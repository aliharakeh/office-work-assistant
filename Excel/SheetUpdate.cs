using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using ClosedXML.Excel;

namespace OfficeWorkAssistant.Excel
{
    // Save mode "Update original sheet": puts a table's values back into the sheets its rows were
    // loaded from. Plan reads the workbooks and lists each cell to change; Apply plans again
    // against the disk and writes only those cells (SheetPatch), leaving the rest of the file alone.
    public static class SheetUpdate
    {
        public const string StatusChange = "Change";
        public const string StatusNewColumn = "New column";
        public const string StatusNewHeader = "New column header";
        public const string StatusKeptFormula = "Kept formula";
        public const string StatusNoOrigin = "No origin";
        public const string StatusWritten = "Written";

        const string InputKey = "OfficeWorkAssistant.UpdateInput";
        const string TargetsKey = "OfficeWorkAssistant.UpdateTargets";
        // "New value" has a binding id of New_value, so it is read by position.
        const int NewValueColumn = 6;

        public static DataTable Plan(DataTable input)
        {
            List<SheetPatch.CellWrite> writes;
            return Build(input, out writes);
        }

        // Plans again against the files as they are now, writes, and returns the plan with the
        // written lines marked. One workbook at a time, each through a temporary copy.
        public static DataTable Apply(DataTable plan)
        {
            var input = InputOf(plan);
            List<SheetPatch.CellWrite> writes;
            var fresh = Build(input, out writes);
            var byPath = new Dictionary<string, List<SheetPatch.CellWrite>>(StringComparer.OrdinalIgnoreCase);
            var paths = new List<string>();
            foreach (var write in writes)
            {
                List<SheetPatch.CellWrite> list;
                if (!byPath.TryGetValue(write.Path, out list))
                {
                    list = new List<SheetPatch.CellWrite>();
                    byPath.Add(write.Path, list);
                    paths.Add(write.Path);
                }
                list.Add(write);
            }
            foreach (var path in paths)
                SheetPatch.Write(path, byPath[path]);
            foreach (DataRow row in fresh.Rows)
            {
                if (IsWritable(row["Status"] as string))
                    row["Status"] = StatusWritten;
            }
            return fresh;
        }

        public static bool IsPlan(DataTable table)
        {
            return table != null && table.ExtendedProperties.ContainsKey(InputKey);
        }

        static DataTable InputOf(DataTable plan)
        {
            var input = plan == null || !plan.ExtendedProperties.ContainsKey(InputKey) ? null : plan.ExtendedProperties[InputKey] as DataTable;
            if (input == null)
                throw new InvalidOperationException("Run the pipeline again: this update has no data to write.");
            return input;
        }

        static bool IsWritable(string status)
        {
            return status == StatusChange || status == StatusNewColumn || status == StatusNewHeader;
        }

        // The workbooks this plan updates: every one its rows came from, changed cells or not,
        // so no other step may replace them in the same run.
        public static List<string> Workbooks(DataTable plan)
        {
            var paths = plan == null || !plan.ExtendedProperties.ContainsKey(TargetsKey) ? null : plan.ExtendedProperties[TargetsKey] as string[];
            return new List<string>(paths ?? new string[0]);
        }

        // "12 cells in C:\...\Book.xlsx > Data", one per sheet; with notes, then what is left out.
        public static List<string> Describe(DataTable plan, bool notes)
        {
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var order = new List<string>();
            int formulas = 0;
            int orphans = 0;
            foreach (DataRow row in plan.Rows)
            {
                var status = row["Status"] as string;
                if (status == StatusKeptFormula)
                    formulas++;
                else if (status == StatusNoOrigin)
                    orphans++;
                if (!IsWritable(status) && status != StatusWritten)
                    continue;
                string key = row["Workbook"] + " > " + row["Sheet"];
                int n;
                if (!counts.TryGetValue(key, out n))
                    order.Add(key);
                counts[key] = n + 1;
            }
            var lines = new List<string>();
            foreach (var key in order)
                lines.Add(Count(counts[key], "cell") + " in " + key);
            if (!notes)
                return lines;
            if (lines.Count == 0)
                lines.Add("No cell changes.");
            if (formulas > 0)
                lines.Add(Count(formulas, "formula cell") + " kept (not overwritten).");
            if (orphans > 0)
                lines.Add(Count(orphans, "row") + " not from a loaded sheet, not written.");
            return lines;
        }

        static string Count(int n, string noun)
        {
            return n.ToString(CultureInfo.InvariantCulture) + " " + noun + (n == 1 ? "" : "s");
        }

        // Null when the plans agree; otherwise why two of them want different values in one cell.
        public static string Conflict(IEnumerable<DataTable> plans)
        {
            var seen = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (var plan in plans)
            {
                foreach (DataRow row in plan.Rows)
                {
                    if (!IsWritable(row["Status"] as string))
                        continue;
                    string key = row["Workbook"] + "|" + row["Sheet"] + "|" + row["Cell"];
                    object other;
                    if (seen.TryGetValue(key, out other) && !Same(other, row[NewValueColumn]))
                        return "Two updates write different values to cell " + row["Cell"] + " of sheet '" + row["Sheet"] +
                            "' in " + row["Workbook"] + ".";
                    seen[key] = row[NewValueColumn];
                }
            }
            return null;
        }

        static DataTable NewPlan(DataTable input)
        {
            var plan = new DataTable { Locale = CultureInfo.InvariantCulture };
            foreach (var header in new[] { "Row", "Workbook", "Sheet", "Cell", "Header", "Old value", "New value", "Status" })
                ExcelFile.AddColumn(plan, header);
            plan.ExtendedProperties[InputKey] = input;
            return plan;
        }

        static void Line(DataTable plan, int row, string path, string sheet, string cell, string header,
            object old, object value, string status)
        {
            plan.Rows.Add(row > 0 ? (object)(double)row : DBNull.Value, path ?? "", sheet ?? "", cell ?? "", header ?? "",
                old ?? DBNull.Value, value ?? DBNull.Value, status);
        }

        static DataTable Build(DataTable input, out List<SheetPatch.CellWrite> writes)
        {
            if (input == null)
                throw new InvalidOperationException("Connect the data to write back.");
            writes = new List<SheetPatch.CellWrite>();
            var plan = NewPlan(input);

            // Rows by the sheet they came from, in first-seen order.
            var groups = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            var sources = new Dictionary<string, SheetSource>(StringComparer.Ordinal);
            var paths = new List<string>();
            for (var r = 0; r < input.Rows.Count; r++)
            {
                var origin = SheetOrigin.Of(input.Rows[r]);
                if (origin == null)
                    continue;
                List<int> list;
                if (!groups.TryGetValue(origin.Source.Key, out list))
                {
                    list = new List<int>();
                    groups.Add(origin.Source.Key, list);
                    sources.Add(origin.Source.Key, origin.Source);
                    if (!paths.Exists(p => string.Equals(p, origin.Source.Path, StringComparison.OrdinalIgnoreCase)))
                        paths.Add(origin.Source.Path);
                }
                list.Add(r);
            }

            foreach (var path in paths)
            {
                using (var copy = ReadCopy(path))
                using (var book = new XLWorkbook(copy))
                {
                    foreach (var pair in groups)
                    {
                        var source = sources[pair.Key];
                        if (!string.Equals(source.Path, path, StringComparison.OrdinalIgnoreCase))
                            continue;
                        IXLWorksheet ws;
                        if (!book.Worksheets.TryGetWorksheet(source.Sheet, out ws))
                            throw new InvalidOperationException("\"" + Path.GetFileName(path) + "\" no longer has a sheet named \"" +
                                source.Sheet + "\".");
                        PlanSheet(input, pair.Value, source, ws, plan, writes);
                    }
                }
            }

            plan.ExtendedProperties[TargetsKey] = paths.ToArray();

            // Rows a step made from scratch have no sheet row to go back to.
            for (var r = 0; r < input.Rows.Count; r++)
            {
                if (SheetOrigin.Of(input.Rows[r]) == null)
                    Line(plan, r + 1, "", "", "", "", null, null, StatusNoOrigin);
            }
            return plan;
        }

        static void PlanSheet(DataTable input, List<int> rows, SheetSource source, IXLWorksheet ws,
            DataTable plan, List<SheetPatch.CellWrite> writes)
        {
            int width = input.Columns.Count;
            var numbers = new int[width];
            var added = new bool[width];
            var used = new Dictionary<int, DataColumn>();
            for (var c = 0; c < width; c++)
            {
                var column = input.Columns[c];
                int n = SheetOrigin.ColumnIn(column, source);
                if (n <= 0)
                    continue;
                DataColumn other;
                if (used.TryGetValue(n, out other))
                    throw new InvalidOperationException("Columns '" + ExcelFile.Header(other) + "' and '" + ExcelFile.Header(column) +
                        "' both come from column " + ExcelColumns.Letter(n - 1) + " of sheet '" + source.Sheet +
                        "'. Remove one of them before updating the sheet.");
                used.Add(n, column);
                numbers[c] = n;
            }

            // Columns the sheet does not have go after its used range, in table order.
            var last = ws.LastColumnUsed();
            int next = (last == null ? 0 : last.ColumnNumber()) + 1;
            foreach (var n in used.Keys)
                next = Math.Max(next, n + 1);
            for (var c = 0; c < width; c++)
            {
                if (numbers[c] > 0)
                    continue;
                var column = input.Columns[c];
                string header = ExcelFile.RealHeader(column);
                bool withHeader = source.HeaderRow > 0 && header.Length > 0;
                bool withValues = false;
                foreach (var r in rows)
                {
                    if (!IsEmpty(input.Rows[r][c]))
                    {
                        withValues = true;
                        break;
                    }
                }
                if (!withHeader && !withValues)
                    continue;
                if (next > 16384)
                    throw new InvalidOperationException("Sheet '" + source.Sheet + "' has no room for column '" + header + "'.");
                numbers[c] = next++;
                added[c] = true;
                if (withHeader)
                {
                    Line(plan, 0, source.Path, source.Sheet, Address(source.HeaderRow, numbers[c]), header, null, header, StatusNewHeader);
                    writes.Add(new SheetPatch.CellWrite(source.Path, source.Sheet, source.HeaderRow, numbers[c], header));
                }
            }

            var seen = new Dictionary<long, int>();
            foreach (var r in rows)
            {
                int sheetRow = SheetOrigin.Of(input.Rows[r]).Row;
                for (var c = 0; c < width; c++)
                {
                    int n = numbers[c];
                    if (n == 0)
                        continue;
                    object value = input.Rows[r][c];
                    long key = (long)sheetRow * 20000 + n;
                    int before;
                    if (seen.TryGetValue(key, out before))
                    {
                        if (!Same(input.Rows[before][c], value))
                            throw new InvalidOperationException("Result rows " + (before + 1).ToString(CultureInfo.InvariantCulture) + " and " +
                                (r + 1).ToString(CultureInfo.InvariantCulture) + " both come from row " +
                                sheetRow.ToString(CultureInfo.InvariantCulture) + " of sheet '" + source.Sheet +
                                "' but differ in column '" + ExcelFile.Header(input.Columns[c]) + "'.");
                        continue;
                    }
                    seen.Add(key, r);

                    var cell = ws.Cell(sheetRow, n);
                    object old = added[c] ? DBNull.Value : ExcelFile.CellValue(cell);
                    if (Same(old, value))
                        continue;
                    string address = Address(sheetRow, n);
                    string header = ExcelFile.Header(input.Columns[c]);
                    if (!added[c] && cell.HasFormula)
                    {
                        Line(plan, r + 1, source.Path, source.Sheet, address, header, old, value, StatusKeptFormula);
                        continue;
                    }
                    Line(plan, r + 1, source.Path, source.Sheet, address, header, old, value, added[c] ? StatusNewColumn : StatusChange);
                    writes.Add(new SheetPatch.CellWrite(source.Path, source.Sheet, sheetRow, n, value));
                }
            }
        }

        static MemoryStream ReadCopy(string path)
        {
            var copy = new MemoryStream();
            try
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    stream.CopyTo(copy);
                copy.Position = 0;
                return copy;
            }
            catch (Exception ex)
            {
                copy.Dispose();
                throw new IOException("Could not read \"" + Path.GetFileName(path) + "\" to update it. " + ex.Message, ex);
            }
        }

        static string Address(int row, int column)
        {
            return ExcelColumns.Letter(column - 1) + row.ToString(CultureInfo.InvariantCulture);
        }

        static bool IsEmpty(object value)
        {
            return value == null || value == DBNull.Value || (value is string && ((string)value).Length == 0);
        }

        // Same cell content: numbers by value, text exactly (spaces count, so cleaned text is written).
        internal static bool Same(object a, object b)
        {
            bool ea = IsEmpty(a);
            bool eb = IsEmpty(b);
            if (ea || eb)
                return ea == eb;
            double x;
            double y;
            if (TryNumber(a, out x) && TryNumber(b, out y))
                return x == y || Math.Abs(x - y) <= 1e-12 * Math.Max(Math.Abs(x), Math.Abs(y));
            if (a is DateTime && b is DateTime)
                return (DateTime)a == (DateTime)b;
            if (a is bool && b is bool)
                return (bool)a == (bool)b;
            return string.Equals(Text(a), Text(b), StringComparison.Ordinal);
        }

        static bool TryNumber(object value, out double number)
        {
            number = 0;
            if (value is double) number = (double)value;
            else if (value is float) number = (float)value;
            else if (value is int) number = (int)value;
            else if (value is long) number = (long)value;
            else if (value is decimal) number = (double)(decimal)value;
            else if (value is short) number = (short)value;
            else if (value is byte) number = (byte)value;
            else return false;
            return true;
        }

        static string Text(object value)
        {
            if (value is DateTime)
            {
                DateTime dt = (DateTime)value;
                return dt.ToString(dt.TimeOfDay == TimeSpan.Zero ? "dd/MM/yyyy" : "dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
            }
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        }
    }
}
