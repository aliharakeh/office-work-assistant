using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Text;
using ClosedXML.Excel;

namespace OfficeWorkAssistant.Excel
{
    public sealed class ExcelLoadResult
    {
        public DataTable Table { get; set; }
        public string[] Sheets { get; set; }
        public string Sheet { get; set; }
        public int TotalRows { get; set; }
        public bool Truncated { get; set; }
    }

    // Shared .xlsx read/write. Column headers stay in Caption; ColumnName is a
    // binding-safe id so WPF DataGrid does not choke on '(', '/', and friends.
    public static class ExcelFile
    {
        static ExcelFile()
        {
            var table = new DataTable();
            var a = AddColumn(table, "Amount (USD)");
            var b = AddColumn(table, "Cost/Unit");
            if (a.Caption != "Amount (USD)" || b.Caption != "Cost/Unit")
                throw new InvalidOperationException("ExcelFile caption check failed.");
            if (a.ColumnName.IndexOfAny(new[] { '(', ')', '/' }) >= 0)
                throw new InvalidOperationException("ExcelFile safe-name check failed.");
            if (FindColumn(table, "Amount (USD)") != a || FindColumn(table, "Cost/Unit") != b)
                throw new InvalidOperationException("ExcelFile find-header check failed.");

            var uniq = new DataTable();
            AddColumn(uniq, "Status");
            uniq.Rows.Add("Open");
            uniq.Rows.Add("open");
            uniq.Rows.Add("Closed");
            uniq.Rows.Add("");
            uniq.Rows.Add(DBNull.Value);
            string[] values = UniqueValues(uniq, 0);
            if (values.Length != 2 || values[0] != "Closed" ||
                !string.Equals(values[1], "Open", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("ExcelFile unique-values check failed.");
        }

        public static ExcelLoadResult Load(string path, string sheetName)
        {
            return Load(path, sheetName, 0);
        }

        // maxRows <= 0 loads everything; a positive value keeps the UI preview small.
        public static ExcelLoadResult Load(string path, string sheetName, int maxRows)
        {
            return Load(path, sheetName, maxRows, true);
        }

        public static ExcelLoadResult Load(string path, string sheetName, int maxRows, bool hasHeaders)
        {
            return Load(path, sheetName, maxRows, hasHeaders ? 1 : 0, true);
        }

        // headerRow: the sheet row with the headers; 0 = no header row, every column is named by
        // its letter. nameBlankHeaders: a blank header cell is named by its letter too.
        // Columns always start at sheet column A, so table letters are sheet letters.
        public static ExcelLoadResult Load(string path, string sheetName, int maxRows, int headerRow, bool nameBlankHeaders)
        {
            if (headerRow < 0)
                throw new InvalidOperationException("The header row cannot be below 0.");
            try
            {
                // Shared read: succeeds even while Excel has the file open.
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var wb = new XLWorkbook(stream))
                {
                    if (wb.Worksheets.Count == 0)
                        throw new InvalidOperationException("The workbook has no sheets.");

                    var sheets = new string[wb.Worksheets.Count];
                    var i = 0;
                    foreach (var w in wb.Worksheets)
                        sheets[i++] = w.Name;

                    var ws = string.IsNullOrEmpty(sheetName)
                        ? wb.Worksheet(1)
                        : wb.Worksheet(sheetName);

                    int total;
                    var source = new SheetSource(Path.GetFullPath(path), ws.Name, headerRow);
                    var table = ToTable(ws, maxRows, source, nameBlankHeaders, out total);

                    return new ExcelLoadResult
                    {
                        Table = table,
                        Sheets = sheets,
                        Sheet = ws.Name,
                        TotalRows = total,
                        Truncated = maxRows > 0 && total > table.Rows.Count
                    };
                }
            }
            catch (Exception ex)
            {
                throw new IOException("Could not read \"" + Path.GetFileName(path) + "\". " +
                    "Make sure it is a valid .xlsx file (a .xls renamed to .xlsx will not open). " + ex.Message, ex);
            }
        }

        // Several sheets of one workbook, opened once: every sheet (allSheets), the named one, or the first.
        // A named sheet the workbook lacks is an error.
        public static List<ExcelLoadResult> LoadSheets(string path, string sheetName, bool allSheets, int maxRows, int headerRow, bool nameBlankHeaders)
        {
            if (headerRow < 0)
                throw new InvalidOperationException("The header row cannot be below 0.");
            IXLWorkbook wb;
            FileStream stream;
            try
            {
                stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                try
                {
                    wb = new XLWorkbook(stream);
                }
                catch
                {
                    stream.Dispose();
                    throw;
                }
            }
            catch (Exception ex)
            {
                throw new IOException("Could not read \"" + Path.GetFileName(path) + "\". " +
                    "Make sure it is a valid .xlsx file (a .xls renamed to .xlsx will not open). " + ex.Message, ex);
            }
            using (stream)
            using (wb)
            {
                if (wb.Worksheets.Count == 0)
                    throw new InvalidOperationException("\"" + Path.GetFileName(path) + "\" has no sheets.");
                var sheets = new List<string>();
                foreach (var w in wb.Worksheets)
                    sheets.Add(w.Name);
                var wanted = new List<IXLWorksheet>();
                if (allSheets)
                {
                    foreach (var w in wb.Worksheets)
                        wanted.Add(w);
                }
                else if (string.IsNullOrEmpty(sheetName))
                    wanted.Add(wb.Worksheet(1));
                else
                {
                    IXLWorksheet found;
                    if (!wb.Worksheets.TryGetWorksheet(sheetName, out found))
                        throw new InvalidOperationException("\"" + Path.GetFileName(path) + "\" has no sheet named \"" + sheetName + "\".");
                    wanted.Add(found);
                }
                var results = new List<ExcelLoadResult>();
                foreach (var ws in wanted)
                {
                    int total;
                    var source = new SheetSource(Path.GetFullPath(path), ws.Name, headerRow);
                    var table = ToTable(ws, maxRows, source, nameBlankHeaders, out total);
                    results.Add(new ExcelLoadResult
                    {
                        Table = table,
                        Sheets = sheets.ToArray(),
                        Sheet = ws.Name,
                        TotalRows = total,
                        Truncated = maxRows > 0 && total > table.Rows.Count
                    });
                }
                return results;
            }
        }

        // Writes the table to a brand-new workbook with one sheet.
        public static void Save(DataTable table, string path)
        {
            Save(table, path, "Result", false);
        }

        // append = false: create/overwrite the file with one sheet.
        // append = true: add a new sheet to the existing workbook, leaving its other sheets alone.
        public static void Save(DataTable table, string path, string sheetName, bool append)
        {
            string error = CheckSheetName(sheetName);
            if (error != null)
                throw new InvalidOperationException(error);

            if (!append)
            {
                using (var wb = new XLWorkbook())
                {
                    WriteSheet(wb.Worksheets.Add(sheetName.Trim()), table);
                    AddChartSheets(wb, table, sheetName.Trim(), path);
                    wb.SaveAs(path);
                }
                WriteCharts(path, sheetName.Trim(), table);
                return;
            }

            // Copy into memory first: ClosedXML keeps reading from the stream while the workbook is open.
            var copy = new MemoryStream();
            try
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    stream.CopyTo(copy);
                copy.Position = 0;
            }
            catch (Exception ex)
            {
                copy.Dispose();
                throw new IOException("Could not read \"" + Path.GetFileName(path) + "\". " + ex.Message, ex);
            }

            // Save beside the original, then swap, so a failed save never damages the workbook.
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (copy)
                using (var book = new XLWorkbook(copy))
                {
                    foreach (var w in book.Worksheets)
                    {
                        if (string.Equals(w.Name, sheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("\"" + Path.GetFileName(path) +
                                "\" already has a sheet named \"" + w.Name + "\". Pick another sheet name.");
                    }
                    WriteSheet(book.Worksheets.Add(sheetName.Trim()), table);
                    AddChartSheets(book, table, sheetName.Trim(), path);
                    book.SaveAs(temp);
                }
                WriteCharts(temp, sheetName.Trim(), table);
                File.Replace(temp, path, null);
            }
            catch (IOException ex)
            {
                throw new IOException("Could not update \"" + Path.GetFileName(path) +
                    "\". Close it in Excel and try again. " + ex.Message, ex);
            }
            finally
            {
                if (File.Exists(temp))
                {
                    try { File.Delete(temp); }
                    catch { }
                }
            }
        }

        internal static void SavePipelineOutput(DataTable table, string path, string sheetName, bool append, bool replace)
        {
            if (append)
            {
                Save(table, path, sheetName, true);
                return;
            }

            string temporary = Path.Combine(Path.GetDirectoryName(path), "." + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                Save(table, temporary, sheetName, false);
                if (replace && File.Exists(path))
                    File.Replace(temporary, path, null);
                else
                    File.Move(temporary, path);
            }
            finally
            {
                if (File.Exists(temporary))
                    File.Delete(temporary);
            }
        }

        // Null when the name works as an Excel sheet name; otherwise the reason it does not.
        public static string CheckSheetName(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return "Enter a sheet name.";
            name = name.Trim();
            if (name.Length > 31)
                return "A sheet name can have at most 31 characters.";
            if (name.IndexOfAny(new[] { '[', ']', ':', '*', '?', '/', '\\' }) >= 0)
                return "A sheet name cannot contain [ ] : * ? / \\";
            if (name[0] == '\'' || name[name.Length - 1] == '\'')
                return "A sheet name cannot start or end with an apostrophe.";
            return null;
        }

        // A table whose names were all made up (no header row) is written without a header
        // row; otherwise made-up names are written as blank header cells.
        static void WriteSheet(IXLWorksheet ws, DataTable table)
        {
            int top = HasRealHeader(table) ? 1 : 0;
            if (top == 1)
            {
                for (var c = 0; c < table.Columns.Count; c++)
                    SetText(ws.Cell(1, c + 1), RealHeader(table.Columns[c]));
            }

            for (var r = 0; r < table.Rows.Count; r++)
            {
                int row = r + 1 + top;
                for (var c = 0; c < table.Columns.Count; c++)
                {
                    var v = table.Rows[r][c];
                    if (v == null || v == DBNull.Value)
                        continue;
                    if (v is DateTime)
                    {
                        DateTime dt = (DateTime)v;
                        ws.Cell(row, c + 1).Value = dt;
                        ws.Cell(row, c + 1).Style.DateFormat.Format =
                            dt.TimeOfDay == TimeSpan.Zero ? "dd/MM/yyyy" : "dd/MM/yyyy HH:mm:ss";
                    }
                    else if (v is bool)
                        ws.Cell(row, c + 1).Value = (bool)v;
                    else if (v is double)
                        ws.Cell(row, c + 1).Value = (double)v;
                    else if (v is float)
                        ws.Cell(row, c + 1).Value = (double)(float)v;
                    else if (v is int)
                        ws.Cell(row, c + 1).Value = (double)(int)v;
                    else if (v is long)
                        ws.Cell(row, c + 1).Value = (double)(long)v;
                    else if (v is decimal)
                        ws.Cell(row, c + 1).Value = (double)(decimal)v;
                    else if (v is TimeSpan)
                        ws.Cell(row, c + 1).Value = (TimeSpan)v;
                    else if (v is short || v is byte || v is uint || v is ulong || v is ushort || v is sbyte)
                        ws.Cell(row, c + 1).Value = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                    else
                        SetText(ws.Cell(row, c + 1), Convert.ToString(v, CultureInfo.InvariantCulture));
                }
            }

            var style = GetStyle(table);
            if (style != null)
                WriteStyle(ws, table, style, top);
        }

        // Text is written as text. Assigning it to Value would let ClosedXML guess: "007" became 7, and "4, 6"
        // or "2026-01" a date. An empty text leaves the cell empty.
        static void SetText(IXLCell cell, string text)
        {
            if (string.IsNullOrEmpty(text))
                return;
            if (text.Length > 32767)
                throw new InvalidOperationException("Cell " + cell.Address + " holds more text than Excel allows (32,767 characters).");
            cell.SetValue<string>(text);
        }

        static bool HasRealHeader(DataTable table)
        {
            if (table.Columns.Count == 0)
                return true;
            foreach (DataColumn col in table.Columns)
            {
                if (!IsGeneratedHeader(col))
                    return true;
            }
            return false;
        }

        // ---------- made-up header names ----------

        const string GeneratedKey = "OfficeWorkAssistant.GeneratedHeader";

        // True when the header is a stand-in (the column letter) for a blank or missing header cell.
        public static bool IsGeneratedHeader(DataColumn col)
        {
            return col != null && col.ExtendedProperties.ContainsKey(GeneratedKey);
        }

        public static void MarkGeneratedHeader(DataColumn col, bool generated)
        {
            if (col == null)
                return;
            if (generated)
                col.ExtendedProperties[GeneratedKey] = true;
            else if (col.ExtendedProperties.ContainsKey(GeneratedKey))
                col.ExtendedProperties.Remove(GeneratedKey);
        }

        // The header the sheet really has: blank for a made-up name.
        public static string RealHeader(DataColumn col)
        {
            return IsGeneratedHeader(col) ? "" : Header(col);
        }

        // ---------- styles from the Highlight and Format sheet steps ----------

        const string StyleKey = "OfficeWorkAssistant.Style";

        // How Save should style this table; null when it is plain.
        public static SheetStyle GetStyle(DataTable table)
        {
            if (table == null || !table.ExtendedProperties.ContainsKey(StyleKey))
                return null;
            return table.ExtendedProperties[StyleKey] as SheetStyle;
        }

        // A copy of the table that carries the style. Tables are shared between steps, so the
        // input itself is never changed.
        public static DataTable WithStyle(DataTable table, SheetStyle style)
        {
            var copy = table.Copy();
            SheetOrigin.CopyRows(table, copy);
            copy.ExtendedProperties[StyleKey] = style;
            return copy;
        }

        // For a step's own new result: rows may have moved, so an old style no longer fits.
        public static void ClearStyle(DataTable table)
        {
            if (table != null && table.ExtendedProperties.ContainsKey(StyleKey))
                table.ExtendedProperties.Remove(StyleKey);
        }

        // ---------- charts from the Chart step ----------

        const string ChartsKey = "OfficeWorkAssistant.Charts";

        // The charts Save adds with this table, oldest first; empty when there are none.
        public static IList<SheetChart> GetCharts(DataTable table)
        {
            var charts = table == null ? null : table.ExtendedProperties[ChartsKey] as List<SheetChart>;
            return charts == null ? new SheetChart[0] : (IList<SheetChart>)charts.AsReadOnly();
        }

        // A copy of the table with one more chart. The input and its chart list stay as they are.
        public static DataTable WithChart(DataTable table, SheetChart chart)
        {
            var copy = table.Copy();
            SheetOrigin.CopyRows(table, copy);
            var charts = new List<SheetChart>();
            foreach (var c in GetCharts(table))
                charts.Add(c);
            charts.Add(chart.Copy());
            copy.ExtendedProperties[ChartsKey] = charts;
            return copy;
        }

        // For a step's own new result: columns may have moved, so the charts' columns no longer fit.
        public static void ClearCharts(DataTable table)
        {
            if (table != null && table.ExtendedProperties.ContainsKey(ChartsKey))
                table.ExtendedProperties.Remove(ChartsKey);
        }

        // Empty sheets for the charts that go on a sheet of their own.
        static void AddChartSheets(XLWorkbook book, DataTable table, string dataSheet, string path)
        {
            foreach (var name in SheetChartWriter.ChartSheets(GetCharts(table), dataSheet))
            {
                string error = CheckSheetName(name);
                if (error != null)
                    throw new InvalidOperationException("Chart sheet \"" + name + "\": " + error);
                IXLWorksheet existing;
                if (book.Worksheets.TryGetWorksheet(name, out existing))
                    throw new InvalidOperationException("\"" + Path.GetFileName(path) + "\" already has a sheet named \"" + existing.Name +
                        "\". Pick another sheet name for the chart.");
                book.Worksheets.Add(name);
            }
        }

        static void WriteCharts(string path, string dataSheet, DataTable table)
        {
            var charts = GetCharts(table);
            if (charts.Count > 0)
                SheetChartWriter.Write(path, dataSheet, table, HasRealHeader(table) ? 1 : 0, charts);
        }

        // Bottom layer first, so each later one only changes what it sets.
        // top: 1 when row 1 holds the headers, 0 when the data starts in row 1.
        static void WriteStyle(IXLWorksheet ws, DataTable table, SheetStyle style, int top)
        {
            ws.RightToLeft = style.RightToLeft;
            int rows = table.Rows.Count;
            int cols = table.Columns.Count;
            if (cols == 0)
                return;
            int first = top + 1;

            var sheet = style.AllCells;
            if (sheet != null && style.BorderValuesOnly && sheet.Border != CellBorder.None)
            {
                var line = BorderLine(sheet.Border);
                sheet = sheet.Copy();
                sheet.Border = CellBorder.None;
                for (var c = 0; c < cols && top == 1; c++)
                {
                    if (RealHeader(table.Columns[c]).Length > 0)
                        ws.Cell(1, c + 1).Style.Border.OutsideBorder = line;
                }
                for (var r = 0; r < rows; r++)
                {
                    for (var c = 0; c < cols; c++)
                    {
                        var value = table.Rows[r][c];
                        if (value != null && value != DBNull.Value && !string.Empty.Equals(value))
                            ws.Cell(r + first, c + 1).Style.Border.OutsideBorder = line;
                    }
                }
            }
            if (sheet != null && !sheet.IsEmpty && rows + top > 0)
                Apply(ws.Range(1, 1, rows + top, cols), sheet);

            if (rows > 0)
            {
                var data = ws.Range(first, 1, rows + top, cols);
                Apply(data, style.DataRows);
                Apply(data, style.DefaultColumn);
                if (style.Band != null)
                {
                    for (var r = 1; r < rows; r += 2)
                        Apply(ws.Range(r + first, 1, r + first, cols), style.Band);
                }
                foreach (var pair in style.Columns)
                {
                    if (pair.Key < cols)
                        Apply(ws.Range(first, pair.Key + 1, rows + top, pair.Key + 1), pair.Value);
                }
                foreach (var pair in style.Rows)
                {
                    if (pair.Key < rows)
                        Apply(ws.Range(pair.Key + first, 1, pair.Key + first, cols), pair.Value);
                }
                foreach (var cell in style.CellKeys)
                {
                    if (cell.Key < rows && cell.Value < cols)
                        Apply(ws.Range(cell.Key + first, cell.Value + 1, cell.Key + first, cell.Value + 1), style.CellOnly(cell.Key, cell.Value));
                }
            }
            if (style.Header != null && top == 1)
                Apply(ws.Range(1, 1, 1, cols), style.Header);

            if (style.AutoFit)
                ws.Columns(1, cols).AdjustToContents();
            if (style.DefaultColumnWidth > 0)
                ws.Columns(1, cols).Width = style.DefaultColumnWidth;
            foreach (var pair in style.Widths)
            {
                if (pair.Key < cols)
                    ws.Column(pair.Key + 1).Width = pair.Value;
            }
            if (style.FreezeRows > 0 || style.FreezeColumns > 0)
                ws.SheetView.Freeze(style.FreezeRows, style.FreezeColumns);
            if (style.AutoFilter)
                ws.Range(1, 1, Math.Max(rows + top, 1), cols).SetAutoFilter();
        }

        static void Apply(IXLRange range, CellStyle s)
        {
            if (s == null)
                return;
            var st = range.Style;
            string hex = NamedColors.ToHex(s.Fill);
            if (!string.IsNullOrEmpty(hex))
                st.Fill.BackgroundColor = XLColor.FromHtml(hex);
            hex = NamedColors.ToHex(s.FontColor);
            if (!string.IsNullOrEmpty(hex))
                st.Font.FontColor = XLColor.FromHtml(hex);
            if (s.Bold)
                st.Font.Bold = true;
            if (s.Italic)
                st.Font.Italic = true;
            if (s.Underline)
                st.Font.Underline = XLFontUnderlineValues.Single;
            if (s.Strike)
                st.Font.Strikethrough = true;
            if (s.Border != CellBorder.None)
            {
                var line = BorderLine(s.Border);
                st.Border.OutsideBorder = line;
                st.Border.InsideBorder = line;
            }
            if (!string.IsNullOrWhiteSpace(s.NumberFormat))
                st.NumberFormat.Format = s.NumberFormat.Trim();
            if (s.Align == CellAlign.Left)
                st.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            else if (s.Align == CellAlign.Center)
                st.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            else if (s.Align == CellAlign.Right)
                st.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
            if (s.VerticalAlign == CellVerticalAlign.Top)
                st.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            else if (s.VerticalAlign == CellVerticalAlign.Center)
                st.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            else if (s.VerticalAlign == CellVerticalAlign.Bottom)
                st.Alignment.Vertical = XLAlignmentVerticalValues.Bottom;
            if (s.Wrap)
                st.Alignment.WrapText = true;
        }

        static XLBorderStyleValues BorderLine(CellBorder border)
        {
            return border == CellBorder.Thick ? XLBorderStyleValues.Medium : XLBorderStyleValues.Thin;
        }

        public static DataColumn AddColumn(DataTable table, string header)
        {
            string caption = string.IsNullOrWhiteSpace(header)
                ? "Column" + (table.Columns.Count + 1)
                : header.Trim();
            var col = table.Columns.Add(UniqueName(table, SafeId(caption)), typeof(object));
            col.Caption = caption;
            return col;
        }

        public static string Header(DataColumn col)
        {
            if (col == null)
                return "";
            if (col.Caption != null)
                return col.Caption;
            return col.ColumnName ?? "";
        }

        // Distinct non-blank display texts, case-insensitive, sorted. Dates match Save.
        public static string[] UniqueValues(DataTable table, int columnIndex)
        {
            if (table == null)
                throw new InvalidOperationException("Choose a data file first.");
            if (columnIndex < 0 || columnIndex >= table.Columns.Count)
                throw new InvalidOperationException("Column is not in the file.");

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var list = new List<string>();
            for (var r = 0; r < table.Rows.Count; r++)
            {
                string text = CellText(table.Rows[r][columnIndex]);
                if (text.Length == 0)
                    continue;
                if (seen.Add(text))
                    list.Add(text);
            }
            list.Sort(StringComparer.OrdinalIgnoreCase);
            return list.ToArray();
        }

        // An id (ColumnName) or header. Real headers win over made-up letter names, and an
        // old "Column3" still finds the 3rd column when that one has no real header.
        // "[Order Date]", as formulas write it, looks for that exact header before any id.
        public static DataColumn FindColumn(DataTable table, string name)
        {
            if (table == null || string.IsNullOrEmpty(name))
                return null;
            if (table.Columns.Contains(name) && !IsGeneratedHeader(table.Columns[name]))
                return table.Columns[name];
            for (var pass = 0; pass < 2; pass++)
            {
                for (var i = 0; i < table.Columns.Count; i++)
                {
                    var col = table.Columns[i];
                    if (IsGeneratedHeader(col) != (pass == 1))
                        continue;
                    if (string.Equals(col.ColumnName, name, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(Header(col), name, StringComparison.OrdinalIgnoreCase))
                        return col;
                }
            }
            int number;
            if (name.Length > 6 && name.StartsWith("Column", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(name.Substring(6), NumberStyles.None, CultureInfo.InvariantCulture, out number) &&
                number >= 1 && number <= table.Columns.Count && RealHeader(table.Columns[number - 1]).Length == 0)
                return table.Columns[number - 1];
            if (name.Length > 2 && name[0] == '[' && name[name.Length - 1] == ']')
            {
                string header = name.Substring(1, name.Length - 2).Trim();
                foreach (DataColumn col in table.Columns)
                {
                    if (!IsGeneratedHeader(col) && string.Equals(Header(col).Trim(), header, StringComparison.OrdinalIgnoreCase))
                        return col;
                }
                return FindColumn(table, header);
            }
            return null;
        }

        static DataTable ToTable(IXLWorksheet ws, int maxRows, SheetSource source, bool nameBlankHeaders, out int total)
        {
            var table = new DataTable();
            table.Locale = CultureInfo.InvariantCulture;
            total = 0;
            var range = ws.RangeUsed();
            if (range == null)
                return table;

            int headerRow = source.HeaderRow;
            int colCount = range.LastColumn().ColumnNumber();
            for (var c = 1; c <= colCount; c++)
            {
                var name = headerRow > 0 ? ws.Cell(headerRow, c).GetString().Trim() : "";
                DataColumn col;
                if (name.Length == 0 && (headerRow == 0 || nameBlankHeaders))
                {
                    col = AddColumn(table, ExcelColumns.Letter(c - 1));
                    MarkGeneratedHeader(col, true);
                }
                else
                {
                    col = AddColumn(table, name);
                    col.Caption = name;
                }
                SheetOrigin.SetColumn(col, source, c);
            }

            foreach (var row in range.RowsUsed())
            {
                int number = row.RowNumber();
                if (number <= headerRow)
                    continue;
                total++;
                if (maxRows > 0 && table.Rows.Count >= maxRows)
                    continue;
                var dr = table.NewRow();
                for (var c = 1; c <= colCount; c++)
                    dr[c - 1] = CellValue(ws.Cell(number, c));
                table.Rows.Add(dr);
                SheetOrigin.Set(dr, new RowOrigin(source, number));
            }

            return table;
        }

        static string CellText(object value)
        {
            if (value == null || value == DBNull.Value)
                return "";
            if (value is DateTime)
            {
                DateTime dt = (DateTime)value;
                return dt.TimeOfDay == TimeSpan.Zero
                    ? dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                    : dt.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
            }
            string text = Convert.ToString(value, CultureInfo.InvariantCulture);
            return text != null ? text.Trim() : "";
        }

        internal static object CellValue(IXLCell cell)
        {
            if (cell == null || cell.IsEmpty())
                return DBNull.Value;
            try
            {
                return cell.Value;
            }
            catch
            {
                try { return cell.GetFormattedString(); }
                catch { return DBNull.Value; }
            }
        }

        static string SafeId(string header)
        {
            var sb = new StringBuilder(header.Length);
            for (var i = 0; i < header.Length; i++)
            {
                char c = header[i];
                if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_')
                    sb.Append(c);
                else
                    sb.Append('_');
            }
            if (sb.Length == 0)
                return "Column";
            if (sb[0] >= '0' && sb[0] <= '9')
                sb.Insert(0, 'C');
            return sb.ToString();
        }

        static string UniqueName(DataTable table, string name)
        {
            if (!table.Columns.Contains(name))
                return name;
            var n = 2;
            while (table.Columns.Contains(name + "_" + n))
                n++;
            return name + "_" + n;
        }
    }
}
