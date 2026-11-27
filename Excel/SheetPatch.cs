using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeWorkAssistant.Excel
{
    // Writes single cells into an existing workbook with the Open XML SDK. Only the touched
    // sheets' cells change (each keeps its style); every other part of the file - other sheets,
    // styles, charts, macros, names - is carried over as it is. Text goes in as inline strings,
    // so the shared string table is not touched. A date cell whose style is not a date format
    // gets a copy of that style with a date format. Excel recalculates formulas on next open.
    public static class SheetPatch
    {
        public sealed class CellWrite
        {
            public string Path { get; private set; }
            public string Sheet { get; private set; }
            public int Row { get; private set; }
            public int Column { get; private set; }
            public object Value { get; private set; }

            public CellWrite(string path, string sheet, int row, int column, object value)
            {
                Path = path;
                Sheet = sheet;
                Row = row;
                Column = column;
                Value = value;
            }
        }

        public static void Write(string path, IList<CellWrite> writes)
        {
            if (writes == null || writes.Count == 0)
                return;
            string name = System.IO.Path.GetFileName(path);
            // Excel locks an open workbook; say so before doing anything.
            try
            {
                using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
            }
            catch (FileNotFoundException)
            {
                throw new IOException("\"" + name + "\" no longer exists, so it cannot be updated.");
            }
            catch (IOException ex)
            {
                throw new IOException("Close \"" + name + "\" (it is open in another program) and run again. Nothing was written to it.", ex);
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new IOException("\"" + name + "\" is read-only or you may not change it. Nothing was written to it.", ex);
            }

            string temp = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path),
                "." + Guid.NewGuid().ToString("N") + System.IO.Path.GetExtension(path));
            try
            {
                File.Copy(path, temp);
                File.SetAttributes(temp, File.GetAttributes(temp) | FileAttributes.Hidden);
                using (var doc = SpreadsheetDocument.Open(temp, true))
                {
                    var book = doc.WorkbookPart;
                    var styles = new DateStyles(book.WorkbookStylesPart);
                    var bySheet = new Dictionary<string, List<CellWrite>>(StringComparer.OrdinalIgnoreCase);
                    foreach (var write in writes)
                    {
                        List<CellWrite> list;
                        if (!bySheet.TryGetValue(write.Sheet, out list))
                        {
                            list = new List<CellWrite>();
                            bySheet.Add(write.Sheet, list);
                        }
                        list.Add(write);
                    }
                    foreach (var pair in bySheet)
                        WriteSheet(book, pair.Key, pair.Value, styles, name);
                    styles.Save();

                    // Formulas that use the new values show them as soon as the file opens.
                    var workbook = book.Workbook;
                    if (workbook.CalculationProperties == null)
                        workbook.CalculationProperties = new CalculationProperties();
                    workbook.CalculationProperties.FullCalculationOnLoad = true;
                    workbook.Save();
                }
                File.SetAttributes(temp, File.GetAttributes(temp) & ~FileAttributes.Hidden);
                File.Replace(temp, path, null);
            }
            catch (IOException ex)
            {
                throw new IOException("Could not update \"" + name + "\". Close it in Excel and try again. " + ex.Message, ex);
            }
            finally
            {
                if (File.Exists(temp))
                {
                    try
                    {
                        File.SetAttributes(temp, FileAttributes.Normal);
                        File.Delete(temp);
                    }
                    catch { }
                }
            }
        }

        static void WriteSheet(WorkbookPart book, string sheetName, List<CellWrite> writes, DateStyles styles, string fileName)
        {
            Sheet sheet = null;
            foreach (var candidate in book.Workbook.Sheets.Elements<Sheet>())
            {
                if (candidate.Name != null && string.Equals(candidate.Name.Value, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    sheet = candidate;
                    break;
                }
            }
            var part = sheet == null || sheet.Id == null ? null : book.GetPartById(sheet.Id.Value) as WorksheetPart;
            if (part == null)
                throw new InvalidOperationException("\"" + fileName + "\" has no worksheet named \"" + sheetName + "\".");

            var worksheet = part.Worksheet;
            var data = worksheet.GetFirstChild<SheetData>();
            if (data == null)
                throw new InvalidOperationException("Sheet \"" + sheetName + "\" in \"" + fileName + "\" has no cell data.");
            var rows = RowIndex(data);
            var columnStyles = ColumnStyles(worksheet);
            int maxRow = 0;
            int maxColumn = 0;

            foreach (var write in writes)
            {
                var row = GetRow(data, rows, (uint)write.Row);
                var cell = GetCell(row, write.Row, write.Column, columnStyles);
                if (cell.CellFormula != null)
                    continue;
                SetValue(cell, write.Value, styles);
                maxRow = Math.Max(maxRow, write.Row);
                maxColumn = Math.Max(maxColumn, write.Column);
            }
            Widen(worksheet, maxRow, maxColumn);
            worksheet.Save();
        }

        // Rows by number. A row without its number takes the one after the row before it.
        static SortedDictionary<uint, Row> RowIndex(SheetData data)
        {
            var rows = new SortedDictionary<uint, Row>();
            uint implied = 0;
            foreach (var row in data.Elements<Row>())
            {
                uint index = row.RowIndex != null ? row.RowIndex.Value : implied + 1;
                if (row.RowIndex == null)
                    row.RowIndex = index;
                implied = index;
                rows[index] = row;
            }
            return rows;
        }

        static Row GetRow(SheetData data, SortedDictionary<uint, Row> rows, uint index)
        {
            Row row;
            if (rows.TryGetValue(index, out row))
                return row;
            row = new Row { RowIndex = index };
            Row after = null;
            foreach (var pair in rows)
            {
                if (pair.Key > index)
                {
                    after = pair.Value;
                    break;
                }
            }
            if (after != null)
                data.InsertBefore(row, after);
            else
                data.AppendChild(row);
            rows[index] = row;
            return row;
        }

        static Cell GetCell(Row row, int rowNumber, int column, Dictionary<int, uint> columnStyles)
        {
            int implied = 0;
            Cell later = null;
            foreach (var cell in row.Elements<Cell>())
            {
                int number = cell.CellReference != null ? ColumnOf(cell.CellReference.Value) : implied + 1;
                if (number <= 0)
                    number = implied + 1;
                if (cell.CellReference == null)
                    cell.CellReference = Address(rowNumber, number);
                implied = number;
                if (number == column)
                    return cell;
                if (number > column && later == null)
                    later = cell;
            }

            var created = new Cell { CellReference = Address(rowNumber, column) };
            // A new cell takes the row's or column's format, as Excel would give it.
            uint style;
            if (row.StyleIndex != null && row.CustomFormat != null && row.CustomFormat.Value)
                created.StyleIndex = row.StyleIndex.Value;
            else if (columnStyles.TryGetValue(column, out style))
                created.StyleIndex = style;
            if (later != null)
                row.InsertBefore(created, later);
            else
            {
                OpenXmlElement tail = null;
                foreach (var child in row.ChildElements)
                {
                    if (!(child is Cell))
                    {
                        tail = child;
                        break;
                    }
                }
                if (tail != null)
                    row.InsertBefore(created, tail);
                else
                    row.AppendChild(created);
            }
            return created;
        }

        static Dictionary<int, uint> ColumnStyles(Worksheet worksheet)
        {
            var styles = new Dictionary<int, uint>();
            var columns = worksheet.GetFirstChild<Columns>();
            if (columns == null)
                return styles;
            foreach (var column in columns.Elements<Column>())
            {
                if (column.Min == null || column.Max == null || column.Style == null)
                    continue;
                for (uint c = column.Min.Value; c <= column.Max.Value && c <= 16384; c++)
                    styles[(int)c] = column.Style.Value;
            }
            return styles;
        }

        static void SetValue(Cell cell, object value, DateStyles styles)
        {
            cell.CellValue = null;
            cell.InlineString = null;
            cell.DataType = null;
            if (value == null || value == DBNull.Value)
                return;
            var text = value as string;
            if (text != null && text.Length == 0)
                return;

            if (value is bool)
            {
                cell.DataType = CellValues.Boolean;
                cell.CellValue = new CellValue((bool)value ? "1" : "0");
                return;
            }
            double number;
            if (TryNumber(value, out number) && !double.IsNaN(number) && !double.IsInfinity(number))
            {
                cell.CellValue = new CellValue(number.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            if (value is DateTime)
            {
                var date = (DateTime)value;
                bool withTime = date.TimeOfDay != TimeSpan.Zero;
                uint? style = styles.DateStyle(cell.StyleIndex == null ? 0u : cell.StyleIndex.Value, withTime);
                if (style != null)
                {
                    if (style.Value != 0 || cell.StyleIndex != null)
                        cell.StyleIndex = style.Value;
                    cell.CellValue = new CellValue(date.ToOADate().ToString("R", CultureInfo.InvariantCulture));
                    return;
                }
                text = date.ToString(withTime ? "dd/MM/yyyy HH:mm:ss" : "dd/MM/yyyy", CultureInfo.InvariantCulture);
            }
            if (text == null)
                text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
            text = XmlSafe(text);
            var t = new Text(text);
            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1])))
                t.Space = SpaceProcessingModeValues.Preserve;
            cell.DataType = CellValues.InlineString;
            cell.InlineString = new InlineString(t);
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

        // XML 1.0 cannot hold most control characters.
        static string XmlSafe(string text)
        {
            StringBuilder sb = null;
            for (var i = 0; i < text.Length; i++)
            {
                char c = text[i];
                bool ok = c == '\t' || c == '\n' || c == '\r' || (c >= 0x20 && c != 0xFFFE && c != 0xFFFF);
                if (ok && char.IsHighSurrogate(c))
                    ok = i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]);
                else if (ok && char.IsLowSurrogate(c))
                    ok = i > 0 && char.IsHighSurrogate(text[i - 1]);
                if (ok)
                {
                    if (sb != null) sb.Append(c);
                    continue;
                }
                if (sb == null)
                    sb = new StringBuilder(text, 0, i, text.Length);
            }
            return sb == null ? text : sb.ToString();
        }

        // Grows <dimension ref="A1:F20"> to take in new cells.
        static void Widen(Worksheet worksheet, int maxRow, int maxColumn)
        {
            var dimension = worksheet.SheetDimension;
            if (dimension == null || dimension.Reference == null || maxRow == 0)
                return;
            string reference = dimension.Reference.Value ?? "";
            string[] parts = reference.Split(':');
            string first = parts[0];
            string last = parts.Length > 1 ? parts[1] : parts[0];
            int lastRow = RowOf(last);
            int lastColumn = ColumnOf(last);
            if (lastRow <= 0 || lastColumn <= 0)
                return;
            int row = Math.Max(lastRow, maxRow);
            int column = Math.Max(lastColumn, maxColumn);
            if (row == lastRow && column == lastColumn)
                return;
            dimension.Reference = first + ":" + Address(row, column);
        }

        static string Address(int row, int column)
        {
            return ExcelColumns.Letter(column - 1) + row.ToString(CultureInfo.InvariantCulture);
        }

        static int ColumnOf(string reference)
        {
            int n = 0;
            int i = 0;
            if (reference == null)
                return 0;
            while (i < reference.Length && char.IsLetter(reference[i]))
            {
                n = n * 26 + (char.ToUpperInvariant(reference[i]) - 'A' + 1);
                i++;
            }
            return n;
        }

        static int RowOf(string reference)
        {
            if (reference == null)
                return 0;
            int i = 0;
            while (i < reference.Length && char.IsLetter(reference[i]))
                i++;
            int row;
            return int.TryParse(reference.Substring(i), NumberStyles.None, CultureInfo.InvariantCulture, out row) ? row : 0;
        }

        // Finds or adds a date number format next to a cell's own style.
        sealed class DateStyles
        {
            readonly WorkbookStylesPart _part;
            readonly Dictionary<long, uint> _made = new Dictionary<long, uint>();
            bool _changed;

            public DateStyles(WorkbookStylesPart part)
            {
                _part = part;
            }

            // Null when the workbook has no styles to build on; the date is then written as text.
            public uint? DateStyle(uint current, bool withTime)
            {
                var sheet = _part == null ? null : _part.Stylesheet;
                var formats = sheet == null ? null : sheet.CellFormats;
                if (formats == null)
                    return null;
                var list = new List<CellFormat>();
                foreach (var child in formats.ChildElements)
                {
                    var cellFormat = child as CellFormat;
                    if (cellFormat != null)
                        list.Add(cellFormat);
                }
                if (current >= list.Count)
                    return null;
                var format = list[(int)current];
                uint id = format.NumberFormatId == null ? 0 : format.NumberFormatId.Value;
                if (IsDate(sheet, id))
                    return current;
                long key = current * 2L + (withTime ? 1 : 0);
                uint made;
                if (_made.TryGetValue(key, out made))
                    return made;
                var copy = (CellFormat)format.CloneNode(true);
                copy.NumberFormatId = withTime ? 22u : 14u;
                copy.ApplyNumberFormat = true;
                formats.AppendChild(copy);
                made = (uint)list.Count;
                formats.Count = made + 1;
                _made.Add(key, made);
                _changed = true;
                return made;
            }

            public void Save()
            {
                if (_changed)
                    _part.Stylesheet.Save();
            }

            static bool IsDate(Stylesheet sheet, uint id)
            {
                if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58))
                    return true;
                if (id < 164 || sheet.NumberingFormats == null)
                    return false;
                foreach (var format in sheet.NumberingFormats.Elements<NumberingFormat>())
                {
                    if (format.NumberFormatId == null || format.NumberFormatId.Value != id || format.FormatCode == null)
                        continue;
                    var code = new StringBuilder();
                    bool quoted = false;
                    bool bracket = false;
                    string text = format.FormatCode.Value ?? "";
                    for (var i = 0; i < text.Length; i++)
                    {
                        char c = text[i];
                        if (c == '"') { quoted = !quoted; continue; }
                        if (quoted) continue;
                        if (c == '\\') { i++; continue; }
                        if (c == '[') { bracket = true; continue; }
                        if (c == ']') { bracket = false; continue; }
                        if (!bracket) code.Append(char.ToLowerInvariant(c));
                    }
                    string plain = code.ToString();
                    return plain.IndexOf('d') >= 0 || plain.IndexOf('y') >= 0 || plain.IndexOf('h') >= 0 || plain.IndexOf('s') >= 0;
                }
                return false;
            }
        }
    }
}
