using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeWorkAssistant.Expressions;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Sheet = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeWorkAssistant.Excel
{
    public enum ChartType
    {
        Column,
        Bar,
        Line,
        Pie
    }

    public enum ChartPlacement
    {
        // On the data's sheet, to the right of the last column.
        BesideData,
        // On a sheet of its own; the series still read the data sheet.
        OwnSheet
    }

    public enum ChartSize
    {
        Small,
        Medium,
        Large
    }

    // One Excel chart that Save adds next to the table it travels with (ExcelFile.WithChart).
    // Columns are 0-based positions in that table, so a step that moves columns must drop it.
    public sealed class SheetChart
    {
        public ChartType Type;
        public string Title = "";
        // -1: no categories (1, 2, 3...).
        public int CategoryColumn = -1;
        public List<int> ValueColumns = new List<int>();
        public bool Legend = true;
        public bool DataLabels;
        public bool Stacked;
        public ChartPlacement Placement;
        // OwnSheet only.
        public string SheetName = "";
        public ChartSize Size = ChartSize.Medium;
        public string CategoryTitle = "";
        public string ValueTitle = "";
        // Rows at the end the chart leaves out, such as a total row.
        public int SkipLastRows;

        public SheetChart Copy()
        {
            var copy = (SheetChart)MemberwiseClone();
            copy.ValueColumns = new List<int>(ValueColumns);
            return copy;
        }

        // The chart sheet's name for a data sheet: the one chosen, or "<sheet> chart".
        public string ChartSheet(string dataSheet)
        {
            if (Placement != ChartPlacement.OwnSheet)
                return null;
            if (!string.IsNullOrWhiteSpace(SheetName))
                return SheetName.Trim();
            string name = (dataSheet ?? "Result").Trim();
            if (name.Length > 25)
                name = name.Substring(0, 25);
            return name + " chart";
        }
    }

    // Adds charts to a workbook ClosedXML has written: a drawing part per sheet with one chart part per
    // chart. Everything else in the file stays as it is.
    public static class SheetChartWriter
    {
        const string ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        const string MainNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

        // Sheet names the charts need besides the data sheet, once each.
        public static List<string> ChartSheets(IList<SheetChart> charts, string dataSheet)
        {
            var names = new List<string>();
            foreach (var chart in charts)
            {
                string name = chart.ChartSheet(dataSheet);
                if (name != null && !names.Exists(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase)))
                    names.Add(name);
            }
            return names;
        }

        // top: 1 when sheet row 1 holds the headers, 0 when the data starts in row 1.
        public static void Write(string path, string dataSheet, DataTable table, int top, IList<SheetChart> charts)
        {
            if (charts == null || charts.Count == 0)
                return;
            using (var doc = SpreadsheetDocument.Open(path, true))
            {
                var book = doc.WorkbookPart;
                // Charts already placed on each sheet in this save, to stack the next one below them.
                var used = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                int number = 0;
                foreach (var chart in charts)
                {
                    number++;
                    string target = chart.ChartSheet(dataSheet) ?? dataSheet;
                    var part = SheetPart(book, target);
                    int before;
                    used.TryGetValue(target, out before);
                    used[target] = before + 1;
                    int firstColumn = chart.Placement == ChartPlacement.OwnSheet ? 1 : table.Columns.Count + 1;
                    AddChart(part, ChartXml(chart, dataSheet, table, top), firstColumn, before, chart.Size, number);
                }
                book.Workbook.Save();
            }
        }

        static WorksheetPart SheetPart(WorkbookPart book, string name)
        {
            foreach (var sheet in book.Workbook.Descendants<Sheet.Sheet>())
            {
                if (string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase))
                    return (WorksheetPart)book.GetPartById(sheet.Id);
            }
            throw new InvalidOperationException("The workbook has no sheet named '" + name + "' for a chart.");
        }

        static void Size(ChartSize size, out int columns, out int rows)
        {
            switch (size)
            {
                case ChartSize.Small: columns = 7; rows = 14; break;
                case ChartSize.Large: columns = 14; rows = 28; break;
                default: columns = 10; rows = 20; break;
            }
        }

        static void AddChart(WorksheetPart sheet, string chartXml, int firstColumn, int index, ChartSize size, int number)
        {
            var drawings = sheet.DrawingsPart;
            if (drawings == null)
            {
                drawings = sheet.AddNewPart<DrawingsPart>();
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(
                    "<xdr:wsDr xmlns:xdr=\"" + DrawingNs + "\" xmlns:a=\"" + MainNs + "\"/>")))
                    drawings.FeedData(stream);
                var worksheet = sheet.Worksheet;
                var link = new Sheet.Drawing { Id = sheet.GetIdOfPart(drawings) };
                // The schema puts <drawing> before these; anything else comes before it.
                DocumentFormat.OpenXml.OpenXmlElement after = null;
                foreach (DocumentFormat.OpenXml.OpenXmlElement e in worksheet.ChildElements)
                {
                    if (e is Sheet.LegacyDrawing || e is Sheet.LegacyDrawingHeaderFooter || e is Sheet.Picture ||
                        e is Sheet.OleObjects || e is Sheet.Controls || e is Sheet.WebPublishItems ||
                        e is Sheet.TableParts || e is Sheet.WorksheetExtensionList)
                    {
                        after = e;
                        break;
                    }
                }
                if (after != null)
                    worksheet.InsertBefore(link, after);
                else
                    worksheet.Append(link);
                worksheet.Save();
            }

            var chart = drawings.AddNewPart<ChartPart>();
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(chartXml)))
                chart.FeedData(stream);
            string id = drawings.GetIdOfPart(chart);

            var root = drawings.WorksheetDrawing;
            uint shapeId = 1;
            foreach (var props in root.Descendants<Xdr.NonVisualDrawingProperties>())
            {
                if (props.Id != null && props.Id.Value >= shapeId)
                    shapeId = props.Id.Value + 1;
            }
            int columns, rows;
            Size(size, out columns, out rows);
            int fromRow = 1 + index * (rows + 2);
            string anchor =
                "<xdr:twoCellAnchor xmlns:xdr=\"" + DrawingNs + "\" xmlns:a=\"" + MainNs + "\">" +
                Cell("from", firstColumn, fromRow) + Cell("to", firstColumn + columns, fromRow + rows) +
                "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>" +
                "<xdr:cNvPr id=\"" + shapeId.ToString(CultureInfo.InvariantCulture) + "\" name=\"Chart " +
                number.ToString(CultureInfo.InvariantCulture) + "\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" +
                "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>" +
                "<a:graphic><a:graphicData uri=\"" + ChartNs + "\">" +
                "<c:chart xmlns:c=\"" + ChartNs + "\" xmlns:r=\"" + RelNs + "\" r:id=\"" + id + "\"/>" +
                "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>";
            root.Append(new Xdr.TwoCellAnchor(anchor));
            root.Save();
        }

        static string Cell(string name, int column, int row)
        {
            return "<xdr:" + name + "><xdr:col>" + column.ToString(CultureInfo.InvariantCulture) + "</xdr:col><xdr:colOff>0</xdr:colOff>" +
                "<xdr:row>" + row.ToString(CultureInfo.InvariantCulture) + "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:" + name + ">";
        }

        // ---------- chart XML ----------

        static string Esc(string text)
        {
            return SecurityElement.Escape(text ?? "");
        }

        static string Range(string sheet, int column, int firstRow, int lastRow)
        {
            string letter = ExcelColumns.Letter(column);
            string quoted = "'" + sheet.Replace("'", "''") + "'";
            return quoted + "!$" + letter + "$" + firstRow.ToString(CultureInfo.InvariantCulture) +
                (lastRow == firstRow ? "" : ":$" + letter + "$" + lastRow.ToString(CultureInfo.InvariantCulture));
        }

        static string Rich(string text)
        {
            return "<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>" + Esc(text) + "</a:t></a:r></a:p></c:rich></c:tx>";
        }

        static string Title(string text)
        {
            return "<c:title>" + Rich(text) + "<c:overlay val=\"0\"/></c:title>";
        }

        public static string ChartXml(SheetChart chart, string sheet, DataTable table, int top)
        {
            int count = Math.Max(0, table.Rows.Count - Math.Max(0, chart.SkipLastRows));
            if (count == 0)
                throw new InvalidOperationException("A chart needs at least one row of data.");
            int firstRow = top + 1;
            int lastRow = top + count;

            var x = new StringBuilder();
            x.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            x.Append("<c:chartSpace xmlns:c=\"" + ChartNs + "\" xmlns:a=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\">");
            x.Append("<c:roundedCorners val=\"0\"/><c:chart>");
            if (!string.IsNullOrWhiteSpace(chart.Title))
                x.Append(Title(chart.Title.Trim())).Append("<c:autoTitleDeleted val=\"0\"/>");
            else
                x.Append("<c:autoTitleDeleted val=\"1\"/>");
            x.Append("<c:plotArea><c:layout/>");

            bool pie = chart.Type == ChartType.Pie;
            var values = pie && chart.ValueColumns.Count > 1 ? chart.ValueColumns.GetRange(0, 1) : chart.ValueColumns;
            string group = chart.Stacked && !pie ? "stacked" : chart.Type == ChartType.Line ? "standard" : "clustered";
            switch (chart.Type)
            {
                case ChartType.Pie:
                    x.Append("<c:pieChart><c:varyColors val=\"1\"/>");
                    break;
                case ChartType.Line:
                    x.Append("<c:lineChart><c:grouping val=\"" + group + "\"/><c:varyColors val=\"0\"/>");
                    break;
                default:
                    x.Append("<c:barChart><c:barDir val=\"" + (chart.Type == ChartType.Bar ? "bar" : "col") + "\"/>" +
                        "<c:grouping val=\"" + group + "\"/><c:varyColors val=\"0\"/>");
                    break;
            }

            for (int s = 0; s < values.Count; s++)
            {
                int column = values[s];
                string index = s.ToString(CultureInfo.InvariantCulture);
                x.Append("<c:ser><c:idx val=\"" + index + "\"/><c:order val=\"" + index + "\"/>");
                string name = ExcelFile.Header(table.Columns[column]);
                if (top == 1)
                    x.Append("<c:tx><c:strRef><c:f>" + Esc(Range(sheet, column, 1, 1)) + "</c:f><c:strCache><c:ptCount val=\"1\"/>" +
                        "<c:pt idx=\"0\"><c:v>" + Esc(name) + "</c:v></c:pt></c:strCache></c:strRef></c:tx>");
                else
                    x.Append("<c:tx><c:v>" + Esc(name) + "</c:v></c:tx>");
                if (chart.Type == ChartType.Bar || chart.Type == ChartType.Column)
                    x.Append("<c:invertIfNegative val=\"0\"/>");
                if (chart.Type == ChartType.Line)
                    x.Append("<c:marker><c:symbol val=\"circle\"/><c:size val=\"5\"/></c:marker>");
                if (chart.CategoryColumn >= 0)
                    x.Append("<c:cat>").Append(Categories(table, chart.CategoryColumn, sheet, firstRow, lastRow, count)).Append("</c:cat>");
                x.Append("<c:val><c:numRef><c:f>" + Esc(Range(sheet, column, firstRow, lastRow)) + "</c:f>");
                x.Append(NumberCache(table, column, count)).Append("</c:numRef></c:val>");
                if (chart.Type == ChartType.Line)
                    x.Append("<c:smooth val=\"0\"/>");
                x.Append("</c:ser>");
            }

            x.Append(Labels(chart));
            switch (chart.Type)
            {
                case ChartType.Pie:
                    x.Append("<c:firstSliceAng val=\"0\"/></c:pieChart>");
                    break;
                case ChartType.Line:
                    x.Append("<c:marker val=\"1\"/><c:axId val=\"10\"/><c:axId val=\"20\"/></c:lineChart>");
                    break;
                default:
                    x.Append("<c:gapWidth val=\"80\"/>");
                    if (chart.Stacked)
                        x.Append("<c:overlap val=\"100\"/>");
                    x.Append("<c:axId val=\"10\"/><c:axId val=\"20\"/></c:barChart>");
                    break;
            }

            if (!pie)
            {
                bool bar = chart.Type == ChartType.Bar;
                x.Append("<c:catAx><c:axId val=\"10\"/><c:scaling><c:orientation val=\"" + (bar ? "maxMin" : "minMax") + "\"/></c:scaling>");
                x.Append("<c:delete val=\"0\"/><c:axPos val=\"" + (bar ? "l" : "b") + "\"/>");
                if (!string.IsNullOrWhiteSpace(chart.CategoryTitle))
                    x.Append(Title(chart.CategoryTitle.Trim()));
                x.Append("<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"out\"/><c:minorTickMark val=\"none\"/>");
                x.Append("<c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"20\"/><c:crosses val=\"autoZero\"/>");
                x.Append("<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>");
                x.Append("<c:valAx><c:axId val=\"20\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>");
                // A bar chart lists the first row at the top; its value axis crosses at that end so it stays at the bottom.
                x.Append("<c:delete val=\"0\"/><c:axPos val=\"" + (bar ? "b" : "l") + "\"/><c:majorGridlines/>");
                if (!string.IsNullOrWhiteSpace(chart.ValueTitle))
                    x.Append(Title(chart.ValueTitle.Trim()));
                x.Append("<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"out\"/><c:minorTickMark val=\"none\"/>");
                x.Append("<c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"10\"/><c:crosses val=\"" + (bar ? "max" : "autoZero") + "\"/>");
                x.Append("<c:crossBetween val=\"between\"/></c:valAx>");
            }
            x.Append("</c:plotArea>");
            if (chart.Legend)
                x.Append("<c:legend><c:legendPos val=\"" + (pie ? "r" : "b") + "\"/><c:overlay val=\"0\"/></c:legend>");
            x.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>");
            return x.ToString();
        }

        static string Labels(SheetChart chart)
        {
            if (!chart.DataLabels)
                return "";
            bool pie = chart.Type == ChartType.Pie;
            return "<c:dLbls>" + (pie ? "<c:dLblPos val=\"bestFit\"/>" : "") +
                "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/>" +
                "<c:showPercent val=\"" + (pie ? "1" : "0") + "\"/><c:showBubbleSize val=\"0\"/>" +
                (pie ? "<c:separator>; </c:separator><c:showLeaderLines val=\"1\"/>" : "") + "</c:dLbls>";
        }

        // Numbers and dates are read as numbers, so Excel keeps them in order and in their format;
        // anything else as text.
        static string Categories(DataTable table, int column, string sheet, int firstRow, int lastRow, int count)
        {
            // Save writes text as text even when it looks like a number, so only real numbers and dates count.
            bool numeric = true;
            for (int r = 0; r < count && numeric; r++)
            {
                object v = table.Rows[r][column];
                if (!Aggregate.IsBlank(v) && !(v is DateTime || v is double || v is int || v is long || v is decimal || v is float))
                    numeric = false;
            }
            string f = "<c:f>" + Esc(Range(sheet, column, firstRow, lastRow)) + "</c:f>";
            if (numeric)
                return "<c:numRef>" + f + NumberCache(table, column, count) + "</c:numRef>";
            var x = new StringBuilder("<c:strRef>" + f + "<c:strCache><c:ptCount val=\"" + count.ToString(CultureInfo.InvariantCulture) + "\"/>");
            for (int r = 0; r < count; r++)
            {
                object v = table.Rows[r][column];
                if (Aggregate.IsBlank(v))
                    continue;
                x.Append("<c:pt idx=\"" + r.ToString(CultureInfo.InvariantCulture) + "\"><c:v>" + Esc(ExpressionEngine.ToText(v)) + "</c:v></c:pt>");
            }
            return x.Append("</c:strCache></c:strRef>").ToString();
        }

        static string NumberCache(DataTable table, int column, int count)
        {
            var x = new StringBuilder("<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"" +
                count.ToString(CultureInfo.InvariantCulture) + "\"/>");
            for (int r = 0; r < count; r++)
            {
                object v = table.Rows[r][column];
                double d;
                if (v is DateTime)
                    d = ((DateTime)v).ToOADate();
                else if (Aggregate.IsBlank(v) || !ExpressionEngine.TryToNumber(v, out d))
                    continue;
                x.Append("<c:pt idx=\"" + r.ToString(CultureInfo.InvariantCulture) + "\"><c:v>" +
                    d.ToString("R", CultureInfo.InvariantCulture) + "</c:v></c:pt>");
            }
            return x.Append("</c:numCache>").ToString();
        }
    }
}
