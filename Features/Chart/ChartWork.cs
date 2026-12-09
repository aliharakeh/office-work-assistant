using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Chart
{
    public sealed class ChartSettings
    {
        public ChartType Type { get; set; }
        public string Title { get; set; }
        // Excel letter of the labels along the axis (or the pie slices); blank = 1, 2, 3...
        public string Category { get; set; }
        // Excel letters of the number columns, one series each. A pie uses the first.
        public List<string> Values { get; set; }
        public bool Legend { get; set; }
        public bool DataLabels { get; set; }
        // Column, bar and line: series on top of each other.
        public bool Stacked { get; set; }
        public ChartPlacement Placement { get; set; }
        // OwnSheet: the chart sheet's name; blank = "<data sheet> chart".
        public string SheetName { get; set; }
        public ChartSize Size { get; set; }
        public string CategoryTitle { get; set; }
        public string ValueTitle { get; set; }
        // Leave the last row out of the chart, such as a Total row from Summarize.
        public bool SkipLastRow { get; set; }

        public ChartSettings()
        {
            Title = "";
            Category = "";
            Values = new List<string>();
            Legend = true;
            SheetName = "";
            Size = ChartSize.Medium;
            CategoryTitle = "";
            ValueTitle = "";
        }
    }

    // Pure logic: the input with one more chart for Save to draw. The rows and columns stay as they are. No WPF.
    public static class ChartWork
    {
        public static DataTable Run(DataTable input, ChartSettings s)
        {
            return ExcelFile.WithChart(input, Build(input, s));
        }

        public static SheetChart Build(DataTable input, ChartSettings s)
        {
            if (input == null)
                throw new InvalidOperationException("Connect an input first.");
            if (s == null)
                throw new InvalidOperationException("Set up the step first.");
            var values = ExcelColumns.Indexes(input, s.Values);
            if (values.Count == 0)
                throw new InvalidOperationException("Pick at least one column with the numbers to chart.");
            int category = string.IsNullOrWhiteSpace(s.Category) ? -1 : ExcelColumns.Index(input, s.Category);
            int rows = input.Rows.Count - (s.SkipLastRow ? 1 : 0);
            if (rows <= 0)
                throw new InvalidOperationException("The chart has no rows to show.");
            foreach (var v in values)
            {
                if (!HasNumbers(input, v, rows))
                    throw new InvalidOperationException("Column " + ExcelColumns.Label(input, v) + " has no numbers to chart.");
            }
            if (s.Placement == ChartPlacement.OwnSheet && !string.IsNullOrWhiteSpace(s.SheetName))
            {
                string error = ExcelFile.CheckSheetName(s.SheetName);
                if (error != null)
                    throw new InvalidOperationException("Chart sheet: " + error);
            }
            var chart = new SheetChart
            {
                Type = s.Type,
                Title = (s.Title ?? "").Trim(),
                CategoryColumn = category,
                ValueColumns = values,
                Legend = s.Legend,
                DataLabels = s.DataLabels,
                Stacked = s.Stacked && s.Type != ChartType.Pie,
                Placement = s.Placement,
                SheetName = (s.SheetName ?? "").Trim(),
                Size = s.Size,
                CategoryTitle = (s.CategoryTitle ?? "").Trim(),
                ValueTitle = (s.ValueTitle ?? "").Trim(),
                SkipLastRows = s.SkipLastRow ? 1 : 0
            };
            if (s.Type == ChartType.Pie && values.Count > 1)
                chart.ValueColumns = values.GetRange(0, 1);
            return chart;
        }

        static bool HasNumbers(DataTable input, int column, int rows)
        {
            for (int r = 0; r < rows; r++)
            {
                object v = input.Rows[r][column];
                double d;
                if (v is DateTime || (!Aggregate.IsBlank(v) && ExpressionEngine.TryToNumber(v, out d)))
                    return true;
            }
            return false;
        }

        public static string TypeLabel(ChartType type)
        {
            switch (type)
            {
                case ChartType.Bar: return "Bar chart (horizontal)";
                case ChartType.Line: return "Line chart";
                case ChartType.Pie: return "Pie chart";
                default: return "Column chart (vertical bars)";
            }
        }

        public static string Summary(ChartSettings s)
        {
            string what = s.Type == ChartType.Pie ? "Pie" : s.Type.ToString();
            string values = string.Join(", ", (s.Type == ChartType.Pie && s.Values.Count > 1 ? s.Values.GetRange(0, 1) : s.Values).ToArray());
            return what + " chart of " + (values.Length == 0 ? "?" : values) +
                (string.IsNullOrWhiteSpace(s.Category) ? "" : " by " + s.Category) +
                (s.Placement == ChartPlacement.OwnSheet ? ", on its own sheet" : ", beside the data");
        }

        public static string Describe(SheetChart chart, DataTable input)
        {
            int rows = input.Rows.Count - chart.SkipLastRows;
            return TypeLabel(chart.Type) + ": " + rows.ToString("N0", CultureInfo.InvariantCulture) +
                (chart.Type == ChartType.Pie ? " slices" : " points") + ", " +
                chart.ValueColumns.Count.ToString(CultureInfo.InvariantCulture) + (chart.ValueColumns.Count == 1 ? " series." : " series.") +
                " Save file draws it in the workbook (New file or New sheet).";
        }
    }
}
