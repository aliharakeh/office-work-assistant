using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Summarize
{
    public enum SummarizeMode
    {
        // One row per group with the chosen totals, like a pivot table.
        Summary,
        // One row per input column: how full it is, how many distinct values, number totals.
        ColumnProfile
    }

    public enum SummaryFunction
    {
        Sum,
        Count,
        CountRows,
        CountDistinct,
        Average,
        Min,
        Max
    }

    public enum SummarySort
    {
        // In order of first appearance.
        None,
        GroupAscending,
        GroupDescending,
        ValueAscending,
        ValueDescending
    }

    public sealed class SummaryValue
    {
        // Excel letter; blank for CountRows.
        public string Column { get; set; }
        public SummaryFunction Function { get; set; }
        // Blank = "Sum of Qty" and so on.
        public string Header { get; set; }

        public SummaryValue()
        {
            Column = "";
            Header = "";
        }
    }

    public sealed class SummarizeSettings
    {
        public SummarizeMode Mode { get; set; }
        // Excel letter of the column to group by; blank (and no formula) = one row for the whole table.
        public string GroupBy { get; set; }
        // true: group by GroupFormula, e.g. FORMAT($Date, "yyyy-MM"), instead of a column.
        public bool UseGroupFormula { get; set; }
        public string GroupFormula { get; set; }
        // The header of the group column when grouping by formula.
        public string GroupHeader { get; set; }
        // Excel letter: one set of value columns per value of this column (a pivot). Blank = none.
        public string SplitBy { get; set; }
        public List<SummaryValue> Values { get; set; }
        public SummarySort Sort { get; set; }
        // Keep only the first rows after sorting; 0 = all.
        public int Top { get; set; }
        public bool TotalRow { get; set; }
        public bool IgnoreCase { get; set; }

        public SummarizeSettings()
        {
            GroupBy = "";
            GroupFormula = "";
            GroupHeader = "Group";
            SplitBy = "";
            Values = new List<SummaryValue>();
            IgnoreCase = true;
        }
    }

    // Pure logic: totals per group, or a profile of each column. No WPF.
    public static class SummarizeWork
    {
        public const string TotalLabel = "Total";
        const string BlankLabel = "(blank)";

        static SummarizeWork()
        {
            var t = new DataTable();
            ExcelFile.AddColumn(t, "Region");
            ExcelFile.AddColumn(t, "Year");
            ExcelFile.AddColumn(t, "Sales");
            t.Rows.Add("North", "2025", 10.0);
            t.Rows.Add("South", "2025", 4.0);
            t.Rows.Add("north", "2026", 5.0);
            var s = new SummarizeSettings { GroupBy = "A", SplitBy = "B", Sort = SummarySort.ValueDescending, TotalRow = true };
            s.Values.Add(new SummaryValue { Column = "C", Function = SummaryFunction.Sum });
            var r = Run(t, s);
            // Region | 2025 | 2026, North first (15 in total), then South, then Total.
            if (r.Columns.Count != 3 || r.Rows.Count != 3 || (string)r.Rows[0][0] != "North" ||
                !Equals(r.Rows[0][1], 10.0) || !Equals(r.Rows[0][2], 5.0) || !Equals(r.Rows[1][2], 0.0) ||
                (string)r.Rows[2][0] != TotalLabel || !Equals(r.Rows[2][1], 14.0))
                throw new InvalidOperationException("SummarizeWork check failed.");
        }

        public static AggregateKind Kind(SummaryFunction f)
        {
            switch (f)
            {
                case SummaryFunction.Count: return AggregateKind.Count;
                case SummaryFunction.CountRows: return AggregateKind.CountRows;
                case SummaryFunction.CountDistinct: return AggregateKind.CountDistinct;
                case SummaryFunction.Average: return AggregateKind.Average;
                case SummaryFunction.Min: return AggregateKind.Min;
                case SummaryFunction.Max: return AggregateKind.Max;
                default: return AggregateKind.Sum;
            }
        }

        public static string FunctionLabel(SummaryFunction f)
        {
            return Aggregate.Label(Kind(f));
        }

        sealed class Group
        {
            public object Value;
            public readonly List<int> Rows = new List<int>();
        }

        public static DataTable Run(DataTable input, SummarizeSettings s)
        {
            if (input == null)
                throw new InvalidOperationException("Connect an input first.");
            if (s == null)
                throw new InvalidOperationException("Set up the step first.");
            return s.Mode == SummarizeMode.ColumnProfile ? Profile(input) : Summary(input, s);
        }

        static DataTable Summary(DataTable input, SummarizeSettings s)
        {
            if (s.Values == null || s.Values.Count == 0)
                throw new InvalidOperationException("Add at least one value to work out.");

            // ---- what each row belongs to ----
            int groupColumn = -1;
            Func<Func<string, object>, object> groupFormula = null;
            string groupHeader;
            if (s.UseGroupFormula)
            {
                string err = ExpressionEngine.Validate(s.GroupFormula);
                if (err != null)
                    throw new InvalidOperationException("Group formula: " + err);
                groupFormula = ExpressionEngine.Compile(s.GroupFormula);
                groupHeader = string.IsNullOrWhiteSpace(s.GroupHeader) ? "Group" : s.GroupHeader.Trim();
            }
            else if (!string.IsNullOrWhiteSpace(s.GroupBy))
            {
                groupColumn = ExcelColumns.Index(input, s.GroupBy);
                groupHeader = ExcelFile.Header(input.Columns[groupColumn]);
            }
            else
                groupHeader = "";
            int splitColumn = string.IsNullOrWhiteSpace(s.SplitBy) ? -1 : ExcelColumns.Index(input, s.SplitBy);

            var values = new List<int>();
            var headers = new List<string>();
            foreach (var v in s.Values)
            {
                int column = v.Function == SummaryFunction.CountRows ? -1 : ExcelColumns.Index(input, v.Column);
                values.Add(column);
                headers.Add(!string.IsNullOrWhiteSpace(v.Header) ? v.Header.Trim()
                    : Aggregate.DefaultHeader(Kind(v.Function), column < 0 ? "" : ExcelFile.Header(input.Columns[column])));
            }

            var lookup = new RowLookup(input);
            var groups = new List<Group>();
            var groupIndex = new Dictionary<string, Group>(StringComparer.Ordinal);
            var splits = new List<Group>();
            var splitIndex = new Dictionary<string, Group>(StringComparer.Ordinal);
            var splitOf = new Group[input.Rows.Count];
            for (int r = 0; r < input.Rows.Count; r++)
            {
                object key;
                if (groupFormula != null)
                {
                    lookup.Row = input.Rows[r];
                    try
                    {
                        key = groupFormula(lookup.Find);
                    }
                    catch (Exception ex)
                    {
                        throw new InvalidOperationException("Group formula, row " + (r + 1).ToString(CultureInfo.InvariantCulture) + ": " + ex.Message, ex);
                    }
                }
                else
                    key = groupColumn < 0 ? (object)TotalLabel : input.Rows[r][groupColumn];
                Add(groups, groupIndex, key, r, s.IgnoreCase);
                if (splitColumn >= 0)
                {
                    splitOf[r] = Add(splits, splitIndex, input.Rows[r][splitColumn], r, s.IgnoreCase);
                }
            }
            if (splitColumn >= 0)
                splits.Sort((a, b) => Aggregate.CompareValues(a.Value, b.Value));

            // ---- the table ----
            var table = new DataTable { Locale = CultureInfo.InvariantCulture };
            bool hasGroup = groupColumn >= 0 || groupFormula != null;
            if (hasGroup)
                ExcelFile.AddColumn(table, groupHeader);
            var cells = new List<KeyValuePair<int, Group>>(); // value index, split (null = all)
            if (splitColumn < 0)
            {
                for (int v = 0; v < values.Count; v++)
                {
                    ExcelFile.AddColumn(table, headers[v]);
                    cells.Add(new KeyValuePair<int, Group>(v, null));
                }
            }
            else
            {
                foreach (var split in splits)
                {
                    for (int v = 0; v < values.Count; v++)
                    {
                        string name = Label(split.Value);
                        ExcelFile.AddColumn(table, values.Count == 1 ? name : name + " - " + headers[v]);
                        cells.Add(new KeyValuePair<int, Group>(v, split));
                    }
                }
            }

            var rows = new List<object[]>();
            foreach (var g in groups)
                rows.Add(Line(input, g.Value, g.Rows, hasGroup, cells, values, s, splits, splitOf));

            // ---- order and size ----
            int sortColumn = hasGroup ? 1 : 0;
            if (s.Sort == SummarySort.GroupAscending || s.Sort == SummarySort.GroupDescending)
            {
                int sign = s.Sort == SummarySort.GroupAscending ? 1 : -1;
                if (hasGroup)
                    StableSort(rows, (a, b) => sign * Aggregate.CompareValues(a[0], b[0]));
            }
            else if (s.Sort == SummarySort.ValueAscending || s.Sort == SummarySort.ValueDescending)
            {
                int sign = s.Sort == SummarySort.ValueAscending ? 1 : -1;
                // With a split, the value is the row's total across the split columns.
                StableSort(rows, (a, b) => sign * Aggregate.CompareValues(SortValue(a, sortColumn, splitColumn >= 0, values.Count),
                    SortValue(b, sortColumn, splitColumn >= 0, values.Count)));
            }
            if (s.Top > 0 && rows.Count > s.Top)
                rows.RemoveRange(s.Top, rows.Count - s.Top);

            foreach (var row in rows)
                table.Rows.Add(row);
            if (s.TotalRow && hasGroup)
            {
                var all = new List<int>();
                for (int r = 0; r < input.Rows.Count; r++)
                    all.Add(r);
                table.Rows.Add(Line(input, TotalLabel, all, true, cells, values, s, splits, splitOf));
            }
            return table;
        }

        static object[] Line(DataTable input, object group, List<int> rows, bool hasGroup, List<KeyValuePair<int, Group>> cells,
            List<int> values, SummarizeSettings s, List<Group> splits, Group[] splitOf)
        {
            var line = new object[(hasGroup ? 1 : 0) + cells.Count];
            if (hasGroup)
                line[0] = Aggregate.IsBlank(group) ? BlankLabel : group;
            var cellValues = new List<object>();
            for (int c = 0; c < cells.Count; c++)
            {
                int v = cells[c].Key;
                var split = cells[c].Value;
                cellValues.Clear();
                foreach (var r in rows)
                {
                    if (split != null && splitOf[r] != split)
                        continue;
                    cellValues.Add(values[v] < 0 ? (object)1.0 : input.Rows[r][values[v]]);
                }
                var kind = Kind(s.Values[v].Function);
                // An empty pivot cell counts as nothing rather than blank, so charts and totals read it.
                object result = cellValues.Count == 0 && (kind == AggregateKind.Average || kind == AggregateKind.Min || kind == AggregateKind.Max)
                    ? (object)DBNull.Value
                    : Aggregate.Compute(kind, cellValues, ", ");
                line[(hasGroup ? 1 : 0) + c] = result;
            }
            return line;
        }

        static object SortValue(object[] row, int first, bool split, int valueCount)
        {
            if (!split)
                return row[first];
            double total = 0;
            for (int c = first; c < row.Length; c += valueCount)
            {
                double d;
                if (ExpressionEngine.TryToNumber(row[c], out d))
                    total += d;
            }
            return total;
        }

        static void StableSort(List<object[]> rows, Comparison<object[]> compare)
        {
            var order = new List<KeyValuePair<int, object[]>>();
            for (int i = 0; i < rows.Count; i++)
                order.Add(new KeyValuePair<int, object[]>(i, rows[i]));
            order.Sort((a, b) =>
            {
                int c = compare(a.Value, b.Value);
                return c != 0 ? c : a.Key.CompareTo(b.Key);
            });
            rows.Clear();
            foreach (var pair in order)
                rows.Add(pair.Value);
        }

        static Group Add(List<Group> list, Dictionary<string, Group> index, object value, int row, bool ignoreCase)
        {
            string key = Aggregate.IsBlank(value) ? "\u001Eblank" : ExpressionEngine.ToText(value).Trim();
            if (ignoreCase)
                key = key.ToUpperInvariant();
            Group g;
            if (!index.TryGetValue(key, out g))
            {
                g = new Group { Value = value is string ? ((string)value).Trim() : value };
                index[key] = g;
                list.Add(g);
            }
            g.Rows.Add(row);
            return g;
        }

        static string Label(object value)
        {
            return Aggregate.IsBlank(value) ? BlankLabel : ExpressionEngine.ToText(value).Trim();
        }

        // ---------- column profile ----------

        public static DataTable Profile(DataTable input)
        {
            var table = new DataTable { Locale = CultureInfo.InvariantCulture };
            foreach (var h in new[] { "Column", "Filled", "Blank", "Distinct", "Numbers", "Sum", "Average", "Smallest", "Largest", "Most common", "Times" })
                ExcelFile.AddColumn(table, h);
            var values = new List<object>();
            for (int c = 0; c < input.Columns.Count; c++)
            {
                values.Clear();
                foreach (DataRow row in input.Rows)
                    values.Add(row[c]);
                int numbers = 0;
                foreach (var v in values)
                {
                    double d;
                    if (!Aggregate.IsBlank(v) && !(v is DateTime) && ExpressionEngine.TryToNumber(v, out d))
                        numbers++;
                }
                double filled = (double)Aggregate.Compute(AggregateKind.Count, values, null);
                var counts = new Dictionary<string, int>(StringComparer.Ordinal);
                object common = DBNull.Value;
                int best = 0;
                foreach (var v in values)
                {
                    if (Aggregate.IsBlank(v))
                        continue;
                    string key = Aggregate.DistinctKey(v);
                    int n;
                    counts[key] = counts.TryGetValue(key, out n) ? n + 1 : 1;
                    if (counts[key] > best)
                    {
                        best = counts[key];
                        common = v;
                    }
                }
                table.Rows.Add(
                    ExcelColumns.Label(input, c),
                    filled,
                    (double)input.Rows.Count - filled,
                    Aggregate.Compute(AggregateKind.CountDistinct, values, null),
                    (double)numbers,
                    numbers > 0 ? Aggregate.Compute(AggregateKind.Sum, values, null) : DBNull.Value,
                    numbers > 0 ? Aggregate.Compute(AggregateKind.Average, values, null) : DBNull.Value,
                    Aggregate.Compute(AggregateKind.Min, values, null),
                    Aggregate.Compute(AggregateKind.Max, values, null),
                    common,
                    best == 0 ? (object)DBNull.Value : (double)best);
            }
            return table;
        }

        public static string Summary(SummarizeSettings s)
        {
            if (s.Mode == SummarizeMode.ColumnProfile)
                return "Profile of every column";
            string by = s.UseGroupFormula ? s.GroupFormula : string.IsNullOrWhiteSpace(s.GroupBy) ? "the whole table" : s.GroupBy;
            var parts = new List<string>();
            foreach (var v in s.Values)
                parts.Add(v.Function == SummaryFunction.CountRows ? "rows" : FunctionLabel(v.Function).ToLowerInvariant() + " of " + v.Column);
            return string.Join(", ", parts.ToArray()) + " by " + by +
                (string.IsNullOrWhiteSpace(s.SplitBy) ? "" : " split by " + s.SplitBy) +
                (s.Top > 0 ? ", top " + s.Top.ToString(CultureInfo.InvariantCulture) : "");
        }
    }
}
