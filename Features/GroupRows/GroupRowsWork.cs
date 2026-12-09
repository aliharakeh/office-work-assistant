using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Text;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.GroupRows
{
    // How a column's cells in one group become the one cell of the grouped row.
    public enum GroupRule
    {
        FirstNonBlank,
        First,
        Last,
        LastNonBlank,
        Sum,
        Count,
        CountDistinct,
        Average,
        Min,
        Max,
        Join,
        JoinDistinct,
        // The cell of the row where Formula is largest / smallest, e.g. the latest $Date.
        FromLargest,
        FromSmallest,
        // Formula on the grouped row, after every other column: $Qty is the grouped Qty.
        Formula,
        // Leave the column out.
        Drop
    }

    public sealed class GroupColumn
    {
        // Excel letter of the input column; blank for a new column (Formula only).
        public string Column { get; set; }
        // The output header; blank = the input column's header.
        public string Header { get; set; }
        public GroupRule Rule { get; set; }
        // Join and JoinDistinct.
        public string Separator { get; set; }
        // FromLargest / FromSmallest: worked out per input row. Formula: worked out on the grouped row.
        public string Formula { get; set; }

        public GroupColumn()
        {
            Column = "";
            Header = "";
            Separator = ", ";
            Formula = "";
        }
    }

    public sealed class GroupRowsSettings
    {
        // true: rows belong together when KeyFormula gives the same result. false: when Keys match.
        public bool UseFormula { get; set; }
        public string KeyFormula { get; set; }
        // Excel letters of the key columns.
        public List<string> Keys { get; set; }
        public bool IgnoreCase { get; set; }
        public bool TrimSpaces { get; set; }
        // For every column not in Columns (key columns always keep their value).
        public GroupRule DefaultRule { get; set; }
        public List<GroupColumn> Columns { get; set; }
        // Blank = none; otherwise a column with how many rows were grouped.
        public string CountHeader { get; set; }
        // Blank = none; otherwise a column naming the columns whose kept value hid other values.
        public string ConflictHeader { get; set; }

        public GroupRowsSettings()
        {
            KeyFormula = "";
            Keys = new List<string>();
            IgnoreCase = true;
            TrimSpaces = true;
            DefaultRule = GroupRule.FirstNonBlank;
            Columns = new List<GroupColumn>();
            CountHeader = "Rows";
            ConflictHeader = "";
        }
    }

    // Pure logic: one row per key, each column combined by its rule. Groups keep the order of their first row. No WPF.
    public static class GroupRowsWork
    {
        static GroupRowsWork()
        {
            var t = new DataTable();
            ExcelFile.AddColumn(t, "ID");
            ExcelFile.AddColumn(t, "Qty");
            ExcelFile.AddColumn(t, "Note");
            t.Rows.Add("a", 2.0, "x");
            t.Rows.Add("b", 5.0, "");
            t.Rows.Add(" A", 3.0, "y");
            var s = new GroupRowsSettings();
            s.Keys.Add("A");
            s.Columns.Add(new GroupColumn { Column = "B", Rule = GroupRule.Sum });
            s.Columns.Add(new GroupColumn { Header = "Double", Rule = GroupRule.Formula, Formula = "$Qty * 2" });
            s.ConflictHeader = "Conflicts";
            var r = Run(t, s);
            if (r.Rows.Count != 2 || !Equals(r.Rows[0][1], 5.0) || (string)r.Rows[0][2] != "x" ||
                !Equals(r.Rows[0][3], 10.0) || !Equals(r.Rows[0][4], 2.0) || (string)r.Rows[0][5] != "Note")
                throw new InvalidOperationException("GroupRowsWork check failed.");
        }

        public static AggregateKind? Kind(GroupRule rule)
        {
            switch (rule)
            {
                case GroupRule.FirstNonBlank: return AggregateKind.FirstNonBlank;
                case GroupRule.First: return AggregateKind.First;
                case GroupRule.Last: return AggregateKind.Last;
                case GroupRule.LastNonBlank: return AggregateKind.LastNonBlank;
                case GroupRule.Sum: return AggregateKind.Sum;
                case GroupRule.Count: return AggregateKind.Count;
                case GroupRule.CountDistinct: return AggregateKind.CountDistinct;
                case GroupRule.Average: return AggregateKind.Average;
                case GroupRule.Min: return AggregateKind.Min;
                case GroupRule.Max: return AggregateKind.Max;
                case GroupRule.Join: return AggregateKind.Join;
                case GroupRule.JoinDistinct: return AggregateKind.JoinDistinct;
                default: return null;
            }
        }

        public static string RuleLabel(GroupRule rule)
        {
            switch (rule)
            {
                case GroupRule.FromLargest: return "From the row where a formula is largest";
                case GroupRule.FromSmallest: return "From the row where a formula is smallest";
                case GroupRule.Formula: return "Formula on the grouped row";
                case GroupRule.Drop: return "Leave the column out";
                default: return Aggregate.Label(Kind(rule).Value);
            }
        }

        // Rules that keep one of the group's values, so a group with different values hides some.
        static bool KeepsOne(GroupRule rule)
        {
            return rule == GroupRule.FirstNonBlank || rule == GroupRule.First || rule == GroupRule.Last ||
                rule == GroupRule.LastNonBlank || rule == GroupRule.FromLargest || rule == GroupRule.FromSmallest;
        }

        public static bool NeedsFormula(GroupRule rule)
        {
            return rule == GroupRule.FromLargest || rule == GroupRule.FromSmallest || rule == GroupRule.Formula;
        }

        public static bool NeedsSeparator(GroupRule rule)
        {
            return rule == GroupRule.Join || rule == GroupRule.JoinDistinct;
        }

        sealed class Output
        {
            public string Header;
            public int Source = -1;
            public GroupRule Rule;
            public string Separator;
            public Func<Func<string, object>, object> Formula;
            public bool Key;
        }

        public static DataTable Run(DataTable input, GroupRowsSettings s)
        {
            if (input == null)
                throw new InvalidOperationException("Connect an input first.");
            if (s == null)
                throw new InvalidOperationException("Set up the step first.");

            // ---- keys ----
            List<int> keys = null;
            Func<Func<string, object>, object> keyFormula = null;
            var lookup = new RowLookup(input);
            if (s.UseFormula)
            {
                string err = ExpressionEngine.Validate(s.KeyFormula);
                if (err != null)
                    throw new InvalidOperationException("Key formula: " + err);
                keyFormula = ExpressionEngine.Compile(s.KeyFormula);
            }
            else
            {
                keys = ExcelColumns.Indexes(input, s.Keys);
                if (keys.Count == 0)
                    throw new InvalidOperationException("Pick the columns that identify a row, or use a key formula.");
            }

            // ---- output columns: every input column in order, then the new formula columns ----
            var byColumn = new Dictionary<int, GroupColumn>();
            var added = new List<GroupColumn>();
            foreach (var c in s.Columns ?? new List<GroupColumn>())
            {
                if (c == null)
                    continue;
                if (string.IsNullOrWhiteSpace(c.Column))
                {
                    if (c.Rule != GroupRule.Formula)
                        throw new InvalidOperationException("A new column needs a formula.");
                    added.Add(c);
                }
                else
                    byColumn[ExcelColumns.Index(input, c.Column)] = c;
            }
            var outputs = new List<Output>();
            for (int i = 0; i < input.Columns.Count; i++)
            {
                GroupColumn c;
                byColumn.TryGetValue(i, out c);
                bool key = keys != null && keys.Contains(i);
                var rule = key ? GroupRule.FirstNonBlank : c != null ? c.Rule : s.DefaultRule;
                if (rule == GroupRule.Drop)
                    continue;
                outputs.Add(Make(c, rule, i, ExcelFile.Header(input.Columns[i]), key));
            }
            foreach (var c in added)
            {
                if (string.IsNullOrWhiteSpace(c.Header))
                    throw new InvalidOperationException("Give the new formula column a header.");
                outputs.Add(Make(c, GroupRule.Formula, -1, c.Header.Trim(), false));
            }

            // ---- groups, in order of first appearance ----
            var groups = new List<List<int>>();
            var index = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int r = 0; r < input.Rows.Count; r++)
            {
                string key;
                if (keyFormula != null)
                {
                    lookup.Row = input.Rows[r];
                    try
                    {
                        key = Normalize(ExpressionEngine.ToText(keyFormula(lookup.Find)), s);
                    }
                    catch
                    {
                        // A row the formula cannot handle stays on its own.
                        key = "\u001Eerror" + r.ToString(CultureInfo.InvariantCulture);
                    }
                }
                else
                {
                    var sb = new StringBuilder();
                    foreach (var k in keys)
                        sb.Append(Normalize(ExpressionEngine.ToText(input.Rows[r][k]), s)).Append('\u001F');
                    key = sb.ToString();
                }
                int g;
                if (!index.TryGetValue(key, out g))
                {
                    g = groups.Count;
                    index[key] = g;
                    groups.Add(new List<int>());
                }
                groups[g].Add(r);
            }

            // ---- the grouped table ----
            var table = new DataTable { Locale = CultureInfo.InvariantCulture };
            foreach (var o in outputs)
            {
                var col = ExcelFile.AddColumn(table, o.Header);
                if (o.Source >= 0 && o.Header == ExcelFile.Header(input.Columns[o.Source]) && ExcelFile.IsGeneratedHeader(input.Columns[o.Source]))
                    ExcelFile.MarkGeneratedHeader(col, true);
            }
            bool withCount = !string.IsNullOrWhiteSpace(s.CountHeader);
            bool withConflicts = !string.IsNullOrWhiteSpace(s.ConflictHeader);
            if (withCount)
                ExcelFile.AddColumn(table, s.CountHeader.Trim());
            if (withConflicts)
                ExcelFile.AddColumn(table, s.ConflictHeader.Trim());

            var outLookup = new RowLookup(table);
            var values = new List<object>();
            foreach (var rows in groups)
            {
                var dest = table.NewRow();
                var conflicts = new List<string>();
                for (int c = 0; c < outputs.Count; c++)
                {
                    var o = outputs[c];
                    if (o.Source < 0)
                        continue;
                    values.Clear();
                    foreach (var r in rows)
                        values.Add(input.Rows[r][o.Source]);
                    object value;
                    if (o.Rule == GroupRule.FromLargest || o.Rule == GroupRule.FromSmallest)
                        value = input.Rows[PickRow(input, rows, o, lookup)][o.Source];
                    else if (o.Rule == GroupRule.Formula)
                        value = Aggregate.Compute(AggregateKind.FirstNonBlank, values, null);
                    else
                        value = Aggregate.Compute(Kind(o.Rule).Value, values, o.Separator);
                    dest[c] = value ?? DBNull.Value;
                    if (!o.Key && KeepsOne(o.Rule) && Aggregate.Distinct(values).Count > 1)
                        conflicts.Add(o.Header);
                }
                if (withCount)
                    dest[outputs.Count] = (double)rows.Count;
                if (withConflicts)
                    dest[outputs.Count + (withCount ? 1 : 0)] = string.Join(", ", conflicts.ToArray());
                // Formulas see the grouped row, each one the results of those before it.
                outLookup.Row = dest;
                for (int c = 0; c < outputs.Count; c++)
                {
                    var o = outputs[c];
                    if (o.Rule != GroupRule.Formula)
                        continue;
                    try
                    {
                        dest[c] = o.Formula(outLookup.Find) ?? DBNull.Value;
                    }
                    catch (Exception ex)
                    {
                        throw new InvalidOperationException("Column '" + o.Header + "': " + ex.Message, ex);
                    }
                }
                table.Rows.Add(dest);
            }
            return table;
        }

        static Output Make(GroupColumn c, GroupRule rule, int source, string header, bool key)
        {
            var o = new Output
            {
                Header = c != null && !string.IsNullOrWhiteSpace(c.Header) ? c.Header.Trim() : header,
                Source = source,
                Rule = rule,
                Separator = c == null || c.Separator == null ? ", " : c.Separator,
                Key = key
            };
            if (NeedsFormula(rule))
            {
                string formula = c == null ? "" : c.Formula;
                if (string.IsNullOrWhiteSpace(formula))
                    throw new InvalidOperationException("Column '" + o.Header + "' needs a formula.");
                string err = ExpressionEngine.Validate(formula);
                if (err != null)
                    throw new InvalidOperationException("Column '" + o.Header + "': " + err);
                o.Formula = ExpressionEngine.Compile(formula);
            }
            return o;
        }

        // The row of the group with the largest (or smallest) formula result; the first one on a tie.
        static int PickRow(DataTable input, List<int> rows, Output o, RowLookup lookup)
        {
            int best = rows[0];
            object bestValue = null;
            bool largest = o.Rule == GroupRule.FromLargest;
            foreach (var r in rows)
            {
                lookup.Row = input.Rows[r];
                object v;
                try
                {
                    v = o.Formula(lookup.Find);
                }
                catch
                {
                    continue;
                }
                if (Aggregate.IsBlank(v))
                    continue;
                if (bestValue == null)
                {
                    best = r;
                    bestValue = v;
                    continue;
                }
                int cmp = Aggregate.CompareValues(v, bestValue);
                if (largest ? cmp > 0 : cmp < 0)
                {
                    best = r;
                    bestValue = v;
                }
            }
            return best;
        }

        static string Normalize(string text, GroupRowsSettings s)
        {
            if (s.TrimSpaces)
                text = text.Trim();
            if (s.IgnoreCase)
                text = text.ToUpperInvariant();
            return text;
        }

        public static string Summary(GroupRowsSettings s)
        {
            string by = s.UseFormula ? s.KeyFormula : string.Join(", ", s.Keys.ToArray());
            int custom = 0;
            foreach (var c in s.Columns)
                if (c != null)
                    custom++;
            return "One row per " + (string.IsNullOrEmpty(by) ? "?" : by) + ", others: " + RuleLabel(s.DefaultRule).ToLowerInvariant() +
                (custom > 0 ? ", " + custom.ToString(CultureInfo.InvariantCulture) + " column rule" + (custom == 1 ? "" : "s") : "");
        }
    }
}
