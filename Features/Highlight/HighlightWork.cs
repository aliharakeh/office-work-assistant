using System;
using System.Collections.Generic;
using System.Data;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Highlight
{
    public enum HighlightTarget
    {
        // The whole row, when the condition is true for it.
        Row,
        // Each cell of Columns on its own; $Value is that cell.
        Cells,
        // The cells of Columns in a row the condition is true for.
        Columns
    }

    public sealed class HighlightRule
    {
        // A formula, true = style it: $Status == "Late", $Value < 0, $Due < $Today.
        public string Condition { get; set; }
        public HighlightTarget Target { get; set; }
        // Excel letters, for Cells and Columns.
        public List<string> Columns { get; set; }
        public CellStyle Style { get; set; }
        // When it matches, later rules leave that row (or cell) alone.
        public bool StopIfTrue { get; set; }

        public HighlightRule()
        {
            Condition = "";
            Columns = new List<string>();
            Style = new CellStyle();
        }

        public override string ToString()
        {
            string where;
            if (Target == HighlightTarget.Row)
                where = "Row";
            else
                where = (Target == HighlightTarget.Cells ? "Cells " : "Columns ") + string.Join(", ", (Columns ?? new List<string>()).ToArray());
            return where + " when " + Condition + " -> " + (Style ?? new CellStyle()).Describe() + (StopIfTrue ? " (stop)" : "");
        }
    }

    public sealed class HighlightSettings
    {
        // Which connected sheet gets the styles (1 = first). The other sheets are lookups that
        // conditions read as $2_Status, $3_A, ... 0 styles every connected sheet on its own (older steps).
        public int OutputInput { get; set; }
        // Optional, like Fill columns: $1_ID == $2_ID picks the lookup rows for each styled row.
        // Blank pairs rows by position.
        public string MatchFormula { get; set; }
        // Use the last matching rows instead of the first.
        public bool LastMatch { get; set; }
        // With OutputInput 1: every table of the first link is styled on its own, the sheets of the other links
        // being inputs 2, 3, ... for each. Otherwise the extra tables are lookups too.
        public bool StyleEach { get; set; }
        // The styled sheet is also the last input, so rules can look for its other rows ($MatchCount2 > 1).
        public bool SelfLookup { get; set; }
        public List<HighlightRule> Rules { get; set; }

        public HighlightSettings()
        {
            Rules = new List<HighlightRule>();
        }
    }

    // What a run did, for the editor: how matching went and which rules could not be checked on some rows.
    public sealed class HighlightResult
    {
        public DataTable Table { get; set; }
        public int Rows { get; set; }
        public int Matched { get; set; }
        // Rows that matched more than one row combination; only counted when asked for.
        public int Ambiguous { get; set; }
        public bool Matching { get; set; }
        public int[] Failed { get; set; }
        public string[] FirstError { get; set; }
    }

    // Pure logic: marks cells and rows for Save to colour. The data is not changed. No WPF.
    public static class HighlightWork
    {
        public static string Validate(HighlightRule rule, int number)
        {
            string at = "Rule " + number + ": ";
            string err = ExpressionEngine.Validate(rule.Condition);
            if (err != null)
                return at + err;
            if (rule.Target != HighlightTarget.Row && (rule.Columns == null || rule.Columns.Count == 0))
                return at + "pick the columns to style.";
            if (rule.Style == null || rule.Style.IsEmpty)
                return at + "choose a style, such as a fill colour.";
            err = rule.Style.Check();
            return err == null ? null : at + err;
        }

        public static DataTable Run(DataTable input, HighlightSettings s)
        {
            if (input == null)
                throw new InvalidOperationException("Connect an input first.");
            // One sheet on its own has nothing to match against.
            return Apply(new[] { input }, 1, s, null, false).Table;
        }

        // inputs are every connected sheet in input order; output (1 = first) is the one styled.
        // Conditions read the styled row as $Qty / $A, and the other sheets through the shared RowMatcher
        // ($2_Qty, $Matched, $MatchCount2, $Sum2_Qty, ...).
        public static DataTable Run(IList<DataTable> inputs, int output, HighlightSettings s)
        {
            return Apply(inputs, output, s, false).Table;
        }

        // countAll also counts rows that matched more than once (slower), for the editor's summary.
        public static HighlightResult Apply(IList<DataTable> inputs, int output, HighlightSettings s, bool countAll)
        {
            return Apply(inputs, output, s, s == null ? null : s.MatchFormula, countAll);
        }

        static HighlightResult Apply(IList<DataTable> inputs, int output, HighlightSettings s, string matchFormula, bool countAll)
        {
            if (inputs == null || inputs.Count == 0 || inputs.Contains(null))
                throw new InvalidOperationException("Connect an input first.");
            if (output < 1 || output > inputs.Count)
                throw new InvalidOperationException("Select a connected sheet to style.");
            if (s == null || s.Rules.Count == 0)
                throw new InvalidOperationException("Add at least one rule.");
            for (var i = 0; i < s.Rules.Count; i++)
            {
                string err = Validate(s.Rules[i], i + 1);
                if (err != null)
                    throw new InvalidOperationException(err);
            }
            var input = inputs[output - 1];
            var match = new RowMatcher(inputs, output, matchFormula, s.LastMatch);

            // Earlier steps' styles stay; these go on top.
            var old = ExcelFile.GetStyle(input);
            var style = old != null ? old.Copy() : new SheetStyle();
            var lookup = new RowLookup(input);
            Func<string, object> find = name =>
            {
                object value;
                if (match.TryFind(name, out value))
                    return value;
                return lookup.Find(name);
            };
            var result = new HighlightResult
            {
                Rows = input.Rows.Count,
                Matching = inputs.Count > 1,
                Failed = new int[s.Rules.Count],
                FirstError = new string[s.Rules.Count]
            };
            var tests = new Func<Func<string, object>, object>[s.Rules.Count];
            var columns = new List<int>[s.Rules.Count];
            var looks = new CellStyle[s.Rules.Count];
            for (var i = 0; i < tests.Length; i++)
            {
                var rule = s.Rules[i];
                tests[i] = ExpressionEngine.Compile(rule.Condition);
                match.Uses(rule.Condition, "Rule " + (i + 1));
                columns[i] = rule.Target == HighlightTarget.Row ? new List<int>() : ExcelColumns.Indexes(input, rule.Columns);
                looks[i] = rule.Style.Copy();
            }
            var stoppedCells = new HashSet<long>();

            for (var r = 0; r < input.Rows.Count; r++)
            {
                try
                {
                    match.MoveTo(r);
                    if (countAll && match.HasFormula && match.MatchCount > 1)
                        result.Ambiguous++;
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException("Match formula on styled row " + (r + 1) + ": " + ex.Message, ex);
                }
                if (match.Matched)
                    result.Matched++;
                lookup.Row = input.Rows[r];
                for (var i = 0; i < s.Rules.Count; i++)
                {
                    var rule = s.Rules[i];
                    var test = tests[i];
                    var cols = columns[i];
                    var look = looks[i];
                    lookup.HasValue = false;
                    if (rule.Target == HighlightTarget.Cells)
                    {
                        lookup.HasValue = true;
                        bool failed = false;
                        foreach (var c in cols)
                        {
                            long key = ((long)r << 16) | (uint)c;
                            if (stoppedCells.Contains(key))
                                continue;
                            lookup.Value = input.Rows[r][c];
                            bool? passes = Passes(test, find, result, i);
                            failed |= passes == null;
                            if (passes != true)
                                continue;
                            style.StyleCell(r, c, look);
                            if (rule.StopIfTrue)
                                stoppedCells.Add(key);
                        }
                        if (failed)
                            result.Failed[i]++;
                        continue;
                    }
                    bool? ok = Passes(test, find, result, i);
                    if (ok == null)
                        result.Failed[i]++;
                    if (ok != true)
                        continue;
                    if (rule.Target == HighlightTarget.Row)
                        style.StyleRow(r, look);
                    else
                    {
                        foreach (var c in cols)
                            style.StyleCell(r, c, look);
                    }
                    if (rule.StopIfTrue)
                        break;
                }
            }
            result.Table = ExcelFile.WithStyle(input, style);
            return result;
        }

        // A formula that cannot work on this row (text in a sum, say) leaves it unstyled, as in Filter.
        // The failure is counted and its first message kept for the editor. Null = failed.
        static bool? Passes(Func<Func<string, object>, object> test, Func<string, object> find, HighlightResult result, int rule)
        {
            try
            {
                return ExpressionEngine.ToBool(test(find));
            }
            catch (Exception ex)
            {
                if (result.FirstError[rule] == null)
                    result.FirstError[rule] = ex.Message;
                return null;
            }
        }

        // How many rows and cells the result styles, for the editor.
        public static string Describe(DataTable result)
        {
            var style = ExcelFile.GetStyle(result);
            if (style == null)
                return "Nothing styled.";
            return style.StyledRows + " rows and " + style.StyledCells + " single cells styled.";
        }

        // "2 rows and 5 single cells styled. 812 of 900 rows matched; 14 matched more than one row (first used).
        //  Rule 2 could not be checked on 37 rows: ..."
        public static string Describe(HighlightResult result, bool lastMatch)
        {
            var text = Describe(result.Table);
            if (result.Matching)
            {
                text += " " + result.Matched + " of " + result.Rows + " rows matched";
                if (result.Ambiguous > 0)
                    text += "; " + result.Ambiguous + " matched more than one row (" + (lastMatch ? "last" : "first") + " used)";
                text += ".";
            }
            for (var i = 0; i < result.Failed.Length; i++)
            {
                if (result.Failed[i] > 0)
                    text += " Rule " + (i + 1) + " could not be checked on " + result.Failed[i] +
                        (result.Failed[i] == 1 ? " row" : " rows") + ": " + result.FirstError[i];
            }
            return text;
        }

        public static bool HasFailures(HighlightResult result)
        {
            foreach (var n in result.Failed)
                if (n > 0)
                    return true;
            return false;
        }
    }
}
