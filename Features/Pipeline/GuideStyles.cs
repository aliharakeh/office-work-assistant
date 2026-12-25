using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.Chart;
using OfficeWorkAssistant.Features.FormatSheet;
using OfficeWorkAssistant.Features.Highlight;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public enum GuideMarkKind
    {
        // Rows for which conditions on either file are true.
        When,
        // Each ticked cell for itself.
        Cells,
        // A colour per value of a column.
        EachValue,
        // Rows here that repeat a key.
        Duplicates,
        Formula,
        // These read the other file.
        Differs,
        NoMatch,
        HasMatch,
        SeveralMatches
    }

    public enum GuideMarkTarget
    {
        Row,
        Columns,
        // Differs only: just the cells that are different.
        Differing
    }

    public sealed class GuideValueColor
    {
        public string Value { get; set; }
        public string Fill { get; set; }

        public GuideValueColor()
        {
            Value = "";
            Fill = "";
        }
    }

    // One highlight rule as answers.
    public sealed class GuideMark
    {
        public GuideMarkKind Kind { get; set; }
        public List<GuideTest> Tests { get; set; }
        public bool MatchAll { get; set; }
        public string Formula { get; set; }
        // EachValue: a column of either file (its name in GuideFiles.Joint), and its colours.
        public string Column { get; set; }
        public List<GuideValueColor> Colors { get; set; }
        // Duplicates: the columns that repeat.
        public List<string> Keys { get; set; }
        // Differs: every column both files have, or these pairs.
        public bool AllColumns { get; set; }
        public List<GuidePair> Pairs { get; set; }
        public string Tolerance { get; set; }
        // Columns: what to style when only some cells are; for Cells, the cells to test.
        public GuideMarkTarget Target { get; set; }
        public List<string> Columns { get; set; }
        public CellStyle Style { get; set; }
        // Later rules leave what this one styled alone.
        public bool Stop { get; set; }

        public GuideMark()
        {
            Tests = new List<GuideTest>();
            MatchAll = true;
            Formula = "";
            Column = "";
            Colors = new List<GuideValueColor>();
            Keys = new List<string>();
            AllColumns = true;
            Pairs = new List<GuidePair>();
            Tolerance = "";
            Columns = new List<string>();
            Style = new CellStyle { Fill = NamedColors.ToHex("Light red") };
        }
    }

    // Answers about colours, formats and charts -> the style steps that go right before Save. Pure logic, no WPF.
    public static class GuideStyles
    {
        public const string CellName = "The cell";

        // Any other step after one of these would drop what it did.
        public static bool IsStyle(GuideTaskKind kind)
        {
            return kind == GuideTaskKind.Highlight || kind == GuideTaskKind.Format || kind == GuideTaskKind.Chart;
        }

        public static bool ReadsOther(GuideMarkKind kind)
        {
            return kind >= GuideMarkKind.Differs;
        }

        // The columns conditions can use: this file's, and the other one's when there is one.
        public static DataTable Source(DataTable table, DataTable other)
        {
            return other == null ? table : GuideFiles.Joint(table, other);
        }

        // Source with a first column that stands for each ticked cell in turn ($Value).
        public static DataTable CellSource(DataTable table, DataTable other, List<string> columns)
        {
            var source = Source(table, other);
            var cells = new DataTable { Locale = CultureInfo.InvariantCulture };
            var cell = ExcelFile.AddColumn(cells, CellName);
            cell.ExtendedProperties[GuideFiles.RefKey] = "$Value";
            cell.ExtendedProperties[GuideFiles.LabelKey] = CellName;
            for (var i = 0; i < source.Columns.Count; i++)
            {
                var column = ExcelFile.AddColumn(cells, ExcelFile.Header(source.Columns[i]));
                column.ExtendedProperties[GuideFiles.RefKey] = GuideFormulas.Ref(source, ExcelColumns.StableName(source, i));
                column.ExtendedProperties[GuideFiles.LabelKey] = source.Columns[i].ExtendedProperties[GuideFiles.LabelKey] as string ?? ExcelColumns.Label(source, i);
            }
            foreach (DataRow from in source.Rows)
            {
                var row = cells.NewRow();
                for (var i = 0; i < source.Columns.Count; i++)
                    row[i + 1] = from[i];
                cells.Rows.Add(row);
            }
            int at = 0;
            foreach (var name in columns)
            {
                int index = GuideWork.IndexOf(table, name);
                for (var r = 0; index >= 0 && r < table.Rows.Count; r++, at++)
                {
                    if (at >= cells.Rows.Count)
                        cells.Rows.Add(cells.NewRow());
                    cells.Rows[at][0] = table.Rows[r][index];
                }
            }
            return cells;
        }

        // ---------- checking ----------

        // other: null when the rules read only this file.
        public static string Check(GuideTask task, DataTable table, DataTable other)
        {
            if (task.Kind == GuideTaskKind.Format)
                return CheckFormat(task.Format, table);
            if (task.Kind == GuideTaskKind.Chart)
                return CheckChart(task.Chart, table);
            if (task.Marks.Count == 0)
                return "Add a rule.";
            for (var i = 0; i < task.Marks.Count; i++)
            {
                string error = CheckMark(task, task.Marks[i], table, other);
                if (error != null)
                    return (task.Marks.Count > 1 ? "Rule " + (i + 1).ToString(CultureInfo.InvariantCulture) + ": " : "") + error;
            }
            return null;
        }

        static string CheckMark(GuideTask task, GuideMark mark, DataTable table, DataTable other)
        {
            if (ReadsOther(mark.Kind) && other == null)
                return "This rule needs the other file.";
            string error = null;
            switch (mark.Kind)
            {
                case GuideMarkKind.When:
                case GuideMarkKind.Cells:
                {
                    if (mark.Kind == GuideMarkKind.Cells && mark.Columns.Count == 0)
                        return "Tick the columns to check.";
                    if (mark.Tests.Count == 0)
                        return "Add a condition.";
                    var source = mark.Kind == GuideMarkKind.Cells ? CellSource(table, other, mark.Columns) : Source(table, other);
                    foreach (var test in mark.Tests)
                        error = error ?? GuideFormulas.CheckTest(source, test);
                    break;
                }
                case GuideMarkKind.EachValue:
                    error = string.IsNullOrWhiteSpace(mark.Column) ? "Choose the column with the values." : GuideWork.MissingColumn(Source(table, other), mark.Column);
                    if (error == null && !mark.Colors.Exists(c => !string.IsNullOrWhiteSpace(c.Fill)))
                        error = "Choose a colour for at least one value.";
                    foreach (var color in mark.Colors)
                        if (!NamedColors.IsValid(color.Fill))
                            error = error ?? "\"" + color.Fill + "\" is not a colour name or #RRGGBB.";
                    break;
                case GuideMarkKind.Duplicates:
                    error = mark.Keys.Count == 0 ? "Tick the columns that repeat." : Missing(table, mark.Keys);
                    break;
                case GuideMarkKind.Formula:
                    error = ExpressionEngine.Validate(mark.Formula);
                    if (error != null)
                        error = "Formula: " + error;
                    break;
                case GuideMarkKind.Differs:
                    if (GuideFiles.Compared(DiffTask(task, mark), table, other).Count == 0)
                        return mark.AllColumns ? "The files have no other column in common." : "Choose the columns to compare.";
                    error = GuideFiles.CheckCompared(DiffTask(task, mark), table, other);
                    break;
            }
            if (error != null)
                return error;
            if (mark.Kind == GuideMarkKind.Cells || TargetOf(mark) == GuideMarkTarget.Columns)
            {
                if (mark.Columns.Count == 0)
                    return "Tick the columns to colour.";
                error = Missing(table, mark.Columns);
                if (error != null)
                    return error;
            }
            if (mark.Kind == GuideMarkKind.EachValue)
                return null;
            return mark.Style.IsEmpty ? "Choose a colour or another look." : mark.Style.Check();
        }

        static string Missing(DataTable table, List<string> names)
        {
            foreach (var name in names)
                if (GuideWork.MissingColumn(table, name) != null)
                    return GuideWork.MissingColumn(table, name);
            return null;
        }

        static GuideMarkTarget TargetOf(GuideMark mark)
        {
            return mark.Target == GuideMarkTarget.Differing && mark.Kind != GuideMarkKind.Differs ? GuideMarkTarget.Row : mark.Target;
        }

        static string CheckFormat(FormatSheetSettings format, DataTable table)
        {
            foreach (var column in format.Columns)
            {
                if (string.IsNullOrWhiteSpace(column.Column))
                    return "Choose the column to format.";
                if (GuideWork.MissingColumn(table, column.Column) != null)
                    return GuideWork.MissingColumn(table, column.Column);
            }
            // The step checks colours and widths itself.
            return null;
        }

        static string CheckChart(ChartSettings chart, DataTable table)
        {
            if (chart.Values.Count == 0)
                return "Tick the column with the numbers.";
            return Missing(table, chart.Values) ?? (string.IsNullOrWhiteSpace(chart.Category) ? null : GuideWork.MissingColumn(table, chart.Category));
        }

        // ---------- answers -> steps ----------

        public static List<GuideStep> Plan(GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            var steps = new List<GuideStep>();
            if (task.Kind == GuideTaskKind.Format)
                steps.Add(new GuideStep(PipelineStepKind.FormatSheet, task.Format, PipelineWork.PortIn, GuideStep.Before));
            else if (task.Kind == GuideTaskKind.Chart)
                steps.Add(new GuideStep(PipelineStepKind.Chart, task.Chart, PipelineWork.PortIn, GuideStep.Before));
            if (steps.Count > 0)
            {
                steps[0].ShowInRunMode = task.ShowInRunMode;
                return steps;
            }

            var rules = new List<HighlightRule>();
            foreach (var mark in task.Marks)
                if (mark.Kind != GuideMarkKind.Duplicates)
                    rules.AddRange(Rules(task, mark, table, other));
            if (other != null && rules.Count > 0)
                steps.Add(new GuideStep(PipelineStepKind.Load, task.Other) { IsOther = true, ShowInRunMode = task.AskOtherInRunMode });
            int before = GuideStep.Before;
            // Repeats match the sheet with itself, each on its own columns, so each takes a step. They go first:
            // the other rules paint over them.
            foreach (var mark in task.Marks)
            {
                if (mark.Kind != GuideMarkKind.Duplicates)
                    continue;
                var step = new HighlightSettings
                {
                    OutputInput = 1,
                    StyleEach = perFile,
                    SelfLookup = true,
                    MatchFormula = string.Join(" && ", mark.Keys.ConvertAll(k => GuideFiles.SameText("TRIM(" + GuideFiles.Cell(1, table, k) + ")",
                        "TRIM(" + GuideFiles.Cell(2, table, k) + ")")).ToArray())
                };
                step.Rules.Add(Rule(mark, "$MatchCount2 > 1"));
                steps.Add(new GuideStep(PipelineStepKind.Highlight, step, PipelineWork.PortIn, before));
                before = steps.Count - 1;
            }
            if (rules.Count == 0)
                return steps;
            var highlight = new HighlightSettings
            {
                OutputInput = 1,
                StyleEach = perFile,
                MatchFormula = other == null ? null : GuideFiles.MatchFormula(task, table, other),
                LastMatch = other != null && task.UseLast && task.Match != GuideMatch.Position,
                Rules = rules
            };
            var last = new GuideStep(PipelineStepKind.Highlight, highlight, PipelineWork.PortIn, before);
            if (other != null)
                last.Read(PipelineWork.PortIn + "2", 0);
            else
                last.ShowInRunMode = task.ShowInRunMode;
            steps.Add(last);
            return steps;
        }

        static HighlightRule Rule(GuideMark mark, string condition)
        {
            var target = TargetOf(mark);
            return new HighlightRule
            {
                Condition = condition,
                Target = mark.Kind == GuideMarkKind.Cells ? HighlightTarget.Cells : target == GuideMarkTarget.Columns ? HighlightTarget.Columns : HighlightTarget.Row,
                Columns = mark.Kind == GuideMarkKind.Cells || target == GuideMarkTarget.Columns ? new List<string>(mark.Columns) : new List<string>(),
                Style = mark.Style.Copy(),
                StopIfTrue = mark.Stop && mark.Kind != GuideMarkKind.Duplicates
            };
        }

        static List<HighlightRule> Rules(GuideTask task, GuideMark mark, DataTable table, DataTable other)
        {
            var rules = new List<HighlightRule>();
            switch (mark.Kind)
            {
                case GuideMarkKind.When:
                    rules.Add(Rule(mark, OnMatch(GuideFormulas.Tests(Source(table, other), mark.Tests, mark.MatchAll))));
                    break;
                case GuideMarkKind.Cells:
                    rules.Add(Rule(mark, OnMatch(GuideFormulas.Tests(CellSource(table, other, mark.Columns), mark.Tests, mark.MatchAll))));
                    break;
                case GuideMarkKind.Formula:
                    rules.Add(Rule(mark, mark.Formula.Trim()));
                    break;
                case GuideMarkKind.HasMatch:
                    rules.Add(Rule(mark, "$Matched"));
                    break;
                case GuideMarkKind.NoMatch:
                    rules.Add(Rule(mark, "!$Matched"));
                    break;
                case GuideMarkKind.SeveralMatches:
                    rules.Add(Rule(mark, "$MatchCount2 > 1"));
                    break;
                case GuideMarkKind.EachValue:
                {
                    string value = GuideFormulas.Ref(Source(table, other), mark.Column);
                    foreach (var color in mark.Colors)
                    {
                        if (string.IsNullOrWhiteSpace(color.Fill))
                            continue;
                        var rule = Rule(mark, OnMatch(value + " == " + GuideFormulas.Literal(color.Value)));
                        rule.Style = new CellStyle { Fill = NamedColors.ToHex(color.Fill) };
                        rules.Add(rule);
                    }
                    break;
                }
                default:
                {
                    var diff = DiffTask(task, mark);
                    var pairs = GuideFiles.Compared(diff, table, other);
                    if (mark.Target != GuideMarkTarget.Differing)
                    {
                        rules.Add(Rule(mark, "$Matched && (" + string.Join(" || ", pairs.ConvertAll(p => GuideFiles.Differs(diff, p, table, other)).ToArray()) + ")"));
                        break;
                    }
                    foreach (var pair in pairs)
                    {
                        var rule = Rule(mark, "$Matched && " + GuideFiles.Differs(diff, pair, table, other));
                        rule.Target = HighlightTarget.Columns;
                        rule.Columns = new List<string> { pair.Left };
                        // Stopping would leave the row's other differing cells unmarked.
                        rule.StopIfTrue = false;
                        rules.Add(rule);
                    }
                    break;
                }
            }
            return rules;
        }

        // A condition on the other file says nothing about a row that has no match there.
        static string OnMatch(string condition)
        {
            foreach (var name in FormulaIndex.Names(condition))
            {
                string column;
                if (RowMatcher.Numbered(name, out column) > 1)
                    return "$Matched && (" + condition + ")";
            }
            return condition;
        }

        // The comparison of a Differs rule, as the Compare questions store it.
        static GuideTask DiffTask(GuideTask task, GuideMark mark)
        {
            return new GuideTask
            {
                Match = task.Match,
                Pairs = task.Pairs,
                AllColumns = mark.AllColumns,
                ComparePairs = mark.AllColumns ? new List<GuidePair>() : mark.Pairs,
                Tolerance = mark.Tolerance
            };
        }

        // The values of a column with a colour each, keeping the colours already chosen.
        public static void FillColors(GuideMark mark, DataTable source)
        {
            int index = GuideWork.IndexOf(source, mark.Column);
            var old = mark.Colors;
            mark.Colors = new List<GuideValueColor>();
            if (index < 0)
                return;
            foreach (var value in ExcelFile.UniqueValues(source, index))
            {
                if (mark.Colors.Count == MaxColors)
                    break;
                var known = old.Find(c => string.Equals(c.Value, value, StringComparison.OrdinalIgnoreCase));
                mark.Colors.Add(known ?? new GuideValueColor { Value = value, Fill = NamedColors.FillNames[mark.Colors.Count % 7] });
            }
        }

        public const int MaxColors = 30;

        // ---------- plain words ----------

        public static string MarkLabel(GuideMarkKind kind)
        {
            switch (kind)
            {
                case GuideMarkKind.When: return "A condition is true";
                case GuideMarkKind.Cells: return "Single cells meet a condition";
                case GuideMarkKind.EachValue: return "A colour for each value";
                case GuideMarkKind.Duplicates: return "Values repeat in this file";
                case GuideMarkKind.Formula: return "My own formula is true";
                case GuideMarkKind.Differs: return "Values differ from the other file";
                case GuideMarkKind.NoMatch: return "The other file does not have the row";
                case GuideMarkKind.HasMatch: return "The other file has the row too";
                default: return "The other file has the row several times";
            }
        }

        public static string Describe(GuideTask task)
        {
            if (task.Kind == GuideTaskKind.Format)
                return "Format: " + FormatSheetWork.Summary(task.Format);
            if (task.Kind == GuideTaskKind.Chart)
                return ChartWork.Summary(task.Chart);
            var parts = task.Marks.ConvertAll(m => MarkText(m) + " -> " + (m.Kind == GuideMarkKind.EachValue ? "own colours" : m.Style.Describe()));
            return "Colour" + (task.WithOther && task.Other != null ? " by " + System.IO.Path.GetFileName(task.Other.Path) : "") + ": " + string.Join("; ", parts.ToArray());
        }

        static string MarkText(GuideMark mark)
        {
            switch (mark.Kind)
            {
                case GuideMarkKind.When: return GuideWork.DescribeTests(mark.Tests, mark.MatchAll);
                case GuideMarkKind.Cells: return string.Join(", ", mark.Columns.ToArray()) + " cells where " + GuideWork.DescribeTests(mark.Tests, mark.MatchAll);
                case GuideMarkKind.EachValue: return "each " + mark.Column;
                case GuideMarkKind.Duplicates: return "repeated " + string.Join(" + ", mark.Keys.ToArray());
                case GuideMarkKind.Formula: return mark.Formula;
                default: return MarkLabel(mark.Kind).ToLowerInvariant();
            }
        }
    }
}
