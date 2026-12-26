using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Xml.Serialization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.Append;
using OfficeWorkAssistant.Features.ArrangeColumns;
using OfficeWorkAssistant.Features.Chart;
using OfficeWorkAssistant.Features.CleanText;
using OfficeWorkAssistant.Features.FilterSort;
using OfficeWorkAssistant.Features.FormatSheet;
using OfficeWorkAssistant.Features.GroupRows;
using OfficeWorkAssistant.Features.RemoveDuplicates;
using OfficeWorkAssistant.Features.SplitCombine;
using OfficeWorkAssistant.Features.Summarize;
using OfficeWorkAssistant.Features.Templates;
using SortKey = OfficeWorkAssistant.Features.FilterSort.SortKey;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public enum GuideTaskKind
    {
        Filter,
        Sort,
        Columns,
        Clean,
        Duplicates,
        Calculate,
        Split,
        Combine,
        Lookup,
        Compare,
        AddRows,
        Highlight,
        Format,
        Chart,
        Summarize,
        Group
    }

    // A date column grouped by more than its days.
    public enum GuidePeriod
    {
        None,
        Week,
        Month,
        Quarter,
        Year,
        Weekday
    }

    public enum GuideColumnType
    {
        Text,
        Number,
        Date
    }

    // One thing the user wants done, as answers. Only the part for its Kind is used. Columns are held by
    // ExcelColumns.StableName, like a pipeline does.
    public sealed class GuideTask
    {
        public GuideTaskKind Kind { get; set; }

        public List<GuideTest> Tests { get; set; }
        public bool MatchAll { get; set; }
        // Filter: remove the rows that match instead of keeping them.
        public bool Exclude { get; set; }

        public List<SortKey> Sorts { get; set; }
        public ArrangeColumnsSettings Columns { get; set; }

        public bool AllColumns { get; set; }
        public CleanTextSettings Clean { get; set; }
        public RemoveDuplicatesSettings Duplicates { get; set; }

        public GuideCalc Calc { get; set; }
        public SplitColumnSettings Split { get; set; }
        public CombineColumnsSettings Combine { get; set; }

        // Lookup, Compare and AddRows (GuideFiles.cs): the other file and how its rows belong to the ones here.
        public LoadStepSettings Other { get; set; }
        public bool AskOtherInRunMode { get; set; }
        public GuideMatch Match { get; set; }
        public List<GuidePair> Pairs { get; set; }
        public string MatchFormula { get; set; }
        // Lookup: when several rows match, copy from the last one.
        public bool UseLast { get; set; }
        public List<GuideFill> Fills { get; set; }
        public bool DropUnmatched { get; set; }
        public bool AddMissing { get; set; }
        // Compare: equal names (all, or CompareColumns) and columns named differently (ComparePairs).
        public GuideCompare Compare { get; set; }
        public List<string> CompareColumns { get; set; }
        public List<GuidePair> ComparePairs { get; set; }
        public string Tolerance { get; set; }
        public bool ShowDifference { get; set; }
        public bool ShowSame { get; set; }
        // AddRows: which columns go together, unless AllColumns (then equal names do).
        public bool NewRowsOnly { get; set; }
        public List<GuidePair> Maps { get; set; }
        public bool KeepExtra { get; set; }
        // Highlight, with the other file (and how its rows match) when WithOther; Format; Chart. See GuideStyles.cs.
        public bool WithOther { get; set; }
        public List<GuideMark> Marks { get; set; }
        public FormatSheetSettings Format { get; set; }
        public ChartSettings Chart { get; set; }

        // Summarize: totals per value of Summary.GroupBy, or per period of its dates.
        public SummarizeSettings Summary { get; set; }
        public GuidePeriod Period { get; set; }
        // Group: one row per key. With PickBy the whole row with its largest (or smallest) value stays.
        public GroupRowsSettings Group { get; set; }
        public string PickBy { get; set; }
        public bool PickSmallest { get; set; }

        // The ready-made option (GuideCatalog) this came from; blank once every question is shown.
        public string Recipe { get; set; }

        // The person running the pipeline later may change this step.
        public bool ShowInRunMode { get; set; }

        // Settings made in the full step editor. They replace the answers.
        [XmlIgnore]
        public object Advanced { get; set; }

        public GuideTask()
        {
            Tests = new List<GuideTest>();
            MatchAll = true;
            Sorts = new List<SortKey>();
            Columns = new ArrangeColumnsSettings();
            AllColumns = true;
            Clean = new CleanTextSettings();
            Duplicates = new RemoveDuplicatesSettings();
            Calc = new GuideCalc();
            Split = new SplitColumnSettings();
            Combine = new CombineColumnsSettings();
            Pairs = new List<GuidePair>();
            AskOtherInRunMode = true;
            MatchFormula = "";
            Fills = new List<GuideFill>();
            CompareColumns = new List<string>();
            ComparePairs = new List<GuidePair>();
            Tolerance = "";
            Maps = new List<GuidePair>();
            Marks = new List<GuideMark>();
            Format = new FormatSheetSettings();
            Chart = new ChartSettings();
            Summary = new SummarizeSettings();
            Group = new GroupRowsSettings { CountHeader = "" };
            PickBy = "";
            Recipe = "";
        }

        public GuideTask Copy()
        {
            var copy = PipelineWork.Clone(this);
            copy.Advanced = PipelineWork.Clone(Advanced);
            return copy;
        }
    }

    // Guided mode's logic: answers -> pipeline steps. Pure logic, no WPF.
    public static class GuideWork
    {
        public static PipelineStepKind StepKind(GuideTaskKind kind)
        {
            switch (kind)
            {
                case GuideTaskKind.Filter:
                case GuideTaskKind.Sort: return PipelineStepKind.FilterSort;
                case GuideTaskKind.Columns: return PipelineStepKind.ArrangeColumns;
                case GuideTaskKind.Clean: return PipelineStepKind.CleanText;
                case GuideTaskKind.Duplicates: return PipelineStepKind.RemoveDuplicates;
                case GuideTaskKind.Calculate: return PipelineStepKind.Templates;
                case GuideTaskKind.Split: return PipelineStepKind.SplitColumn;
                case GuideTaskKind.Combine: return PipelineStepKind.CombineColumns;
                case GuideTaskKind.Format: return PipelineStepKind.FormatSheet;
                case GuideTaskKind.Chart: return PipelineStepKind.Chart;
                case GuideTaskKind.Summarize: return PipelineStepKind.Summarize;
                case GuideTaskKind.Group: return PipelineStepKind.GroupRows;
                default: throw new InvalidOperationException("This answer takes several steps.");
            }
        }

        // The column a stable name points to, the way the pipeline finds it; -1 when it is gone.
        public static int IndexOf(DataTable table, string name)
        {
            if (table == null || string.IsNullOrWhiteSpace(name))
                return -1;
            var column = ExcelFile.FindColumn(table, "[" + name.Trim() + "]");
            return column == null ? -1 : column.Ordinal;
        }

        // What most of a column holds, from its first filled cells.
        public static GuideColumnType ColumnType(DataTable table, int index)
        {
            int numbers = 0;
            int dates = 0;
            int filled = 0;
            for (var r = 0; r < table.Rows.Count && filled < 200; r++)
            {
                object value = table.Rows[r][index];
                if (ExpressionEngine.ToText(value).Trim().Length == 0)
                    continue;
                filled++;
                double number;
                if (value is DateTime)
                    dates++;
                else if (ExpressionEngine.TryToNumber(value, out number))
                    numbers++;
                else if (ExpressionEngine.IsDateLike(value))
                    dates++;
            }
            if (filled == 0)
                return GuideColumnType.Text;
            if (dates * 10 >= filled * 8)
                return GuideColumnType.Date;
            return numbers * 10 >= filled * 8 ? GuideColumnType.Number : GuideColumnType.Text;
        }

        // Up to three different values, to recognise a column by.
        public static string Sample(DataTable table, int index)
        {
            var seen = new List<string>();
            for (var r = 0; r < table.Rows.Count && r < 200 && seen.Count < 3; r++)
            {
                string text = ExpressionEngine.ToText(table.Rows[r][index]).Trim().Replace("\r", " ").Replace("\n", " ");
                if (text.Length > 18)
                    text = text.Substring(0, 15) + "...";
                if (text.Length > 0 && !seen.Contains(text))
                    seen.Add(text);
            }
            return string.Join(", ", seen.ToArray());
        }

        // ---------- checking answers ----------

        // What is still missing, or null when the task can run on this table.
        public static string Check(GuideTask task, DataTable table)
        {
            if (task.Advanced != null)
                return null; // the step itself reports what does not fit
            switch (task.Kind)
            {
                case GuideTaskKind.Filter:
                    if (task.Tests.Count == 0)
                        return "Add a condition.";
                    foreach (var test in task.Tests)
                    {
                        var error = GuideFormulas.CheckTest(table, test);
                        if (error != null)
                            return error;
                    }
                    return null;
                case GuideTaskKind.Sort:
                    if (task.Sorts.Count == 0)
                        return "Choose a column to sort by.";
                    return Missing(table, task.Sorts.ConvertAll(s => s.Column));
                case GuideTaskKind.Columns:
                {
                    var kept = task.Columns.Columns.FindAll(c => c.Keep);
                    if (kept.Count == 0 && (task.Columns.Columns.Count == 0 || task.Columns.Columns.Count >= table.Columns.Count))
                        return "Keep at least one column.";
                    return Missing(table, kept.ConvertAll(c => c.Source));
                }
                case GuideTaskKind.Clean:
                    if (!task.AllColumns && task.Clean.Columns.Count == 0)
                        return "Tick the columns to clean.";
                    if (!task.Clean.DoesAnything)
                        return "Tick what to clean.";
                    return task.AllColumns ? null : Missing(table, task.Clean.Columns);
                case GuideTaskKind.Duplicates:
                    if (!task.AllColumns && task.Duplicates.Keys.Count == 0)
                        return "Tick the columns that make two rows the same.";
                    return task.AllColumns ? null : Missing(table, task.Duplicates.Keys);
                case GuideTaskKind.Calculate:
                    if (string.IsNullOrWhiteSpace(task.Calc.Header))
                        return "Name the new column.";
                    if (HasHeader(table, task.Calc.Header))
                        return "There is already a column named \"" + task.Calc.Header.Trim() + "\". Choose another name.";
                    return GuideFormulas.CheckCalc(table, task.Calc);
                case GuideTaskKind.Split:
                    if (string.IsNullOrWhiteSpace(task.Split.Column))
                        return "Choose the column to split.";
                    if (task.Split.Mode == SplitMode.Delimiter && string.IsNullOrEmpty(task.Split.Delimiter))
                        return "Choose what separates the parts.";
                    if (task.Split.Mode == SplitMode.FixedWidths && string.IsNullOrWhiteSpace(task.Split.Widths))
                        return "Enter the length of each part, for example 3,5,2.";
                    return Missing(table, new List<string> { task.Split.Column });
                case GuideTaskKind.Summarize: return GuideTotals.CheckSummary(task, table);
                case GuideTaskKind.Group: return GuideTotals.CheckGroup(task, table);
                default:
                    if (task.Combine.Columns.Count < 2)
                        return "Tick at least two columns.";
                    if (string.IsNullOrWhiteSpace(task.Combine.Header))
                        return "Name the new column.";
                    return Missing(table, task.Combine.Columns);
            }
        }

        public static string MissingColumn(DataTable table, string name)
        {
            return IndexOf(table, name) < 0 ? "There is no column \"" + name + "\"." : null;
        }

        // Check for a task that may need the other file too. perFile: several files, each with its own result.
        public static string Check(GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            if (task.Advanced == null && (other != null || !GuideFiles.UsesOther(task)))
            {
                var recipe = GuideCatalog.Find(task.Recipe);
                var missing = recipe == null ? null : recipe.Unanswered(task, table, other);
                if (missing != null)
                    return missing;
            }
            if (GuideFiles.UsesOther(task))
                return GuideFiles.Check(task, table, other, perFile);
            return GuideStyles.IsStyle(task.Kind) && task.Advanced == null ? GuideStyles.Check(task, table, null) : Check(task, table);
        }

        // The steps this task becomes. The last one has its result.
        public static List<GuideStep> Plan(GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            if (GuideFiles.NeedsOther(task.Kind))
                return GuideFiles.Plan(task, table, other, perFile);
            if (GuideStyles.IsStyle(task.Kind) && task.Advanced == null)
                return GuideStyles.Plan(task, table, other, perFile);
            return new List<GuideStep>
            {
                new GuideStep(StepKind(task.Kind), Settings(task, table), PipelineWork.PortIn, GuideStep.Before) { ShowInRunMode = task.ShowInRunMode }
            };
        }

        internal static string Missing(DataTable table, List<string> names)
        {
            foreach (var name in names)
            {
                if (string.IsNullOrWhiteSpace(name))
                    return "Choose a column.";
                if (IndexOf(table, name) < 0)
                    return "There is no column \"" + name + "\".";
            }
            return null;
        }

        public static bool HasHeader(DataTable table, string header)
        {
            foreach (DataColumn column in table.Columns)
                if (string.Equals(ExcelFile.Header(column).Trim(), header.Trim(), StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        // ---------- answers -> step settings ----------

        // The settings of the step this task becomes, with columns by name as a pipeline stores them.
        public static object Settings(GuideTask task, DataTable table)
        {
            if (task.Advanced != null)
                return PipelineWork.Clone(task.Advanced);
            var error = Check(task, table);
            if (error != null)
                throw new InvalidOperationException(error);
            switch (task.Kind)
            {
                case GuideTaskKind.Filter: return Filter(task, table);
                case GuideTaskKind.Sort:
                    return new FilterSortSettings
                    {
                        Sorts = task.Sorts.ConvertAll(s => new SortKey { Column = s.Column, Descending = s.Descending })
                    };
                case GuideTaskKind.Columns:
                {
                    var columns = PipelineWork.Clone(task.Columns);
                    // Someone who dropped columns wants just this list; otherwise new ones may join it.
                    // A list of only dropped columns leaves the rest as it is.
                    columns.KeepNew = columns.Columns.TrueForAll(c => c.Keep) || columns.Columns.TrueForAll(c => !c.Keep);
                    return columns;
                }
                case GuideTaskKind.Clean:
                {
                    var clean = PipelineWork.Clone(task.Clean);
                    if (task.AllColumns)
                        clean.Columns.Clear();
                    return clean;
                }
                case GuideTaskKind.Duplicates:
                {
                    var duplicates = PipelineWork.Clone(task.Duplicates);
                    if (task.AllColumns)
                        duplicates.Keys.Clear();
                    return duplicates;
                }
                case GuideTaskKind.Calculate:
                {
                    var column = new TemplateColumn { Name = task.Calc.Header.Trim(), Kind = TemplateColumnKind.Math };
                    if (task.Calc.Type == GuideCalcType.If)
                    {
                        column.Kind = TemplateColumnKind.Conditional;
                        column.Condition = GuideFormulas.Tests(table, task.Calc.Tests, task.Calc.MatchAll);
                        column.TrueExpression = Branch(table, task.Calc.Then);
                        column.FalseExpression = Branch(table, task.Calc.Else);
                    }
                    else
                        column.Expression = GuideFormulas.Calc(table, task.Calc);
                    return new TemplateDefinition { Columns = new List<TemplateColumn> { column } };
                }
                case GuideTaskKind.Split: return PipelineWork.Clone(task.Split);
                case GuideTaskKind.Summarize: return GuideTotals.Summary(task, table);
                case GuideTaskKind.Group: return GuideTotals.Group(task, table);
                default: return PipelineWork.Clone(task.Combine);
            }
        }

        static string Branch(DataTable table, GuideOperand operand)
        {
            return operand.Kind == GuideOperandKind.Value && string.IsNullOrEmpty(operand.Text) ? "" : GuideFormulas.Operand(table, operand);
        }

        static FilterSortSettings Filter(GuideTask task, DataTable table)
        {
            var filter = new FilterSortSettings { MatchAll = task.MatchAll };
            if (task.Exclude)
            {
                filter.Conditions.Add(new FilterCondition
                {
                    Kind = FilterConditionKind.Formula,
                    Expression = "!(" + GuideFormulas.Tests(table, task.Tests, task.MatchAll) + ")"
                });
                return filter;
            }
            foreach (var test in task.Tests)
                filter.Conditions.Add(Condition(table, test));
            return filter;
        }

        // Plain tests become plain column conditions, which are easier to change in Builder mode.
        static FilterCondition Condition(DataTable table, GuideTest test)
        {
            string op = null;
            bool plain = !test.UseColumn && (test.Values.Count == 0 || (test.Values[0] ?? "").IndexOf('$') < 0);
            switch (test.Op)
            {
                case GuideOp.Is: op = "=="; break;
                case GuideOp.IsNot: op = "!="; break;
                case GuideOp.Contains: op = "contains"; break;
                case GuideOp.StartsWith: op = "startsWith"; break;
                case GuideOp.EndsWith: op = "endsWith"; break;
                case GuideOp.Blank: op = "isEmpty"; plain = true; break;
                case GuideOp.NotBlank: op = "isNotEmpty"; plain = true; break;
            }
            if (op == null || !plain)
                return new FilterCondition { Kind = FilterConditionKind.Formula, Expression = GuideFormulas.Test(table, test) };
            return new FilterCondition
            {
                Column = test.Column,
                Operator = op,
                Value = GuideFormulas.NeedsValue(test.Op) ? test.Values[0] : ""
            };
        }

        // ---------- plain words ----------

        public static string TaskLabel(GuideTaskKind kind)
        {
            switch (kind)
            {
                case GuideTaskKind.Filter: return "Keep or remove rows";
                case GuideTaskKind.Sort: return "Sort rows";
                case GuideTaskKind.Columns: return "Choose, order or rename columns";
                case GuideTaskKind.Clean: return "Clean up text";
                case GuideTaskKind.Duplicates: return "Handle duplicates";
                case GuideTaskKind.Calculate: return "Add a calculated column";
                case GuideTaskKind.Split: return "Split a column";
                case GuideTaskKind.Combine: return "Join columns into one";
                case GuideTaskKind.Lookup: return "Fill columns from another file";
                case GuideTaskKind.AddRows: return "Add rows from another file";
                case GuideTaskKind.Highlight: return "Colour rows or cells";
                case GuideTaskKind.Format: return "Format the sheet";
                case GuideTaskKind.Chart: return "Add a chart";
                case GuideTaskKind.Summarize: return "Totals per group";
                case GuideTaskKind.Group: return "One row for each...";
                default: return "Compare with another file";
            }
        }

        public static string TaskHint(GuideTaskKind kind)
        {
            switch (kind)
            {
                case GuideTaskKind.Filter: return "For example only open orders, or everything due this month.";
                case GuideTaskKind.Sort: return "By one or more columns, up or down.";
                case GuideTaskKind.Columns: return "Drop the ones you do not need, change their order or names.";
                case GuideTaskKind.Clean: return "Extra spaces, capitals, hidden characters, numbers stored as text.";
                case GuideTaskKind.Duplicates: return "Keep one of each, or show only the repeats.";
                case GuideTaskKind.Calculate: return "Math, percentages, dates, text, or if / then / else.";
                case GuideTaskKind.Split: return "For example a full name into first and last name.";
                case GuideTaskKind.Combine: return "For example street, number and city into one address.";
                case GuideTaskKind.Lookup: return "Match the rows, then fill columns here with its values, totals or calculations.";
                case GuideTaskKind.AddRows: return "All of its rows, or only the ones not here yet.";
                case GuideTaskKind.Highlight: return "By conditions, values or repeats, also from another file.";
                case GuideTaskKind.Format: return "Header, borders, stripes, widths, number formats, freeze and filter.";
                case GuideTaskKind.Summarize: return "Sums, counts and averages for each customer, month, ...";
                case GuideTaskKind.Group: return "Put the rows that belong together into one, with a rule for each column.";
                case GuideTaskKind.Chart: return "Columns, bars, a line or a pie, drawn in the Excel file.";
                default: return "What is missing, new or changed. Another sheet works too.";
            }
        }

        public static string OpLabel(GuideOp op, GuideColumnType type)
        {
            bool date = type == GuideColumnType.Date;
            switch (op)
            {
                case GuideOp.Is: return "is";
                case GuideOp.IsNot: return "is not";
                case GuideOp.OneOf: return "is one of";
                case GuideOp.NotOneOf: return "is none of";
                case GuideOp.Contains: return "contains";
                case GuideOp.NotContains: return "does not contain";
                case GuideOp.StartsWith: return "starts with";
                case GuideOp.EndsWith: return "ends with";
                case GuideOp.Blank: return "is empty";
                case GuideOp.NotBlank: return "is not empty";
                case GuideOp.Greater: return date ? "is after" : "is more than";
                case GuideOp.AtLeast: return date ? "is on or after" : "is at least";
                case GuideOp.Less: return date ? "is before" : "is less than";
                case GuideOp.AtMost: return date ? "is on or before" : "is at most";
                case GuideOp.Between: return "is between";
                case GuideOp.Today: return "is today";
                case GuideOp.BeforeToday: return "is before today";
                case GuideOp.AfterToday: return "is after today";
                case GuideOp.ThisWeek: return "is this week";
                case GuideOp.ThisMonth: return "is this month";
                case GuideOp.LastMonth: return "is last month";
                case GuideOp.ThisYear: return "is this year";
                case GuideOp.LastDays: return "is in the last ... days";
                case GuideOp.NextDays: return "is in the next ... days";
                case GuideOp.LastWeek: return "is last week";
                case GuideOp.NextWeek: return "is next week";
                case GuideOp.NextMonth: return "is next month";
                case GuideOp.LastYear: return "is last year";
                case GuideOp.OlderDays: return "is more than ... days ago";
                case GuideOp.NotNumber: return "is not a number";
                default: return "is not a date";
            }
        }

        // The tests worth offering for a column, most useful first.
        public static GuideOp[] Ops(GuideColumnType type)
        {
            if (type == GuideColumnType.Date)
                return new[] { GuideOp.BeforeToday, GuideOp.Today, GuideOp.AfterToday, GuideOp.ThisWeek, GuideOp.LastWeek, GuideOp.NextWeek,
                    GuideOp.ThisMonth, GuideOp.LastMonth, GuideOp.NextMonth, GuideOp.ThisYear, GuideOp.LastYear,
                    GuideOp.LastDays, GuideOp.NextDays, GuideOp.OlderDays, GuideOp.Less, GuideOp.AtMost, GuideOp.Greater, GuideOp.AtLeast,
                    GuideOp.Between, GuideOp.Is, GuideOp.IsNot, GuideOp.Blank, GuideOp.NotBlank, GuideOp.NotDate };
            if (type == GuideColumnType.Number)
                return new[] { GuideOp.Greater, GuideOp.AtLeast, GuideOp.Less, GuideOp.AtMost, GuideOp.Between, GuideOp.Is, GuideOp.IsNot,
                    GuideOp.OneOf, GuideOp.NotOneOf, GuideOp.Blank, GuideOp.NotBlank, GuideOp.NotNumber, GuideOp.Contains, GuideOp.StartsWith, GuideOp.EndsWith };
            return new[] { GuideOp.OneOf, GuideOp.NotOneOf, GuideOp.Is, GuideOp.IsNot, GuideOp.Contains, GuideOp.NotContains,
                GuideOp.StartsWith, GuideOp.EndsWith, GuideOp.Blank, GuideOp.NotBlank, GuideOp.Greater, GuideOp.Less, GuideOp.NotNumber, GuideOp.NotDate };
        }

        // One sentence for the list on the left and the review.
        public static string Describe(GuideTask task)
        {
            if (task.Advanced != null)
                return TaskLabel(task.Kind) + " (set in the full editor)";
            if (GuideFiles.NeedsOther(task.Kind))
                return GuideFiles.Describe(task);
            if (GuideStyles.IsStyle(task.Kind))
                return GuideStyles.Describe(task);
            switch (task.Kind)
            {
                case GuideTaskKind.Filter:
                    return (task.Exclude ? "Remove" : "Keep") + " rows where " + DescribeTests(task.Tests, task.MatchAll);
                case GuideTaskKind.Sort:
                    return "Sort by " + Join(task.Sorts.ConvertAll(s => s.Column + (s.Descending ? " (descending)" : "")), " then ");
                case GuideTaskKind.Columns:
                {
                    int kept = task.Columns.Columns.FindAll(c => c.Keep).Count;
                    int renamed = task.Columns.Columns.FindAll(c => c.Keep && !string.IsNullOrWhiteSpace(c.Header)).Count;
                    int dropped = task.Columns.Columns.Count - kept;
                    if (kept == 0)
                        return "Remove " + Join(task.Columns.Columns.ConvertAll(c => c.Source), ", ");
                    return "Keep " + Count(kept, "column") + (dropped > 0 ? ", drop " + dropped.ToString(CultureInfo.InvariantCulture) : "") +
                        (renamed > 0 ? ", rename " + renamed.ToString(CultureInfo.InvariantCulture) : "");
                }
                case GuideTaskKind.Clean:
                    return "Clean text in " + (task.AllColumns ? "every column" : Join(task.Clean.Columns, ", "));
                case GuideTaskKind.Duplicates:
                {
                    string by = task.AllColumns ? "whole rows" : "the same " + Join(task.Duplicates.Keys, " + ");
                    switch (task.Duplicates.Keep)
                    {
                        case DuplicateKeep.First: return "Remove duplicates (" + by + "), keep the first";
                        case DuplicateKeep.Last: return "Remove duplicates (" + by + "), keep the last";
                        case DuplicateKeep.UniqueOnly: return "Keep only rows that appear once (" + by + ")";
                        default: return "Show only the duplicates (" + by + ")";
                    }
                }
                case GuideTaskKind.Calculate:
                    return "Add \"" + task.Calc.Header + "\": " + DescribeCalc(task.Calc);
                case GuideTaskKind.Split:
                    return "Split " + task.Split.Column + (task.Split.Mode == SplitMode.FixedWidths ? " by length " + task.Split.Widths
                        : " at each " + SeparatorName(task.Split.Delimiter));
                case GuideTaskKind.Summarize: return GuideTotals.DescribeSummary(task);
                case GuideTaskKind.Group: return GuideTotals.DescribeGroup(task);
                default:
                    return "Join " + Join(task.Combine.Columns, " + ") + " into \"" + task.Combine.Header + "\"";
            }
        }

        public static string DescribeTests(List<GuideTest> tests, bool matchAll)
        {
            return Join(tests.ConvertAll(DescribeTest), matchAll ? " and " : " or ");
        }

        static string DescribeTest(GuideTest test)
        {
            var type = test.Values.Count > 0 && !test.UseColumn && ExpressionEngine.IsDateLike(test.Values[0]) ? GuideColumnType.Date : GuideColumnType.Text;
            string label = OpLabel(test.Op, type);
            if (test.UseColumn && GuideFormulas.TakesColumn(test.Op))
                return test.Column + " " + label + " " + test.OtherColumn;
            if (!GuideFormulas.NeedsValue(test.Op))
                return test.Column + " " + label;
            var values = test.Values.FindAll(v => !string.IsNullOrWhiteSpace(v));
            if (label.Contains("..."))
                return test.Column + " " + label.Replace("...", values.Count > 0 ? values[0] : "?");
            if (test.Op == GuideOp.Between)
                return test.Column + " " + label + " " + Join(values, " and ");
            string shown = values.Count > 4 ? Join(values.GetRange(0, 3), ", ") + " or " + (values.Count - 3).ToString(CultureInfo.InvariantCulture) + " more"
                : Join(values, ", ");
            return test.Column + " " + label + " " + shown;
        }

        public static string DescribeCalc(GuideCalc calc)
        {
            string a = DescribeOperand(calc.Left);
            string b = DescribeOperand(calc.Right);
            switch (calc.Type)
            {
                case GuideCalcType.Math:
                    switch (calc.Math)
                    {
                        case GuideMath.Add: return a + " + " + b;
                        case GuideMath.Subtract: return a + " - " + b;
                        case GuideMath.Multiply: return a + " x " + b;
                        case GuideMath.Divide: return a + " / " + b;
                        case GuideMath.PercentOf: return b + "% of " + a;
                        case GuideMath.AddPercent: return a + " plus " + b + "%";
                        case GuideMath.TakePercent: return a + " minus " + b + "%";
                        default: return a + " as a percentage of " + b;
                    }
                case GuideCalcType.JoinText: return Join(calc.Parts.ConvertAll(DescribeOperand), " & ");
                case GuideCalcType.TextPart: return TextLabel(calc.Text) + " of " + a;
                case GuideCalcType.Date:
                    return calc.Date == GuideDate.DaysBetween ? "days from " + a + " to " + b : DateLabel(calc.Date) + ": " + a;
                case GuideCalcType.If:
                    return "if " + DescribeTests(calc.Tests, calc.MatchAll) + " then " + DescribeOperand(calc.Then) + ", else " + DescribeOperand(calc.Else);
                case GuideCalcType.Same: return a;
                default: return calc.Formula;
            }
        }

        static string DescribeOperand(GuideOperand operand)
        {
            if (operand.Kind == GuideOperandKind.Today)
                return "today";
            if (operand.Kind == GuideOperandKind.Column)
                return string.IsNullOrEmpty(operand.Text) ? "?" : operand.Text;
            double number;
            return string.IsNullOrEmpty(operand.Text) ? "nothing" : GuideFormulas.IsNumber(operand.Text, out number) ? operand.Text : "\"" + operand.Text + "\"";
        }

        public static string MathLabel(GuideMath math)
        {
            switch (math)
            {
                case GuideMath.Add: return "plus (+)";
                case GuideMath.Subtract: return "minus (-)";
                case GuideMath.Multiply: return "times (x)";
                case GuideMath.Divide: return "divided by (/)";
                case GuideMath.PercentOf: return "take this % of it";
                case GuideMath.AddPercent: return "increase by this %";
                case GuideMath.TakePercent: return "decrease by this %";
                default: return "as a % of";
            }
        }

        public static string TextLabel(GuideText text)
        {
            switch (text)
            {
                case GuideText.First: return "First characters";
                case GuideText.Last: return "Last characters";
                case GuideText.Middle: return "Characters from the middle";
                case GuideText.FirstWord: return "First word";
                case GuideText.LastWord: return "Last word";
                case GuideText.Replace: return "Replace some text";
                case GuideText.Upper: return "UPPER CASE";
                case GuideText.Lower: return "lower case";
                case GuideText.Proper: return "Capitalise Each Word";
                case GuideText.Length: return "Number of characters";
                case GuideText.NoDigits: return "Without digits";
                default: return "Without symbols";
            }
        }

        public static string DateLabel(GuideDate date)
        {
            switch (date)
            {
                case GuideDate.DaysBetween: return "Days between two dates";
                case GuideDate.AddDays: return "Add days";
                case GuideDate.AddWeeks: return "Add weeks";
                case GuideDate.AddMonths: return "Add months";
                case GuideDate.AddYears: return "Add years";
                case GuideDate.Year: return "Year";
                case GuideDate.YearMonth: return "Year and month (2026-01)";
                case GuideDate.MonthName: return "Month name";
                case GuideDate.WeekdayName: return "Day of the week";
                case GuideDate.StartOfWeek: return "Monday of that week";
                case GuideDate.StartOfMonth: return "First day of the month";
                default: return "Last day of the month";
            }
        }

        public static string SeparatorName(string separator)
        {
            switch (separator)
            {
                case " ": return "space";
                case ",": return "comma";
                case ", ": return "comma and space";
                case ";": return "semicolon";
                case "-": return "dash";
                case "/": return "slash";
                case "_": return "underscore";
                case "\\t": return "tab";
                case "\\n": return "new line";
                case "": return "nothing";
                default: return "\"" + separator + "\"";
            }
        }

        static string Join(List<string> parts, string separator)
        {
            return string.Join(separator, parts.ToArray());
        }

        static string Count(int n, string noun)
        {
            return n.ToString(CultureInfo.InvariantCulture) + " " + noun + (n == 1 ? "" : "s");
        }
    }

    // The answers so far, with the result after every one of them. Earlier results are kept, so an answer
    // only runs again when something before it changed. Nothing here writes to disk.
    public sealed class GuideSession
    {
        public GuideSource Source { get; set; }
        public List<GuideTask> Tasks { get; private set; }
        public SaveStepSettings Save { get; set; }
        public bool AskFileInRunMode { get; set; }
        public bool AskSaveInRunMode { get; set; }

        readonly Dictionary<string, DataTable> _cache = new Dictionary<string, DataTable>();
        // By position: 0 = the loaded files, i + 1 = after task i. A null table did not work out; see _problems.
        readonly List<DataTable> _tables = new List<DataTable>();
        readonly List<string> _problems = new List<string>();
        readonly List<List<GuideStep>> _plans = new List<List<GuideStep>>();
        // Other files of Lookup and Compare, so trying an answer does not read them again.
        readonly Dictionary<string, DataTable> _others = new Dictionary<string, DataTable>(StringComparer.OrdinalIgnoreCase);
        static readonly ConditionalWeakTable<DataTable, DataTable> Views = new ConditionalWeakTable<DataTable, DataTable>();

        public GuideSession()
        {
            Source = new GuideSource();
            Tasks = new List<GuideTask>();
            Save = new SaveStepSettings();
            AskFileInRunMode = true;
            AskSaveInRunMode = true;
        }

        // Works everything out again from this position on: 0 = the files changed, i + 1 = task i changed.
        public void Refresh(int from)
        {
            from = Math.Max(0, Math.Min(from, _tables.Count));
            _tables.RemoveRange(from, _tables.Count - from);
            _problems.RemoveRange(from, _problems.Count - from);
            _plans.RemoveRange(from, _plans.Count - from);
            for (var i = from; i <= Tasks.Count; i++)
            {
                DataTable table = null;
                string problem = null;
                List<GuideStep> plan = null;
                try
                {
                    if (i == 0)
                        plan = Source.Plan();
                    else if (_tables[i - 1] == null)
                        problem = "Waiting for the step before it.";
                    else
                        plan = PlanTask(Tasks[i - 1], _tables[i - 1], out problem);
                    if (plan != null)
                        table = RunPlan(i, plan, _cache, out problem);
                }
                catch (Exception ex)
                {
                    problem = ex.Message;
                }
                _tables.Add(table);
                _problems.Add(problem);
                _plans.Add(plan);
            }
        }

        // Null, with the problem, when the answers are not complete or do not fit one of the files.
        List<GuideStep> PlanTask(GuideTask task, DataTable input, out string problem)
        {
            var other = GuideFiles.UsesOther(task) ? Other(task.Other) : null;
            var items = PipelineWork.ResultItems(input);
            foreach (var item in items)
            {
                problem = GuideWork.Check(task, item.Table, other, Source.PerFile);
                if (problem == null)
                    continue;
                // Only name the file when it is the odd one out.
                if (items.Count > 1 && GuideWork.Check(task, View(input), other, Source.PerFile) == null)
                    problem = item.Name + ": " + problem;
                return null;
            }
            problem = null;
            return GuideWork.Plan(task, items[0].Table, other, Source.PerFile);
        }

        // The table of another file, or null when none is chosen. Read again once the file changes.
        public DataTable Other(LoadStepSettings file)
        {
            if (file == null || string.IsNullOrWhiteSpace(file.Path))
                return null;
            string key = file.Path + "|" + file.Sheet + "|" + file.HeaderRow.ToString(CultureInfo.InvariantCulture) + "|" +
                File.GetLastWriteTimeUtc(file.Path).Ticks.ToString(CultureInfo.InvariantCulture);
            DataTable table;
            if (!_others.TryGetValue(key, out table))
            {
                table = ExcelFile.Load(file.Path, string.IsNullOrEmpty(file.Sheet) ? null : file.Sheet, 0, file.HeaderRow, file.NameBlankHeaders).Table;
                _others.Add(key, table);
            }
            return table;
        }

        // 0 = the loaded files, i + 1 = after task i; null when it does not work yet. With one result per file
        // this stands for all of them: read it through View or PipelineWork.ResultItems.
        public DataTable Table(int position)
        {
            return position >= 0 && position < _tables.Count ? _tables[position] : null;
        }

        // One table to show and to pick columns and values from: with several results, all their rows and columns.
        public static DataTable View(DataTable table)
        {
            if (table == null)
                return null;
            var items = PipelineWork.ResultItems(table);
            if (items.Count == 1)
                return items[0].Table;
            return Views.GetValue(table, t => Stack(items, ""));
        }

        // The same, with a first column that names each row's file.
        public static DataTable Preview(DataTable table)
        {
            if (table == null)
                return null;
            var items = PipelineWork.ResultItems(table);
            // Stacking would drop the colours, so a styled batch shows its first file.
            return items.Count == 1 || ExcelFile.GetStyle(items[0].Table) != null ? items[0].Table : Stack(items, "File");
        }

        static DataTable Stack(IList<PipelineItem> items, string source)
        {
            var tables = new List<DataTable>();
            var names = new List<string>();
            foreach (var item in items)
            {
                tables.Add(item.Table);
                names.Add(item.Name);
            }
            return AppendWork.Run(tables, names, new AppendSettings { SourceHeader = source });
        }

        // Why that position has no result, or null.
        public string Problem(int position)
        {
            return position >= 0 && position < _problems.Count ? _problems[position] : null;
        }

        public DataTable Result
        {
            get { return Table(Tasks.Count); }
        }

        public string FirstProblem()
        {
            foreach (var problem in _problems)
                if (problem != null)
                    return problem;
            return _tables.Count == 0 ? Source.Check() ?? "Choose your Excel file first." : null;
        }

        // What a task would give at this place, without adding it.
        public DataTable Try(int index, GuideTask task, out string problem)
        {
            var input = Table(index);
            if (input == null)
            {
                problem = Problem(index) ?? "Choose your Excel file first.";
                return null;
            }
            try
            {
                var plan = PlanTask(task, input, out problem);
                return plan == null ? null : RunPlan(index + 1, plan, new Dictionary<string, DataTable>(_cache), out problem);
            }
            catch (Exception ex)
            {
                problem = ex.Message;
                return null;
            }
        }

        // The steps up to this one-step task as a pipeline, for the full step editor. Incomplete answers give an empty step.
        public PipelineDefinition Draft(int index, GuideTask task, out PipelineNode node)
        {
            object settings = null;
            var input = Table(index);
            string problem = null;
            if (input != null)
            {
                var plan = PlanTask(task, input, out problem);
                if (plan != null)
                    settings = plan[0].Settings;
            }
            var step = new GuideStep(GuideWork.StepKind(task.Kind), settings, PipelineWork.PortIn, GuideStep.Before);
            List<PipelineNode> nodes;
            var def = Chain(index + 1, new List<GuideStep> { step }, out nodes);
            node = nodes[0];
            return def;
        }

        DataTable RunPlan(int position, List<GuideStep> plan, Dictionary<string, DataTable> cache, out string problem)
        {
            List<PipelineNode> nodes;
            var def = Chain(position, plan, out nodes);
            for (var i = 0; i < nodes.Count; i++)
            {
                cache.Remove(nodes[i].Id);
                if (plan[i].IsOther)
                    cache[nodes[i].Id] = Other((LoadStepSettings)plan[i].Settings);
            }
            var last = nodes[nodes.Count - 1];
            var result = PipelineWork.Run(def, cache, last.Id, false);
            problem = result.Error;
            return problem == null ? cache[last.Id] : null;
        }

        // The finished answers before this position, then this plan. nodes: one per step of the plan. Ids count
        // up, so a step keeps its id, and its result in the cache, while nothing before it changes.
        PipelineDefinition Chain(int position, List<GuideStep> plan, out List<PipelineNode> nodes)
        {
            var def = new PipelineDefinition();
            PipelineNode before = null;
            for (var i = 0; i < position; i++)
            {
                var done = Add(def, _plans[i], before);
                before = done[done.Count - 1];
            }
            nodes = Add(def, plan, before);
            return def;
        }

        static List<PipelineNode> Add(PipelineDefinition def, List<GuideStep> plan, PipelineNode before)
        {
            var nodes = new List<PipelineNode>();
            foreach (var step in plan)
            {
                // Other files sit below the line of steps.
                var node = PipelineWork.AddNode(def, step.Kind, 30 + def.Nodes.Count * 200, step.IsOther ? 260 : 60);
                node.Settings = PipelineWork.Clone(step.Settings);
                node.ShowInRunMode = step.ShowInRunMode;
                foreach (var input in step.Inputs)
                    def.Links.Add(new PipelineLink { From = (input.Value == GuideStep.Before ? before : nodes[input.Value]).Id, To = node.Id, Port = input.Key });
                nodes.Add(node);
            }
            return nodes;
        }

        public bool HasStyles
        {
            get { return Tasks.Exists(t => GuideStyles.IsStyle(t.Kind)); }
        }

        // Where a new step goes: style steps stay last, because every other step drops what they did.
        public int PlaceFor(GuideTaskKind kind)
        {
            int first = Tasks.FindIndex(t => GuideStyles.IsStyle(t.Kind));
            return GuideStyles.IsStyle(kind) || first < 0 ? Tasks.Count : first;
        }

        public bool CanMove(int index, int by)
        {
            int to = index + by;
            return to >= 0 && to < Tasks.Count && GuideStyles.IsStyle(Tasks[index].Kind) == GuideStyles.IsStyle(Tasks[to].Kind);
        }

        // Only rows that still stand for a sheet row can be written back to it.
        public bool CanUpdate
        {
            get
            {
                if (Result == null)
                    return false;
                foreach (var item in PipelineWork.ResultItems(Result))
                    if (SheetOrigin.HasRows(item.Table))
                        return true;
                return false;
            }
        }

        // Why the save answer is not complete, or null.
        public string CheckSave()
        {
            if (Save.Mode == SaveStepMode.UpdateSheet)
                return HasStyles ? "Colours, formats and charts are only written to a new file or a new sheet. Save there, or remove those steps."
                    : CanUpdate ? null : "This result can no longer be written back to the original sheet. Save it to a new file or sheet.";
            if (Save.Mode == SaveStepMode.NewSheet && Source.PerFile)
                return "With one result per file, save to new files or back into the originals.";
            var error = PipelineWork.CheckSave(Save);
            if (error != null)
                return error;
            try
            {
                if (Save.Mode == SaveStepMode.NewFile || Source.Kind == GuideSourceKind.Folder)
                    error = Source.CheckOutput(Save.Path);
                if (error == null && Save.Mode == SaveStepMode.NewFile)
                    foreach (var task in Tasks)
                        if (GuideFiles.UsesOther(task) && task.Other != null && !string.IsNullOrWhiteSpace(task.Other.Path) &&
                            string.Equals(Path.GetFullPath(task.Other.Path), Path.GetFullPath(Save.Path), StringComparison.OrdinalIgnoreCase))
                            error = "That is a file you are reading. Choose another name, so your original stays as it is.";
                return error;
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
        }

        // The finished pipeline. Throws when an answer is missing.
        public PipelineDefinition Build()
        {
            var problem = FirstProblem() ?? CheckSave();
            if (problem != null)
                throw new InvalidOperationException(problem);
            var save = new GuideStep(PipelineStepKind.Save, Save, PipelineWork.PortIn, GuideStep.Before)
            {
                ShowInRunMode = AskSaveInRunMode && Save.Mode != SaveStepMode.UpdateSheet
            };
            List<PipelineNode> nodes;
            var def = Chain(Tasks.Count + 1, new List<GuideStep> { save }, out nodes);
            def.Nodes[0].ShowInRunMode = AskFileInRunMode;
            // These choices may have changed since the step was worked out.
            int at = _plans[0].Count;
            for (var i = 0; i < Tasks.Count; i++)
                foreach (var step in _plans[i + 1])
                {
                    bool several = _plans[i + 1].Count > 1;
                    def.Nodes[at++].ShowInRunMode = several ? step.IsOther && Tasks[i].AskOtherInRunMode : Tasks[i].ShowInRunMode;
                }
            return def;
        }
    }
}
