using System;
using System.Collections.Generic;
using System.Data;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.GroupRows;
using OfficeWorkAssistant.Features.Summarize;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // Answers about totals per group and one row per key -> step settings. Pure logic, no WPF.
    public static class GuideTotals
    {
        // ---------- totals per group ----------

        public static string CheckSummary(GuideTask task, DataTable table)
        {
            var summary = task.Summary;
            if (summary.Mode == SummarizeMode.ColumnProfile)
                return null;
            if (task.Period != GuidePeriod.None && summary.GroupBy.Length == 0)
                return "Choose the column with the dates.";
            if (summary.Values.Count == 0)
                return "Add something to work out.";
            foreach (var value in summary.Values)
            {
                if (value.Function == SummaryFunction.CountRows)
                    continue;
                if (string.IsNullOrWhiteSpace(value.Column))
                    return "Choose the column to work out.";
                if (GuideWork.MissingColumn(table, value.Column) != null)
                    return GuideWork.MissingColumn(table, value.Column);
            }
            foreach (var name in new[] { summary.GroupBy, summary.SplitBy })
                if (!string.IsNullOrWhiteSpace(name) && GuideWork.MissingColumn(table, name) != null)
                    return GuideWork.MissingColumn(table, name);
            return null;
        }

        public static SummarizeSettings Summary(GuideTask task, DataTable table)
        {
            var summary = PipelineWork.Clone(task.Summary);
            if (task.Period == GuidePeriod.None || summary.Mode == SummarizeMode.ColumnProfile)
                return summary;
            summary.UseGroupFormula = true;
            summary.GroupFormula = PeriodFormula(GuideFormulas.Ref(table, summary.GroupBy), task.Period);
            summary.GroupHeader = PeriodLabel(task.Period);
            summary.GroupBy = "";
            return summary;
        }

        // Text that sorts in the order of time; a cell without a date gives a blank.
        public static string PeriodFormula(string x, GuidePeriod period)
        {
            string part;
            switch (period)
            {
                case GuidePeriod.Week: part = "STARTOFWEEK(" + x + ")"; break;
                case GuidePeriod.Month: part = "FORMAT(" + x + ", \"yyyy-MM\")"; break;
                // January to March give 0.67 to 1.33, and so on.
                case GuidePeriod.Quarter: part = "YEAR(" + x + ") & \"-Q\" & ROUND((MONTH(" + x + ") + 1) / 3)"; break;
                case GuidePeriod.Year: part = "FORMAT(" + x + ", \"yyyy\")"; break;
                // 1 is Monday.
                default: part = "WEEKDAY(" + x + ") & \" \" & FORMAT(" + x + ", \"dddd\")"; break;
            }
            return "IF(" + GuideFormulas.IsDateCell(x) + ", " + part + ", \"\")";
        }

        public static string PeriodLabel(GuidePeriod period)
        {
            switch (period)
            {
                case GuidePeriod.None: return "Value";
                case GuidePeriod.Week: return "Week from";
                default: return period.ToString();
            }
        }

        public static string FunctionLabel(SummaryFunction function)
        {
            switch (function)
            {
                case SummaryFunction.Sum: return "the total of";
                case SummaryFunction.Count: return "how many cells are filled in";
                case SummaryFunction.CountRows: return "how many rows";
                case SummaryFunction.CountDistinct: return "how many different";
                case SummaryFunction.Average: return "the average of";
                case SummaryFunction.Min: return "the smallest";
                default: return "the largest";
            }
        }

        public static string DescribeSummary(GuideTask task)
        {
            var summary = task.Summary;
            if (summary.Mode == SummarizeMode.ColumnProfile)
                return "Show what is in every column";
            var parts = summary.Values.ConvertAll(v => FunctionLabel(v.Function) + (v.Function == SummaryFunction.CountRows ? "" : " " + v.Column));
            string by = summary.GroupBy.Length == 0 ? " for everything" : " for each " + (task.Period == GuidePeriod.None ? summary.GroupBy
                : (task.Period == GuidePeriod.Week ? "week" : PeriodLabel(task.Period).ToLowerInvariant()) + " of " + summary.GroupBy);
            string text = string.Join(", ", parts.ToArray()) + by;
            return (text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text.Substring(1)) +
                (summary.SplitBy.Length > 0 ? ", a column for each " + summary.SplitBy : "") + (summary.Top > 0 ? ", only the first " + summary.Top : "");
        }

        // ---------- one row per key ----------

        public static string CheckGroup(GuideTask task, DataTable table)
        {
            if (task.Group.Keys.Count == 0)
                return "Tick the columns that say which rows belong together.";
            foreach (var column in task.Group.Columns)
                if (column.Rule == GroupRule.Formula || column.Rule == GroupRule.FromLargest || column.Rule == GroupRule.FromSmallest)
                    return "Use the full editor for formulas.";
            return GuideWork.Missing(table, task.Group.Keys) ?? (task.PickBy.Length == 0 ? null : GuideWork.MissingColumn(table, task.PickBy));
        }

        public static GroupRowsSettings Group(GuideTask task, DataTable table)
        {
            var group = PipelineWork.Clone(task.Group);
            if (task.PickBy.Length == 0)
                return group;
            // Every column from the same row: the one with the largest or smallest value.
            string by = GuideFormulas.Ref(table, task.PickBy);
            group.Columns.Clear();
            for (var i = 0; i < table.Columns.Count; i++)
            {
                int at = i;
                if (!group.Keys.Exists(k => GuideWork.IndexOf(table, k) == at))
                    group.Columns.Add(new GroupColumn
                    {
                        Column = ExcelColumns.StableName(table, i),
                        Rule = task.PickSmallest ? GroupRule.FromSmallest : GroupRule.FromLargest,
                        Formula = by
                    });
            }
            return group;
        }

        public static string RuleLabel(GroupRule rule)
        {
            switch (rule)
            {
                case GroupRule.FirstNonBlank: return "the first value";
                case GroupRule.LastNonBlank: return "the last value";
                case GroupRule.Sum: return "the total";
                case GroupRule.Average: return "the average";
                case GroupRule.Min: return "the smallest";
                case GroupRule.Max: return "the largest";
                case GroupRule.Join: return "a list of all values";
                case GroupRule.JoinDistinct: return "a list without repeats";
                case GroupRule.Count: return "how many are filled in";
                case GroupRule.CountDistinct: return "how many different";
                case GroupRule.Drop: return "leave it out";
                default: return GroupRowsWork.RuleLabel(rule);
            }
        }

        // The columns with this rule become exactly these; other rules stay.
        public static void SetRule(GuideTask task, GroupRule rule, List<string> names)
        {
            task.Group.Columns.RemoveAll(c => c.Rule == rule || names.Contains(c.Column));
            foreach (var name in names)
                task.Group.Columns.Add(new GroupColumn { Column = name, Rule = rule });
        }

        public static string DescribeGroup(GuideTask task)
        {
            string text = "One row for each " + string.Join(" + ", task.Group.Keys.ToArray());
            if (task.PickBy.Length > 0)
                return text + ": the one with the " + (task.PickSmallest ? "smallest" : "largest") + " " + task.PickBy;
            foreach (var column in task.Group.Columns)
                text += ", " + RuleLabel(column.Rule) + " of " + column.Column;
            return text;
        }
    }
}
