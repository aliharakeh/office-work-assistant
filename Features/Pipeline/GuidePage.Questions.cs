using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.ArrangeColumns;
using OfficeWorkAssistant.Features.CleanText;
using OfficeWorkAssistant.Features.FilterSort;
using OfficeWorkAssistant.Features.GroupRows;
using OfficeWorkAssistant.Features.RemoveDuplicates;
using OfficeWorkAssistant.Features.SplitCombine;
using OfficeWorkAssistant.Features.Summarize;
using SortKey = OfficeWorkAssistant.Features.FilterSort.SortKey;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The question for each kind of task. Every control writes its answer straight into _draft, then calls
    // Changed (new preview) or ChangedShape (the questions themselves change).
    public partial class GuidePage
    {
        // More different values than this are offered as a list to type into, not as ticks.
        const int MaxTicks = 200;

        static string TaskQuestion(GuideTaskKind kind)
        {
            switch (kind)
            {
                case GuideTaskKind.Filter: return "Which rows do you want?";
                case GuideTaskKind.Sort: return "How should the rows be sorted?";
                case GuideTaskKind.Columns: return "Which columns do you want, and in what order?";
                case GuideTaskKind.Clean: return "What should be cleaned up?";
                case GuideTaskKind.Duplicates: return "What should happen with duplicates?";
                case GuideTaskKind.Calculate: return "What should the new column show?";
                case GuideTaskKind.Split: return "Which column do you want to split?";
                case GuideTaskKind.Combine: return "Which columns do you want to join?";
                case GuideTaskKind.Lookup: return "Which columns do you want to fill from the other file?";
                case GuideTaskKind.AddRows: return "Which rows do you want to add?";
                case GuideTaskKind.Highlight: return "What should be coloured, and when?";
                case GuideTaskKind.Format: return "How should the sheet look?";
                case GuideTaskKind.Chart: return "Which chart do you want?";
                case GuideTaskKind.Summarize: return "What do you want to add up or count?";
                case GuideTaskKind.Group: return "Which rows become one?";
                default: return "What do you want to compare?";
            }
        }

        void RenderTask(DataTable input)
        {
            if (_draft.Advanced != null)
            {
                Question.Children.Add(Text("This step was set up in the full editor.", HintBrush));
                var row = Row(null);
                row.Children.Add(SmallButton("Open the full editor...", OpenFullEditor));
                row.Children.Add(SmallButton("Answer the questions instead", () => { _draft.Advanced = null; ChangedShape(); }));
                Question.Children.Add(row);
                return;
            }
            var recipe = GuideCatalog.Find(_draft.Recipe);
            if (recipe != null)
            {
                RenderRecipe(recipe, input);
                return;
            }
            switch (_draft.Kind)
            {
                case GuideTaskKind.Filter: RenderFilter(input); break;
                case GuideTaskKind.Sort: RenderSort(input); break;
                case GuideTaskKind.Columns: RenderColumns(input); break;
                case GuideTaskKind.Clean: RenderClean(input); break;
                case GuideTaskKind.Duplicates: RenderDuplicates(input); break;
                case GuideTaskKind.Calculate: RenderCalc(input); break;
                case GuideTaskKind.Split: RenderSplit(input); break;
                case GuideTaskKind.Combine: RenderCombine(input); break;
                case GuideTaskKind.Lookup: RenderLookup(input); break;
                case GuideTaskKind.AddRows: RenderAddRows(input); break;
                case GuideTaskKind.Highlight: RenderHighlight(input); break;
                case GuideTaskKind.Format: RenderFormat(input); break;
                case GuideTaskKind.Chart: RenderChart(input); break;
                case GuideTaskKind.Summarize: RenderSummary(input); break;
                case GuideTaskKind.Group: RenderGroup(input); break;
                default: RenderCompare(input); break;
            }
        }

        // ---------- one question per task ----------

        void RenderFilter(DataTable input)
        {
            Question.Children.Add(Cards(new[] { false, true }, x => x ? "Remove the rows that match" : "Keep the rows that match",
                _draft.Exclude, x => { _draft.Exclude = x; Changed(); }));
            RenderTests(input, _draft.Tests, _draft.MatchAll, all => _draft.MatchAll = all);
        }

        void RenderTests(DataTable input, List<GuideTest> tests, bool matchAll, Action<bool> setMatchAll)
        {
            if (tests.Count == 0)
                tests.Add(new GuideTest());
            for (var i = 0; i < tests.Count; i++)
            {
                var test = tests[i];
                Question.Children.Add(TestRow(input, tests, test));
            }
            var row = Row(null);
            row.Children.Add(SmallButton("+ Another condition", () => { tests.Add(new GuideTest()); ChangedShape(); }));
            Question.Children.Add(row);
            if (tests.Count > 1)
            {
                Ask("When does a row match?");
                Question.Children.Add(Cards(new[] { true, false }, x => x ? "All conditions are true" : "Any one of them is true",
                    matchAll, x => { setMatchAll(x); Changed(); }));
            }
        }

        FrameworkElement TestRow(DataTable input, List<GuideTest> tests, GuideTest test)
        {
            int index = GuideWork.IndexOf(input, test.Column);
            var type = index < 0 ? GuideColumnType.Text : GuideWork.ColumnType(input, index);
            var panel = new StackPanel();
            var row = Row(null);
            row.Children.Add(ColumnBox(input, test.Column, name =>
            {
                var picked = GuideWork.ColumnType(input, GuideWork.IndexOf(input, name));
                // The old test and values rarely suit another column.
                test.Column = name;
                test.Op = GuideWork.Ops(picked)[0];
                test.Values.Clear();
                test.UseColumn = false;
                ChangedShape();
            }));
            if (index >= 0)
            {
                var ops = new List<GuideOp>(GuideWork.Ops(type));
                if (!ops.Contains(test.Op))
                    ops.Add(test.Op);
                row.Children.Add(Pick(ops, op => GuideWork.OpLabel(op, type), test.Op, 170, op =>
                {
                    test.Op = op;
                    ChangedShape();
                }));
                if (test.UseColumn && GuideFormulas.TakesColumn(test.Op))
                    row.Children.Add(ColumnBox(input, test.OtherColumn, name => { test.OtherColumn = name; Changed(); }));
                else if (GuideFormulas.NeedsValue(test.Op) && test.Op != GuideOp.OneOf && test.Op != GuideOp.NotOneOf)
                {
                    row.Children.Add(ValueBox(input, index, type, test, 0));
                    if (test.Op == GuideOp.Between)
                    {
                        row.Children.Add(Label("and"));
                        row.Children.Add(ValueBox(input, index, type, test, 1));
                    }
                }
            }
            if (tests.Count > 1)
                row.Children.Add(SmallButton("Remove", () => { tests.Remove(test); ChangedShape(); }));
            panel.Children.Add(row);
            if (index >= 0 && GuideFormulas.TakesColumn(test.Op))
                panel.Children.Add(Tick("Compare with another column", test.UseColumn, on => { test.UseColumn = on; ChangedShape(); }));
            if (index >= 0 && (test.Op == GuideOp.OneOf || test.Op == GuideOp.NotOneOf))
                panel.Children.Add(ValueTicks(input, index, test));
            return new Border
            {
                Child = panel,
                BorderBrush = CardBorder,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(8, 8, 8, 2),
                Margin = new Thickness(0, 0, 0, 8)
            };
        }

        // A date picker for dates, otherwise the column's own values to pick from, or typed.
        FrameworkElement ValueBox(DataTable input, int index, GuideColumnType type, GuideTest test, int at)
        {
            while (test.Values.Count <= at)
                test.Values.Add("");
            string value = test.Values[at];
            Action<string> set = text => { test.Values[at] = text; Changed(); };
            if (GuideFormulas.CountsDays(test.Op))
            {
                int days;
                if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out days))
                {
                    days = 7;
                    test.Values[at] = "7";
                }
                return NumberBox(days, 0, 100000, n => set(n.ToString(CultureInfo.InvariantCulture)));
            }
            if (type == GuideColumnType.Date)
            {
                DateTime date;
                var picker = new DatePicker { Width = 140, Margin = new Thickness(0, 0, 8, 6) };
                if (ExpressionEngine.TryToDate(value, out date))
                    picker.SelectedDate = date;
                picker.SelectedDateChanged += (s, e) =>
                    set(picker.SelectedDate == null ? "" : picker.SelectedDate.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));
                return picker;
            }
            var values = ExcelFile.UniqueValues(input, index);
            if (values.Length > 500)
                Array.Resize(ref values, 500);
            var box = new ComboBox { IsEditable = true, IsTextSearchEnabled = false, ItemsSource = values, Text = value, Width = 180, Margin = new Thickness(0, 0, 8, 6) };
            box.AddHandler(System.Windows.Controls.Primitives.TextBoxBase.TextChangedEvent, new TextChangedEventHandler((s, e) => set(box.Text)));
            return box;
        }

        FrameworkElement ValueTicks(DataTable input, int index, GuideTest test)
        {
            var values = new List<string>(ExcelFile.UniqueValues(input, index));
            bool cut = values.Count > MaxTicks;
            if (cut)
                values.RemoveRange(MaxTicks, values.Count - MaxTicks);
            // A picked value this file does not have stays visible, so it can be unticked.
            foreach (var value in test.Values)
                if (value.Length > 0 && !values.Exists(v => string.Equals(v, value, StringComparison.OrdinalIgnoreCase)))
                    values.Insert(0, value);
            var panel = new StackPanel();
            if (cut)
                panel.Children.Add(Text("This column has many different values; the first " + MaxTicks.ToString(CultureInfo.InvariantCulture) +
                    " are listed. Use \"contains\" or \"starts with\" to reach the others.", HintBrush));
            panel.Children.Add(TickList(values, v => v, v => test.Values.Exists(x => string.Equals(x, v, StringComparison.OrdinalIgnoreCase)), (v, on) =>
            {
                test.Values.RemoveAll(x => x.Length == 0 || string.Equals(x, v, StringComparison.OrdinalIgnoreCase));
                if (on)
                    test.Values.Add(v);
                Changed();
            }));
            return panel;
        }

        void RenderSort(DataTable input)
        {
            if (_draft.Sorts.Count == 0)
                _draft.Sorts.Add(new SortKey());
            for (var i = 0; i < _draft.Sorts.Count; i++)
            {
                var key = _draft.Sorts[i];
                var row = Row(i == 0 ? "First by" : "Then by");
                row.Children.Add(ColumnBox(input, key.Column, name => { key.Column = name; ChangedShape(); }));
                int index = GuideWork.IndexOf(input, key.Column);
                if (index >= 0)
                {
                    var type = GuideWork.ColumnType(input, index);
                    row.Children.Add(Pick(new[] { false, true }, down => type == GuideColumnType.Number ? (down ? "Largest first" : "Smallest first")
                        : type == GuideColumnType.Date ? (down ? "Newest first" : "Oldest first") : (down ? "Z to A" : "A to Z"),
                        key.Descending, 130, down => { key.Descending = down; Changed(); }));
                }
                if (_draft.Sorts.Count > 1)
                    row.Children.Add(SmallButton("Remove", () => { _draft.Sorts.Remove(key); ChangedShape(); }));
                Question.Children.Add(row);
            }
            var add = Row(null);
            add.Children.Add(SmallButton("+ Then by another column", () => { _draft.Sorts.Add(new SortKey()); ChangedShape(); }));
            Question.Children.Add(add);
        }

        void RenderColumns(DataTable input)
        {
            var columns = _draft.Columns.Columns;
            columns.RemoveAll(c => GuideWork.IndexOf(input, c.Source) < 0);
            bool any = columns.Count > 0;
            // Only dropped columns in the list: the rest stays.
            bool dropped = columns.Exists(c => !c.Keep) && columns.Exists(c => c.Keep);
            for (var i = 0; i < input.Columns.Count; i++)
            {
                int at = i;
                if (!columns.Exists(c => GuideWork.IndexOf(input, c.Source) == at))
                    // Shown as the step treats it: dropped when only a chosen few are kept.
                    columns.Add(new ArrangeColumn { Source = ExcelColumns.StableName(input, i), Keep = !any || !dropped });
            }
            Question.Children.Add(Text("Untick what you do not need. Type a new name only where you want one.", HintBrush));
            var tools = Row(null);
            tools.Children.Add(SmallButton("Tick all", () => { columns.ForEach(c => c.Keep = true); ChangedShape(); }));
            tools.Children.Add(SmallButton("Untick all", () => { columns.ForEach(c => c.Keep = false); ChangedShape(); }));
            Question.Children.Add(tools);
            // Lines up with the name boxes: 180 wide, then the Up and Down buttons.
            Question.Children.Add(new TextBlock { Text = "New name", Foreground = HintBrush, FontSize = 11, Width = 282, HorizontalAlignment = HorizontalAlignment.Right });
            for (var i = 0; i < columns.Count; i++)
            {
                var column = columns[i];
                int at = i;
                var row = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
                var buttons = new StackPanel { Orientation = Orientation.Horizontal };
                DockPanel.SetDock(buttons, Dock.Right);
                var up = SmallButton("Up", () => { Swap(columns, at, at - 1); ChangedShape(); });
                up.IsEnabled = i > 0;
                var down = SmallButton("Down", () => { Swap(columns, at, at + 1); ChangedShape(); });
                down.IsEnabled = i < columns.Count - 1;
                buttons.Children.Add(up);
                buttons.Children.Add(down);
                row.Children.Add(buttons);
                var name = TextField(column.Header, 180, t => { column.Header = t; Changed(); });
                name.Margin = new Thickness(8, 0, 8, 0);
                name.ToolTip = "New name; leave blank to keep the old one.";
                DockPanel.SetDock(name, Dock.Right);
                row.Children.Add(name);
                var tick = Tick(ColumnLabel(input, GuideWork.IndexOf(input, column.Source)), column.Keep, on => { column.Keep = on; Changed(); });
                tick.VerticalAlignment = VerticalAlignment.Center;
                tick.Margin = new Thickness(0);
                row.Children.Add(tick);
                Question.Children.Add(row);
            }
        }

        static void Swap(List<ArrangeColumn> columns, int a, int b)
        {
            var kept = columns[a];
            columns[a] = columns[b];
            columns[b] = kept;
        }

        void RenderClean(DataTable input)
        {
            var clean = _draft.Clean;
            Question.Children.Add(Tick("Remove spaces at the start and end", clean.Trim, on => { clean.Trim = on; Changed(); }));
            Question.Children.Add(Tick("Turn several spaces into one", clean.CollapseSpaces, on => { clean.CollapseSpaces = on; Changed(); }));
            Question.Children.Add(Tick("Remove hidden characters", clean.RemoveNonPrinting, on => { clean.RemoveNonPrinting = on; Changed(); }));
            Question.Children.Add(Tick("Turn line breaks into spaces", clean.RemoveLineBreaks, on => { clean.RemoveLineBreaks = on; Changed(); }));
            Question.Children.Add(Tick("Turn numbers stored as text into numbers", clean.TextToNumber, on => { clean.TextToNumber = on; Changed(); }));
            Question.Children.Add(Tick("Empty the cells that only hold spaces", clean.EmptyToBlank, on => { clean.EmptyToBlank = on; Changed(); }));
            Ask("Capitals");
            Question.Children.Add(Cards(new[] { TextCase.Keep, TextCase.Upper, TextCase.Lower, TextCase.Proper, TextCase.Sentence }, c =>
                c == TextCase.Keep ? "Leave as they are" : c == TextCase.Upper ? "UPPER CASE" : c == TextCase.Lower ? "lower case" :
                c == TextCase.Proper ? "Each Word" : "First letter only", clean.Case, c => { clean.Case = c; Changed(); }));
            AskColumns(input, "In which columns?", "Every column", clean.Columns);
        }

        void RenderDuplicates(DataTable input)
        {
            var settings = _draft.Duplicates;
            Question.Children.Add(Cards(new[] { DuplicateKeep.First, DuplicateKeep.Last, DuplicateKeep.UniqueOnly, DuplicateKeep.DuplicatesOnly }, k =>
                k == DuplicateKeep.First ? "Keep the first of each" : k == DuplicateKeep.Last ? "Keep the last of each" :
                k == DuplicateKeep.UniqueOnly ? "Keep only rows without a duplicate" : "Show only the duplicates",
                settings.Keep, k => { settings.Keep = k; Changed(); }));
            AskColumns(input, "When are two rows duplicates?", "When every column is the same", settings.Keys);
            Question.Children.Add(Tick("Ignore capitals", settings.IgnoreCase, on => { settings.IgnoreCase = on; Changed(); }));
            Question.Children.Add(Tick("Ignore spaces at the start and end", settings.TrimSpaces, on => { settings.TrimSpaces = on; Changed(); }));
            Question.Children.Add(Tick("Add a column that counts them", settings.CountHeader.Length > 0,
                on => { settings.CountHeader = on ? "Count" : ""; Changed(); }));
        }

        // Every column, or ticked ones.
        void AskColumns(DataTable input, string question, string all, List<string> names)
        {
            Ask(question);
            Question.Children.Add(Cards(new[] { true, false }, x => x ? all : names == _draft.Duplicates.Keys ? "When these columns are the same" : "These columns",
                _draft.AllColumns, x => { _draft.AllColumns = x; ChangedShape(); }));
            if (!_draft.AllColumns)
                Question.Children.Add(ColumnTicks(input, names, Changed));
        }

        void RenderSplit(DataTable input)
        {
            var split = _draft.Split;
            Question.Children.Add(ColumnBox(input, split.Column, name => { split.Column = name; Changed(); }));
            Ask("What separates the parts?");
            var known = new[] { " ", ",", ";", "-", "/", "_", "\\t" };
            const string other = "\u0001";
            const string widths = "\u0002";
            var choices = new List<string>(known) { other, widths };
            string current = split.Mode == SplitMode.FixedWidths ? widths : Array.IndexOf(known, split.Delimiter) >= 0 ? split.Delimiter : other;
            Question.Children.Add(Cards(choices, c => c == other ? "Something else" : c == widths ? "Nothing: fixed lengths" : Capital(GuideWork.SeparatorName(c)),
                current, c =>
                {
                    split.Mode = c == widths ? SplitMode.FixedWidths : SplitMode.Delimiter;
                    if (c != widths)
                        split.Delimiter = c == other ? "" : c;
                    ChangedShape();
                }));
            if (current == other)
            {
                var row = Row("The separator");
                row.Children.Add(TextField(split.Delimiter, 100, t => { split.Delimiter = t; Changed(); }));
                Question.Children.Add(row);
            }
            if (current == widths)
            {
                var row = Row("Length of each part");
                row.Children.Add(TextField(split.Widths, 120, t => { split.Widths = t; Changed(); }));
                row.Children.Add(Label("for example 3,5,2"));
                Question.Children.Add(row);
            }
            else
            {
                Ask("Into how many columns?");
                Question.Children.Add(Cards(new[] { 0, 2, 3, 4, 5, 6 }, n => n == 0 ? "As many as needed" : n.ToString(CultureInfo.InvariantCulture),
                    split.MaxParts, n => { split.MaxParts = n; ChangedShape(); }));
                if (split.MaxParts > 0)
                {
                    Question.Children.Add(Text("The last column gets everything that is left. Name them if you like:", HintBrush));
                    var names = new WrapPanel();
                    while (split.Headers.Count < split.MaxParts)
                        split.Headers.Add("");
                    if (split.Headers.Count > split.MaxParts)
                        split.Headers.RemoveRange(split.MaxParts, split.Headers.Count - split.MaxParts);
                    for (var i = 0; i < split.MaxParts; i++)
                    {
                        int at = i;
                        names.Children.Add(Label((i + 1).ToString(CultureInfo.InvariantCulture) + "."));
                        names.Children.Add(TextField(split.Headers[i], 130, t => { split.Headers[at] = t; Changed(); }));
                    }
                    Question.Children.Add(names);
                }
                else
                    split.Headers.Clear();
            }
            Question.Children.Add(Tick("Keep the original column too", split.KeepSource, on => { split.KeepSource = on; Changed(); }));
        }

        void RenderCombine(DataTable input)
        {
            var combine = _draft.Combine;
            Question.Children.Add(Text("They are joined in the order you tick them.", HintBrush));
            var order = Text(combine.Columns.Count == 0 ? "" : "Order: " + string.Join(" + ", combine.Columns.ToArray()), TitleBrush);
            Question.Children.Add(ColumnTicks(input, combine.Columns, () =>
            {
                order.Text = combine.Columns.Count == 0 ? "" : "Order: " + string.Join(" + ", combine.Columns.ToArray());
                Changed();
            }));
            Question.Children.Add(order);
            Ask("What goes between them?");
            var known = new List<string> { " ", ", ", "-", "/", "_", "\\n", "" };
            if (!known.Contains(combine.Separator))
                known.Add(combine.Separator);
            Question.Children.Add(Cards(known, s => Capital(GuideWork.SeparatorName(s)), combine.Separator, s => { combine.Separator = s; Changed(); }));
            var name = Row("Name of the new column");
            name.Children.Add(TextField(combine.Header, 200, t => { combine.Header = t; Changed(); }));
            Question.Children.Add(name);
            Question.Children.Add(Tick("Skip empty cells", combine.SkipBlanks, on => { combine.SkipBlanks = on; Changed(); }));
            Question.Children.Add(Tick("Remove the original columns", combine.RemoveSources, on => { combine.RemoveSources = on; Changed(); }));
        }

        // ---------- totals ----------

        void RenderSummary(DataTable input)
        {
            var summary = _draft.Summary;
            Question.Children.Add(Cards(new[] { SummarizeMode.Summary, SummarizeMode.ColumnProfile }, m => m == SummarizeMode.Summary ? "Totals" : "What is in every column",
                summary.Mode, m => { summary.Mode = m; ChangedShape(); }));
            if (summary.Mode == SummarizeMode.ColumnProfile)
                return;
            var group = Row("One row for each");
            group.Children.Add(ColumnBox(input, summary.GroupBy, name =>
            {
                summary.GroupBy = name;
                if (GuideWork.ColumnType(input, GuideWork.IndexOf(input, name)) != GuideColumnType.Date)
                    _draft.Period = GuidePeriod.None;
                ChangedShape();
            }));
            int index = GuideWork.IndexOf(input, summary.GroupBy);
            if (index >= 0 && (_draft.Period != GuidePeriod.None || GuideWork.ColumnType(input, index) == GuideColumnType.Date))
                group.Children.Add(Pick((GuidePeriod[])Enum.GetValues(typeof(GuidePeriod)), p => p == GuidePeriod.None ? "each date" : p == GuidePeriod.Weekday ? "day of the week"
                    : p.ToString().ToLowerInvariant(), _draft.Period, 120, p => { _draft.Period = p; Changed(); }));
            if (summary.GroupBy.Length > 0)
                group.Children.Add(SmallButton("None", () => { summary.GroupBy = ""; _draft.Period = GuidePeriod.None; ChangedShape(); }));
            else
                group.Children.Add(Label("(blank = one row for everything)"));
            Question.Children.Add(group);
            var split = Row("A column for each");
            split.Children.Add(ColumnBox(input, summary.SplitBy, name => { summary.SplitBy = name; ChangedShape(); }));
            if (summary.SplitBy.Length > 0)
                split.Children.Add(SmallButton("None", () => { summary.SplitBy = ""; ChangedShape(); }));
            else
                split.Children.Add(Label("(blank = none)"));
            Question.Children.Add(split);

            Ask("What should be worked out?");
            if (summary.Values.Count == 0)
                summary.Values.Add(new SummaryValue());
            foreach (var one in summary.Values)
            {
                var value = one;
                var row = Row(null);
                row.Children.Add(Pick((SummaryFunction[])Enum.GetValues(typeof(SummaryFunction)), GuideTotals.FunctionLabel, value.Function, 170, f => { value.Function = f; ChangedShape(); }));
                if (value.Function != SummaryFunction.CountRows)
                    row.Children.Add(ColumnBox(input, value.Column, name => { value.Column = name; Changed(); }));
                row.Children.Add(Label("named"));
                row.Children.Add(TextField(value.Header, 120, t => { value.Header = t; Changed(); }));
                if (summary.Values.Count > 1)
                    row.Children.Add(SmallButton("Remove", () => { summary.Values.Remove(value); ChangedShape(); }));
                Question.Children.Add(row);
            }
            var add = Row(null);
            add.Children.Add(SmallButton("+ Something else", () => { summary.Values.Add(new SummaryValue()); ChangedShape(); }));
            Question.Children.Add(add);

            var order = Row("Order");
            order.Children.Add(Pick((SummarySort[])Enum.GetValues(typeof(SummarySort)), s => s == SummarySort.None ? "as they come" : s == SummarySort.GroupAscending ? "by name or date, up"
                : s == SummarySort.GroupDescending ? "by name or date, down" : s == SummarySort.ValueAscending ? "smallest first" : "largest first", summary.Sort, 160, s => { summary.Sort = s; Changed(); }));
            order.Children.Add(Label("only the first"));
            order.Children.Add(NumberBox(summary.Top, 0, 1000000, n => { summary.Top = n; Changed(); }));
            order.Children.Add(Label("(0 = all)"));
            Question.Children.Add(order);
            Question.Children.Add(Tick("Add a row with the total of everything", summary.TotalRow, on => { summary.TotalRow = on; Changed(); }));
        }

        void RenderGroup(DataTable input)
        {
            var group = _draft.Group;
            Ask("One row for each");
            Question.Children.Add(ColumnTicks(input, group.Keys, ChangedShape));
            var by = Row("Keep the whole row with the");
            by.Children.Add(Pick(new[] { false, true }, x => x ? "smallest / oldest" : "largest / newest", _draft.PickSmallest, 130, x => { _draft.PickSmallest = x; Changed(); }));
            by.Children.Add(ColumnBox(input, _draft.PickBy, name => { _draft.PickBy = name; ChangedShape(); }));
            if (_draft.PickBy.Length > 0)
                by.Children.Add(SmallButton("None: a rule for each column", () => { _draft.PickBy = ""; ChangedShape(); }));
            else
                by.Children.Add(Label("(blank = a rule for each column)"));
            Question.Children.Add(by);
            if (_draft.PickBy.Length == 0)
            {
                Ask("What should the other columns show?");
                var rules = new List<GroupRule> { GroupRule.FirstNonBlank, GroupRule.LastNonBlank, GroupRule.Sum, GroupRule.Average, GroupRule.Min, GroupRule.Max,
                    GroupRule.JoinDistinct, GroupRule.Join, GroupRule.Count, GroupRule.CountDistinct, GroupRule.Drop };
                for (var i = 0; i < input.Columns.Count; i++)
                {
                    int at = i;
                    if (group.Keys.Exists(k => GuideWork.IndexOf(input, k) == at))
                        continue;
                    var column = group.Columns.Find(c => GuideWork.IndexOf(input, c.Column) == at);
                    var row = new DockPanel { Margin = new Thickness(0, 0, 0, 2) };
                    var pick = Pick(rules, GuideTotals.RuleLabel, column == null ? group.DefaultRule : column.Rule, 180, r =>
                    {
                        group.Columns.RemoveAll(c => GuideWork.IndexOf(input, c.Column) == at);
                        group.Columns.Add(new GroupColumn { Column = ExcelColumns.StableName(input, at), Rule = r });
                        Changed();
                    });
                    DockPanel.SetDock(pick, Dock.Right);
                    row.Children.Add(pick);
                    row.Children.Add(Label(ColumnLabel(input, i)));
                    Question.Children.Add(row);
                }
            }
            Question.Children.Add(Tick("Add a column that counts the rows", group.CountHeader.Length > 0, on => { group.CountHeader = on ? "Rows" : ""; Changed(); }));
        }

        // ---------- a new column ----------

        void RenderCalc(DataTable input)
        {
            var calc = _draft.Calc;
            var name = Row("Name of the new column");
            name.Children.Add(TextField(calc.Header, 220, t => { calc.Header = t; Changed(); }));
            Question.Children.Add(name);
            RenderCalcBody(input, calc);
        }

        void RenderCalcBody(DataTable input, GuideCalc calc)
        {
            Question.Children.Add(Cards(new[] { GuideCalcType.Math, GuideCalcType.If, GuideCalcType.Date, GuideCalcType.JoinText, GuideCalcType.TextPart,
                GuideCalcType.Same, GuideCalcType.Formula }, t =>
                {
                    switch (t)
                    {
                        case GuideCalcType.Math: return "Math or percentage";
                        case GuideCalcType.If: return "If ... then ... else";
                        case GuideCalcType.Date: return "Something with dates";
                        case GuideCalcType.JoinText: return "Text put together";
                        case GuideCalcType.TextPart: return "Part of a text";
                        case GuideCalcType.Same: return "The same value or a copy";
                        default: return "My own formula";
                    }
                }, calc.Type, t => { calc.Type = t; ChangedShape(); }));
            switch (calc.Type)
            {
                case GuideCalcType.Math:
                {
                    var row = Row(null);
                    AddOperand(row, input, calc.Left, true);
                    row.Children.Add(Pick(new[] { GuideMath.Add, GuideMath.Subtract, GuideMath.Multiply, GuideMath.Divide, GuideMath.PercentOf,
                        GuideMath.AddPercent, GuideMath.TakePercent, GuideMath.ShareOf }, GuideWork.MathLabel, calc.Math, 160, m => { calc.Math = m; Changed(); }));
                    AddOperand(row, input, calc.Right, true);
                    Question.Children.Add(row);
                    Ask("Round it?");
                    Question.Children.Add(Cards(new[] { 2, 0, 1, 3, -1 }, n => n < 0 ? "Do not round" : n == 0 ? "Whole number" :
                        n.ToString(CultureInfo.InvariantCulture) + (n == 1 ? " decimal" : " decimals"), calc.Round, n => { calc.Round = n; Changed(); }));
                    break;
                }
                case GuideCalcType.If:
                    Ask("If...");
                    RenderTests(input, calc.Tests, calc.MatchAll, all => calc.MatchAll = all);
                    var then = Row("then show");
                    AddOperand(then, input, calc.Then, false);
                    Question.Children.Add(then);
                    var otherwise = Row("otherwise show");
                    AddOperand(otherwise, input, calc.Else, false);
                    Question.Children.Add(otherwise);
                    Question.Children.Add(Text("Leave a value blank to show nothing.", HintBrush));
                    break;
                case GuideCalcType.Date: RenderDate(input, calc); break;
                case GuideCalcType.JoinText: RenderParts(input, calc); break;
                case GuideCalcType.TextPart: RenderTextPart(input, calc); break;
                case GuideCalcType.Same:
                {
                    var row = Row("Show");
                    AddOperand(row, input, calc.Left, false);
                    Question.Children.Add(row);
                    break;
                }
                default: RenderFormula(input, calc); break;
            }
        }

        void RenderDate(DataTable input, GuideCalc calc)
        {
            var values = (GuideDate[])Enum.GetValues(typeof(GuideDate));
            Question.Children.Add(Cards(values, GuideWork.DateLabel, calc.Date, d => { calc.Date = d; ChangedShape(); }));
            var row = Row(calc.Date == GuideDate.DaysBetween ? "From" : "Date");
            AddOperand(row, input, calc.Left, false);
            if (calc.Date == GuideDate.DaysBetween)
            {
                row.Children.Add(Label("to"));
                AddOperand(row, input, calc.Right, false);
            }
            Question.Children.Add(row);
            if (calc.Date == GuideDate.AddDays || calc.Date == GuideDate.AddWeeks || calc.Date == GuideDate.AddMonths || calc.Date == GuideDate.AddYears)
            {
                var amount = Row("How many?");
                amount.Children.Add(NumberBox(calc.Amount, -100000, 100000, n => { calc.Amount = n; Changed(); }));
                amount.Children.Add(Label("use a minus to go back"));
                Question.Children.Add(amount);
            }
        }

        void RenderTextPart(DataTable input, GuideCalc calc)
        {
            var row = Row("From");
            AddOperand(row, input, calc.Left, false);
            Question.Children.Add(row);
            Question.Children.Add(Cards((GuideText[])Enum.GetValues(typeof(GuideText)), GuideWork.TextLabel, calc.Text, t => { calc.Text = t; ChangedShape(); }));
            if (calc.Text == GuideText.First || calc.Text == GuideText.Last || calc.Text == GuideText.Middle)
            {
                var count = Row("How many characters?");
                count.Children.Add(NumberBox(calc.Count, 1, 32767, n => { calc.Count = n; Changed(); }));
                if (calc.Text == GuideText.Middle)
                {
                    count.Children.Add(Label("starting at character"));
                    count.Children.Add(NumberBox(calc.Start, 1, 32767, n => { calc.Start = n; Changed(); }));
                }
                Question.Children.Add(count);
            }
            if (calc.Text == GuideText.Replace)
            {
                var replace = Row("Replace");
                replace.Children.Add(TextField(calc.Find, 140, t => { calc.Find = t; Changed(); }));
                replace.Children.Add(Label("with"));
                replace.Children.Add(TextField(calc.ReplaceWith, 140, t => { calc.ReplaceWith = t; Changed(); }));
                Question.Children.Add(replace);
            }
        }

        void RenderParts(DataTable input, GuideCalc calc)
        {
            if (calc.Parts.Count == 0)
                calc.Parts.Add(new GuideOperand());
            for (var i = 0; i < calc.Parts.Count; i++)
            {
                var part = calc.Parts[i];
                var row = Row(i == 0 ? "Start with" : "then");
                AddOperand(row, input, part, false);
                if (calc.Parts.Count > 1)
                    row.Children.Add(SmallButton("Remove", () => { calc.Parts.Remove(part); ChangedShape(); }));
                Question.Children.Add(row);
            }
            var add = Row(null);
            add.Children.Add(SmallButton("+ Column", () => { calc.Parts.Add(new GuideOperand()); ChangedShape(); }));
            add.Children.Add(SmallButton("+ Space", () => { calc.Parts.Add(GuideOperand.Of(GuideOperandKind.Value, " ")); ChangedShape(); }));
            add.Children.Add(SmallButton("+ Dash", () => { calc.Parts.Add(GuideOperand.Of(GuideOperandKind.Value, "-")); ChangedShape(); }));
            add.Children.Add(SmallButton("+ Text", () => { calc.Parts.Add(GuideOperand.Of(GuideOperandKind.Value, "")); ChangedShape(); }));
            Question.Children.Add(add);
        }

        void RenderFormula(DataTable input, GuideCalc calc)
        {
            RenderFormulaBox(input, calc.Formula, t => calc.Formula = t, "Click a column to put it in the formula.");
        }

        void RenderFormulaBox(DataTable input, string formula, Action<string> set, string hint)
        {
            Question.Children.Add(Text(hint, HintBrush));
            var box = TextField(formula, double.NaN, t => { set(t); Changed(); });
            box.MinHeight = 44;
            box.TextWrapping = TextWrapping.Wrap;
            FormulaField.WatchOptional(box);
            Question.Children.Add(box);
            var row = Row(null);
            row.Children.Add(ColumnBox(input, null, name =>
            {
                string reference = GuideFormulas.Ref(input, name);
                int at = box.CaretIndex;
                box.Text = box.Text.Insert(at, reference);
                box.CaretIndex = at + reference.Length;
                box.Focus();
            }));
            row.Children.Add(SmallButton("Functions and names...", () =>
                ExpressionHelp.Show(Window.GetWindow(this), "A column is $Qty, or $[Order Date] when its name has spaces. With two files, $1_ is this file and $2_ the other one. These names and functions work too.")));
            Question.Children.Add(row);
        }

        // Column, typed value or today, then the matching control.
        void AddOperand(Panel row, DataTable input, GuideOperand operand, bool number)
        {
            var kinds = new List<GuideOperandKind> { GuideOperandKind.Column, GuideOperandKind.Value };
            if (!number)
                kinds.Add(GuideOperandKind.Today);
            row.Children.Add(Pick(kinds, k => k == GuideOperandKind.Column ? "Column" : k == GuideOperandKind.Today ? "Today's date" : number ? "Number" : "Text or number",
                operand.Kind, 110, k =>
                {
                    operand.Kind = k;
                    operand.Text = "";
                    ChangedShape();
                }));
            if (operand.Kind == GuideOperandKind.Column)
                row.Children.Add(ColumnBox(input, operand.Text, name => { operand.Text = name; Changed(); }));
            else if (operand.Kind == GuideOperandKind.Value)
                row.Children.Add(TextField(operand.Text, 130, t => { operand.Text = t; Changed(); }));
        }

        // ---------- controls ----------

        // "A - Qty   (12, 15, 20)"
        static string ColumnLabel(DataTable table, int index)
        {
            string sample = GuideWork.Sample(table, index);
            string label = table.Columns[index].ExtendedProperties[GuideFiles.LabelKey] as string ?? ExcelColumns.Label(table, index);
            return label + (sample.Length == 0 ? "" : "   (" + sample + ")");
        }

        // first: leaves out the columns before it.
        static ComboBox ColumnBox(DataTable table, string name, Action<string> set, int first = 0)
        {
            var box = new ComboBox { Width = 250, Margin = new Thickness(0, 0, 8, 6), HorizontalAlignment = HorizontalAlignment.Left };
            for (var i = first; i < table.Columns.Count; i++)
                box.Items.Add(ColumnLabel(table, i));
            box.SelectedIndex = Math.Max(GuideWork.IndexOf(table, name) - first, -1);
            box.SelectionChanged += (s, e) =>
            {
                if (box.SelectedIndex >= 0)
                    set(ExcelColumns.StableName(table, box.SelectedIndex + first));
            };
            return box;
        }

        static ComboBox Pick<T>(IList<T> values, Func<T, string> label, T current, double width, Action<T> set)
        {
            var box = new ComboBox { Width = width, Margin = new Thickness(0, 0, 8, 6) };
            foreach (var value in values)
                box.Items.Add(label(value));
            box.SelectedIndex = values.IndexOf(current);
            box.SelectionChanged += (s, e) =>
            {
                if (box.SelectedIndex >= 0)
                    set(values[box.SelectedIndex]);
            };
            return box;
        }

        // Answers to click, one of them chosen.
        WrapPanel Cards<T>(IList<T> values, Func<T, string> label, T current, Action<T> set, Func<T, string> icon = null)
        {
            var panel = new WrapPanel { Margin = new Thickness(0, 0, 0, 4) };
            string group = Guid.NewGuid().ToString("N");
            foreach (var one in values)
            {
                var value = one;
                var card = new RadioButton
                {
                    Content = new TextBlock { Text = label(value), TextWrapping = TextWrapping.Wrap, MaxWidth = 260 },
                    GroupName = group,
                    Style = (Style)FindResource("ChoiceCard"),
                    Tag = icon == null ? null : GuidePictures.Icon(icon(value)),
                    IsChecked = EqualityComparer<T>.Default.Equals(value, current)
                };
                card.Checked += (s, e) => set(value);
                panel.Children.Add(card);
            }
            return panel;
        }

        static CheckBox Tick(string text, bool on, Action<bool> set)
        {
            var box = new CheckBox { Content = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap }, IsChecked = on, Margin = new Thickness(0, 0, 0, 6) };
            box.Checked += (s, e) => set(true);
            box.Unchecked += (s, e) => set(false);
            return box;
        }

        static FrameworkElement TickList<T>(IList<T> values, Func<T, string> label, Func<T, bool> on, Action<T, bool> set)
        {
            var panel = new WrapPanel();
            foreach (var one in values)
            {
                var value = one;
                var tick = Tick(label(value), on(value), x => set(value, x));
                tick.Margin = new Thickness(0, 0, 18, 6);
                tick.MaxWidth = 380;
                panel.Children.Add(tick);
            }
            return new ScrollViewer { Content = panel, MaxHeight = 150, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Margin = new Thickness(0, 0, 0, 6) };
        }

        // fits: the columns worth offering; ticked ones always are.
        static FrameworkElement ColumnTicks(DataTable table, List<string> names, Action changed, Predicate<int> fits = null)
        {
            // Names that are gone cannot be unticked here, so let go of them.
            names.RemoveAll(n => GuideWork.IndexOf(table, n) < 0);
            var indexes = new List<int>();
            for (var i = 0; i < table.Columns.Count; i++)
                if (fits == null || fits(i) || names.Exists(n => GuideWork.IndexOf(table, n) == i))
                    indexes.Add(i);
            return TickList(indexes, i => ColumnLabel(table, i), i => names.Exists(n => GuideWork.IndexOf(table, n) == i), (i, on) =>
            {
                names.RemoveAll(n => GuideWork.IndexOf(table, n) == i);
                if (on)
                    names.Add(ExcelColumns.StableName(table, i));
                changed();
            });
        }

        static TextBox TextField(string text, double width, Action<string> set)
        {
            var box = new TextBox { Text = text ?? "", Width = width, Margin = new Thickness(0, 0, 8, 6), Padding = new Thickness(2) };
            if (!double.IsNaN(width))
                box.HorizontalAlignment = HorizontalAlignment.Left;
            box.TextChanged += (s, e) => set(box.Text);
            return box;
        }

        // Only whole numbers in range count; anything else turns red and changes nothing.
        static TextBox NumberBox(int value, int min, int max, Action<int> set)
        {
            var box = new TextBox { Text = value.ToString(CultureInfo.InvariantCulture), Width = 70, Margin = new Thickness(0, 0, 8, 6), Padding = new Thickness(2) };
            box.TextChanged += (s, e) =>
            {
                int number;
                if (int.TryParse(box.Text.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out number) && number >= min && number <= max)
                {
                    box.ClearValue(Control.BorderBrushProperty);
                    set(number);
                }
                else
                    box.BorderBrush = ErrorBrush;
            };
            return box;
        }

        static WrapPanel Row(string label)
        {
            var row = new WrapPanel { Margin = new Thickness(0, 0, 0, 2) };
            if (label != null)
                row.Children.Add(Label(label));
            return row;
        }

        static TextBlock Label(string text)
        {
            return new TextBlock { Text = text, Margin = new Thickness(0, 3, 8, 6), Foreground = TitleBrush, VerticalAlignment = VerticalAlignment.Center };
        }

        static TextBlock Text(string text, Brush brush)
        {
            return new TextBlock { Text = text, Foreground = brush, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8) };
        }

        void Ask(string text)
        {
            Question.Children.Add(new TextBlock { Text = text, FontWeight = FontWeights.SemiBold, Foreground = TitleBrush, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 6) });
        }

        Button SmallButton(string text, Action click)
        {
            var button = new Button { Content = text, Style = (Style)FindResource("SmallButton"), Margin = new Thickness(0, 0, 4, 4) };
            button.Click += (s, e) =>
            {
                e.Handled = true;
                click();
            };
            return button;
        }

        static string Capital(string text)
        {
            return text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text.Substring(1);
        }
    }
}
