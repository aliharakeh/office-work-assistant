using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.ArrangeColumns;
using OfficeWorkAssistant.Features.CleanText;
using OfficeWorkAssistant.Features.FormatSheet;
using OfficeWorkAssistant.Features.GroupRows;
using OfficeWorkAssistant.Features.RemoveDuplicates;
using OfficeWorkAssistant.Features.SplitCombine;
using OfficeWorkAssistant.Features.Summarize;
using SortKey = OfficeWorkAssistant.Features.FilterSort.SortKey;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The ready-made options. To add one: Add(...) in its topic, with the settings made and an ask for each thing only
    // the user can know. Pure logic, no WPF.
    static class GuideRecipes
    {
        const string DateWords = "due deadline date delivery expiry order invoice";
        const string KeyWords = "id code key no number ref reference email sku";
        const string AmountWords = "amount total price value sales cost sum qty quantity";
        const string QuantityWords = "qty quantity units count hours stock";
        const string PriceWords = "price rate cost";

        static List<GuideRecipe> _all;
        static GuideGroup _group;
        static GuideTaskKind _kind;

        public static List<GuideRecipe> Build()
        {
            _all = new List<GuideRecipe>();
            Compare();
            Fill();
            AddRows();
            Rows();
            Dates();
            Duplicates();
            Totals();
            Sort();
            Columns();
            Clean();
            Numbers();
            DateMath();
            Texts();
            Colours();
            Format();
            Charts();
            return _all;
        }

        static void Topic(GuideGroup group, GuideTaskKind kind)
        {
            _group = group;
            _kind = kind;
        }

        static GuideRecipe Add(string id, string title, string hint, string words, Action<GuideTask> start)
        {
            var recipe = new GuideRecipe { Id = id, Group = _group, Kind = _kind, Title = title, Hint = hint, Words = words, Start = start };
            _all.Add(recipe);
            return recipe;
        }

        // The blank task of the topic, with every question.
        static GuideRecipe Own(string title, string hint)
        {
            var recipe = Add("own-" + _group + "-" + _kind, title, hint, "custom own other everything options", null);
            recipe.Full = true;
            return recipe;
        }

        // ---------- questions ----------

        static GuideAsk Column(string label, GuideColumnType? type, string words, Func<GuideTask, string> get, GuideSet<string> set)
        {
            return new GuideAsk { Kind = GuideAskKind.Column, Label = label, Type = type, Words = words, Get = t => get(t) ?? "", Set = set };
        }

        static GuideAsk There(GuideAsk ask)
        {
            ask.There = true;
            return ask;
        }

        static GuideAsk ColumnList(string label, GuideColumnType? type, Func<GuideTask, List<string>> list, GuideSet<List<string>> set)
        {
            return new GuideAsk { Kind = GuideAskKind.Columns, Label = label, Type = type, List = list, SetList = set };
        }

        // Ticks that fill a list of the task as it is.
        static GuideAsk ColumnList(string label, GuideColumnType? type, Func<GuideTask, List<string>> list)
        {
            return ColumnList(label, type, t => new List<string>(list(t)), (t, names, a, b) =>
            {
                var target = list(t);
                target.Clear();
                target.AddRange(names);
            });
        }

        static GuideAsk Type(string label, Func<GuideTask, string> get, Action<GuideTask, string> set)
        {
            return new GuideAsk { Kind = GuideAskKind.Text, Label = label, Get = get, Set = (t, text, a, b) => set(t, text) };
        }

        static GuideAsk Number(string label, Func<GuideTask, string> get, Action<GuideTask, string> set)
        {
            var ask = Type(label, get, set);
            ask.Kind = GuideAskKind.Number;
            return ask;
        }

        static GuideAsk Match()
        {
            return new GuideAsk { Kind = GuideAskKind.Match, Label = "" };
        }

        static GuideAsk NewName()
        {
            return Type("Name of the new column", t => t.Calc.Header, (t, text) => t.Calc.Header = text);
        }

        static GuideAsk Left(string label, GuideColumnType? type, string words)
        {
            return Column(label, type, words, t => t.Calc.Left.Text, (t, name, a, b) => t.Calc.Left = C(name));
        }

        static GuideAsk Right(string label, GuideColumnType? type, string words)
        {
            return Column(label, type, words, t => t.Calc.Right.Kind == GuideOperandKind.Column ? t.Calc.Right.Text : "", (t, name, a, b) => t.Calc.Right = C(name));
        }

        static GuideAsk RightNumber(string label)
        {
            return Number(label, t => t.Calc.Right.Text, (t, text) => t.Calc.Right = V(text));
        }

        // ---------- conditions ----------

        static GuideTest T(GuideOp op, params string[] values)
        {
            return new GuideTest { Op = op, Values = new List<string>(values) };
        }

        static List<GuideTest> Tests(GuideTask task)
        {
            if (task.Kind == GuideTaskKind.Filter)
                return task.Tests;
            if (task.Kind == GuideTaskKind.Calculate)
                return task.Calc.Tests;
            var all = new List<GuideTest>();
            foreach (var mark in task.Marks)
                all.AddRange(mark.Tests);
            return all;
        }

        // The column of every condition, or of just one.
        static GuideAsk TestColumn(string label, GuideColumnType? type, string words, int only = -1)
        {
            return Column(label, type, words, t => Tests(t)[Math.Max(only, 0)].Column, (t, name, a, b) =>
            {
                var tests = Tests(t);
                for (var i = 0; i < tests.Count; i++)
                {
                    if (only >= 0 && i != only)
                        continue;
                    // Ticked values belong to the column they were ticked for.
                    if (tests[i].Column != name && (tests[i].Op == GuideOp.OneOf || tests[i].Op == GuideOp.NotOneOf))
                        tests[i].Values.Clear();
                    tests[i].Column = name;
                }
            });
        }

        static GuideAsk TestOther(string label, GuideColumnType? type, string words)
        {
            return Column(label, type, words, t => Tests(t)[0].OtherColumn, (t, name, a, b) => Tests(t)[0].OtherColumn = name);
        }

        static GuideAsk Ticks(string label, int test = 0)
        {
            return new GuideAsk { Kind = GuideAskKind.Ticks, Label = label, Test = t => Tests(t)[test] };
        }

        static GuideAsk Value(string label, GuideColumnType type, int test = 0, int at = 0)
        {
            return new GuideAsk { Kind = GuideAskKind.Value, Label = label, Type = type, Test = t => Tests(t)[test], At = at };
        }

        static GuideAsk Days(string label, int test = 0)
        {
            return new GuideAsk { Kind = GuideAskKind.Days, Label = label, Test = t => Tests(t)[test] };
        }

        // One condition of the same kind for each ticked column.
        static GuideAsk TestColumns(string label, GuideOp op)
        {
            return ColumnList(label, null, t => t.Tests.ConvertAll(x => x.Column), (t, names, a, b) => t.Tests = names.ConvertAll(n => new GuideTest { Column = n, Op = op }));
        }

        static GuideOperand C(string column)
        {
            return GuideOperand.Of(GuideOperandKind.Column, column);
        }

        static GuideOperand V(string value)
        {
            return GuideOperand.Of(GuideOperandKind.Value, value);
        }

        static GuideOperand Today()
        {
            return GuideOperand.Of(GuideOperandKind.Today, "");
        }

        static List<string> AllNames(DataTable table)
        {
            var names = new List<string>();
            for (var i = 0; i < table.Columns.Count; i++)
                names.Add(ExcelColumns.StableName(table, i));
            return names;
        }

        // ---------- compare ----------

        static GuideRecipe Comparison(string id, string title, string hint, string words, GuideCompare what, Action<GuideTask> more = null)
        {
            var recipe = Add(id, title, hint, words + " compare difference file sheet", t =>
            {
                t.Compare = what;
                if (more != null)
                    more(t);
            }).Ask(Match());
            recipe.OneTable = what == GuideCompare.Report;
            return recipe;
        }

        static void Compare()
        {
            Topic(GuideGroup.Compare, GuideTaskKind.Compare);
            Comparison("compare-a-only", "In A, not in B", "Rows of your file (A) that the other file (B) does not have.", "missing removed deleted only first left", GuideCompare.OnlyHere);
            Comparison("compare-b-only", "In B, not in A", "Rows of the other file (B) that your file (A) does not have.", "missing new added extra only second right", GuideCompare.OnlyThere);
            Comparison("compare-both", "In both A and B", "Rows of A that B has too. Only the columns of A.", "common shared same intersection matching", GuideCompare.InBoth);
            Comparison("compare-side", "In both, side by side", "One row per match, with the columns of A and B next to each other.", "common shared join merge next", GuideCompare.SideBySide);
            Comparison("compare-not-both", "Not in both", "Rows only A has and rows only B has, in one list that says which.", "missing new either exclusive unmatched", GuideCompare.Report, t => t.AllColumns = false);
            Comparison("compare-marked", "Every row, marked", "All rows of A and B in one list: in both, only in A or only in B.", "full outer status all where", GuideCompare.Report, t =>
            {
                t.AllColumns = false;
                t.ShowSame = true;
            });
            Comparison("compare-changed", "Values that changed", "Rows both have, but with other values. Shows what changed and the values of B.", "changed modified updated different old new", GuideCompare.Changed);
            Comparison("compare-changed-by", "Values that changed, and by how much", "Rows both have, but with other values, and the difference for each number.", "changed modified delta amount", GuideCompare.Changed, t => t.ShowDifference = true);
            Comparison("compare-one", "One value that changed", "Only look at one column, such as the price, and show the old value, the new one and the difference.", "price changed column single", GuideCompare.Changed, t =>
            {
                t.AllColumns = false;
                t.ShowDifference = true;
                t.ComparePairs.Add(new GuidePair());
            }).Ask(Column("Compare this column of A", null, AmountWords, t => t.ComparePairs[0].Left, (t, name, a, b) => t.ComparePairs[0].Left = name),
                There(Column("with this column of B", null, AmountWords, t => t.ComparePairs[0].Right, (t, name, a, b) => t.ComparePairs[0].Right = name)));
            Comparison("compare-near", "Values that changed by more than ...", "Leaves small number differences out, such as rounding.", "tolerance rounding threshold changed", GuideCompare.Changed, t =>
            {
                t.Tolerance = "0.01";
                t.ShowDifference = true;
            }).Ask(Number("Ignore differences up to", t => t.Tolerance, (t, text) => t.Tolerance = text));
            Comparison("compare-same", "Rows that did not change", "Rows both have, with the same values in every column they share.", "unchanged identical equal", GuideCompare.Unchanged);
            Comparison("compare-report", "All differences in one list", "What only A has, what only B has and what changed, each row marked.", "report everything audit reconcile", GuideCompare.Report);
            Comparison("compare-several", "In B several times", "Rows of A that match more than one row of B.", "duplicates repeated multiple double", GuideCompare.Several);
            Add("compare-by-row", "Row 1 with row 1, row 2 with row 2 ...", "Two versions of a sheet in the same order: what changed. No matching column needed.", "compare position order line version", t =>
            {
                t.Compare = GuideCompare.Changed;
                t.Match = GuideMatch.Position;
            });
            Own("My own comparison", "Choose how rows match, what to compare and what to show.");
        }

        // ---------- fill from another file ----------

        // One column of B, worked out into a new column of A named after it.
        static GuideRecipe Lookup(string id, string title, string hint, string words, string label, GuideFillKind kind, string prefix, GuideColumnType? type, string guess, Action<GuideTask> more = null)
        {
            return Add(id, title, hint, words, t =>
            {
                t.Fills.Add(new GuideFill { Kind = kind });
                if (more != null)
                    more(t);
            }).Ask(Match(), There(Column(label, type, guess, t => t.Fills[0].Column, (t, name, a, b) =>
            {
                t.Fills[0].Column = name;
                string header = ExcelFile.Header(b.Columns[GuideWork.IndexOf(b, name)]).Trim();
                if (prefix.Length == 0 && GuideWork.HasHeader(a, header))
                    header += " (other file)";
                t.Fills[0].NewHeader = GuideFiles.Free(a, prefix + header);
            })), Type("Name of the new column", t => t.Fills[0].NewHeader, (t, text) => t.Fills[0].NewHeader = text));
        }

        static GuideRecipe Update(string id, string title, string hint, string words, GuideWhen when)
        {
            return Add(id, title, hint, words, t => t.Fills.Add(new GuideFill { IsNew = false, When = when })).Ask(Match(),
                Column("Column of A to fill", null, "", t => t.Fills[0].Target, (t, name, a, b) => t.Fills[0].Target = name),
                There(Column("with this column of B", null, "", t => t.Fills[0].Column, (t, name, a, b) => t.Fills[0].Column = name)));
        }

        // A number of A and one of B.
        static GuideRecipe BothNumbers(string id, string title, string hint, string words, string header, GuideMath math, string left, string leftWords, string right, string rightWords)
        {
            var other = There(Column(right, GuideColumnType.Number, rightWords, t => t.Fills[0].Calc.Right.Text, (t, name, a, b) => t.Fills[0].Calc.Right = C(name)));
            other.Joint = true;
            return Add(id, title, hint, words, t => t.Fills.Add(new GuideFill { Kind = GuideFillKind.Calc, NewHeader = header, Calc = new GuideCalc { Math = math } })).Ask(Match(),
                Column(left, GuideColumnType.Number, leftWords, t => t.Fills[0].Calc.Left.Text, (t, name, a, b) => t.Fills[0].Calc.Left = C(name)), other,
                Type("Name of the new column", t => t.Fills[0].NewHeader, (t, text) => t.Fills[0].NewHeader = text));
        }

        // Every column both files have takes the value of B.
        static void UpdateShared(GuideTask task, DataTable here, DataTable there, GuideWhen when)
        {
            task.Fills = GuideFiles.Shared(here, there, task.Pairs).ConvertAll(n => new GuideFill { IsNew = false, Target = n, Column = n, When = when });
        }

        static void Fill()
        {
            Topic(GuideGroup.Fill, GuideTaskKind.Lookup);
            Lookup("fill-one", "Bring in one column", "For example the price or the name for each code.", "vlookup xlookup lookup copy get", "Which column of B?", GuideFillKind.Copy, "", null, "");
            Add("fill-some", "Bring in several columns", "Tick the columns of B you want next to the rows of A.", "vlookup xlookup lookup copy join", null).Ask(Match(),
                There(ColumnList("Which columns of B?", null, t => t.Fills.FindAll(f => f.Column.Length > 0).ConvertAll(f => f.Column), (t, names, a, b) =>
                {
                    t.Fills.Clear();
                    foreach (var name in names)
                    {
                        string header = ExcelFile.Header(b.Columns[GuideWork.IndexOf(b, name)]).Trim();
                        t.Fills.Add(new GuideFill { Column = name, NewHeader = GuideFiles.Free(a, header + (GuideWork.HasHeader(a, header) ? " (other file)" : "")) });
                    }
                })));
            Add("fill-all", "Bring in every column A does not have", "All the extra columns of B, next to the matching rows of A.", "vlookup lookup merge join everything", null).Ask(Match())
                .Settle = (t, x, a, b) =>
                {
                    t.Fills.Clear();
                    GuideFiles.AddMissingColumns(t, a, b);
                };
            Lookup("fill-inner", "Bring in a column, and drop rows without a match", "Only rows both files have stay.", "inner join lookup remove unmatched", "Which column of B?", GuideFillKind.Copy, "", null, "", t => t.DropUnmatched = true);
            Lookup("fill-text", "Bring in a column, or \"Not found\"", "Rows without a match say so instead of staying empty.", "vlookup iferror lookup missing", "Which column of B?", GuideFillKind.Copy, "", null, "", t =>
            {
                t.Fills[0].NoMatch = GuideNoMatch.Text;
                t.Fills[0].NoMatchText = "Not found";
            }).Ask(Type("Text without a match", t => t.Fills[0].NoMatchText, (t, text) => t.Fills[0].NoMatchText = text));
            Lookup("fill-last", "Bring in the last match", "When B has the row several times, use the lowest one, such as the latest price.", "lookup latest newest recent", "Which column of B?", GuideFillKind.Copy, "Last ", null, "", t => t.UseLast = true);
            Update("fill-update", "Update a column", "Replace the values of A with those of B. Rows without a match keep what they have.", "refresh replace overwrite new", GuideWhen.Always);
            Update("fill-empty", "Fill only the empty cells", "Values that are there stay.", "blank gaps missing complete", GuideWhen.Empty);
            Add("fill-refresh", "Update every column both files have", "Matching rows of A take all their values from B, also where B is empty.", "refresh replace overwrite sync", null).Ask(Match())
                .Settle = (t, x, a, b) => UpdateShared(t, a, b, GuideWhen.Always);
            Add("fill-gaps", "Fill every empty cell B has a value for", "In all columns both files have. Values that are there stay.", "blank gaps missing complete", null).Ask(Match())
                .Settle = (t, x, a, b) => UpdateShared(t, a, b, GuideWhen.Empty);
            var sync = Add("fill-sync", "Bring A up to date: update and add rows", "Matching rows take the values of B, and rows only B has are added at the end.", "upsert merge sync refresh master", t => t.AddMissing = true).Ask(Match());
            sync.Settle = (t, x, a, b) => UpdateShared(t, a, b, GuideWhen.Always);
            sync.OneTable = true;
            Add("fill-exists", "Is it in B? Yes or No", "A new column that says whether B has the row.", "exists check present found flag match", t => t.Fills.Add(new GuideFill
            {
                Kind = GuideFillKind.Calc,
                NewHeader = "In other file",
                Calc = new GuideCalc { Type = GuideCalcType.Same, Left = V("Yes") },
                NoMatch = GuideNoMatch.Text,
                NoMatchText = "No"
            })).Ask(Match(), Type("Name of the new column", t => t.Fills[0].NewHeader, (t, text) => t.Fills[0].NewHeader = text),
                Type("When it is", t => t.Fills[0].Calc.Left.Text, (t, text) => t.Fills[0].Calc.Left = V(text)),
                Type("When it is not", t => t.Fills[0].NoMatchText, (t, text) => t.Fills[0].NoMatchText = text));
            Add("fill-count", "Count the matching rows of B", "How often each row of A is in B, such as orders per customer.", "countif how many times", t => t.Fills.Add(new GuideFill
            {
                Kind = GuideFillKind.Count,
                NewHeader = "Rows in other file",
                NoMatch = GuideNoMatch.Text,
                NoMatchText = "0"
            })).Ask(Match(), Type("Name of the new column", t => t.Fills[0].NewHeader, (t, text) => t.Fills[0].NewHeader = text));
            Lookup("fill-total", "Add up the matching rows of B", "For example everything paid for each invoice.", "sumif sum total", "Which numbers of B?", GuideFillKind.Total, "Total ", GuideColumnType.Number, AmountWords);
            Lookup("fill-average", "Average of the matching rows of B", "For example the average price for each product.", "averageif mean", "Which numbers of B?", GuideFillKind.Average, "Average ", GuideColumnType.Number, AmountWords);
            Lookup("fill-latest", "Latest date in B", "For example the last order of each customer.", "maxif newest recent last", "Which dates of B?", GuideFillKind.Largest, "Latest ", GuideColumnType.Date, DateWords);
            Lookup("fill-earliest", "Earliest date in B", "For example the first order of each customer.", "minif oldest first", "Which dates of B?", GuideFillKind.Smallest, "Earliest ", GuideColumnType.Date, DateWords);
            Lookup("fill-largest", "Largest number in B", "The highest value of the matching rows.", "maxif highest most top", "Which numbers of B?", GuideFillKind.Largest, "Largest ", GuideColumnType.Number, AmountWords);
            Lookup("fill-smallest", "Smallest number in B", "The lowest value of the matching rows, such as the best price.", "minif lowest cheapest least", "Which numbers of B?", GuideFillKind.Smallest, "Smallest ", GuideColumnType.Number, AmountWords);
            Lookup("fill-list", "List all matching values in one cell", "For example every order number of a customer.", "textjoin concatenate all join", "Which column of B?", GuideFillKind.List, "All ", null, "");
            BothNumbers("fill-times", "A x B: quantity here, price there", "Multiply a number of A by one of the matching row of B.", "multiply amount cost", "Amount", GuideMath.Multiply, "Number of A", QuantityWords, "times number of B", PriceWords);
            BothNumbers("fill-minus", "A - B: how far apart they are", "Subtract the number of B from the one of A, such as budget and actual.", "subtract difference variance gap", "Difference", GuideMath.Subtract, "Number of A", AmountWords, "minus number of B", AmountWords);
            BothNumbers("fill-share", "A as a % of B", "For example sales against their target.", "percentage target share achieved", "% of other file", GuideMath.ShareOf, "Number of A", AmountWords, "as a % of number of B", "target budget plan goal " + AmountWords);
            var unpaid = There(Column("minus the total of this column of B", GuideColumnType.Number, "paid payment " + AmountWords, t => t.Fills[0].Column, (t, name, a, b) => t.Fills[0].Column = name));
            Add("fill-left", "What is left: A minus the total of B", "For example an invoice minus all its payments. Without a match nothing is taken off.", "balance open outstanding remaining sumif paid stock", t =>
                t.Fills.Add(new GuideFill { Kind = GuideFillKind.Calc, NewHeader = "Left", Calc = new GuideCalc { Type = GuideCalcType.Formula } })).Ask(Match(), Column("Number of A", GuideColumnType.Number, AmountWords, t => t.Fills[0].Calc.Left.Text, (t, name, a, b) => t.Fills[0].Calc.Left = C(name)), unpaid,
                Type("Name of the new column", t => t.Fills[0].NewHeader, (t, text) => t.Fills[0].NewHeader = text))
                .Settle = (t, x, a, b) => SettleLeft(t, a, b);
            Lookup("fill-band", "Find the band a number falls in", "B lists where each band starts, from low to high, such as discounts from 0, 100 and 500.", "range tier bracket scale approximate rate discount", "Which column of B?", GuideFillKind.Copy, "", null, "", t =>
            {
                t.Pairs.Add(new GuidePair { Op = GuidePairOp.AtLeast });
                t.UseLast = true;
            });
            Lookup("fill-keyword", "Find a word of B inside a text of A", "For example a category for each description, from a list of words.", "contains keyword category partial search", "Which column of B?", GuideFillKind.Copy, "", null, "", t => t.Pairs.Add(new GuidePair { Op = GuidePairOp.Contains }));
            Add("fill-by-row", "Put the columns of B next to A, row by row", "Row 1 with row 1, and so on. No matching column needed.", "position order side paste", t => t.Match = GuideMatch.Position)
                .Settle = (t, x, a, b) =>
                {
                    t.Fills.Clear();
                    for (var i = 0; i < b.Columns.Count; i++)
                    {
                        string header = ExcelFile.Header(b.Columns[i]).Trim();
                        if (GuideWork.HasHeader(a, header) || t.Fills.Exists(f => string.Equals(f.Name, header, StringComparison.OrdinalIgnoreCase)))
                            header = "Other file: " + ExcelColumns.Label(b, i);
                        t.Fills.Add(new GuideFill { Column = ExcelColumns.StableName(b, i), NewHeader = GuideFiles.Free(a, header) });
                    }
                };
            Own("My own columns from another file", "Any number of columns, each with its own value, condition and calculation.");
        }

        static void SettleLeft(GuideTask task, DataTable here, DataTable there)
        {
            var fill = task.Fills[0];
            fill.Calc.Formula = "";
            if (GuideWork.IndexOf(here, fill.Calc.Left.Text) < 0 || GuideWork.IndexOf(there, fill.Column) < 0)
                return;
            string left = GuideFiles.Cell(1, here, fill.Calc.Left.Text);
            fill.Calc.Formula = "ROUND(" + left + " - $Sum" + GuideFiles.Cell(2, there, fill.Column).Substring(1) + ", 2)";
            // Without a match the whole amount is left.
            fill.NoMatch = GuideNoMatch.Formula;
            fill.NoMatchText = left;
        }

        // ---------- add rows ----------

        static void AddRows()
        {
            Topic(GuideGroup.AddRows, GuideTaskKind.AddRows);
            int first = _all.Count;
            Add("rows-all", "All rows of B under A", "Columns with the same name go together. Columns only B has are left out.", "append union stack combine merge", null);
            Add("rows-all-columns", "All rows of B, with its extra columns", "Columns A does not have are added at the end.", "append union stack combine merge everything", t => t.KeepExtra = true);
            Add("rows-new", "Only rows of B that are not in A yet", "For example this month's new customers.", "append new missing without duplicates", t => t.NewRowsOnly = true).Ask(Match());
            Add("rows-new-columns", "Only new rows, with the extra columns of B", "Rows that are not in A yet, and columns A does not have.", "append new missing everything", t =>
            {
                t.NewRowsOnly = true;
                t.KeepExtra = true;
            }).Ask(Match());
            var maps = Add("rows-map", "All rows of B, columns have other names", "Say which column of B goes into which column of A.", "append map rename different headers", t => t.AllColumns = false);
            maps.Ask(new GuideAsk { Kind = GuideAskKind.Maps, Label = "Which columns go together?" });
            maps.Settle = (t, x, a, b) =>
            {
                if (t.Maps.Count == 0)
                    t.Maps = GuideFiles.Shared(a, b, new List<GuidePair>()).ConvertAll(n => new GuidePair { Left = n, Right = n });
            };
            Own("My own way to add rows", "Which rows, how they match, and which columns go together.");
            for (var i = first; i < _all.Count; i++)
                _all[i].OneTable = true;
        }

        // ---------- keep or remove rows ----------

        static GuideRecipe Keep(string id, string title, string hint, string words, params GuideTest[] tests)
        {
            return Add(id, title, hint, words + " filter keep only show", t => t.Tests.AddRange(PipelineWork.Clone(new List<GuideTest>(tests))));
        }

        static GuideRecipe Remove(string id, string title, string hint, string words, params GuideTest[] tests)
        {
            return Add(id, title, hint, words + " filter remove delete drop hide without", t =>
            {
                t.Exclude = true;
                t.Tests.AddRange(PipelineWork.Clone(new List<GuideTest>(tests)));
            });
        }

        static void Rows()
        {
            const GuideColumnType text = GuideColumnType.Text;
            const GuideColumnType number = GuideColumnType.Number;
            Topic(GuideGroup.Rows, GuideTaskKind.Filter);
            Keep("keep-values", "Keep rows with the values I tick", "For example only open orders.", "status choose list", T(GuideOp.OneOf)).Ask(TestColumn("Column", null, "status state"), Ticks("Keep these"));
            Remove("remove-values", "Remove rows with the values I tick", "For example cancelled orders.", "status choose list exclude", T(GuideOp.OneOf)).Ask(TestColumn("Column", null, "status state"), Ticks("Remove these"));
            Keep("keep-two-values", "Keep rows by two columns", "Ticked values in one column and in another one, such as open orders of one region.", "status and both", T(GuideOp.OneOf), T(GuideOp.OneOf))
                .Ask(TestColumn("Column", null, "status state", 0), Ticks("Keep these"), TestColumn("and column", null, "", 1), Ticks("Keep these", 1));
            Keep("keep-contains", "Keep rows that contain a text", "The text may be anywhere in the cell.", "search find word", T(GuideOp.Contains, "")).Ask(TestColumn("Column", null, "description name"), Value("Contains", text));
            Remove("remove-contains", "Remove rows that contain a text", "For example test or total rows.", "search find word exclude", T(GuideOp.Contains, "")).Ask(TestColumn("Column", null, "description name"), Value("Contains", text));
            Keep("keep-starts", "Keep rows that start with ...", "For example codes that start with AB.", "begin prefix", T(GuideOp.StartsWith, "")).Ask(TestColumn("Column", null, KeyWords), Value("Starts with", text));
            Keep("keep-ends", "Keep rows that end with ...", "For example email addresses of one company.", "suffix finish", T(GuideOp.EndsWith, "")).Ask(TestColumn("Column", null, KeyWords), Value("Ends with", text));
            Keep("keep-above", "Keep numbers above a limit", "The limit itself counts too.", "more greater least over minimum large", T(GuideOp.AtLeast, "")).Ask(TestColumn("Column", number, AmountWords), Value("At least", number));
            Keep("keep-below", "Keep numbers below a limit", "The limit itself counts too. Empty cells do not.", "less smaller most under maximum small low", T(GuideOp.AtMost, "")).Ask(TestColumn("Column", number, AmountWords), Value("At most", number));
            Keep("keep-between", "Keep numbers in a range", "Both ends count too.", "between from to", T(GuideOp.Between, "", "")).Ask(TestColumn("Column", number, AmountWords), Value("From", number), Value("to", number, 0, 1));
            Keep("keep-negative", "Keep only negative numbers", "Everything below zero, such as credits.", "minus less zero credit", T(GuideOp.Less, "0")).Ask(TestColumn("Column", number, "balance " + AmountWords));
            Remove("remove-zero", "Remove rows with zero or nothing", "The number is 0 or the cell is empty.", "blank empty null", T(GuideOp.Is, "0"), T(GuideOp.Blank)).Ask(TestColumn("Column", number, AmountWords));
            _all[_all.Count - 1].Start += t => t.MatchAll = false;
            Keep("keep-missing", "Find rows with something missing", "At least one of the columns you tick is empty.", "blank empty incomplete check problem").Ask(TestColumns("Which columns may not be empty?", GuideOp.Blank));
            _all[_all.Count - 1].Start += t => t.MatchAll = false;
            Keep("keep-complete", "Keep only complete rows", "Every column you tick is filled in.", "blank empty filled missing", new GuideTest[0]).Ask(TestColumns("Which columns must be filled in?", GuideOp.NotBlank));
            Remove("remove-empty", "Remove empty rows", "Rows without a value in any column.", "blank clean").Settle = (t, x, a, b) => t.Tests = AllNames(a).ConvertAll(n => new GuideTest { Column = n, Op = GuideOp.Blank });
            Keep("keep-not-number", "Find cells that are not a number", "Filled in, but with text where a number belongs.", "invalid wrong check problem error", T(GuideOp.NotNumber)).Ask(TestColumn("Column", null, AmountWords));
            Keep("keep-not-date", "Find cells that are not a date", "Filled in, but with text where a date belongs.", "invalid wrong check problem error", T(GuideOp.NotDate)).Ask(TestColumn("Column", null, DateWords));
            Keep("keep-differ", "Two columns are different", "For example ordered and delivered.", "compare not equal mismatch", new GuideTest { Op = GuideOp.IsNot, UseColumn = true }).Ask(TestColumn("Column", null, ""), TestOther("is not the same as", null, ""));
            Keep("keep-equal", "Two columns are the same", "Rows where both cells hold the same value.", "compare equal match", new GuideTest { Op = GuideOp.Is, UseColumn = true }).Ask(TestColumn("Column", null, ""), TestOther("is the same as", null, ""));
            Keep("keep-larger", "One number is larger than another", "For example actual above budget.", "compare more greater over exceeds", new GuideTest { Op = GuideOp.Greater, UseColumn = true }).Ask(TestColumn("Column", number, "actual"), TestOther("is more than", number, "budget plan target limit"));
            Own("My own conditions", "Any number of conditions: all of them, or any one.");
        }

        // ---------- rows by date ----------

        static void Dates()
        {
            const GuideColumnType date = GuideColumnType.Date;
            Topic(GuideGroup.Dates, GuideTaskKind.Filter);
            Func<GuideAsk> column = () => TestColumn("Which date?", date, DateWords);
            Keep("date-overdue", "Overdue", "The date is before today.", "late past expired", T(GuideOp.BeforeToday)).Ask(column());
            Keep("date-overdue-open", "Overdue and not done", "Before today, without the rows whose status is done.", "late past open status unpaid", T(GuideOp.BeforeToday), T(GuideOp.NotOneOf))
                .Ask(TestColumn("Which date?", date, DateWords, 0), TestColumn("Status column", null, "status state", 1), Ticks("These are done", 1));
            Keep("date-older", "Overdue by more than ... days", "For example open for over 30 days.", "late old aging before ago", T(GuideOp.OlderDays, "30")).Ask(column(), Days("Days"));
            Keep("date-next", "Due in the next ... days", "From today on.", "coming upcoming soon future", T(GuideOp.NextDays, "7")).Ask(column(), Days("Days"));
            Keep("date-last", "In the last ... days", "Up to and with today.", "recent past", T(GuideOp.LastDays, "30")).Ask(column(), Days("Days"));
            Keep("date-today", "Today", "The date is today.", "now current", T(GuideOp.Today)).Ask(column());
            Keep("date-future", "After today", "Everything still to come.", "coming upcoming later", T(GuideOp.AfterToday)).Ask(column());
            Keep("date-this-week", "This week", "Monday to Sunday.", "current", T(GuideOp.ThisWeek)).Ask(column());
            Keep("date-last-week", "Last week", "Monday to Sunday of the week before.", "previous", T(GuideOp.LastWeek)).Ask(column());
            Keep("date-next-week", "Next week", "Monday to Sunday of the week to come.", "coming upcoming", T(GuideOp.NextWeek)).Ask(column());
            Keep("date-this-month", "This month", "From the first to the last day.", "current", T(GuideOp.ThisMonth)).Ask(column());
            Keep("date-last-month", "Last month", "For the monthly report.", "previous", T(GuideOp.LastMonth)).Ask(column());
            Keep("date-next-month", "Next month", "From its first to its last day.", "coming upcoming", T(GuideOp.NextMonth)).Ask(column());
            Keep("date-this-year", "This year", "From January to December.", "current", T(GuideOp.ThisYear)).Ask(column());
            Keep("date-last-year", "Last year", "From January to December of the year before.", "previous", T(GuideOp.LastYear)).Ask(column());
            Keep("date-between", "Between two dates", "Both days count too.", "from to range period", T(GuideOp.Between, "", "")).Ask(column(), Value("From", date), Value("to", date, 0, 1));
            Keep("date-before", "Before a date", "The day itself does not count.", "until earlier older", T(GuideOp.Less, "")).Ask(column(), Value("Before", date));
            Keep("date-from", "From a date on", "The day itself counts too.", "after since later newer", T(GuideOp.AtLeast, "")).Ask(column(), Value("From", date));
            Keep("date-none", "Without a date", "The date is not filled in.", "empty blank missing", T(GuideOp.Blank)).Ask(column());
        }

        // ---------- duplicates ----------

        static GuideAsk Keys(string label)
        {
            return ColumnList(label, null, t => t.Duplicates.Keys);
        }

        static GuideRecipe Repeats(string id, string title, string hint, string words, DuplicateKeep keep, bool count, bool all)
        {
            var recipe = Add(id, title, hint, words + " duplicates repeated double unique", t =>
            {
                t.AllColumns = all;
                t.Duplicates.Keep = keep;
                t.Duplicates.CountHeader = count ? "Times" : "";
            });
            return all ? recipe : recipe.Ask(Keys("Rows are the same when these are the same"));
        }

        static GuideAsk GroupKeys(string label)
        {
            return ColumnList(label, null, t => t.Group.Keys);
        }

        static void Duplicates()
        {
            Topic(GuideGroup.Duplicates, GuideTaskKind.Duplicates);
            Repeats("dup-rows", "Remove rows that are the same in every column", "One of each stays.", "delete exact full", DuplicateKeep.First, false, true);
            Repeats("dup-first", "One row for each ..., keep the first", "For example one row per customer.", "delete remove distinct", DuplicateKeep.First, false, false);
            Repeats("dup-last", "One row for each ..., keep the last", "The lowest row wins, such as the latest entry.", "delete remove distinct latest", DuplicateKeep.Last, false, false);
            _kind = GuideTaskKind.Group;
            Add("dup-newest", "One row for each ..., keep the newest date", "The whole row with the latest date stays.", "duplicates latest recent distinct unique", null)
                .Ask(GroupKeys("One row for each"), Column("Newest", GuideColumnType.Date, DateWords, t => t.PickBy, (t, name, a, b) => t.PickBy = name));
            Add("dup-oldest", "One row for each ..., keep the oldest date", "The whole row with the first date stays.", "duplicates earliest first distinct unique", t => t.PickSmallest = true)
                .Ask(GroupKeys("One row for each"), Column("Oldest", GuideColumnType.Date, DateWords, t => t.PickBy, (t, name, a, b) => t.PickBy = name));
            Add("dup-largest", "One row for each ..., keep the largest number", "The whole row with the highest value stays.", "duplicates highest most best distinct unique", null)
                .Ask(GroupKeys("One row for each"), Column("Largest", GuideColumnType.Number, AmountWords, t => t.PickBy, (t, name, a, b) => t.PickBy = name));
            Add("dup-smallest", "One row for each ..., keep the smallest number", "The whole row with the lowest value stays, such as the best price.", "duplicates lowest cheapest least distinct unique", t => t.PickSmallest = true)
                .Ask(GroupKeys("One row for each"), Column("Smallest", GuideColumnType.Number, PriceWords + " " + AmountWords, t => t.PickBy, (t, name, a, b) => t.PickBy = name));
            _kind = GuideTaskKind.Duplicates;
            Repeats("dup-show", "Show only the duplicates", "Every row that is there more than once, to check them.", "find list problem check", DuplicateKeep.DuplicatesOnly, false, false);
            Repeats("dup-show-count", "Show the duplicates, and how often", "With a column that counts them.", "find list number times check", DuplicateKeep.DuplicatesOnly, true, false);
            Repeats("dup-count", "One row for each ..., and how often it was there", "The first of each stays, with a count.", "number times frequency", DuplicateKeep.First, true, false);
            Repeats("dup-unique", "Keep only rows that are there once", "Everything that repeats goes away completely.", "single never", DuplicateKeep.UniqueOnly, false, false);
            Own("My own rule for duplicates", "What makes rows the same, and which of them stay.");
        }

        // ---------- totals ----------

        static SummaryValue Work(SummaryFunction function, string header)
        {
            return new SummaryValue { Function = function, Header = header };
        }

        static GuideAsk GroupBy(string label)
        {
            return Column(label, null, "customer category region department product type status name", t => t.Summary.GroupBy, (t, name, a, b) => t.Summary.GroupBy = name);
        }

        static GuideAsk PeriodDate()
        {
            return Column("Which date?", GuideColumnType.Date, "order invoice date sale", t => t.Summary.GroupBy, (t, name, a, b) => t.Summary.GroupBy = name);
        }

        // The column every value but the count of rows is worked out from.
        static GuideAsk Worked(string label, GuideColumnType? type, string words)
        {
            return Column(label, type, words, t => t.Summary.Values.Find(v => v.Function != SummaryFunction.CountRows).Column, (t, name, a, b) =>
            {
                foreach (var value in t.Summary.Values)
                    if (value.Function != SummaryFunction.CountRows)
                        value.Column = name;
            });
        }

        static GuideAsk Numbers(string label)
        {
            return Worked(label, GuideColumnType.Number, AmountWords);
        }

        static GuideRecipe Total(string id, string title, string hint, string words, SummarySort sort, bool totalRow, params SummaryValue[] values)
        {
            return Add(id, title, hint, words + " summarize pivot group per each", t =>
            {
                t.Summary.Sort = sort;
                t.Summary.TotalRow = totalRow;
                t.Summary.Values.AddRange(PipelineWork.Clone(new List<SummaryValue>(values)));
            });
        }

        static void PeriodTotals(GuidePeriod period, string per)
        {
            string id = period.ToString().ToLowerInvariant();
            Total("total-" + id, "Total per " + per, period == GuidePeriod.Weekday ? "Which days are the busiest." : "The sum of a number for each " + per + ".", "sum sumif date time sales", SummarySort.GroupAscending, period != GuidePeriod.Weekday, Work(SummaryFunction.Sum, ""))
                .Ask(PeriodDate(), Numbers("Add up")).Start += t => t.Period = period;
        }

        static void Totals()
        {
            Topic(GuideGroup.Totals, GuideTaskKind.Summarize);
            Total("total-each", "Total for each ...", "For example sales per customer, largest first, with a total at the end.", "sum sumif", SummarySort.ValueDescending, true, Work(SummaryFunction.Sum, "")).Ask(GroupBy("For each"), Numbers("Add up"));
            Total("count-each", "How many rows for each ...", "For example orders per customer, most first.", "count countif number times frequency", SummarySort.ValueDescending, true, Work(SummaryFunction.CountRows, "")).Ask(GroupBy("For each"));
            Total("total-count-each", "Total and number of rows for each ...", "For example sales and orders per customer.", "sum count", SummarySort.ValueDescending, true, Work(SummaryFunction.Sum, ""), Work(SummaryFunction.CountRows, "")).Ask(GroupBy("For each"), Numbers("Add up"));
            Total("average-each", "Average for each ...", "For example the average price per product.", "mean averageif", SummarySort.ValueDescending, false, Work(SummaryFunction.Average, "")).Ask(GroupBy("For each"), Numbers("Average of"));
            Total("range-each", "Smallest and largest for each ...", "For example the lowest and highest price per product.", "min max minimum maximum lowest highest", SummarySort.GroupAscending, false, Work(SummaryFunction.Min, ""), Work(SummaryFunction.Max, "")).Ask(GroupBy("For each"), Numbers("Numbers"));
            Total("dates-each", "First and last date for each ...", "For example the first and last order per customer.", "earliest latest oldest newest min max", SummarySort.GroupAscending, false, Work(SummaryFunction.Min, "First"), Work(SummaryFunction.Max, "Last")).Ask(GroupBy("For each"), Worked("Dates", GuideColumnType.Date, DateWords));
            Total("figures-each", "All figures for each ...", "Count, total, average, smallest and largest.", "statistics sum min max mean overview", SummarySort.GroupAscending, true, Work(SummaryFunction.CountRows, ""), Work(SummaryFunction.Sum, ""), Work(SummaryFunction.Average, ""), Work(SummaryFunction.Min, ""), Work(SummaryFunction.Max, ""))
                .Ask(GroupBy("For each"), Numbers("Numbers"));
            Total("different-each", "How many different ... for each ...", "For example different products per customer.", "distinct unique count", SummarySort.ValueDescending, false, Work(SummaryFunction.CountDistinct, "")).Ask(GroupBy("For each"), Worked("Count the different", null, "product item customer"));
            Total("top-each", "Top 10 by total", "The ten largest, such as the best customers. The number can be changed.", "best largest most ranking highest", SummarySort.ValueDescending, false, Work(SummaryFunction.Sum, ""))
                .Ask(GroupBy("For each"), Numbers("Add up"), TopAsk()).Start += t => t.Summary.Top = 10;
            Total("bottom-each", "Bottom 10 by total", "The ten smallest. The number can be changed.", "worst smallest least ranking lowest", SummarySort.ValueAscending, false, Work(SummaryFunction.Sum, ""))
                .Ask(GroupBy("For each"), Numbers("Add up"), TopAsk()).Start += t => t.Summary.Top = 10;
            PeriodTotals(GuidePeriod.Month, "month");
            PeriodTotals(GuidePeriod.Week, "week");
            PeriodTotals(GuidePeriod.Quarter, "quarter");
            PeriodTotals(GuidePeriod.Year, "year");
            PeriodTotals(GuidePeriod.Weekday, "day of the week");
            Total("count-month", "How many rows per month", "For example new orders each month.", "count date time number", SummarySort.GroupAscending, true, Work(SummaryFunction.CountRows, "")).Ask(PeriodDate()).Start += t => t.Period = GuidePeriod.Month;
            var split = Column("A column for each", null, "status month year type region", t => t.Summary.SplitBy, (t, name, a, b) => t.Summary.SplitBy = name);
            Total("pivot-total", "Table of totals: rows by columns", "For example customers down and regions across.", "cross matrix crosstab sum", SummarySort.GroupAscending, true, Work(SummaryFunction.Sum, "")).Ask(GroupBy("A row for each"), split, Numbers("Add up"));
            Total("pivot-count", "Table of counts: rows by columns", "For example orders per customer and status.", "cross matrix crosstab number", SummarySort.GroupAscending, true, Work(SummaryFunction.CountRows, "")).Ask(GroupBy("A row for each"), split);
            Total("pivot-month", "Table of totals: months by columns", "Months down, and a column for each value.", "cross matrix crosstab sum date", SummarySort.GroupAscending, true, Work(SummaryFunction.Sum, "")).Ask(PeriodDate(), split, Numbers("Add up")).Start += t => t.Period = GuidePeriod.Month;
            Total("total-all", "One grand total", "Total, average and number of rows of the whole sheet.", "sum everything overall", SummarySort.None, false, Work(SummaryFunction.Sum, ""), Work(SummaryFunction.Average, ""), Work(SummaryFunction.CountRows, "")).Ask(Numbers("Add up"));
            Add("profile", "What is in every column?", "How full each one is, how many different values, totals, smallest and largest.", "statistics quality overview check blank empty profile", t => t.Summary.Mode = SummarizeMode.ColumnProfile);

            _kind = GuideTaskKind.Group;
            Add("group-sum", "Merge repeated rows, adding up numbers", "One row for each, with the first value of the other columns.", "combine consolidate total sum duplicates", null)
                .Ask(GroupKeys("One row for each"), RuleColumns("Add up", GroupRule.Sum, GuideColumnType.Number));
            Add("group-list", "Merge repeated rows, listing their values", "One row for each, with all different values in one cell.", "combine consolidate textjoin join concatenate", null)
                .Ask(GroupKeys("One row for each"), RuleColumns("List the values of", GroupRule.JoinDistinct, null));
            Add("group-fill", "Merge repeated rows, filling their gaps", "One row for each, with the first value that is filled in.", "combine consolidate blanks duplicates complete", null).Ask(GroupKeys("One row for each"));
            Own("My own merge of rows", "One row for each, and a rule for every other column.");
            _kind = GuideTaskKind.Summarize;
            Own("My own totals", "Choose the groups, what to work out, the order and how many.");
        }

        static GuideAsk TopAsk()
        {
            return Number("How many?", t => t.Summary.Top == 0 ? "" : GuideCatalog.Text(t.Summary.Top), (t, text) =>
            {
                int top;
                t.Summary.Top = int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out top) ? top : 0;
            });
        }

        static GuideAsk RuleColumns(string label, GroupRule rule, GuideColumnType? type)
        {
            return ColumnList(label, type, t => t.Group.Columns.FindAll(c => c.Rule == rule).ConvertAll(c => c.Column), (t, names, a, b) => GuideTotals.SetRule(t, rule, names));
        }

        // ---------- sort ----------

        static GuideRecipe SortBy(string id, string title, string hint, string words, GuideColumnType? type, string guess, params bool[] down)
        {
            var recipe = Add(id, title, hint, words + " sort order", t =>
            {
                foreach (var one in down)
                    t.Sorts.Add(new SortKey { Descending = one });
            });
            for (var i = 0; i < down.Length; i++)
            {
                int at = i;
                recipe.Ask(Column(i == 0 ? "Sort by" : "then by", i == 0 ? type : null, i == 0 ? guess : "", t => t.Sorts[at].Column, (t, name, a, b) => t.Sorts[at].Column = name));
            }
            return recipe;
        }

        static void Sort()
        {
            Topic(GuideGroup.Sort, GuideTaskKind.Sort);
            SortBy("sort-az", "A to Z", "By a name or another text.", "alphabet ascending", null, "name customer", false);
            SortBy("sort-za", "Z to A", "By a name or another text, backwards.", "alphabet descending reverse", null, "name customer", true);
            SortBy("sort-large", "Largest first", "By a number.", "descending highest most", GuideColumnType.Number, AmountWords, true);
            SortBy("sort-small", "Smallest first", "By a number.", "ascending lowest least", GuideColumnType.Number, AmountWords, false);
            SortBy("sort-new", "Newest first", "By a date.", "descending latest recent", GuideColumnType.Date, DateWords, true);
            SortBy("sort-old", "Oldest first", "By a date, such as the most urgent.", "ascending earliest due", GuideColumnType.Date, DateWords, false);
            SortBy("sort-two", "By two columns", "For example by region, then by name. Both A to Z or smallest first.", "then second ascending", null, "", false, false);
            SortBy("sort-group-large", "By a group, then largest first", "For example each region with its best sales on top.", "then second descending", null, "region category department customer", false, true);
            Own("My own order", "Any number of columns, each up or down.");
        }

        // ---------- columns ----------

        static void Columns()
        {
            Topic(GuideGroup.Columns, GuideTaskKind.Columns);
            Add("columns-keep", "Keep only some columns", "Tick the ones you need; the others go away.", "select choose", null).Ask(ColumnList("Keep these", null,
                t => t.Columns.Columns.FindAll(c => c.Keep).ConvertAll(c => c.Source), (t, names, a, b) =>
                    t.Columns.Columns = AllNames(a).ConvertAll(n => new ArrangeColumn { Source = n, Keep = names.Contains(n) })));
            Add("columns-remove", "Remove some columns", "Tick the ones you do not need. New columns next time stay.", "delete drop hide", null).Ask(ColumnList("Remove these", null,
                t => t.Columns.Columns.ConvertAll(c => c.Source), (t, names, a, b) => t.Columns.Columns = names.ConvertAll(n => new ArrangeColumn { Source = n, Keep = false })));
            Add("columns-front", "Move columns to the front", "In the order you tick them. The others follow.", "first order arrange reorder", null).Ask(ColumnList("Put these first", null,
                t => t.Columns.Columns.ConvertAll(c => c.Source), (t, names, a, b) => t.Columns.Columns = names.ConvertAll(n => new ArrangeColumn { Source = n })));
            Add("columns-az", "Put the columns in order, A to Z", "By their names.", "sort alphabet arrange reorder", null).Settle = (t, x, a, b) =>
            {
                var names = AllNames(a);
                names.Sort(StringComparer.CurrentCultureIgnoreCase);
                t.Columns.Columns = names.ConvertAll(n => new ArrangeColumn { Source = n });
            };
            Add("columns-empty", "Remove the empty columns", "The ones without any value in this file. They are fixed now: another file loses the same ones.", "blank delete drop clean", null).Settle = (t, x, a, b) =>
            {
                t.Columns.Columns.Clear();
                for (var i = 0; i < a.Columns.Count; i++)
                    if (GuideWork.Sample(a, i).Length == 0 && ExcelFile.UniqueValues(a, i).Length == 0)
                        t.Columns.Columns.Add(new ArrangeColumn { Source = ExcelColumns.StableName(a, i), Keep = false });
            };
            var rename = Add("columns-rename", "Rename columns", "Type the new names; the others stay.", "header title change label", null);
            rename.Full = true;
            Own("My own columns: choose, order and rename", "Everything about columns in one place.");
        }

        // ---------- clean up ----------

        static GuideRecipe Tidy(string id, string title, string hint, string words, bool all, Action<CleanTextSettings> set)
        {
            var recipe = Add(id, title, hint, words, t =>
            {
                t.AllColumns = all;
                t.Clean.Trim = t.Clean.CollapseSpaces = t.Clean.RemoveNonPrinting = false;
                set(t.Clean);
            });
            return all ? recipe : recipe.Ask(ColumnList("In these columns", null, t => t.Clean.Columns));
        }

        static void Clean()
        {
            Topic(GuideGroup.Clean, GuideTaskKind.Clean);
            Tidy("clean-all", "Tidy the whole sheet", "Extra spaces, hidden characters and line breaks, in every column.", "trim fix everything spaces", true, c => c.Trim = c.CollapseSpaces = c.RemoveNonPrinting = c.RemoveLineBreaks = c.EmptyToBlank = true);
            Tidy("clean-all-numbers", "Tidy the whole sheet, and fix numbers", "Spaces, hidden characters and line breaks go, and numbers stored as text become numbers. Codes such as 007 become 7.", "trim fix everything convert", true, c => c.Trim = c.CollapseSpaces = c.RemoveNonPrinting = c.RemoveLineBreaks = c.EmptyToBlank = c.TextToNumber = true);
            Tidy("clean-spaces", "Remove extra spaces", "At the start, at the end and double ones, in every column.", "trim blanks whitespace", true, c => c.Trim = c.CollapseSpaces = true);
            Tidy("clean-numbers", "Turn text into numbers", "For numbers Excel will not add up.", "convert stored value green triangle", false, c => c.Trim = c.TextToNumber = c.RemoveNonPrinting = true);
            Tidy("clean-lines", "Put text on one line", "Line breaks inside cells become spaces, in every column.", "wrap enter newline breaks", true, c => c.RemoveLineBreaks = c.CollapseSpaces = true);
            Tidy("clean-hidden", "Remove hidden characters", "The invisible ones that come with copied data, in every column.", "invisible nonprinting web copy", true, c => c.RemoveNonPrinting = true);
            Tidy("clean-blank", "Empty the cells that only hold spaces", "They look empty but are not.", "blank whitespace", true, c => c.EmptyToBlank = true);
            Tidy("clean-names", "Capitalise Names Like This", "Each word starts with a capital, and extra spaces go.", "proper case title uppercase capitals", false, c =>
            {
                c.Trim = c.CollapseSpaces = true;
                c.Case = TextCase.Proper;
            });
            Tidy("clean-upper", "UPPER CASE", "For example for codes.", "capitals uppercase case", false, c => c.Case = TextCase.Upper);
            Tidy("clean-lower", "lower case", "For example for email addresses.", "lowercase small case capitals", false, c => c.Case = TextCase.Lower);
            Tidy("clean-sentence", "First letter only", "Like a sentence.", "sentence case capitals", false, c => c.Case = TextCase.Sentence);
            Own("My own clean-up", "Pick each thing to clean, and where.");
        }

        // ---------- calculate ----------

        static GuideRecipe Math2(string id, string title, string hint, string words, string header, GuideMath math, GuideAsk left, GuideAsk right)
        {
            return Add(id, title, hint, words + " math calculate", t =>
            {
                t.Calc.Header = header;
                t.Calc.Math = math;
            }).Ask(left, right, NewName());
        }

        // A formula made from the first two answers, which may be columns or a number.
        static GuideRecipe Formula(string id, string title, string hint, string words, string header, Func<GuideTask, DataTable, string> build, params GuideAsk[] asks)
        {
            var recipe = Add(id, title, hint, words, t =>
            {
                t.Calc.Header = header;
                t.Calc.Type = GuideCalcType.Formula;
            }).Ask(asks).Ask(NewName());
            recipe.Settle = (t, x, a, b) =>
            {
                // Something is still to be chosen; the page says what.
                try { t.Calc.Formula = build(t, a); }
                catch (InvalidOperationException) { t.Calc.Formula = ""; }
            };
            return recipe;
        }

        static string A(GuideTask task, DataTable here)
        {
            return GuideFormulas.Ref(here, task.Calc.Left.Text);
        }

        static string B(GuideTask task, DataTable here)
        {
            double number;
            if (task.Calc.Right.Kind == GuideOperandKind.Value && !GuideFormulas.IsNumber(task.Calc.Right.Text, out number))
                throw new InvalidOperationException("Enter a number.");
            return GuideFormulas.Operand(here, task.Calc.Right);
        }

        static string Sum(GuideTask task, DataTable here)
        {
            return string.Join(" + ", task.Calc.Parts.ConvertAll(p => GuideFormulas.ZeroIfBlank(p, GuideFormulas.Operand(here, p))).ToArray());
        }

        static GuideAsk Parts(string label, GuideColumnType? type)
        {
            return ColumnList(label, type, t => t.Calc.Parts.ConvertAll(p => p.Text), (t, names, a, b) => t.Calc.Parts = names.ConvertAll(C));
        }

        // One text when a condition is true, another when it is not.
        static GuideRecipe Label(string id, string title, string hint, string words, string header, string then, string otherwise, GuideTest test, params GuideAsk[] asks)
        {
            return Add(id, title, hint, words + " if then else label flag", t =>
            {
                t.Calc.Header = header;
                t.Calc.Type = GuideCalcType.If;
                t.Calc.Tests.Add(PipelineWork.Clone(test));
                t.Calc.Then = V(then);
                t.Calc.Else = V(otherwise);
            }).Ask(asks).Ask(Type("Then show", t => t.Calc.Then.Text, (t, text) => t.Calc.Then = V(text)), Type("otherwise show", t => t.Calc.Else.Text, (t, text) => t.Calc.Else = V(text)), NewName());
        }

        static void Numbers()
        {
            const GuideColumnType number = GuideColumnType.Number;
            Topic(GuideGroup.Numbers, GuideTaskKind.Calculate);
            Math2("calc-times", "Quantity x price", "Multiply two columns.", "times product amount", "Amount", GuideMath.Multiply, Left("Quantity", number, QuantityWords), Right("times", number, PriceWords));
            Math2("calc-plus", "Add two columns", "An empty cell counts as 0.", "plus sum total", "Sum", GuideMath.Add, Left("Column", number, ""), Right("plus", number, ""));
            Formula("calc-sum", "Add up several columns", "Tick any number of columns. An empty cell counts as 0.", "plus sum total row", "Total", (t, a) => "ROUND(" + Sum(t, a) + ", 10)", Parts("Add up", number));
            Formula("calc-average", "Average of several columns", "Empty cells do not count.", "mean row", "Average", (t, a) => "ROUND((" + Sum(t, a) + ") / (" +
                string.Join(" + ", t.Calc.Parts.ConvertAll(p => "IF(ISBLANK(" + GuideFormulas.Operand(a, p) + "), 0, 1)").ToArray()) + "), 2)", Parts("Average of", number));
            Math2("calc-minus", "Subtract two columns", "For example revenue minus cost. An empty cell counts as 0.", "minus difference profit", "Difference", GuideMath.Subtract, Left("Column", number, "revenue sales price"), Right("minus", number, "cost"));
            Math2("calc-divide", "Divide two columns", "For example the amount per unit.", "per unit ratio average", "Per unit", GuideMath.Divide, Left("Column", number, "amount total cost"), Right("divided by", number, QuantityWords));
            Math2("calc-factor", "Multiply by a fixed number", "For example an exchange rate.", "times convert currency rate factor", "Converted", GuideMath.Multiply, Left("Column", number, AmountWords), RightNumber("times"));
            Math2("calc-add-tax", "Add a percentage", "The price with tax or a raise.", "tax vat gross increase plus markup", "With tax", GuideMath.AddPercent, Left("Column", number, "net " + PriceWords + " " + AmountWords), RightNumber("plus %"));
            Math2("calc-tax", "Work out a percentage of it", "Only the tax, fee or commission itself.", "tax vat commission fee part", "Tax", GuideMath.PercentOf, Left("Column", number, "net " + PriceWords + " " + AmountWords), RightNumber("%"));
            Math2("calc-discount", "Take off a percentage", "The price after a discount.", "discount rebate reduction sale minus", "After discount", GuideMath.TakePercent, Left("Column", number, PriceWords + " " + AmountWords), RightNumber("minus %"));
            Formula("calc-without-tax", "Take the tax out of a price", "From a price with tax to the price without it.", "tax vat net gross excluding", "Without tax", (t, a) => "ROUND(" + A(t, a) + " / (1 + " + B(t, a) + " / 100), 2)", Left("Price with tax", number, "gross " + PriceWords + " " + AmountWords), RightNumber("Tax in %"));
            Math2("calc-share", "One column as a % of another", "For example done out of planned.", "percentage ratio progress", "%", GuideMath.ShareOf, Left("Column", number, "actual done"), Right("as a % of", number, "target budget plan total"));
            Formula("calc-change", "Change in %", "From an old number to a new one.", "percentage growth increase decrease difference", "Change %", (t, a) => "ROUND((" + B(t, a) + " - " + A(t, a) + ") / " + A(t, a) + " * 100, 1)", Left("Old number", number, "old previous last before"), Right("New number", number, "new current this after"));
            Formula("calc-margin", "Profit margin in %", "What is left of the price after the cost.", "percentage profit markup gross", "Margin %", (t, a) => "ROUND((" + A(t, a) + " - " + B(t, a) + ") / " + A(t, a) + " * 100, 1)", Left("Price", number, "price sales revenue"), Right("Cost", number, "cost purchase"));
            Add("calc-round", "Round a number", "To as many decimals as you like.", "decimals whole", t =>
            {
                t.Calc.Header = "Rounded";
                t.Calc.Math = GuideMath.Multiply;
                t.Calc.Right = V("1");
            }).Ask(Left("Column", number, AmountWords), Number("Decimals", t => t.Calc.Round < 0 ? "" : GuideCatalog.Text(t.Calc.Round), (t, text) =>
            {
                int digits;
                if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out digits) && digits <= 10)
                    t.Calc.Round = digits;
            }), NewName());
            Formula("calc-absolute", "Without the minus sign", "-5 becomes 5.", "absolute positive negative", "Amount", (t, a) => "IF(" + A(t, a) + " < 0, 0 - " + A(t, a) + ", " + A(t, a) + ")", Left("Column", number, AmountWords));
            Label("if-limit", "Label by a limit", "For example Big from 1000, otherwise Small.", "size class category large small", "Size", "Big", "Small", T(GuideOp.AtLeast, ""), TestColumn("If", number, AmountWords), Value("is at least", number));
            Label("if-value", "Yes or No by a value", "Yes for the values you tick.", "status check", "Check", "Yes", "No", T(GuideOp.OneOf), TestColumn("If", null, "status state"), Ticks("is one of"));
            Label("if-contains", "Label by a word", "For example Transport for descriptions with taxi.", "category search text contains", "Label", "Yes", "No", T(GuideOp.Contains, ""), TestColumn("If", null, "description name"), Value("contains", GuideColumnType.Text));
            Label("if-filled", "Filled in or missing", "Says whether a cell has a value.", "blank empty check", "Filled in", "Missing", "OK", T(GuideOp.Blank), TestColumn("If this is empty", null, ""));
            Label("if-same", "Two columns: same or different", "For example ordered and delivered.", "compare equal match check", "Check", "Same", "Different", new GuideTest { Op = GuideOp.Is, UseColumn = true }, TestColumn("If", null, ""), TestOther("is the same as", null, ""));
            Add("if-empty", "Replace empty cells by a text", "A copy of the column, with your text where it is empty.", "blank default missing fill if", t =>
            {
                t.Calc.Header = "Filled";
                t.Calc.Type = GuideCalcType.If;
                t.Calc.Tests.Add(T(GuideOp.Blank));
                t.Calc.Then = V("Unknown");
            }).Ask(Column("Column", null, "", t => t.Calc.Tests[0].Column, (t, name, a, b) =>
            {
                t.Calc.Tests[0].Column = name;
                t.Calc.Else = C(name);
            }), Type("When empty show", t => t.Calc.Then.Text, (t, text) => t.Calc.Then = V(text)), NewName());
            Own("My own calculation", "Math, dates, text, if / then / else or a formula.");
        }

        // ---------- dates ----------

        static GuideRecipe DateOf(string id, string title, string hint, string words, string header, GuideDate date, params GuideAsk[] more)
        {
            return Add(id, title, hint, words + " date", t =>
            {
                t.Calc.Header = header;
                t.Calc.Type = GuideCalcType.Date;
                t.Calc.Date = date;
            }).Ask(Left("Date", GuideColumnType.Date, "start " + DateWords)).Ask(more).Ask(NewName());
        }

        static GuideAsk Amount(string label)
        {
            return Number(label, t => GuideCatalog.Text(t.Calc.Amount), (t, text) =>
            {
                int amount;
                if (int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out amount) && Math.Abs((long)amount) <= 100000)
                    t.Calc.Amount = amount;
            });
        }

        // Blank for a cell without a date.
        static GuideRecipe FromDate(string id, string title, string hint, string words, string header, string guess, Func<string, string> build)
        {
            return Formula(id, title, hint, words + " date", header, (t, a) => "IF(" + GuideFormulas.IsDateCell(A(t, a)) + ", " + build(A(t, a)) + ", \"\")", Left("Date", GuideColumnType.Date, guess));
        }

        static void DateMath()
        {
            const GuideColumnType date = GuideColumnType.Date;
            Topic(GuideGroup.DateMath, GuideTaskKind.Calculate);
            Add("date-days", "Days between two dates", "For example from order to delivery.", "duration difference count length", t =>
            {
                t.Calc.Header = "Days";
                t.Calc.Type = GuideCalcType.Date;
                t.Calc.Date = GuideDate.DaysBetween;
            }).Ask(Left("From", date, "start from order invoice"), Right("to", date, "end to delivery due paid"), NewName());
            FromDate("date-age", "Days since a date", "How old something is today.", "age ago old until today", "Days ago", "created order invoice start date", x => "$Today - " + x);
            FromDate("date-left", "Days left until a date", "Below zero when it has passed.", "remaining countdown due deadline until", "Days left", DateWords, x => x + " - $Today");
            FromDate("date-status", "Overdue or on time", "Overdue when the date is before today.", "late status due deadline check", "Status", DateWords, x => "IF(" + x + " < $Today, \"Overdue\", \"On time\")");
            FromDate("date-years", "Age in years", "Whole years until today, such as from a birthday.", "birthday birth old anniversary service", "Years", "birthday birth born hired start", x =>
                "YEAR($Today) - YEAR(" + x + ") - IF(MONTH($Today) * 100 + DAY($Today) < MONTH(" + x + ") * 100 + DAY(" + x + "), 1, 0)");
            DateOf("date-add-days", "Add days to a date", "For example when a payment is due. A minus goes back.", "due deadline term plus later", "Due date", GuideDate.AddDays, Amount("Days")).Start += t => t.Calc.Amount = 30;
            DateOf("date-add-months", "Add months to a date", "For example when a contract ends. A minus goes back.", "end renewal plus later", "End date", GuideDate.AddMonths, Amount("Months")).Start += t => t.Calc.Amount = 12;
            DateOf("date-year", "Year", "Only the year of a date.", "extract part", "Year", GuideDate.Year);
            DateOf("date-month", "Year and month", "Like 2026-01, which sorts well.", "extract part period", "Month", GuideDate.YearMonth);
            DateOf("date-month-name", "Month name", "Like January.", "extract part", "Month", GuideDate.MonthName);
            FromDate("date-quarter", "Quarter", "Like 2026-Q1.", "extract part period", "Quarter", DateWords, x => "YEAR(" + x + ") & \"-Q\" & ROUND((MONTH(" + x + ") + 1) / 3)");
            DateOf("date-weekday", "Day of the week", "Like Monday.", "extract part name", "Weekday", GuideDate.WeekdayName);
            DateOf("date-monday", "Monday of that week", "To group by week.", "start first extract", "Week from", GuideDate.StartOfWeek);
            DateOf("date-month-start", "First day of the month", "To group by month.", "start beginning", "Month start", GuideDate.StartOfMonth);
            DateOf("date-month-end", "Last day of the month", "For example for closing dates.", "end closing", "Month end", GuideDate.EndOfMonth);
            Add("date-stamp", "Today's date in every row", "The day you run it.", "date stamp now export", t =>
            {
                t.Calc.Header = "Date";
                t.Calc.Type = GuideCalcType.Same;
                t.Calc.Left = Today();
            }).Ask(NewName());
        }

        // ---------- text ----------

        static GuideRecipe Join(string id, string title, string hint, string words, string separator, string header)
        {
            return Add(id, title, hint, words + " combine concatenate merge", t =>
            {
                t.Combine.Separator = separator;
                t.Combine.Header = header;
            }).Ask(ColumnList("Join these, in the order you tick them", null, t => t.Combine.Columns), Type("Name of the new column", t => t.Combine.Header, (t, text) => t.Combine.Header = text));
        }

        static GuideRecipe Split(string id, string title, string hint, string words, string separator, int parts, string guess, params string[] headers)
        {
            return Add(id, title, hint, words + " separate divide columns", t =>
            {
                t.Split.Delimiter = separator;
                t.Split.MaxParts = parts;
                t.Split.Headers.AddRange(headers);
            }).Ask(Column("Split", null, guess, t => t.Split.Column, (t, name, a, b) => t.Split.Column = name));
        }

        static GuideRecipe PartOf(string id, string title, string hint, string words, string header, GuideText part, params GuideAsk[] more)
        {
            return Add(id, title, hint, words + " text extract", t =>
            {
                t.Calc.Header = header;
                t.Calc.Type = GuideCalcType.TextPart;
                t.Calc.Text = part;
            }).Ask(Left("Column", null, "")).Ask(more).Ask(NewName());
        }

        static GuideAsk Count(string label, Func<GuideTask, int> get, Action<GuideTask, int> set)
        {
            return Number(label, t => GuideCatalog.Text(get(t)), (t, text) =>
            {
                int count;
                if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out count) && count > 0 && count <= 32767)
                    set(t, count);
            });
        }

        static void Texts()
        {
            Topic(GuideGroup.Text, GuideTaskKind.Combine);
            Join("join-space", "Join columns with a space", "For example first and last name.", "full name", " ", "Full name");
            Join("join-comma", "Join columns with commas", "For example street, city and country.", "address list", ", ", "Address");
            Join("join-dash", "Join columns with a dash", "For example to make one code or key.", "key code id reference", "-", "Key");
            Join("join-lines", "Join columns on separate lines", "Each value on its own line in one cell.", "address label newline", "\\n", "Address");
            Join("join-none", "Join columns with nothing between", "One value right after the other.", "key code id", "", "Key");
            _kind = GuideTaskKind.Split;
            Split("split-name", "Split a full name", "Into first name and the rest, at the first space.", "first last surname", " ", 2, "name", "First name", "Last name");
            Split("split-email", "Split an email address", "Into the name and the company part, at the @.", "domain company mail", "@", 2, "email mail", "Email name", "Email domain");
            Split("split-comma", "Split at each comma", "As many columns as needed.", "csv list", ",", 0, "");
            Split("split-space", "Split at each space", "Each word in its own column.", "words", " ", 0, "");
            Split("split-dash", "Split at each dash", "For example a code like AB-12-X.", "code hyphen", "-", 0, "code sku");
            Split("split-semicolon", "Split at each semicolon", "As many columns as needed.", "csv list", ";", 0, "");
            Split("split-slash", "Split at each slash", "For example a path or a category like Food/Fruit.", "path category", "/", 0, "category path");
            Split("split-lines", "Split at each line break", "Every line of a cell in its own column.", "newline enter address", "\\n", 0, "address");
            Split("split-widths", "Split by length", "For example 3,5,2 for three parts.", "fixed width characters", "", 0, "code")
                .Ask(Type("Length of each part", t => t.Split.Widths, (t, text) => t.Split.Widths = text)).Start += t =>
                {
                    t.Split.Mode = SplitMode.FixedWidths;
                    t.Split.Widths = "3";
                };
            _kind = GuideTaskKind.Calculate;
            var length = Count("How many characters?", t => t.Calc.Count, (t, n) => t.Calc.Count = n);
            PartOf("text-first", "First characters", "For example the first 3 of a code.", "left start prefix", "Start", GuideText.First, length);
            PartOf("text-last", "Last characters", "For example the last 4 of a number.", "right end suffix", "End", GuideText.Last, length);
            PartOf("text-middle", "Characters from the middle", "From a place on, as many as you say.", "mid substring", "Part", GuideText.Middle, Count("Starting at character", t => t.Calc.Start, (t, n) => t.Calc.Start = n), length);
            PartOf("text-first-word", "First word", "Everything before the first space.", "left start", "First word", GuideText.FirstWord);
            PartOf("text-last-word", "Last word", "Everything after the last space.", "right end surname", "Last word", GuideText.LastWord);
            PartOf("text-replace", "Find and replace", "Every time it is there.", "substitute change swap", "Replaced", GuideText.Replace, Type("Replace", t => t.Calc.Find, (t, text) => t.Calc.Find = text), Type("with", t => t.Calc.ReplaceWith, (t, text) => t.Calc.ReplaceWith = text));
            PartOf("text-remove", "Remove a word or character", "Every time it is there.", "delete substitute strip", "Cleaned", GuideText.Replace, Type("Remove", t => t.Calc.Find, (t, text) => t.Calc.Find = text));
            PartOf("text-no-digits", "Remove the digits", "Only the letters and symbols stay.", "numbers delete strip", "Without digits", GuideText.NoDigits);
            PartOf("text-no-symbols", "Remove the symbols", "Only letters, digits and spaces stay, such as for phone numbers.", "dash punctuation delete strip phone", "Without symbols", GuideText.NoSymbols);
            PartOf("text-length", "Count the characters", "To find codes that are too long or too short.", "len length check", "Length", GuideText.Length);
            Add("text-prefix", "Put a text before every value", "For example INV- before a number.", "prefix add start", t =>
            {
                t.Calc.Header = "New value";
                t.Calc.Type = GuideCalcType.JoinText;
                t.Calc.Parts.AddRange(new[] { V(""), C("") });
            }).Ask(Column("Column", null, KeyWords, t => t.Calc.Parts[1].Text, (t, name, a, b) => t.Calc.Parts[1] = C(name)), Type("Text before it", t => t.Calc.Parts[0].Text, (t, text) => t.Calc.Parts[0] = V(text)), NewName());
            Add("text-suffix", "Put a text after every value", "For example a unit such as kg.", "suffix add end unit", t =>
            {
                t.Calc.Header = "New value";
                t.Calc.Type = GuideCalcType.JoinText;
                t.Calc.Parts.AddRange(new[] { C(""), V("") });
            }).Ask(Column("Column", null, "", t => t.Calc.Parts[0].Text, (t, name, a, b) => t.Calc.Parts[0] = C(name)), Type("Text after it", t => t.Calc.Parts[1].Text, (t, text) => t.Calc.Parts[1] = V(text)), NewName());
            Add("text-fixed", "The same value in every row", "For example a source or a department.", "constant fixed column add", t =>
            {
                t.Calc.Header = "Source";
                t.Calc.Type = GuideCalcType.Same;
                t.Calc.Left = V("");
            }).Ask(Type("Value", t => t.Calc.Left.Text, (t, text) => t.Calc.Left = V(text)), NewName());
            _kind = GuideTaskKind.Combine;
            Own("My own way to join columns", "Any text between them, and what happens with empty cells.");
            _kind = GuideTaskKind.Split;
            Own("My own way to split a column", "Any separator, how many columns and their names.");
        }

        // ---------- colours ----------

        static GuideMark Mark(GuideMarkKind kind, string color, params GuideTest[] tests)
        {
            return new GuideMark { Kind = kind, Style = new CellStyle { Fill = NamedColors.ToHex(color) }, Tests = new List<GuideTest>(tests) };
        }

        static GuideAsk Color(string label, int mark = 0)
        {
            return new GuideAsk { Kind = GuideAskKind.Color, Label = label, Mark = t => t.Marks[mark] };
        }

        static GuideRecipe Paint(string id, string title, string hint, string words, params GuideMark[] marks)
        {
            return Add(id, title, hint, words + " colour color highlight mark conditional", t => t.Marks.AddRange(PipelineWork.Clone(new List<GuideMark>(marks))));
        }

        static GuideRecipe PaintByOther(string id, string title, string hint, string words, params GuideMark[] marks)
        {
            var recipe = Paint(id, title, hint, words + " other file compare", marks).Ask(Match());
            recipe.Start += t => t.WithOther = true;
            return recipe;
        }

        // Cells of ticked columns, each for itself.
        static GuideMark Cells(string color, GuideTest test)
        {
            test.Column = GuideStyles.CellName;
            return Mark(GuideMarkKind.Cells, color, test);
        }

        static GuideAsk CellColumns(string label, GuideColumnType? type)
        {
            return ColumnList(label, type, t => new List<string>(t.Marks[0].Columns), (t, names, a, b) => t.Marks.ForEach(m => m.Columns = new List<string>(names)));
        }

        static void Colours()
        {
            const GuideColumnType number = GuideColumnType.Number;
            const GuideColumnType date = GuideColumnType.Date;
            Topic(GuideGroup.Colours, GuideTaskKind.Highlight);
            Paint("color-values", "Rows with the values I tick", "For example every late order.", "status", Mark(GuideMarkKind.When, "Light yellow", T(GuideOp.OneOf))).Ask(TestColumn("Column", null, "status state"), Ticks("Colour these"), Color("Colour"));
            var each = Paint("color-each", "A colour for each value", "For example one per status. The colours are chosen for you.", "status category legend", new GuideMark { Kind = GuideMarkKind.EachValue });
            each.Ask(Column("Column", null, "status state category type", t => t.Marks[0].Column, (t, name, a, b) =>
            {
                t.Marks[0].Column = name;
                GuideStyles.FillColors(t.Marks[0], a);
            }));
            Paint("color-contains", "Rows that contain a text", "The text may be anywhere in the cell.", "search find word", Mark(GuideMarkKind.When, "Light yellow", T(GuideOp.Contains, ""))).Ask(TestColumn("Column", null, "description name"), Value("Contains", GuideColumnType.Text), Color("Colour"));
            Paint("color-above", "Numbers above a limit", "Only the cells themselves.", "more greater high over", Cells("Light green", T(GuideOp.AtLeast, ""))).Ask(CellColumns("In these columns", number), Value("At least", number), Color("Colour"));
            Paint("color-below", "Numbers below a limit", "Only the cells themselves, such as low stock.", "less smaller low under", Cells("Light red", T(GuideOp.AtMost, ""))).Ask(CellColumns("In these columns", number), Value("At most", number), Color("Colour"));
            var negative = Cells("", T(GuideOp.Less, "0"));
            negative.Style = new CellStyle { FontColor = NamedColors.ToHex("Red") };
            Paint("color-negative", "Negative numbers in red", "Red text for everything below zero.", "minus loss zero", negative).Ask(CellColumns("In these columns", number));
            Paint("color-lights", "Traffic lights", "Green from a good value on, yellow from an acceptable one, red below that.", "red yellow green rating score kpi",
                Cells("Light red", T(GuideOp.NotBlank)), Cells("Light yellow", T(GuideOp.AtLeast, "")), Cells("Light green", T(GuideOp.AtLeast, "")))
                .Ask(CellColumns("In these columns", number), Value("Green from", number, 2), Value("Yellow from", number, 1));
            Paint("color-empty", "Empty cells", "To see what is still missing.", "blank missing incomplete", Cells("Light yellow", T(GuideOp.Blank))).Ask(CellColumns("In these columns", null), Color("Colour"));
            Paint("color-duplicates", "Repeated values", "Every row whose values are there more than once.", "duplicates double twice", Mark(GuideMarkKind.Duplicates, "Light orange")).Ask(ColumnList("Repeated in", null, t => t.Marks[0].Keys), Color("Colour"));
            Paint("color-overdue", "Overdue dates", "The whole row, when the date is before today.", "late past expired deadline", Mark(GuideMarkKind.When, "Light red", T(GuideOp.BeforeToday))).Ask(TestColumn("Which date?", date, DateWords), Color("Colour"));
            Paint("color-due", "Overdue in red, due soon in yellow", "Soon is within the days you say.", "late deadline upcoming next", Mark(GuideMarkKind.When, "Light red", T(GuideOp.BeforeToday)), Mark(GuideMarkKind.When, "Light yellow", T(GuideOp.NextDays, "7")))
                .Ask(TestColumn("Which date?", date, DateWords), Days("Due in the next ... days", 1));
            Paint("color-differ", "Two columns that are different", "For example ordered and delivered.", "compare not equal mismatch", Mark(GuideMarkKind.When, "Light red", new GuideTest { Op = GuideOp.IsNot, UseColumn = true })).Ask(TestColumn("Column", null, ""), TestOther("is not the same as", null, ""), Color("Colour"));
            var cells = Mark(GuideMarkKind.Differs, "Light red");
            cells.Target = GuideMarkTarget.Differing;
            PaintByOther("color-a-only", "In A, not in B", "Rows of A the other file does not have.", "missing", Mark(GuideMarkKind.NoMatch, "Light red")).Ask(Color("Colour"));
            PaintByOther("color-both", "In both A and B", "Rows of A the other file has too.", "common same found", Mark(GuideMarkKind.HasMatch, "Light green")).Ask(Color("Colour"));
            PaintByOther("color-in-out", "Green when in B, red when not", "Every row of A gets a colour.", "found missing check", Mark(GuideMarkKind.HasMatch, "Light green"), Mark(GuideMarkKind.NoMatch, "Light red"));
            PaintByOther("color-changed", "Cells that differ from B", "In every column both files have.", "changed difference values", cells).Ask(Color("Colour"));
            PaintByOther("color-changed-new", "Changed cells red, new rows green", "A against an older file B.", "difference values missing version", Mark(GuideMarkKind.NoMatch, "Light green"), cells);
            PaintByOther("color-changed-rows", "Rows that differ from B", "The whole row, when any value is different.", "changed difference values", Mark(GuideMarkKind.Differs, "Light yellow")).Ask(Color("Colour"));
            PaintByOther("color-several", "In B several times", "Rows of A that match more than one row of B.", "duplicates multiple", Mark(GuideMarkKind.SeveralMatches, "Light orange")).Ask(Color("Colour"));
            Own("My own colours", "Any number of rules, looks, single cells and formulas.");
        }

        // ---------- format ----------

        static GuideRecipe Look(string id, string title, string hint, string words, Action<FormatSheetSettings> set)
        {
            return Add(id, title, hint, words + " format style layout", t =>
            {
                t.Format.StyleHeader = t.Format.FreezeHeader = t.Format.AutoFilter = t.Format.AutoFit = false;
                set(t.Format);
            });
        }

        static Action<FormatSheetSettings> Table(string header, string text, string band, bool borders)
        {
            return f =>
            {
                f.StyleHeader = f.FreezeHeader = f.AutoFilter = f.AutoFit = true;
                f.Header = new CellStyle { Bold = true, Fill = header, FontColor = NamedColors.ToHex(text), Border = CellBorder.Thin };
                f.BandRows = band.Length > 0;
                if (f.BandRows)
                    f.BandFill = band;
                if (borders)
                    f.DataRows = new CellStyle { Border = CellBorder.Thin };
            };
        }

        static GuideRecipe Cells(string id, string title, string hint, string words, GuideColumnType? type, CellStyle style)
        {
            return Look(id, title, hint, words + " number cells column", f => { }).Ask(ColumnList("In these columns", type, t => t.Format.Columns.ConvertAll(c => c.Column),
                (t, names, a, b) => t.Format.Columns = names.ConvertAll(n => new ColumnFormat { Column = n, Style = style.Copy() })));
        }

        static void Format()
        {
            const GuideColumnType number = GuideColumnType.Number;
            const GuideColumnType date = GuideColumnType.Date;
            Topic(GuideGroup.Format, GuideTaskKind.Format);
            Look("format-ready", "Ready to share", "Bold header that stays in view, filter buttons and fitting widths.", "table nice default", Table("#D9E1F2", "", "", false));
            Look("format-blue", "Blue table", "Blue header with white text and light stripes.", "banded stripes nice", Table("#0070C0", "White", "#DDEBF7", false));
            Look("format-green", "Green table", "Green header with white text and light stripes.", "banded stripes nice", Table("#00803C", "White", "#E2F0D9", false));
            Look("format-grey", "Grey table", "Dark header with white text and grey stripes.", "gray black banded stripes nice", Table("#404040", "White", "#F2F2F2", false));
            Look("format-grid", "Grid with borders", "Bold header and a thin line around every cell.", "lines table", Table("#D9D9D9", "", "", true));
            Look("format-print", "For printing", "Borders and fitting widths, without colours or filter buttons.", "paper plain lines", f =>
            {
                f.StyleHeader = f.AutoFit = true;
                f.Header = new CellStyle { Bold = true, Border = CellBorder.Thin };
                f.DataRows = new CellStyle { Border = CellBorder.Thin };
            });
            Look("format-stripes", "Stripes only", "Every second row in light grey.", "banded shade rows", f => f.BandRows = true);
            Look("format-fit", "Fit the column widths", "Every column as wide as its contents.", "autofit size", f => f.AutoFit = true);
            Look("format-freeze", "Keep the header in view", "It stays when you scroll down.", "freeze panes top row", f => f.FreezeHeader = true);
            Look("format-freeze-both", "Keep the header and first column in view", "They stay when you scroll.", "freeze panes left", f =>
            {
                f.FreezeHeader = true;
                f.FreezeColumns = 1;
            });
            Look("format-filter", "Filter buttons", "On every column of the header.", "autofilter arrows", f => f.AutoFilter = true);
            Look("format-rtl", "Right-to-left sheet", "For Arabic or Hebrew.", "arabic hebrew direction", f => f.RightToLeft = true);
            Cells("format-money", "Amounts: 1,234.50", "With thousands and two decimals.", "money currency decimals price", number, new CellStyle { NumberFormat = "#,##0.00" });
            Cells("format-euro", "Euro: 1,234.50 \u20AC", "With the euro sign.", "money currency price eur", number, new CellStyle { NumberFormat = "#,##0.00 \"\u20AC\"" });
            Cells("format-dollar", "Dollar: $1,234.50", "With the dollar sign.", "money currency price usd", number, new CellStyle { NumberFormat = "\"$\"#,##0.00" });
            Cells("format-whole", "Whole numbers: 1,235", "Without decimals.", "integer thousands round", number, new CellStyle { NumberFormat = "#,##0" });
            Cells("format-percent", "Percent: 0.12 as 12%", "For shares stored as 0.12.", "percentage", number, new CellStyle { NumberFormat = "0%" });
            Cells("format-percent-sign", "Percent: 12 as 12.0%", "For percentages stored as 12, such as the ones calculated here.", "percentage", number, new CellStyle { NumberFormat = "0.0\"%\"" });
            Cells("format-negative", "Negative numbers in red", "-5.00 in red, with two decimals.", "minus loss money", number, new CellStyle { NumberFormat = "#,##0.00;[Red]-#,##0.00" });
            Cells("format-date", "Dates: 25/12/2026", "Day, month and year.", "day", date, new CellStyle { NumberFormat = "dd/MM/yyyy" });
            Cells("format-date-long", "Dates: 25 December 2026", "With the name of the month.", "day long", date, new CellStyle { NumberFormat = "d mmmm yyyy" });
            Cells("format-date-iso", "Dates: 2026-12-25", "Year first, as many systems want it.", "day iso", date, new CellStyle { NumberFormat = "yyyy-mm-dd" });
            Cells("format-wrap", "Wrap long text", "Long cells use several lines, from the top.", "lines description", null, new CellStyle { Wrap = true, VerticalAlign = CellVerticalAlign.Top });
            Cells("format-center", "Centre columns", "For short codes and statuses.", "center align middle", null, new CellStyle { Align = CellAlign.Center });
            Cells("format-bold", "Bold columns", "To make them stand out.", "strong important", null, new CellStyle { Bold = true });
            Own("My own format", "Header, rows, borders, widths and single columns.");
        }

        // ---------- charts ----------

        static GuideRecipe Draw(string id, string title, string hint, string words, ChartType type, string label, GuideColumnType? along, string guess, bool several, Action<GuideTask> more = null)
        {
            var recipe = Add(id, title, hint, words + " chart graph plot diagram", t =>
            {
                t.Chart.Type = type;
                t.Chart.Legend = several || type == ChartType.Pie;
                if (more != null)
                    more(t);
            }).Ask(Column(label, along, guess, t => t.Chart.Category, (t, name, a, b) => t.Chart.Category = name));
            recipe.Ask(several ? ColumnList("Which numbers?", GuideColumnType.Number, t => t.Chart.Values)
                : Column("Which numbers?", GuideColumnType.Number, "sum rows " + AmountWords, t => t.Chart.Values.Count == 0 ? "" : t.Chart.Values[0], (t, name, a, b) =>
                {
                    t.Chart.Values.Clear();
                    t.Chart.Values.Add(name);
                }));
            return recipe.Ask(Type("Title", t => t.Chart.Title, (t, text) => t.Chart.Title = text));
        }

        static void Charts()
        {
            const string names = "month week quarter customer category region department product name";
            const string dates = "month week quarter year date";
            Topic(GuideGroup.Charts, GuideTaskKind.Chart);
            Draw("chart-column", "Columns", "One column per row of the sheet. For groups, add totals first.", "compare vertical bar", ChartType.Column, "One for each", null, names, false);
            Draw("chart-bar", "Bars", "Lying down: better for long names.", "compare horizontal ranking", ChartType.Bar, "One for each", null, names, false);
            Draw("chart-line", "Line over time", "How a number develops.", "trend development date month", ChartType.Line, "Along the time", null, dates, false);
            Draw("chart-pie", "Pie", "Shares of a whole. Best with up to about six rows.", "share part percentage", ChartType.Pie, "One slice for each", null, names, false, t => t.Chart.DataLabels = true);
            Draw("chart-columns-several", "Columns side by side", "Several numbers for each row, such as budget and actual.", "compare grouped clustered", ChartType.Column, "One group for each", null, names, true);
            Draw("chart-stacked", "Stacked columns", "Several numbers on top of each other, with their total height.", "sum parts pile", ChartType.Column, "One for each", null, names, true, t => t.Chart.Stacked = true);
            Draw("chart-lines", "Several lines over time", "Compare how numbers develop.", "trend development date month", ChartType.Line, "Along the time", null, dates, true);
            Draw("chart-column-values", "Columns with their values", "The number is written on every column.", "labels compare", ChartType.Column, "One for each", null, names, false, t => t.Chart.DataLabels = true);
            Draw("chart-no-total", "Columns, without the total row", "Leaves out the last row, such as the total of \"Totals and groups\".", "compare sum", ChartType.Column, "One for each", null, names, false, t => t.Chart.SkipLastRow = true);
            Draw("chart-sheet", "Large columns on their own sheet", "The data sheet stays as it is.", "separate big", ChartType.Column, "One for each", null, names, false, t =>
            {
                t.Chart.Placement = ChartPlacement.OwnSheet;
                t.Chart.Size = ChartSize.Large;
            });
            Own("My own chart", "Every setting: type, size, place, titles and labels.");
        }
    }
}
