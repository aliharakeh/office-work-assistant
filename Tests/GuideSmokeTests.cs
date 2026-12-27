using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.ArrangeColumns;
using OfficeWorkAssistant.Features.CleanText;
using OfficeWorkAssistant.Features.FilterSort;
using OfficeWorkAssistant.Features.LoadFolder;
using OfficeWorkAssistant.Features.Pipeline;
using OfficeWorkAssistant.Features.RemoveDuplicates;

// Guided mode: $[Header] names and ROUND, clicked answers -> formulas and steps, the finished pipeline, and
// the page itself. Everything stays in one temp folder; Documents is never touched.
// An argument names a folder to save pictures of the page in.
internal static class GuideSmokeTests
{
    static int _checks;
    static string _folder;

    static void Check(bool ok, string message)
    {
        if (!ok) throw new Exception(message);
        _checks++;
    }

    static void Same(object expected, object actual, string what)
    {
        string e = ExpressionEngine.ToText(expected);
        string a = ExpressionEngine.ToText(actual);
        Check(e == a, what + ": expected <" + e + ">, got <" + a + ">");
    }

    static DataTable Table(string[] headers, params object[][] rows)
    {
        var table = new DataTable();
        foreach (var h in headers) ExcelFile.AddColumn(table, h);
        foreach (var r in rows)
        {
            var row = table.NewRow();
            for (var i = 0; i < r.Length; i++) row[i] = r[i] ?? DBNull.Value;
            table.Rows.Add(row);
        }
        return table;
    }

    static string Column(DataTable table, string header)
    {
        var list = new List<string>();
        var col = ExcelFile.FindColumn(table, "[" + header + "]");
        if (col == null) throw new Exception("No column " + header);
        foreach (DataRow row in table.Rows) list.Add(ExpressionEngine.ToText(row[col]));
        return string.Join("|", list.ToArray());
    }

    static object Eval(DataTable table, string formula)
    {
        var lookup = new RowLookup(table) { Row = table.Rows[0] };
        return ExpressionEngine.Evaluate(formula, lookup.Find);
    }

    static object[] R(params object[] cells) { return cells; }

    // ---------- the engine ----------

    static void Engine()
    {
        var t = Table(new[] { "A Code", "Order Date", "Qty", "Qty", "2025", "Today", "Net (USD)", "x]y", "Two\nlines" },
            R("c1", new DateTime(2026, 1, 31), 2.0, 9.0, 5.0, "col", 7.0, "odd", "nl"));
        Same("c1", Eval(t, "$[A Code]"), "A header whose first word is a letter reads that header");
        Same("31/01/2026", Eval(t, "$[order date]"), "Headers ignore case");
        Same(2.0, Eval(t, "$[Qty]"), "First of two equal headers");
        Same(5.0, Eval(t, "$[2025]"), "Header that is a number");
        Same("col", Eval(t, "$[Today]"), "Header named like a built-in");
        Same(DateTime.Today, Eval(Table(new[] { "X" }, R("1")), "$Today"), "Built-in without brackets");
        Same(14.0, Eval(t, "$[Net (USD)] * $Qty"), "Symbols in a header");
        Same("nl", Eval(t, "$[Two\nlines]"), "Line break in a header");
        for (var i = 0; i < t.Columns.Count; i++)
            Same(t.Rows[0][i], Eval(t, ExcelColumns.FormulaRef(t, i)), "FormulaRef of column " + i + " (" + ExcelColumns.FormulaRef(t, i) + ")");
        Check(ExcelColumns.FormulaRef(t, 1) == "$[Order Date]" && ExcelColumns.FormulaRef(t, 2) == "$Qty", "FormulaRef should prefer headers");
        Check(ExpressionEngine.Validate("$[Order Date") != null, "An open bracket must be refused");
        Check(ExpressionEngine.Validate("$[]") != null, "Empty brackets must be refused");
        Same("d 31/01/2026.", ExpressionEngine.ExpandPlaceholders("d $[Order Date].", n => new RowLookup(t) { Row = t.Rows[0] }.Find(n)), "Bracketed name in a text pattern");
        var names = FormulaIndex.Names("$1_[Order Date] == $2_[Ship, Date] && $Qty > 1 & \"$[no]\"");
        Check(string.Join("/", names.ToArray()) == "1_[Order Date]/2_[Ship, Date]/Qty", "Names: " + string.Join("/", names.ToArray()));

        // Matching across sheets reads bracketed names too.
        var left = Table(new[] { "Cust No", "N" }, R("a", 1.0), R("b", 2.0));
        var right = Table(new[] { "Their No", "Unit Price" }, R("b", 5.0), R("a", 3.0), R("a", 4.0));
        var filled = OfficeWorkAssistant.Features.FillColumns.FillColumnsWork.Fill(new[] { right }, left, null,
            new[] { new OfficeWorkAssistant.Features.FillColumns.FillColumnsRule { Target = "Price", Value = "$2_[Unit Price]" },
                new OfficeWorkAssistant.Features.FillColumns.FillColumnsRule { Target = "All", Value = "$Sum2_[Unit Price]" } },
            0, true, 1, "$1_[Cust No] == $2_[Their No]").Table;
        Same("3|5", Column(filled, "Price"), "Fill columns with bracketed names");
        Same("7|5", Column(filled, "All"), "Sum over matches with a bracketed name");

        Same(2.68, Eval(t, "ROUND(2.675, 2)"), "ROUND halves away from zero");
        Same(-2.68, Eval(t, "ROUND(-2.675, 2)"), "ROUND negative");
        Same(3.0, Eval(t, "ROUND(2.5)"), "ROUND without digits");
        Same(1200.0, Eval(t, "ROUND(1234, -2)"), "ROUND to hundreds");
        Same("", Eval(t, "ROUND(\"n/a\", 2)"), "ROUND of text is blank");
        Same("", Eval(t, "ROUND(\"\")"), "ROUND of a blank is blank");
        Check(ExpressionEngine.Validate("ROUND(1, 2, 3)") != null, "ROUND takes at most two");
    }

    // ---------- conditions ----------

    static GuideTest T(string column, GuideOp op, params string[] values)
    {
        return new GuideTest { Column = column, Op = op, Values = new List<string>(values) };
    }

    static string Rows(DataTable table, GuideTest test, bool exclude)
    {
        var task = new GuideTask { Kind = GuideTaskKind.Filter, Exclude = exclude };
        task.Tests.Add(test);
        Check(GuideWork.Check(task, table) == null, "Test refused: " + GuideWork.Check(task, table));
        var settings = PipelineWork.FilterSortToLetters((FilterSortSettings)GuideWork.Settings(task, table), table, true);
        return Column(FilterSortWork.Run(table, settings), "Id");
    }

    static void Conditions()
    {
        var today = DateTime.Today;
        var t = Table(new[] { "Id", "Unit Price", "State", "Due Date", "Limit" },
            R("1", 5.0, "Open", today, 5.0),
            R("2", 10.0, "Closed", today.AddDays(-1), 20.0),
            R("3", 15.5, "open", today.AddDays(1), null),
            R("4", null, null, null, 1.0),
            R("5", "n/a", "say \"hi\" it's", "n/a", 3.0),
            R("6", -3.0, "On hold", today.AddHours(15), -3.0),
            R("7", 20.0, "Open late", today.AddDays(-400), 2.0));
        string all = "1|2|3|4|5|6|7";
        Action<string, GuideTest> expect = (ids, test) =>
        {
            string what = test.Column + " " + test.Op + " " + string.Join(",", test.Values.ToArray());
            Same(ids, Rows(t, test, false), what);
            // Removing gives exactly the other rows.
            var rest = new List<string>(all.Split('|'));
            foreach (var id in ids.Split('|')) rest.Remove(id);
            Same(string.Join("|", rest.ToArray()), Rows(t, test, true), "not " + what);
        };
        expect("2|3|7", T("Unit Price", GuideOp.Greater, "5"));
        expect("1|2|3|7", T("Unit Price", GuideOp.AtLeast, "5"));
        expect("1|6", T("Unit Price", GuideOp.Less, "10"));
        expect("1|2|6", T("Unit Price", GuideOp.AtMost, "10"));
        expect("1|2", T("Unit Price", GuideOp.Between, "5", "10"));
        expect("6", T("Unit Price", GuideOp.Less, "-1"));
        expect("1", T("Unit Price", GuideOp.Is, "5"));
        expect("3", T("Unit Price", GuideOp.Is, "15.5"));
        expect("2|3|4|5|6|7", T("Unit Price", GuideOp.IsNot, "5"));
        expect("1|2", T("Unit Price", GuideOp.OneOf, "5", "10"));
        expect("4", T("Unit Price", GuideOp.Blank));
        expect("1|2|3|5|6|7", T("Unit Price", GuideOp.NotBlank));
        expect("1|3", T("State", GuideOp.OneOf, "Open"));
        expect("2|4|5|6|7", T("State", GuideOp.NotOneOf, "Open", ""));
        expect("1|2|3", T("State", GuideOp.OneOf, "Open", "Closed"));
        expect("5", T("State", GuideOp.OneOf, "say \"hi\" it's"));
        expect("5", T("State", GuideOp.Is, "say \"hi\" it's"));
        expect("1|3|7", T("State", GuideOp.Contains, "open"));
        expect("2|4|5|6", T("State", GuideOp.NotContains, "open"));
        expect("1|3|6|7", T("State", GuideOp.StartsWith, "O"));
        expect("6", T("State", GuideOp.EndsWith, "hold"));
        expect("1|6", T("Due Date", GuideOp.Today));
        expect("2|7", T("Due Date", GuideOp.BeforeToday));
        expect("3", T("Due Date", GuideOp.AfterToday));
        expect("1|2|6", T("Due Date", GuideOp.LastDays, "7"));
        expect("1|3|6", T("Due Date", GuideOp.NextDays, "7"));
        string d = today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        string y = today.AddDays(-1).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        expect("3", T("Due Date", GuideOp.Greater, d));
        expect("1|3|6", T("Due Date", GuideOp.AtLeast, d));
        expect("2|7", T("Due Date", GuideOp.Less, d));
        expect("1|2|6|7", T("Due Date", GuideOp.AtMost, d));
        expect("1|2|6", T("Due Date", GuideOp.Between, y, d));
        expect("7", new GuideTest { Column = "Unit Price", Op = GuideOp.Greater, UseColumn = true, OtherColumn = "Limit" });
        expect("1|6", new GuideTest { Column = "Unit Price", Op = GuideOp.Is, UseColumn = true, OtherColumn = "Limit" });

        // Calendar ranges, with dates chosen around their edges.
        var month = new DateTime(today.Year, today.Month, 1);
        var week = today.AddDays(-(((int)today.DayOfWeek + 6) % 7));
        var c = Table(new[] { "Id", "When" }, R("a", month.AddDays(-1)), R("b", month), R("c", month.AddMonths(1).AddHours(-1)), R("d", month.AddMonths(1)),
            R("e", month.AddMonths(-1)), R("f", month.AddMonths(-1).AddDays(-1)));
        Same("b|c", Rows(c, T("When", GuideOp.ThisMonth), false), "This month");
        Same("a|e", Rows(c, T("When", GuideOp.LastMonth), false), "Last month");
        c = Table(new[] { "Id", "When" }, R("a", week.AddHours(-1)), R("b", week), R("c", week.AddDays(7).AddHours(-1)), R("d", week.AddDays(7)));
        Same("b|c", Rows(c, T("When", GuideOp.ThisWeek), false), "This week");
        c = Table(new[] { "Id", "When" }, R("a", new DateTime(today.Year - 1, 12, 31)), R("b", new DateTime(today.Year, 1, 1)), R("c", new DateTime(today.Year, 12, 31, 18, 0, 0)), R("d", new DateTime(today.Year + 1, 1, 1)));
        Same("b|c", Rows(c, T("When", GuideOp.ThisYear), false), "This year");

        var two = new GuideTask { Kind = GuideTaskKind.Filter, MatchAll = false };
        two.Tests.Add(T("Unit Price", GuideOp.Greater, "15"));
        two.Tests.Add(T("Due Date", GuideOp.Today));
        var set = PipelineWork.FilterSortToLetters((FilterSortSettings)GuideWork.Settings(two, t), t, true);
        Same("1|3|6|7", Column(FilterSortWork.Run(t, set), "Id"), "Any of two");
        two.Exclude = true;
        set = PipelineWork.FilterSortToLetters((FilterSortSettings)GuideWork.Settings(two, t), t, true);
        Same("2|4|5", Column(FilterSortWork.Run(t, set), "Id"), "Remove any of two");

        Check(GuideFormulas.CheckTest(t, T("Unit Price", GuideOp.Between, "5")) != null, "Half a range is not complete");
        Check(GuideFormulas.CheckTest(t, T("Gone", GuideOp.Blank)) != null, "A missing column is reported");
        Check(GuideWork.ColumnType(t, 1) == GuideColumnType.Number && GuideWork.ColumnType(t, 2) == GuideColumnType.Text &&
            GuideWork.ColumnType(t, 3) == GuideColumnType.Date, "Column types");
    }

    // ---------- new columns ----------

    static GuideOperand C(string column) { return GuideOperand.Of(GuideOperandKind.Column, column); }
    static GuideOperand V(string value) { return GuideOperand.Of(GuideOperandKind.Value, value); }

    static void Calc(DataTable t, GuideCalc calc, string expected)
    {
        calc.Header = "New one";
        var task = new GuideTask { Kind = GuideTaskKind.Calculate, Calc = calc };
        string what = GuideWork.Describe(task);
        Check(GuideWork.Check(task, t) == null, what + " refused: " + GuideWork.Check(task, t));
        var settings = (OfficeWorkAssistant.Features.Templates.TemplateDefinition)GuideWork.Settings(task, t);
        var result = OfficeWorkAssistant.Features.Templates.TemplatesWork.ApplyTemplate(t, settings);
        Same(expected, Column(result, "New one"), what);
    }

    static void Calculations()
    {
        var t = Table(new[] { "Unit Price", "Qty", "Full Name", "Start", "End" },
            R(10.0, 3.0, "Ann Lee", new DateTime(2026, 1, 31), new DateTime(2026, 2, 10)),
            R(2.5, null, "bob \"b\" ray", new DateTime(2026, 3, 1), null),
            R(null, 4.0, null, null, new DateTime(2026, 1, 1)));
        Func<GuideMath, string, GuideCalc> math = (m, right) => new GuideCalc { Math = m, Left = C("Unit Price"), Right = right == null ? C("Qty") : V(right) };
        Calc(t, math(GuideMath.Add, null), "13|2.5|4");
        Calc(t, math(GuideMath.Subtract, null), "7|2.5|-4");
        Calc(t, math(GuideMath.Multiply, null), "30||");
        Calc(t, math(GuideMath.Divide, null), "3.33||");
        Calc(t, math(GuideMath.PercentOf, "20"), "2|0.5|");
        Calc(t, math(GuideMath.AddPercent, "20"), "12|3|");
        Calc(t, math(GuideMath.TakePercent, "25"), "7.5|1.88|");
        Calc(t, math(GuideMath.ShareOf, null), "333.33||");
        Calc(t, math(GuideMath.Multiply, "-2"), "-20|-5|");
        var raw = math(GuideMath.Divide, "4"); raw.Round = -1;
        Calc(t, raw, "2.5|0.625|");
        var join = new GuideCalc { Type = GuideCalcType.JoinText };
        join.Parts.AddRange(new[] { C("Full Name"), V(" - "), C("Qty") });
        Calc(t, join, "Ann Lee - 3|bob \"b\" ray - | - 4");
        Func<GuideText, GuideCalc> text = p => new GuideCalc { Type = GuideCalcType.TextPart, Text = p, Left = C("Full Name"), Start = 5, Count = 3, Find = "\"b\"", ReplaceWith = "'B'" };
        Calc(t, text(GuideText.First), "Ann|bob|");
        Calc(t, text(GuideText.Last), "Lee|ray|");
        Calc(t, text(GuideText.Middle), "Lee|\"b\"|");
        Calc(t, text(GuideText.FirstWord), "Ann|bob|");
        Calc(t, text(GuideText.LastWord), "Lee|ray|");
        Calc(t, text(GuideText.Replace), "Ann Lee|bob 'B' ray|");
        Calc(t, text(GuideText.Upper), "ANN LEE|BOB \"B\" RAY|");
        Calc(t, text(GuideText.Length), "7|11|0");
        Calc(t, text(GuideText.NoSymbols), "Ann Lee|bob b ray|");
        Func<GuideDate, int, GuideCalc> date = (d, n) => new GuideCalc { Type = GuideCalcType.Date, Date = d, Left = C("Start"), Right = C("End"), Amount = n };
        Calc(t, date(GuideDate.DaysBetween, 0), "10||");
        Calc(t, date(GuideDate.AddDays, -1), "30/01/2026|28/02/2026|");
        Calc(t, date(GuideDate.AddWeeks, 1), "07/02/2026|08/03/2026|");
        Calc(t, date(GuideDate.AddMonths, 1), "28/02/2026|01/04/2026|");
        Calc(t, date(GuideDate.AddYears, 1), "31/01/2027|01/03/2027|");
        Calc(t, date(GuideDate.Year, 0), "2026|2026|");
        Calc(t, date(GuideDate.YearMonth, 0), "2026-01|2026-03|");
        Calc(t, date(GuideDate.MonthName, 0), "January|March|");
        Calc(t, date(GuideDate.WeekdayName, 0), "Saturday|Sunday|");
        Calc(t, date(GuideDate.StartOfWeek, 0), "26/01/2026|23/02/2026|");
        Calc(t, date(GuideDate.StartOfMonth, 0), "01/01/2026|01/03/2026|");
        Calc(t, date(GuideDate.EndOfMonth, 0), "31/01/2026|31/03/2026|");
        var choose = new GuideCalc { Type = GuideCalcType.If, Then = V("Big"), Else = C("Unit Price") };
        choose.Tests.Add(T("Unit Price", GuideOp.Greater, "5"));
        Calc(t, choose, "Big|2.5|");
        choose.Else = V("");
        Calc(t, choose, "Big||");
        Calc(t, new GuideCalc { Type = GuideCalcType.Same, Left = V("007") }, "007|007|007");
        Calc(t, new GuideCalc { Type = GuideCalcType.Same, Left = GuideOperand.Of(GuideOperandKind.Today, "") },
            string.Join("|", new[] { ExpressionEngine.ToText(DateTime.Today), ExpressionEngine.ToText(DateTime.Today), ExpressionEngine.ToText(DateTime.Today) }));
        Calc(t, new GuideCalc { Type = GuideCalcType.Formula, Formula = "$[Unit Price] * 2" }, "20|5|");
        var clash = new GuideTask { Kind = GuideTaskKind.Calculate, Calc = new GuideCalc { Header = "qty", Left = C("Qty"), Right = V("1") } };
        Check(GuideWork.Check(clash, t) != null, "A new column may not repeat a header");
        double num;
        Check(!GuideFormulas.IsNumber("007", out num) && GuideFormulas.IsNumber("0.5", out num) && !GuideFormulas.IsNumber("1E5", out num), "Which values are numbers");
        foreach (var quoted in new[] { "plain", "it's", "a \"b\"", "\"it's\"", "'\"" })
            Same(quoted, Eval(t, GuideFormulas.Quote(quoted)), "Quote " + quoted);
    }

    // ---------- the whole flow ----------

    static GuideSession Session(string path)
    {
        var s = new GuideSession { Source = GuideSource.One(new LoadStepSettings { Path = path, Sheet = "Result" }) };
        s.Refresh(0);
        Check(s.FirstProblem() == null, "Load: " + s.FirstProblem());
        return s;
    }

    static void Flow()
    {
        string path = Path.Combine(_folder, "orders.xlsx");
        ExcelFile.Save(Table(new[] { "Order No", "Customer Name", "Unit Price", "Qty", "State" },
            R("a1", "  ann   lee ", 2.0, 5.0, "Open"), R("a2", "BOB RAY", 3.0, 1.0, "Closed"), R("a3", "cy oh", 4.0, 2.0, "Open"), R("a3", "cy oh", 4.0, 2.0, "Open")), path);
        var s = Session(path);
        Check(s.CanUpdate, "A loaded file can be updated");

        var clean = new GuideTask { Kind = GuideTaskKind.Clean, AllColumns = false };
        clean.Clean.Columns.Add("Customer Name");
        clean.Clean.Case = TextCase.Proper;
        var once = new GuideTask { Kind = GuideTaskKind.Duplicates, AllColumns = false };
        once.Duplicates.Keys.Add("Order No");
        var total = new GuideTask { Kind = GuideTaskKind.Calculate, Calc = new GuideCalc { Header = "Total Due", Math = GuideMath.Multiply, Left = C("Unit Price"), Right = C("Qty") } };
        var open = new GuideTask { Kind = GuideTaskKind.Filter };
        open.Tests.Add(T("Total Due", GuideOp.AtLeast, "5"));
        var split = new GuideTask { Kind = GuideTaskKind.Split };
        split.Split.Column = "Customer Name"; split.Split.Delimiter = " "; split.Split.MaxParts = 2;
        split.Split.Headers.AddRange(new[] { "First", "Last" });
        var combine = new GuideTask { Kind = GuideTaskKind.Combine };
        combine.Combine.Columns.AddRange(new[] { "Last", "First" }); combine.Combine.Separator = ", "; combine.Combine.Header = "Sort Name";
        var sort = new GuideTask { Kind = GuideTaskKind.Sort };
        sort.Sorts.Add(new OfficeWorkAssistant.Features.FilterSort.SortKey { Column = "Total Due" });
        var pick = new GuideTask { Kind = GuideTaskKind.Columns };
        pick.Columns.Columns.Add(new ArrangeColumn { Source = "Sort Name", Header = "Name" });
        pick.Columns.Columns.Add(new ArrangeColumn { Source = "Total Due" });
        pick.Columns.Columns.Add(new ArrangeColumn { Source = "Qty", Keep = false });
        foreach (var task in new[] { clean, once, total, open, split, combine, sort, pick })
        {
            string problem;
            Check(s.Try(s.Tasks.Count, task, out problem) != null, GuideWork.Describe(task) + ": " + problem);
            Check(s.Tasks.Count == 0 || s.Table(s.Tasks.Count) != null, "Trying a task changes nothing");
            s.Tasks.Add(task);
            s.Refresh(s.Tasks.Count);
            Check(s.FirstProblem() == null, GuideWork.Describe(task) + ": " + s.FirstProblem());
        }
        Same("Oh, Cy|Lee, Ann", Column(s.Result, "Name"), "Result names");
        Same("8|10", Column(s.Result, "Total Due"), "Result totals");
        Check(s.Result.Columns.Count == 2, "Only the chosen columns stay");

        s.Save.Path = path;
        Check(s.CheckSave() != null, "The file being read may not be the output");
        string output = Path.Combine(_folder, "out.xlsx");
        s.Save.Path = output;
        var def = s.Build();
        Check(def.Nodes.Count == 10 && def.Links.Count == 9, "Ten steps in one chain");
        Check(def.Nodes[0].ShowInRunMode && def.Nodes[9].ShowInRunMode && !def.Nodes[1].ShowInRunMode, "Run mode choices");

        // Through the file, against next month's workbook with its columns in another order.
        string file = Path.Combine(_folder, "p.xml");
        PipelineWork.SaveFile(def, file);
        var again = PipelineWork.LoadFile(file);
        string next = Path.Combine(_folder, "next.xlsx");
        ExcelFile.Save(Table(new[] { "State", "Note", "Qty", "Unit Price", "Customer Name", "Order No" },
            R("Open", "x", 10.0, 1.5, "di fox", "b1"), R("Open", "x", 1.0, 1.0, "ed gee", "b2")), next);
        ((LoadStepSettings)again.Nodes[0].Settings).Path = next;
        Check(RunnerWork.CheckInputs(RunnerWork.Inputs(again)) == null, "Run mode accepts it");
        var result = PipelineWork.Run(again, new Dictionary<string, DataTable>(), null, true);
        Check(result.Error == null, "Run: " + result.Error);
        var written = ExcelFile.Load(output, null).Table;
        Same("Fox, Di", Column(written, "Name"), "Moved columns: names");
        Same("15", Column(written, "Total Due"), "Moved columns: totals");

        // Changing an early answer flags the later one that needed it.
        s.Tasks.RemoveAt(2);
        s.Refresh(3);
        Check(s.Problem(3) != null && s.Problem(3).Contains("Total Due"), "The filter should say its column is gone: " + s.Problem(3));
        Check(s.Table(2) != null && s.Result == null, "Steps before it still work");
        bool refused = false;
        try { s.Build(); } catch (InvalidOperationException) { refused = true; }
        Check(refused, "A broken session does not build");

        // Back into the original: a new column and cleaned names, with a filter that skips rows.
        var u = Session(path);
        foreach (var task in new[] { clean, total }) { u.Tasks.Add(task); u.Refresh(u.Tasks.Count); }
        Check(u.CanUpdate, "Rows keep their origin through a calculated column");
        u.Save.Mode = SaveStepMode.UpdateSheet;
        result = PipelineWork.Run(u.Build(), new Dictionary<string, DataTable>(), null, true);
        Check(result.Error == null, "Update: " + result.Error);
        written = ExcelFile.Load(path, null).Table;
        Same("Ann Lee|Bob Ray|Cy Oh|Cy Oh", Column(written, "Customer Name"), "Updated names");
        Same("10|3|8|8", Column(written, "Total Due"), "Column added to the original");

        // Two columns with the same header are told apart.
        string twice = Path.Combine(_folder, "twice.xlsx");
        ExcelFile.Save(Table(new[] { "Qty", "Qty" }, R(1.0, 9.0), R(2.0, 8.0)), twice);
        var d = Session(twice);
        var second = new GuideTask { Kind = GuideTaskKind.Sort };
        second.Sorts.Add(new OfficeWorkAssistant.Features.FilterSort.SortKey { Column = ExcelColumns.StableName(d.Table(0), 1) });
        d.Tasks.Add(second); d.Refresh(1);
        Check(d.FirstProblem() == null, "Second Qty: " + d.FirstProblem());
        Same("2|1", Column(d.Result, "Qty"), "Sorted by the second Qty");
    }

    // ---------- several files ----------

    static string Write(string name, DataTable table)
    {
        string path = Path.Combine(_folder, name);
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        if (File.Exists(path)) File.Delete(path);
        ExcelFile.Save(table, path);
        return path;
    }

    static GuideSession Many(LoadFolderOutput output, string folder, params string[] paths)
    {
        var s = new GuideSession();
        s.Source.Kind = folder == null ? GuideSourceKind.Files : GuideSourceKind.Folder;
        s.Source.Paths.AddRange(paths);
        s.Source.Many.Folder = folder ?? "";
        s.Source.Many.Output = output;
        s.Refresh(0);
        Check(s.FirstProblem() == null, "Load many: " + s.FirstProblem());
        return s;
    }

    static void Add(GuideSession s, GuideTask task)
    {
        s.Tasks.Add(task);
        s.Refresh(s.Tasks.Count);
        Check(s.FirstProblem() == null, GuideWork.Describe(task) + ": " + s.FirstProblem());
    }

    // Saved, loaded again and run, the way Run mode does it.
    static PipelineRunResult RunSaved(GuideSession s)
    {
        string file = Path.Combine(_folder, "many.xml");
        PipelineWork.SaveFile(s.Build(), file);
        var result = PipelineWork.Run(PipelineWork.LoadFile(file), new Dictionary<string, DataTable>(), null, true);
        Check(result.Error == null, "Run: " + result.Error);
        return result;
    }

    static GuideTask Other(GuideTaskKind kind, string path, params string[] pairs)
    {
        var task = new GuideTask { Kind = kind, Other = new LoadStepSettings { Path = path } };
        for (var i = 0; i < pairs.Length; i += 2) task.Pairs.Add(new GuidePair { Left = pairs[i], Right = pairs[i + 1] });
        return task;
    }

    static GuideFill F(string header, string column)
    {
        return new GuideFill { NewHeader = header, Column = column };
    }

    // Run mode's list: the chosen order, and pipelines saved since on top. No file is read or written.
    static void Order()
    {
        Func<string, SavedPipeline> saved = n => new SavedPipeline { Name = n };
        var list = PipelineStore.Arrange(new List<SavedPipeline> { saved("New"), saved("B"), saved("A"), saved("C") }, new[] { "C", "gone", "a", "B" });
        Check(string.Join(",", list.ConvertAll(p => p.Name).ToArray()) == "New,C,A,B", "Order: " + string.Join(",", list.ConvertAll(p => p.Name).ToArray()));
        Check(PipelineStore.Arrange(list, new string[0]).Count == 4, "No order keeps the list");
    }

    // What is written is what comes back, with its type: nothing guesses that a text is a number or a date.
    static void SavedText()
    {
        var values = new object[] { "007", "4, 6", "2026-01", "1-2", "TRUE", "10:30", "=1+1", "'quoted", " pad ", "1e5", "a\nb", "12345678901234567890",
            5.0, 0.1, true, new DateTime(2026, 1, 2), new DateTime(2026, 1, 2, 3, 4, 5), new TimeSpan(26, 30, 0) };
        var table = Table(new[] { "2025", "01/02/2026", "Empty" });
        foreach (var value in values) table.Rows.Add(value, "x", "");
        string path = Path.Combine(_folder, "text.xlsx");
        ExcelFile.Save(table, path);
        ExcelFile.Save(table, path, "Second", true);
        foreach (var sheet in new[] { null, "Second" })
        {
            var back = ExcelFile.Load(path, sheet).Table;
            Check(ExcelFile.Header(back.Columns[0]) == "2025" && ExcelFile.Header(back.Columns[1]) == "01/02/2026", "Headers stay as they are");
            for (var i = 0; i < values.Length; i++)
                Check(values[i].Equals(back.Rows[i][0]), "Saved <" + values[i] + ">, got <" + back.Rows[i][0] + "> " + back.Rows[i][0].GetType().Name);
            Check(back.Rows[0][2] == DBNull.Value, "Empty text is an empty cell");
        }
        bool refused = false;
        try { ExcelFile.Save(Table(new[] { "x" }, R(new string('a', 32768))), Path.Combine(_folder, "long.xlsx")); } catch (Exception) { refused = true; }
        Check(refused, "Text Excel cannot hold is refused");

        // A fixed value of Add columns counts as if typed into Excel.
        var expected = new Dictionary<string, object> { { "5", 5.0 }, { "-2.5", -2.5 }, { "0", 0.0 }, { "007", "007" }, { "+33612345678", "+33612345678" },
            { "12345678901234567", "12345678901234567" }, { "$Today", DateTime.Today }, { "25/12/2026", new DateTime(2026, 12, 25) }, { "true", true },
            { "Due $CurrentYear", "Due " + DateTime.Today.Year }, { "a, b", "a, b" }, { "", "" } };
        foreach (var pair in expected)
        {
            var template = new OfficeWorkAssistant.Features.Templates.TemplateDefinition();
            template.Columns.Add(new OfficeWorkAssistant.Features.Templates.TemplateColumn { Name = "F", FixedValue = pair.Key });
            var result = OfficeWorkAssistant.Features.Templates.TemplatesWork.ApplyTemplate(Table(new[] { "x" }, R("1")), template).Rows[0][1];
            Check(pair.Value.Equals(result), "Fixed " + pair.Key + " gave " + result + " " + result.GetType().Name);
        }
    }

    // ---------- colours, format, chart ----------

    // One letter per cell for its fill (R red, G green, Y yellow, B blue, . none), rows apart by |.
    static string Fills(DataTable table)
    {
        var style = ExcelFile.GetStyle(table);
        var rows = new List<string>();
        for (var r = 0; r < table.Rows.Count; r++)
        {
            string row = "";
            for (var c = 0; c < table.Columns.Count; c++)
            {
                var cell = style == null ? null : style.Effective(r, c);
                string name = cell == null || string.IsNullOrEmpty(cell.Fill) ? "." : NamedColors.NameOf(cell.Fill);
                row += name == "." ? "." : name.StartsWith("Light ", StringComparison.Ordinal) ? name.Substring(6, 1).ToUpperInvariant() : "?";
            }
            rows.Add(row);
        }
        return string.Join("|", rows.ToArray());
    }

    static GuideMark Mark(GuideMarkKind kind, string color, params GuideTest[] tests)
    {
        var mark = new GuideMark { Kind = kind, Style = new CellStyle { Fill = NamedColors.ToHex("Light " + color) } };
        mark.Tests.AddRange(tests);
        return mark;
    }

    static GuideMark On(GuideMark mark, params string[] columns)
    {
        mark.Target = GuideMarkTarget.Columns;
        mark.Columns.AddRange(columns);
        return mark;
    }

    // The colours in the preview, and the same from the saved and reloaded pipeline.
    static void Colours(string path, string expected, GuideTask task)
    {
        var s = Session2(path);
        Add(s, task);
        Same(expected, Fills(s.Result), GuideWork.Describe(task));
        string file = Path.Combine(_folder, "colour.xml");
        PipelineWork.SaveFile(s.Build(), file);
        var def = PipelineWork.LoadFile(file);
        var cache = new Dictionary<string, DataTable>();
        var result = PipelineWork.Run(def, cache, null, true);
        Check(result.Error == null, "Run: " + result.Error);
        Same(expected, Fills(cache[def.Nodes[def.Nodes.Count - 1].Id]), "Reloaded: " + GuideWork.Describe(task));
        foreach (var node in def.Nodes)
            if (node.Kind == PipelineStepKind.Highlight)
            {
                object applied = null;
                var editor = PipelineStepEditor.Prepare(def, node, x => applied = x);
                var apply = All<Button>(editor).Find(b => Equals(b.Content, "Apply to step"));
                apply.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var before = (OfficeWorkAssistant.Features.Highlight.HighlightSettings)node.Settings;
                var after = applied as OfficeWorkAssistant.Features.Highlight.HighlightSettings;
                Check(after != null && after.StyleEach == before.StyleEach && after.SelfLookup == before.SelfLookup && after.MatchFormula == before.MatchFormula,
                    "Builder keeps what it does not edit");
            }
    }

    static GuideTask Colour(string other, params GuideMark[] marks)
    {
        var task = other == null ? new GuideTask() : Other(GuideTaskKind.Highlight, other, "Item No", "Code");
        task.Kind = GuideTaskKind.Highlight;
        task.WithOther = other != null;
        task.Marks.AddRange(marks);
        return task;
    }

    static void Styles()
    {
        string here = Write("stock.xlsx", Table(new[] { "Item No", "Qty", "State" }, R("a", 5.0, "Open"), R("b", 0.0, "Late"), R("c", 7.0, "Open"), R("a", null, "Done")));
        string there = Write("limits.xlsx", Table(new[] { "Code", "Qty", "Limit", "Group" }, R("a", 5.0, 9.0, "x"), R("b", 1.0, 0.0, "y"), R("b", 2.0, 3.0, "y"), R("z", 0.0, 0.0, "z")));

        // This file only.
        Colours(here, "...|RRR|...|...", Colour(null, Mark(GuideMarkKind.When, "red", T("State", GuideOp.Is, "Late"))));
        Colours(here, "..G|...|..G|...", Colour(null, On(Mark(GuideMarkKind.When, "green", T("State", GuideOp.Is, "Open")), "State")));
        Colours(here, "...|.R.|...|...", Colour(null, CellMark("red", "Qty", T(GuideStyles.CellName, GuideOp.Less, "1"))));
        Colours(here, "...|...|...|.Y.", Colour(null, CellMark("yellow", "Qty", T(GuideStyles.CellName, GuideOp.Blank))));
        var twice = Mark(GuideMarkKind.Duplicates, "yellow");
        twice.Keys.Add("Item No");
        Colours(here, "YYY|...|...|YYY", Colour(null, twice));
        // Later over earlier, repeats first, cells over rows, and stopping.
        Colours(here, "GGG|...|GGG|YYY", Colour(null, Mark(GuideMarkKind.When, "green", T("State", GuideOp.Is, "Open")), twice));
        Colours(here, "BBB|RRR|BBB|BBB", Colour(null, Mark(GuideMarkKind.When, "red", T("State", GuideOp.NotBlank)), Mark(GuideMarkKind.When, "blue", T("State", GuideOp.IsNot, "Late"))));
        var first = Mark(GuideMarkKind.When, "red", T("State", GuideOp.Is, "Open"));
        first.Stop = true;
        Colours(here, "RRR|BBB|RRR|BBB", Colour(null, first, Mark(GuideMarkKind.When, "blue", T("State", GuideOp.NotBlank))));
        var each = On(new GuideMark { Kind = GuideMarkKind.EachValue, Column = "State" }, "State");
        GuideStyles.FillColors(each, ExcelFile.Load(here, null).Table);
        Check(each.Colors.Count == 3, "One colour per value");
        Colours(here, "..Y|..G|..Y|..R", Colour(null, each));
        each.Colors[2].Fill = "";
        Colours(here, "...|..G|...|..R", Colour(null, each));
        var own = Mark(GuideMarkKind.Formula, "blue");
        own.Formula = "$Qty > 5";
        Colours(here, "...|...|BBB|...", Colour(null, own));

        // By conditions and values of the other file.
        Colours(here, "...|...|RRR|...", Colour(there, Mark(GuideMarkKind.NoMatch, "red")));
        Colours(here, "GGG|GGG|...|GGG", Colour(there, Mark(GuideMarkKind.HasMatch, "green")));
        Colours(here, "...|YYY|...|...", Colour(there, Mark(GuideMarkKind.SeveralMatches, "yellow")));
        Colours(here, "...|RRR|...|...", Colour(there, Mark(GuideMarkKind.When, "red", T("Other file: Limit", GuideOp.Is, "0"))));
        Colours(here, ".G.|...|...|...", Colour(there, On(Mark(GuideMarkKind.When, "green",
            new GuideTest { Column = "Qty", Op = GuideOp.Less, UseColumn = true, OtherColumn = "Other file: Limit" }), "Qty")));
        Colours(here, "...|.R.|...|.R.", Colour(there, Differ("red", GuideMarkTarget.Differing)));
        Colours(here, "...|RRR|...|RRR", Colour(there, Differ("red", GuideMarkTarget.Row)));
        var near = Differ("red", GuideMarkTarget.Differing);
        near.Tolerance = "1";
        Colours(here, "...|...|...|.R.", Colour(there, near));
        var pair = Differ("red", GuideMarkTarget.Differing);
        pair.AllColumns = false;
        pair.Pairs.Add(new GuidePair { Left = "Qty", Right = "Limit" });
        Colours(here, ".R.|...|...|.R.", Colour(there, pair));
        var last = Colour(there, Mark(GuideMarkKind.When, "blue", T("Other file: Limit", GuideOp.Is, "3")));
        last.UseLast = true;
        Colours(here, "...|BBB|...|...", last);
        var cell = CellMark("yellow", "Qty", new GuideTest { Column = GuideStyles.CellName, Op = GuideOp.Is, UseColumn = true, OtherColumn = "Other file: Qty" });
        Colours(here, ".Y.|...|...|...", Colour(there, cell));
        var group = new GuideMark { Kind = GuideMarkKind.EachValue, Column = "Other file: Group" };
        GuideStyles.FillColors(group, GuideFiles.Joint(ExcelFile.Load(here, null).Table, ExcelFile.Load(there, null).Table));
        Colours(here, "RRR|GGG|...|RRR", Colour(there, group));
        var both = Mark(GuideMarkKind.Formula, "blue");
        both.Formula = "$Matched && $1_Qty + $2_Qty > 9";
        Colours(here, "BBB|YYY|...|YYY", Colour(there, Mark(GuideMarkKind.HasMatch, "yellow"), both));
        Colours(here, "YYY|...|RRR|YYY", Colour(there, Mark(GuideMarkKind.NoMatch, "red"), twice));
        var byRow = Colour(there, Mark(GuideMarkKind.When, "red", T("Other file: Group", GuideOp.Is, "y")));
        byRow.Match = GuideMatch.Position;
        Colours(here, "...|RRR|RRR|...", byRow);
        Check(GuideWork.Check(Colour(null, Mark(GuideMarkKind.NoMatch, "red")), ExcelFile.Load(here, null).Table, null, false) != null, "A rule on the other file needs one");
        var plain = Mark(GuideMarkKind.HasMatch, "red");
        plain.Style = new CellStyle();
        Check(GuideWork.Check(Colour(there, plain), ExcelFile.Load(here, null).Table, ExcelFile.Load(there, null).Table, false) != null, "A rule needs a look");

        // Several files, each on its own, also with repeats and the other file.
        string more = Write("stock2.xlsx", Table(new[] { "State", "Item No", "Qty" }, R("x", "b", 1.0), R("y", "q", 2.0)));
        var s = Many(LoadFolderOutput.PerFile, null, here, more);
        Add(s, Colour(there, Mark(GuideMarkKind.NoMatch, "red"), Differ("green", GuideMarkTarget.Differing), twice));
        var items = PipelineWork.ResultItems(s.Result);
        Check(items.Count == 2, "Two styled results");
        Same("YYY|.G.|RRR|YGY", Fills(items[0].Table), "First file");
        Same("...|RRR", Fills(items[1].Table), "Second file: no repeats of its own, columns in another order");
        Check(ExcelFile.GetStyle(GuideSession.Preview(s.Result)) != null, "The preview keeps the colours");
        s.Save.Path = Path.Combine(_folder, "styled.xlsx");
        Check(RunSaved(s).Written.Count == 2, "Two coloured files");

        // Style steps stay last, and need a new file or sheet.
        s = Session2(here);
        Add(s, Colour(null, Mark(GuideMarkKind.When, "red", T("State", GuideOp.Is, "Late"))));
        Check(s.PlaceFor(GuideTaskKind.Sort) == 0 && s.PlaceFor(GuideTaskKind.Format) == 1, "New steps go before the colours");
        var sort = new GuideTask { Kind = GuideTaskKind.Sort };
        sort.Sorts.Add(new OfficeWorkAssistant.Features.FilterSort.SortKey { Column = "Qty", Descending = true });
        s.Tasks.Insert(s.PlaceFor(sort.Kind), sort);
        s.Refresh(1);
        Same("...|...|RRR|...", Fills(s.Result), "Coloured after sorting");
        Check(!s.CanMove(0, 1) && !s.CanMove(1, -1), "A step cannot move past the colours");
        s.Save.Mode = SaveStepMode.UpdateSheet;
        Check(s.CheckSave() != null, "The original sheet does not take colours");
        s.Save.Mode = SaveStepMode.NewFile;

        var format = new GuideTask { Kind = GuideTaskKind.Format };
        format.Format.BandRows = true;
        format.Format.FreezeColumns = 1;
        format.Format.Columns.Add(new OfficeWorkAssistant.Features.FormatSheet.ColumnFormat { Column = "Qty", Width = 20, Style = new CellStyle { NumberFormat = "0.00", Bold = true } });
        Add(s, format);
        var look = ExcelFile.GetStyle(s.Result);
        Check(look.Effective(0, 1).NumberFormat == "0.00" && look.Effective(0, 1).Bold && look.FreezeRows == 1 && look.FreezeColumns == 1 && look.AutoFilter && look.Band != null, "Format");
        Same("Light red", NamedColors.NameOf(look.Effective(2, 0).Fill), "Colours stay on top of the format");
        var chart = new GuideTask { Kind = GuideTaskKind.Chart };
        Check(GuideWork.Check(chart, s.Result, null, false) != null, "A chart needs numbers");
        chart.Chart.Category = "Item No";
        chart.Chart.Values.Add("Qty");
        chart.Chart.Placement = ChartPlacement.OwnSheet;
        Add(s, chart);
        s.Save.Path = Path.Combine(_folder, "all styles.xlsx");
        RunSaved(s);
        Check(ExcelFile.Load(s.Save.Path, null).Sheets.Length == 2 || System.Text.Encoding.ASCII.GetString(File.ReadAllBytes(s.Save.Path)).Contains("xl/charts/"), "The chart is in the file");
        Check(ExcelFile.GetStyle(s.Result).Effective(2, 0) != null, "The chart keeps the colours");
    }

    static GuideMark CellMark(string color, string column, GuideTest test)
    {
        var mark = Mark(GuideMarkKind.Cells, color, test);
        mark.Columns.Add(column);
        return mark;
    }

    static GuideMark Differ(string color, GuideMarkTarget target)
    {
        var mark = Mark(GuideMarkKind.Differs, color);
        mark.Target = target;
        return mark;
    }

    static void StylePage(string pictures)
    {
        string a = Write(@"look\Stock.xlsx", Table(new[] { "Order No", "Qty", "State" }, R("1", 5.0, "Open"), R("2", 6.0, "Late"), R("3", 7.0, "Open")));
        string b = Write(@"look\New.xlsx", Table(new[] { "Order No", "Qty" }, R("1", 5.0), R("2", 9.0)));
        var page = new GuidePage();
        var window = new Window { Content = new Frame { Content = page }, Width = 1180, Height = 860, Left = -5000, Top = 0, ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual };
        window.Show();
        Pump();
        try
        {
            Call(page, "OpenFile", a);
            Pump();
            var session = (GuideSession)Field(page, "_session");
            var question = (StackPanel)Field(page, "Question");
            var buttons = (StackPanel)Field(page, "Buttons");
            NewTask(page, GuideTaskKind.Highlight);
            Pump();
            var draft = (GuideTask)Field(page, "_draft");
            foreach (GuideMarkKind kind in Enum.GetValues(typeof(GuideMarkKind)))
            {
                draft.Marks[0].Kind = kind;
                Call(page, "ShowTask");
                Pump();
            }
            draft.Marks[0].Kind = GuideMarkKind.EachValue;
            Call(page, "ShowTask");
            Pump();
            All<ComboBox>(question)[1].SelectedIndex = 2;
            Pump();
            Check(draft.Marks[0].Colors.Count == 2, "Picking a column lists its values");
            Call(page, "ShowDraft");
            Picture(page, pictures, "s1-values");
            draft.Marks[0] = new GuideMark { Kind = GuideMarkKind.Differs, Target = GuideMarkTarget.Differing };
            All<CheckBox>(question)[0].IsChecked = true;
            Pump();
            Call(page, "OpenOther", b, null);
            Pump();
            draft.Marks.Add(new GuideMark { Kind = GuideMarkKind.NoMatch, Style = new CellStyle { Fill = NamedColors.ToHex("Light yellow") } });
            Call(page, "ShowTask");
            Pump();
            Call(page, "ShowDraft");
            Press(question, "More...");
            ((ScrollViewer)Field(page, "QuestionScroll")).ScrollToVerticalOffset(330);
            Picture(page, pictures, "s2-other-file");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 1, "Added: " + ((TextBlock)Field(page, "Problem")).Text);
            Same("...|.R.|YYY", Fills(session.Result), "Coloured by clicking");
            Picture(page, pictures, "s3-menu");
            NewTask(page, GuideTaskKind.Format);
            Pump();
            Press(question, "+ Format a column");
            Press(question, "Change...");
            Picture(page, pictures, "s4-format");
            Call(page, "CloseDraft");
            NewTask(page, GuideTaskKind.Chart);
            Pump();
            All<CheckBox>(question)[0].IsChecked = true;
            Call(page, "ShowDraft");
            Picture(page, pictures, "s5-chart");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 2, "Chart added: " + ((TextBlock)Field(page, "Problem")).Text);
            Call(page, "ShowSave");
            Pump();
            Check(!All<RadioButton>(question).Exists(r => ((TextBlock)r.Content).Text == "Back into the original sheet"), "The original sheet is not offered");
        }
        finally
        {
            window.Close();
        }
    }

    static void ManyFiles()
    {
        string jan = Write(@"in\Jan.xlsx", Table(new[] { "Item No", "Qty", "State" }, R("k7", 2.0, "Open"), R("a", 3.0, "Closed"), R(null, 9.0, "Open")));
        string feb = Write(@"in\Feb.xlsx", Table(new[] { "State", "Item No", "Qty" }, R("Open", "A ", 5.0), R("Open", "zz", 1.0)));
        string prices = Write("prices.xlsx", Table(new[] { "Code", "Unit Price", "Qty", "Note" }, R("7", 99.0, 0.0, "seven"), R("k7", 10.0, 70.0, "bond"), R("a", 4.0, 71.0, "x"), R("A", 6.0, 72.0, "y"), R(null, 1.0, 1.0, "blank")));
        Func<GuideTask> open = () => { var t = new GuideTask { Kind = GuideTaskKind.Filter }; t.Tests.Add(T("State", GuideOp.OneOf, "Open")); return t; };
        Func<GuideTask> price = () => { var t = Other(GuideTaskKind.Lookup, prices, "Item No", "Code"); t.Fills.Add(F("Unit Price", "Unit Price")); return t; };

        // Codes are compared as text: 007 is not 7. In memory, because saving would write 007 as a number.
        var codes = Table(new[] { "Item No" }, R("007"), R(7.0), R(" A "));
        var list = Table(new[] { "Code", "Unit Price" }, R("7", 1.0), R("007", 2.0), R("a", 3.0));
        foreach (var perFile in new[] { false, true })
        {
            var fill = (OfficeWorkAssistant.Features.FillColumns.FillColumnsSettings)GuideFiles.Plan(price(), codes, list, perFile)[1].Settings;
            Same("2|1|3", Column(OfficeWorkAssistant.Features.FillColumns.FillColumnsWork.Fill(new[] { list }, codes, null, fill.Rules, 0, true, 1, fill.MatchFormula, false, false, fill.FillUnmatched).Table, "Unit Price"), "Codes as text, per file " + perFile);
        }

        // The same work on each picked file, one result each, through a saved pipeline.
        var s = Many(LoadFolderOutput.PerFile, null, jan, feb);
        Check(PipelineWork.ResultItems(s.Result).Count == 2 && GuideSession.View(s.Result).Rows.Count == 5, "Two files, seen together");
        Same("Jan|Jan|Jan|Feb|Feb", Column(GuideSession.Preview(s.Result), "File"), "The preview names the files");
        Add(s, open());
        Add(s, price());
        var total = new GuideTask { Kind = GuideTaskKind.Calculate, Calc = new GuideCalc { Header = "Total", Math = GuideMath.Multiply, Left = C("Unit Price"), Right = C("Qty") } };
        Add(s, total);
        s.Save.Path = Path.Combine(_folder, "each.xlsx");
        Check(RunSaved(s).Written.Count == 2, "One file each");
        Same("20|", Column(ExcelFile.Load(Path.Combine(_folder, "each-Jan.xlsx"), null).Table, "Total"), "January: a blank matches nothing");
        Same("20|", Column(ExcelFile.Load(Path.Combine(_folder, "each-Feb.xlsx"), null).Table, "Total"), "February is looked up too, after saving and loading");
        s.Save.Mode = SaveStepMode.NewSheet;
        Check(s.CheckSave() != null, "One new sheet cannot hold a result per file");

        // A column only one file lacks is reported with that file's name.
        string mar = Write(@"in2\Mar.xlsx", Table(new[] { "Item No", "Qty" }, R("a", 1.0)));
        s = Many(LoadFolderOutput.PerFile, null, jan, mar);
        s.Tasks.Add(open()); s.Refresh(1);
        Check(s.FirstProblem() != null && s.FirstProblem().StartsWith("Mar: ", StringComparison.Ordinal), "Names the odd file: " + s.FirstProblem());

        // Together in one table, from a folder.
        string folder = Path.GetDirectoryName(jan);
        s = Many(LoadFolderOutput.Stacked, folder);
        Same("Feb|Feb|Jan|Jan|Jan", Column(s.Result, "File"), "Stacked with the file name");
        Add(s, open());
        s.Save.Path = Path.Combine(folder, "out.xlsx");
        Check(s.CheckSave() != null, "The result may not go into the folder that is read");
        Check(!s.Source.SuggestedOutput().StartsWith(folder + "\\", StringComparison.OrdinalIgnoreCase) && s.Source.CheckOutput(s.Source.SuggestedOutput()) == null, "The suggestion is outside it");
        s.Save.Path = Path.Combine(_folder, "all.xlsx");
        var def = s.Build();
        Check(def.Nodes[0].Kind == PipelineStepKind.LoadFolder && def.Nodes[0].ShowInRunMode, "Run mode asks for the folder");
        RunSaved(s);
        Same("5|1|2|9", Column(ExcelFile.Load(s.Save.Path, null).Table, "Qty"), "Stacked result");

        // Back into each original file.
        s = Many(LoadFolderOutput.PerFile, folder);
        Add(s, price());
        s.Save.Mode = SaveStepMode.UpdateSheet;
        RunSaved(s);
        Same("10|4|", Column(ExcelFile.Load(jan, null).Table, "Unit Price"), "January updated in place");
        Same("4|", Column(ExcelFile.Load(feb, null).Table, "Unit Price"), "February updated in place");

        // Every way to bring values in, from one file.
        string left = Write("left.xlsx", Table(new[] { "Item No", "Qty" }, R("a", null), R("k7", 5.0), R("q", 6.0), R(null, 7.0)));
        Action<string, string, Action<GuideTask>> lookup = (column, expected, set) =>
        {
            var one = Session2(left);
            var task = price();
            set(task);
            Add(one, task);
            Same(expected, Column(one.Result, column), "Lookup " + column + " " + GuideWork.Describe(task));
            one.Save.Path = Path.Combine(_folder, "lookup.xlsx");
            RunSaved(one);
            // Rows left empty at the end are no rows in the file.
            Same(expected.TrimEnd('|'), Column(ExcelFile.Load(one.Save.Path, null).Table, column).TrimEnd('|'), "Lookup " + column + " after a run");
        };
        lookup("Unit Price", "4|10||", t => { });
        Func<GuideTask, GuideFill> only = t => { t.Fills.Clear(); var f = F("Got", "Unit Price"); t.Fills.Add(f); return f; };
        lookup("Unit Price", "4|10|none|none", t => { t.Fills[0].NoMatch = GuideNoMatch.Text; t.Fills[0].NoMatchText = "none"; });
        lookup("Unit Price", "6|10||", t => t.UseLast = true);
        foreach (var kind in new[] { "Total 10|10||", "Average 5|10||", "Smallest 4|10||", "Largest 6|10||", "Count 2|1|0|0", "List 4, 6|10||" })
        {
            string word = kind.Split(' ')[0];
            lookup("Got", kind.Substring(word.Length + 1), t => { only(t).Kind = (GuideFillKind)Enum.Parse(typeof(GuideFillKind), word); if (word == "Count") t.Fills[0].NoMatch = GuideNoMatch.Text; t.Fills[0].NoMatchText = "0"; });
        }
        // A column here from a column with another name there: always, where empty, on conditions of either file.
        Action<GuideTask, GuideFill> into = (t, f) => { t.Fills.Clear(); f.IsNew = false; f.Target = "Qty"; t.Fills.Add(f); };
        lookup("Qty", "4|10|6|7", t => into(t, F("", "Unit Price")));
        lookup("Qty", "4|5|6|7", t => { into(t, F("", "Unit Price")); t.Fills[0].When = GuideWhen.Empty; });
        lookup("Qty", "4|10||", t => { into(t, F("", "Unit Price")); t.Fills[0].NoMatch = GuideNoMatch.Clear; });
        lookup("Qty", "4|5|6|7", t => { into(t, F("", "Unit Price")); t.Fills[0].When = GuideWhen.If; t.Fills[0].Tests.Add(T("Other file: Qty", GuideOp.Greater, "70")); });
        lookup("Qty", "|10|6|7", t => { into(t, F("", "Unit Price")); t.Fills[0].When = GuideWhen.If;
            t.Fills[0].Tests.Add(new GuideTest { Column = "Qty", Op = GuideOp.Less, UseColumn = true, OtherColumn = "Other file: Unit Price" }); });
        // Two values for one column, by condition.
        lookup("Got", "x|10|-|-", t =>
        {
            var f = only(t); f.Column = "Note"; f.When = GuideWhen.If; f.Tests.Add(T("Other file: Note", GuideOp.Is, "x"));
            var g = F("Got", "Unit Price"); g.NoMatch = GuideNoMatch.Text; g.NoMatchText = "-"; t.Fills.Add(g);
        });
        // Calculations with both files.
        Action<GuideTask, GuideCalc> calc = (t, x) => { var f = only(t); f.Kind = GuideFillKind.Calc; f.Calc = x; };
        lookup("Got", "|50||", t => calc(t, new GuideCalc { Math = GuideMath.Multiply, Left = C("Qty"), Right = C("Other file: Unit Price") }));
        lookup("Got", "4|15||", t => calc(t, new GuideCalc { Math = GuideMath.Add, Left = C("Qty"), Right = C("Other file: Unit Price") }));
        lookup("Got", "4 x|10 bond||", t => { var x = new GuideCalc { Type = GuideCalcType.JoinText }; x.Parts.AddRange(new[] { C("Other file: Unit Price"), V(" "), C("Other file: Note") }); calc(t, x); });
        lookup("Got", "Low|High||", t => { var x = new GuideCalc { Type = GuideCalcType.If, Then = V("High"), Else = V("Low") }; x.Tests.Add(T("Other file: Unit Price", GuideOp.Greater, "5")); calc(t, x); });
        lookup("Got", "|100||", t => calc(t, new GuideCalc { Type = GuideCalcType.Formula, Formula = "$1_Qty * $2_[Unit Price] * 2" }));
        // A date sum on a cell without a date stays blank instead of stopping the run.
        lookup("Got", "|||", t => calc(t, new GuideCalc { Type = GuideCalcType.Date, Date = GuideDate.AddDays, Left = C("Other file: Note"), Amount = 3 }));
        // Rows only one file has.
        lookup("Item No", "a|k7", t => t.DropUnmatched = true);
        lookup("Item No", "a|k7|q||7|", t => t.AddMissing = true);
        lookup("Unit Price", "4|10|||99|1", t => t.AddMissing = true);
        lookup("Qty", "|5|0|1", t => { t.AddMissing = true; t.DropUnmatched = true; });
        lookup("Item No", "a|k7", t => { t.Fills.Clear(); t.DropUnmatched = true; });
        Check(GuideFiles.MatchInfo(price(), ExcelFile.Load(left, null).Table, ExcelFile.Load(prices, null).Table) == "2 of 4 rows here have a match; 1 match more than one row.", "Match info");

        // Every way rows can belong together.
        string ways = Write("ways.xlsx", Table(new[] { "K", "N", "Alt", "Row" }, R("AB-12 red", 5.0, "zz", 1.0), R("cd 34", 15.0, "k", 2.0), R(null, null, null, 3.0)));
        string rates = Write("rates.xlsx", Table(new[] { "Key", "From", "Rate", "Alt" }, R("ab 12", 0.0, "low", "k"), R("CD-34", 10.0, "high", "q"), R(null, 99.0, "never", null)));
        Action<string, Action<GuideTask>> way = (expected, set) =>
        {
            var one = Session2(ways);
            var task = Other(GuideTaskKind.Lookup, rates, "K", "Key");
            task.Fills.Add(F("Rate", "Rate"));
            set(task);
            Add(one, task);
            one.Save.Path = Path.Combine(_folder, "way.xlsx");
            RunSaved(one);
            Same(expected, Column(one.Result, "Rate"), GuideWork.Describe(task));
            Same(expected.TrimEnd('|'), Column(ExcelFile.Load(one.Save.Path, null).Table, "Rate").TrimEnd('|'), "After a run: " + GuideWork.Describe(task));
        };
        way("||", t => { });
        way("|high|", t => t.Pairs[0].Op = GuidePairOp.SameLoose);
        way("low|never|", t => { t.Pairs[0] = new GuidePair { Left = "K", Right = "Key" }; t.Match = GuideMatch.Formula; t.MatchFormula = "CONTAINS(CLEARSYMBOLS($1_K), \"12\") && $2_From == 0 || $1_N == 15 && $2_From == 99"; });
        way("low|high|", t => { t.Pairs[0] = new GuidePair { Left = "N", Right = "From", Op = GuidePairOp.AtLeast }; t.UseLast = true; });
        way("high|never|", t => t.Pairs[0] = new GuidePair { Left = "N", Right = "From", Op = GuidePairOp.AtMost });
        way("low|high|never", t => t.Match = GuideMatch.Position);
        way("|low|", t => { t.Pairs[0].Op = GuidePairOp.Same; t.Pairs.Add(new GuidePair { Left = "Alt", Right = "Alt" }); t.Match = GuideMatch.AnyPair; });
        way("||", t => t.Pairs.Add(new GuidePair { Left = "Alt", Right = "Alt" }));
        string parts = Write("parts.xlsx", Table(new[] { "Key", "Rate" }, R("ab", "starts"), R("34", "has"), R("cd 34 xl", "whole"), R(null, "never")));
        Action<GuidePairOp, string> part = (op, expected) =>
        {
            var one = Session2(ways);
            var task = Other(GuideTaskKind.Lookup, parts, "K", "Key");
            task.Pairs[0].Op = op;
            task.Fills.Add(F("Rate", "Rate"));
            Add(one, task);
            Same(expected, Column(one.Result, "Rate"), "Match " + op);
        };
        part(GuidePairOp.StartsWith, "starts||");
        part(GuidePairOp.Contains, "starts|has|");
        part(GuidePairOp.Within, "|whole|");
        var zero = Table(new[] { "Item No" }, R("007"), R("x"), R(""));
        var seven = Table(new[] { "Code", "Unit Price" }, R(7.0, 1.0), R(null, 2.0));
        var number = Other(GuideTaskKind.Lookup, prices, "Item No", "Code");
        number.Pairs[0].Op = GuidePairOp.SameNumber;
        Check(GuideFiles.MatchInfo(number, zero, seven) == "1 of 3 rows here have a match.", "007 is the number 7: " + GuideFiles.MatchInfo(number, zero, seven));
        var bad = Other(GuideTaskKind.Lookup, prices, "Item No", "Code");
        bad.Fills.Add(F("Unit Price", "Unit Price"));
        bad.Match = GuideMatch.Formula;
        foreach (var wrong in new[] { "", "$1_K ==", "$K == $2_Code", "$1_Nope == $2_Code", "$1_[Item No] == 5", "$3_A == $2_Code" })
        {
            bad.MatchFormula = wrong;
            Check(GuideWork.Check(bad, ExcelFile.Load(left, null).Table, ExcelFile.Load(prices, null).Table, false) != null, "Refused: " + wrong);
        }

        // Adding rows.
        Func<Action<GuideTask>, DataTable> rows = set =>
        {
            var one = Session2(left);
            var task = Other(GuideTaskKind.AddRows, prices);
            set(task);
            Add(one, task);
            one.Save.Path = Path.Combine(_folder, "rows.xlsx");
            RunSaved(one);
            return ExcelFile.Load(one.Save.Path, null).Table;
        };
        var added = rows(t => { });
        Same("|5|6|7|0|70|71|72|1", Column(added, "Qty"), "All rows, equal names");
        Check(added.Columns.Count == 2, "Only the columns here");
        added = rows(t => { t.AllColumns = false; t.Maps.Add(new GuidePair { Left = "Item No", Right = "Code" }); t.KeepExtra = true; });
        Same("a|k7|q||7|k7|a|A|", Column(added, "Item No"), "Rows with chosen columns");
        Same("||||seven|bond|x|y|blank", Column(added, "Note"), "Extra columns are kept");
        Same("|5|6|7|||||", Column(added, "Qty"), "An equal name that was not chosen stays out");
        added = rows(t => { t.NewRowsOnly = true; t.Pairs.Add(new GuidePair { Left = "Item No", Right = "Code" }); });
        Same("|5|6|7|0|1", Column(added, "Qty"), "Only rows that are not here yet");
        added = rows(t => { t.NewRowsOnly = true; t.Pairs.Add(new GuidePair { Left = "Item No", Right = "Code", Op = GuidePairOp.Within }); });
        Same("|5|6|7|0|1", Column(added, "Qty"), "New rows with a looser match");
        added = rows(t => { t.NewRowsOnly = true; t.Match = GuideMatch.Position; });
        Same("|5|6|7|1", Column(added, "Qty"), "Rows past the end");

        // Every comparison.
        string old = Write("old.xlsx", Table(new[] { "Item No", "Name", "Unit Price", "Due" },
            R("1", "Ann", 5.0, new DateTime(2026, 1, 2)), R("2", "Bob ", 6.0, null), R("3", "Cy", 7.0, null), R("4", "Di", 8.0, new DateTime(2026, 1, 2)), R(null, "No key", 1.0, null)));
        string now = Write("new.xlsx", Table(new[] { "Due", "Code", "Unit Price", "Name" },
            R(new DateTime(2026, 1, 2), 1.0, "5", "ann"), R(null, "2", 6.5, "Bob"), R(new DateTime(2026, 1, 3), " 4 ", 9.0, "Di"), R(null, "5", 1.0, "Ed")));
        Func<GuideCompare, Action<GuideTask>, DataTable> compare = (what, set) =>
        {
            var one = Session2(old);
            var task = Other(GuideTaskKind.Compare, now, "Item No", "Code");
            task.Compare = what;
            if (set != null) set(task);
            Add(one, task);
            one.Save.Path = Path.Combine(_folder, "compare.xlsx");
            RunSaved(one);
            return ExcelFile.Load(one.Save.Path, null).Table;
        };
        var c = compare(GuideCompare.OnlyHere, null);
        Same("Cy|No key", Column(c, "Name"), "Missing from the other file");
        Same("Ed", Column(compare(GuideCompare.OnlyThere, null), "Name"), "Only in the other file");
        Same("1|2|4", Column(compare(GuideCompare.SideBySide, null), "Item No"), "In both");
        c = compare(GuideCompare.Changed, null);
        Same("2|4", Column(c, "Item No"), "Changed rows; case, spaces and number text do not count");
        Same("[Unit Price]|[Unit Price] [Due]", Column(c, "What changed"), "What changed");
        Same("6.5|9", Column(c, "Unit Price (other file)"), "New values");
        c = compare(GuideCompare.Changed, t => { t.AllColumns = false; t.CompareColumns.Add("Due"); });
        Same("4", Column(c, "Item No"), "Only the ticked columns count");
        c = compare(GuideCompare.Report, null);
        Same("2|3|4||5", Column(c, "Item No"), "Report, with the other file's key in the same column");
        Same("Changed|Only in the first file|Changed|Only in the first file|Only in the other file", Column(c, "Comparison"), "Report marks");
        c = compare(GuideCompare.Report, t => t.ShowSame = true);
        Same("Same|Changed|Only in the first file|Changed|Only in the first file|Only in the other file", Column(c, "Comparison"), "Report with equal rows");

        Same("Ann|Bob |Di", Column(compare(GuideCompare.InBoth, null), "Name"), "Rows the other file has too");
        // Columns with different names, a tolerance and the difference.
        c = compare(GuideCompare.Changed, t => { t.AllColumns = false; t.CompareColumns.Add("Unit Price"); t.Tolerance = "0.5"; t.ShowDifference = true; });
        Same("4", Column(c, "Item No"), "Half a point is ignored");
        Same("1", Column(c, "Unit Price difference"), "The difference is shown");
        c = compare(GuideCompare.Changed, t => { t.AllColumns = false; t.ComparePairs.Add(new GuidePair { Left = "Name", Right = "Code" }); });
        Same("1|2|4", Column(c, "Item No"), "Columns with different names");
        Same("[Name]|[Name]|[Name]", Column(c, "What changed"), "Named as here");
        c = compare(GuideCompare.Report, t => { t.Pairs[0].Op = GuidePairOp.SameLoose; });
        Same("2|3|4||5", Column(c, "Item No"), "A report with a looser match");
        c = compare(GuideCompare.Report, t => { t.Match = GuideMatch.Position; t.AllColumns = false; t.CompareColumns.Add("Name"); });
        Same("Changed|Changed|Only in the first file", Column(c, "Comparison"), "Row by row");

        // Every way of matching and filling works on each of several files too.
        s = Many(LoadFolderOutput.PerFile, null, left, Write("left2.xlsx", Table(new[] { "Qty", "Item No" }, R(1.0, "k7 blue"), R(2.0, "zz"))));
        var each = Other(GuideTaskKind.Lookup, prices, "Item No", "Code");
        each.Pairs[0].Op = GuidePairOp.StartsWith;
        each.Fills.Add(new GuideFill { NewHeader = "Sum", Kind = GuideFillKind.Total, Column = "Qty" });
        each.DropUnmatched = true;
        Add(s, each);
        s.Save.Path = Path.Combine(_folder, "e.xlsx");
        Check(RunSaved(s).Written.Count == 2, "Two results");
        Same("143|70", Column(ExcelFile.Load(Path.Combine(_folder, "e-left.xlsx"), null).Table, "Sum"), "First file");
        Same("70", Column(ExcelFile.Load(Path.Combine(_folder, "e-left2.xlsx"), null).Table, "Sum"), "Second file");
        var eachDef = s.Build();
        var fillNode = eachDef.Nodes.Find(n => n.Kind == PipelineStepKind.FillColumns);
        Check(PipelineStepEditor.Prepare(eachDef, fillNode, x => { }) != null, "Builder can show the step");

        // Several files, each compared with one.
        s = Many(LoadFolderOutput.PerFile, null, old, old.Replace("old", "left"));
        var changed = Other(GuideTaskKind.Compare, now, "Item No", "Code");
        changed.Compare = GuideCompare.OnlyHere;
        Add(s, changed);
        var both = PipelineWork.ResultItems(s.Result);
        Check(both.Count == 2 && both[0].Table.Rows.Count == 2 && both[1].Table.Rows.Count == 4, "Each file is compared on its own");
        changed.Compare = GuideCompare.Report;
        s.Refresh(1);
        Check(s.FirstProblem() != null, "A report per file is refused, not wrong");

        // A step after a two-file answer, and changing the file under it.
        var after = Session2(left);
        Add(after, price());
        var sort = new GuideTask { Kind = GuideTaskKind.Sort };
        sort.Sorts.Add(new OfficeWorkAssistant.Features.FilterSort.SortKey { Column = "Unit Price", Descending = true });
        Add(after, sort);
        Same("10|4||", Column(after.Result, "Unit Price"), "Sorted by a looked-up column");
        def = after.Build();
        Check(def.Nodes.FindAll(n => n.Kind == PipelineStepKind.Load && n.ShowInRunMode).Count == 2, "Run mode asks for both files");
        Check(RunnerWork.CheckInputs(RunnerWork.Inputs(def)) == null, "Run mode accepts both");
    }

    static GuideSession Session2(string path)
    {
        var s = Session(path);
        s.Save.Path = Path.Combine(_folder, "any.xlsx");
        return s;
    }

    static string Names(ItemsControl cards)
    {
        var names = new List<string>();
        foreach (Border card in cards.Items) names.Add(((SavedPipeline)card.Tag).Name);
        return string.Join(",", names.ToArray());
    }

    static void RunList(string pictures)
    {
        PipelineStore.Folder = Path.Combine(_folder, "Pipelines");
        var def = new PipelineDefinition();
        PipelineWork.AddNode(def, PipelineStepKind.Save, 0, 0);
        foreach (var name in new[] { "A", "B", "C" })
        {
            PipelineStore.Save(def, name, null);
            File.SetLastWriteTime(PipelineStore.PathFor(name), new DateTime(2026, 1, 1).AddDays(name[0]));
        }
        var page = new RunnerPage();
        var window = new Window { Content = new Frame { Content = page }, Width = 1000, Height = 600, Left = -5000, Top = 0, ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual };
        window.Show();
        Pump();
        try
        {
            var cards = (ItemsControl)Field(page, "Cards");
            Same("C,B,A", Names(cards), "Newest first");
            Press((Border)cards.Items[0], "Down");
            Same("B,C,A", Names(cards), "Moved down");
            Press((Border)cards.Items[2], "Up");
            Same("B,A,C", Names(cards), "Moved up");
            Check(((string)Field(page, "_openPath")).EndsWith("C.xml", StringComparison.Ordinal), "The buttons do not open another pipeline");
            PipelineStore.Save(def, "A2", PipelineStore.PathFor("A"));
            Call(page, "RefreshList");
            Same("B,A2,C", Names(cards), "A renamed pipeline keeps its place");
            PipelineStore.Save(def, "D", null);
            Call(page, "RefreshList");
            Same("D,B,A2,C", Names(cards), "A new one comes first");
            Same("D,B,A2,C", string.Join(",", PipelineStore.ListInOrder().ConvertAll(p => p.Name).ToArray()), "The order is kept");
            Picture2(page, pictures, "r1-run-list");
            // Gone already, so nothing goes to the real Recycle Bin.
            File.Delete(PipelineStore.PathFor("C"));
            Call(page, "RemoveSaved", ((Border)cards.Items[3]).Tag);
            Same("D,B,A2", Names(cards), "Deleted");
            Check(Field(page, "_openPath") == null, "The open pipeline closes when it is deleted");
        }
        finally
        {
            window.Close();
            PipelineStore.Folder = null;
        }
    }

    static void ManyPage(string pictures)
    {
        string a = Write(@"shop\North.xlsx", Table(new[] { "Order No", "Unit Price", "State" }, R("1", 5.0, "Open"), R("2", 6.0, "Closed")));
        string b = Write(@"shop\South.xlsx", Table(new[] { "Order No", "Unit Price", "State" }, R("1", 5.5, "Held"), R("3", 8.0, "Open")));
        var page = new GuidePage();
        var window = new Window { Content = new Frame { Content = page }, Width = 1180, Height = 760, Left = -5000, Top = 0, ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual };
        window.Show();
        Pump();
        try
        {
            var session = (GuideSession)Field(page, "_session");
            var question = (StackPanel)Field(page, "Question");
            var buttons = (StackPanel)Field(page, "Buttons");
            Card(page, "Several Excel files").IsChecked = true;
            Pump();
            Call(page, "AddFiles", new object[] { new[] { a, b } });
            Picture(page, pictures, "m1-files");
            Check(session.Source.PerFile && session.Table(0) != null, "Two files are loaded, each on its own");
            Press(buttons, "Next: what to do");
            Picture(page, pictures, "m2-menu");
            NewTask(page, GuideTaskKind.Filter);
            Pump();
            All<ComboBox>(question)[0].SelectedIndex = 2;
            Pump();
            Check(All<CheckBox>(question).Exists(x => x.Content is TextBlock && ((TextBlock)x.Content).Text == "Held"), "Values of the second file are offered too");
            Call(page, "CloseDraft");
            Call(page, "ShowSave");
            Picture(page, pictures, "m3-save");
            Call(page, "ShowFile");
            Card(page, "Put all their rows into one table").IsChecked = true;
            Pump();
            Check(session.Result.Rows.Count == 4 && ExcelFile.FindColumn(session.Result, "File") != null, "Together in one table");
            Card(page, "All Excel files in a folder").IsChecked = true;
            Pump();
            Call(page, "OpenFolder", Path.GetDirectoryName(a));
            Picture(page, pictures, "m4-folder");
            Check(session.Table(0) != null && session.Problem(0) == null, "The folder is read");

            // Two files, start to finish.
            Card(page, "Two Excel files").IsChecked = true;
            Pump();
            Call(page, "OpenFile", a);
            Pump();
            Press(buttons, "Next: what to do");
            Picture(page, pictures, "m5-two-files");
            NewTask(page, GuideTaskKind.Compare);
            Pump();
            Call(page, "OpenOther", b, null);
            Pump();
            Call(page, "ShowDraft");
            Picture(page, pictures, "m6-compare");
            Press(question, "Swap the two files");
            Check(session.Source.File.Path == b && ((GuideTask)Field(page, "_draft")).Other.Path == a, "Swapped");
            Press(question, "Swap the two files");
            Check(session.Source.File.Path == a, "And back");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 1, "The comparison is added: " + ((TextBlock)Field(page, "Problem")).Text);
            Same("Changed|Only in the first file|Only in the other file", Column(session.Result, "Comparison"), "Compared by clicking");
            NewTask(page, GuideTaskKind.Lookup);
            Pump();
            Call(page, "OpenOther", b, null);
            Pump();
            // Fill the first column of the list with the other file's State: here it exists already, so that one is chosen.
            var fill = ((GuideTask)Field(page, "_draft")).Fills[0];
            var boxes = All<ComboBox>(question);
            var target = boxes.FindIndex(x => x.Items.Count > 0 && Equals(x.Items[0], "+ A new column"));
            boxes[target + 2].SelectedIndex = 2;
            Pump();
            Check(!fill.IsNew && fill.Target == "State" && fill.Column == "State", "The column with the same name is suggested");
            fill.When = GuideWhen.If;
            Call(page, "ShowTask");
            Pump();
            Picture(page, pictures, "m7-condition");
            fill.When = GuideWhen.Always;
            fill.Kind = GuideFillKind.Calc;
            Call(page, "ShowTask");
            ((ScrollViewer)Field(page, "QuestionScroll")).ScrollToVerticalOffset(330);
            Picture(page, pictures, "m7-calc");
            fill.Kind = GuideFillKind.Copy;
            Call(page, "ShowTask");
            ((ScrollViewer)Field(page, "QuestionScroll")).ScrollToVerticalOffset(330);
            Pump();
            Call(page, "ShowDraft");
            Picture(page, pictures, "m7-lookup");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 2, "The lookup is added: " + ((TextBlock)Field(page, "Problem")).Text);
            NewTask(page, GuideTaskKind.AddRows);
            Pump();
            Call(page, "OpenOther", b, null);
            Pump();
            ((GuideTask)Field(page, "_draft")).AllColumns = false;
            Call(page, "ShowTask");
            Picture(page, pictures, "m9-rows");
            Call(page, "CloseDraft");
            Call(page, "ShowReview");
            Picture(page, pictures, "m8-review");
            Press(buttons, "Run now");
            Check(File.Exists(session.Save.Path), "Run now wrote " + session.Save.Path);
        }
        finally
        {
            window.Close();
        }
    }

    // ---------- ready-made options ----------

    static GuideRecipe Recipe(string id)
    {
        var recipe = GuideCatalog.Find(id);
        Check(recipe != null, "No option " + id);
        return recipe;
    }

    static GuideAsk AskOf(GuideRecipe recipe, string label)
    {
        var ask = recipe.Asks.Find(a => a.Label == label);
        Check(ask != null, recipe.Id + " does not ask \"" + label + "\"");
        return ask;
    }

    // Answers as label, value pairs; lists and ticks with | between them.
    static GuideTask Ready(string id, DataTable here, DataTable there, string other, params string[] answers)
    {
        var recipe = Recipe(id);
        var task = recipe.New(here);
        if (GuideFiles.UsesOther(task)) task.Other = new LoadStepSettings { Path = other };
        recipe.Prepare(task, here, there);
        for (var i = 0; i < answers.Length; i += 2)
        {
            var ask = AskOf(recipe, answers[i]);
            if (ask.Kind == GuideAskKind.Columns) ask.SetList(task, new List<string>(answers[i + 1].Split('|')), here, there);
            else if (ask.Kind == GuideAskKind.Ticks) { ask.Test(task).Values.Clear(); ask.Test(task).Values.AddRange(answers[i + 1].Split('|')); }
            else if (ask.Kind == GuideAskKind.Value || ask.Kind == GuideAskKind.Days)
            {
                while (ask.Test(task).Values.Count <= ask.At) ask.Test(task).Values.Add("");
                ask.Test(task).Values[ask.At] = answers[i + 1];
            }
            else ask.Set(task, ask.Joint ? GuideFiles.JointName(here, there, answers[i + 1]) : answers[i + 1], here, there);
        }
        recipe.Prepare(task, here, there);
        return task;
    }

    static void Recipes()
    {
        var day = DateTime.Today;
        var hereTable = Table(new[] { "Order No", "Customer", "Status", "Qty", "Unit Price", "Order Date", "Due Date", "Email", "Notes" },
            R("a1", "Ann Lee", "Open", 2.0, 10.0, day.AddDays(-40), day.AddDays(-3), "ann@x.com", null),
            R("a2", "Bob Ray", "Closed", 1.0, 5.0, day.AddDays(-20), day.AddDays(-2), "bob@y.com", null),
            R("a3", "Ann Lee", "Open", 4.0, 2.5, day.AddDays(-1), day.AddDays(3), "ann@x.com", null),
            R("a4", "Cy Oh", "Held", 0.0, 8.0, day, null, "cy", null));
        string here = Write(@"ready\A.xlsx", hereTable);
        string there = Write(@"ready\B.xlsx", Table(new[] { "Order No", "Qty", "Paid", "Paid Date", "City" },
            R("a1", 2.0, 5.0, day.AddDays(-9), "Oslo"), R("a1", 2.0, 6.0, day.AddDays(-5), "Rome"), R("a2", 7.0, 5.0, day.AddDays(-1), "Bonn"), R("b9", 1.0, 1.0, day, "Lima")));
        hereTable = ExcelFile.Load(here, null).Table;
        var thereTable = ExcelFile.Load(there, null).Table;

        // Every option: found once by its id, understandable, and working on real data once its open questions are answered.
        var ids = new HashSet<string>();
        var titles = new HashSet<string>();
        foreach (var recipe in GuideCatalog.All)
        {
            Check(ids.Add(recipe.Id), "Twice: " + recipe.Id);
            Check(titles.Add(recipe.Group + recipe.Title), "Two options look the same: " + recipe.Title);
            Check(recipe.Title.Length > 0 && recipe.Hint.Length > 0, recipe.Id + " needs a title and a hint");
            Check(GuideCatalog.Search(recipe.Title, recipe.Group, false).Contains(recipe), "Its title finds " + recipe.Id);
            Check(GuidePictures.Has(recipe.Id), "No picture for " + recipe.Id + ": add a line to GuidePictures.List.cs");
            var picture = GuidePictures.Create(recipe.Id, 48);
            Check(picture.Source.Width <= 300 && picture.Source.Height <= 66, "The picture of " + recipe.Id + " is too large to read: " + picture.Source.Width + " x " + picture.Source.Height);
            if (recipe.Full) continue;
            var task = Ready(recipe.Id, hereTable, thereTable, there);
            foreach (var ask in recipe.Asks)
            {
                var table = ask.There ? thereTable : hereTable;
                Func<GuideColumnType?, string, string> pick = (type, not) =>
                {
                    for (var i = 0; i < table.Columns.Count; i++)
                        if ((type == null || GuideWork.ColumnType(table, i) == type) && ExcelFile.Header(table.Columns[i]) != not) return ExcelColumns.StableName(table, i);
                    throw new Exception(recipe.Id + ": no column for " + ask.Label);
                };
                if (ask.Kind == GuideAskKind.Column && ask.Get(task).Length == 0) ask.Set(task, ask.Joint ? GuideFiles.JointName(hereTable, thereTable, pick(ask.Type, "")) : pick(ask.Type, ""), hereTable, thereTable);
                else if (ask.Kind == GuideAskKind.Columns && ask.List(task).Count == 0)
                {
                    string one = pick(ask.Type, recipe.Kind == GuideTaskKind.Group ? "Customer" : "");
                    var two = new List<string> { recipe.Kind == GuideTaskKind.Group && ask.Label == "One row for each" ? "Customer" : one };
                    if (recipe.Kind == GuideTaskKind.Combine) two.Add("Customer");
                    ask.SetList(task, two, hereTable, thereTable);
                }
                else if (ask.Kind == GuideAskKind.Ticks) ask.Test(task).Values.Add(ExcelFile.UniqueValues(hereTable, GuideWork.IndexOf(hereTable, ask.Test(task).Column))[0]);
                else if (ask.Kind == GuideAskKind.Value && string.IsNullOrEmpty(ask.Test(task).Values[ask.At]))
                    ask.Test(task).Values[ask.At] = ask.Type == GuideColumnType.Date ? ExpressionEngine.ToText(day) : ask.Type == GuideColumnType.Number ? "2" : "a";
                else if (ask.Kind == GuideAskKind.Number && ask.Get(task).Length == 0) ask.Set(task, "20", hereTable, thereTable);
                else if (ask.Kind == GuideAskKind.Text && ask.Get(task).Length == 0) ask.Set(task, "x", hereTable, thereTable);
            }
            foreach (var pair in task.Pairs)
                if (pair.Left.Length == 0) pair.Left = pair.Right = "Qty";
            recipe.Prepare(task, hereTable, thereTable);
            var s = Session2(here);
            s.Tasks.Insert(s.PlaceFor(recipe.Kind), task);
            s.Refresh(1);
            Check(s.FirstProblem() == null, recipe.Id + ": " + s.FirstProblem());
            Check(GuideWork.Describe(task).Length > 0, recipe.Id + " has no description");
            RunSaved(s);
            if (recipe.OneTable) continue;
            // The same on each of two files.
            s = Many(LoadFolderOutput.PerFile, null, here, Write(@"ready\A2.xlsx", ExcelFile.Load(here, null).Table));
            s.Tasks.Add(task);
            s.Refresh(1);
            Check(s.FirstProblem() == null, recipe.Id + " per file: " + s.FirstProblem());
        }

        foreach (var name in GuidePictures.Names)
            Check(name == "legend" || ids.Contains(name), "A picture without an option: " + name);

        Func<string, string[], DataTable> run = (id, answers) =>
        {
            var s = Session2(here);
            Add(s, Ready(id, hereTable, thereTable, there, answers));
            return s.Result;
        };
        Action<string, string, string, string[]> gives = (expected, id, column, answers) => Same(expected, Column(run(id, answers), column), id);
        var none = new string[0];
        // Matching columns are suggested, so these need no answer at all.
        gives("a3|a4", "compare-a-only", "Order No", none);
        gives("b9", "compare-b-only", "Order No", none);
        gives("a1|a2", "compare-both", "Order No", none);
        gives("a3|a4|b9", "compare-not-both", "Order No", none);
        gives("Only in the first file|Only in the first file|Only in the other file", "compare-not-both", "Comparison", none);
        gives("Same|Same|Only in the first file|Only in the first file|Only in the other file", "compare-marked", "Comparison", none);
        gives("a2", "compare-changed", "Order No", none);
        gives("a1", "compare-same", "Order No", none);
        gives("a1", "compare-several", "Order No", none);
        gives("6", "compare-one", "Qty difference", new[] { "Compare this column of A", "Qty", "with this column of B", "Qty" });
        gives("Oslo|Bonn||", "fill-one", "City", new[] { "Which column of B?", "City" });
        gives("Rome|Bonn||", "fill-last", "Last City", new[] { "Which column of B?", "City" });
        gives("Oslo|Bonn", "fill-inner", "City", new[] { "Which column of B?", "City" });
        gives("2|7||", "fill-one", "Qty (other file)", new[] { "Which column of B?", "Qty" });
        gives("Oslo|Bonn|Not found|Not found", "fill-text", "City", new[] { "Which column of B?", "City" });
        gives("11|5||", "fill-total", "Total Paid", new[] { "Which numbers of B?", "Paid" });
        gives("Yes|Yes|No|No", "fill-exists", "In other file", none);
        gives("2|1|0|0", "fill-count", "Rows in other file", none);
        gives("Oslo, Rome|Bonn||", "fill-list", "All City", new[] { "Which column of B?", "City" });
        gives("-1|0|2.5|8", "fill-left", "Left", new[] { "Number of A", "Unit Price", "minus the total of this column of B", "Paid" });
        gives("10|5||", "fill-times", "Amount", new[] { "Number of A", "Qty", "times number of B", "Paid" });
        gives("2|7|4|0", "fill-refresh", "Qty", none);
        gives("2|7|4|0|1", "fill-sync", "Qty", none);
        gives("Oslo|Bonn||", "fill-all", "City", none);
        gives("a1|a2|a3|a4|b9", "rows-new", "Order No", none);
        // Rows, dates, duplicates.
        gives("a1|a3", "keep-values", "Order No", new[] { "Keep these", "Open" });
        gives("a2|a4", "remove-values", "Order No", new[] { "Remove these", "Open" });
        gives("a1|a2|a3", "remove-zero", "Order No", new[] { "Column", "Qty" });
        gives("a4", "keep-missing", "Order No", new[] { "Which columns may not be empty?", "Due Date|Status" });
        gives("a1|a2|a3", "keep-complete", "Order No", new[] { "Which columns must be filled in?", "Due Date|Status" });
        gives("a1|a2|a3|a4", "remove-empty", "Order No", none);
        gives("a1|a2", "date-overdue", "Order No", new[] { "Which date?", "Due Date" });
        gives("a1", "date-overdue-open", "Order No", new[] { "Which date?", "Due Date", "These are done", "Closed" });
        gives("a1", "date-older", "Order No", new[] { "Which date?", "Order Date", "Days", "30" });
        gives("a4", "date-none", "Order No", new[] { "Which date?", "Due Date" });
        gives("a3|a2|a4", "dup-newest", "Order No", new[] { "One row for each", "Customer", "Newest", "Order Date" });
        gives("a1|a2|a4", "dup-smallest", "Order No", new[] { "One row for each", "Customer", "Smallest", "Qty" });
        gives("a1|a3", "dup-show", "Order No", new[] { "Rows are the same when these are the same", "Customer" });
        gives("2|1|1", "dup-count", "Times", new[] { "Rows are the same when these are the same", "Customer" });
        // Totals.
        gives("Ann Lee|Bob Ray|Cy Oh|Total", "total-each", "Customer", new[] { "For each", "Customer", "Add up", "Qty" });
        gives("6|1|0|7", "total-each", "Sum of Qty", new[] { "For each", "Customer", "Add up", "Qty" });
        gives("6|1", "top-each", "Sum of Qty", new[] { "For each", "Customer", "Add up", "Qty", "How many?", "2" });
        gives("7", "total-all", "Sum of Qty", new[] { "Add up", "Qty" });
        gives("6|1|0", "group-sum", "Qty", new[] { "One row for each", "Customer", "Add up", "Qty" });
        gives("a1, a3|a2|a4", "group-list", "Order No", new[] { "One row for each", "Customer", "List the values of", "Order No" });
        Check(run("profile", none).Rows.Count == 9, "A profile has a row per column");
        // Columns, calculations, dates and text.
        Check(run("columns-keep", new[] { "Keep these", "Qty|Status" }).Columns.Count == 2 && run("columns-remove", new[] { "Remove these", "Qty|Status" }).Columns.Count == 7, "Keep or remove columns");
        Check(ExcelFile.Header(run("columns-front", new[] { "Put these first", "Qty|Status" }).Columns[1]) == "Status" && run("columns-front", new[] { "Put these first", "Qty" }).Columns.Count == 9, "Columns to the front");
        Check(run("columns-empty", none).Columns.Count == 8, "The empty column goes");
        gives("20|5|10|0", "calc-times", "Amount", none);
        gives("12|6|6.5|8", "calc-sum", "Total", new[] { "Add up", "Qty|Unit Price" });
        gives("6|3|3.25|4", "calc-average", "Average", new[] { "Average of", "Qty|Unit Price" });
        gives("400|400|-37.5|", "calc-change", "Change %", new[] { "Old number", "Qty", "New number", "Unit Price" });
        gives("8|4|2|6.4", "calc-without-tax", "Without tax", new[] { "Price with tax", "Unit Price", "Tax in %", "25" });
        gives("Overdue|Overdue|On time|", "date-status", "Status 2", new[] { "Date", "Due Date" });
        gives("40|20|1|0", "date-age", "Days ago", new[] { "Date", "Order Date" });
        gives("Ann|Bob|Ann|Cy", "split-name", "First name", new[] { "Split", "Customer" });
        gives("x.com|y.com|x.com|", "split-email", "Email domain", none);
        gives("INV-a1|INV-a2|INV-a3|INV-a4", "text-prefix", "New value", new[] { "Column", "Order No", "Text before it", "INV-" });
        gives("Unknown|Unknown|Unknown|Unknown", "if-empty", "Filled", new[] { "Column", "Notes" });
        // Colours by ticks and by the other file.
        Same("GGGGGGGGG|GGGGGGGGG|RRRRRRRRR|RRRRRRRRR", Fills(run("color-in-out", none)), "In and out");
        Same("...Y.....|...R.....|...G.....|...R.....", Fills(run("color-lights", new[] { "In these columns", "Qty", "Green from", "4", "Yellow from", "2" })), "Traffic lights");

        // Date ranges at their edges.
        var month = new DateTime(day.Year, day.Month, 1);
        var week = day.AddDays(-(((int)day.DayOfWeek + 6) % 7));
        Func<GuideOp, DateTime, string> edges = (op, from) =>
        {
            DateTime to = op == GuideOp.NextMonth ? from.AddMonths(1) : op == GuideOp.LastYear ? from.AddYears(1) : from.AddDays(7);
            return Rows(Table(new[] { "Id", "When" }, R("a", from.AddMinutes(-1)), R("b", from), R("c", to.AddMinutes(-1)), R("d", to), R("e", null), R("f", "n/a")), T("When", op), false);
        };
        Same("b|c", edges(GuideOp.LastWeek, week.AddDays(-7)), "Last week");
        Same("b|c", edges(GuideOp.NextWeek, week.AddDays(7)), "Next week");
        Same("b|c", edges(GuideOp.NextMonth, month.AddMonths(1)), "Next month");
        Same("b|c", edges(GuideOp.LastYear, new DateTime(day.Year - 1, 1, 1)), "Last year");
        var odd = Table(new[] { "Id", "V" }, R("a", 5.0), R("b", "n/a"), R("c", null), R("d", day), R("e", "7"));
        Same("b|d", Rows(odd, T("V", GuideOp.NotNumber), false), "Not a number");
        Check(Rows(odd, T("V", GuideOp.NotDate), false).StartsWith("a|b", StringComparison.Ordinal), "Not a date");
        // Periods.
        var dates = Table(new[] { "D", "N" }, R(new DateTime(2026, 1, 31), 1.0), R(new DateTime(2026, 3, 31), 2.0), R(new DateTime(2026, 4, 1), 4.0), R(new DateTime(2026, 12, 31), 8.0), R(null, 16.0));
        Func<GuidePeriod, string> per = p => { var lookup = new RowLookup(dates); var list = new List<string>(); foreach (DataRow r in dates.Rows) { lookup.Row = r; list.Add(ExpressionEngine.ToText(ExpressionEngine.Evaluate(GuideTotals.PeriodFormula("$D", p), lookup.Find))); } return string.Join("|", list.ToArray()); };
        Same("2026-Q1|2026-Q1|2026-Q2|2026-Q4|", per(GuidePeriod.Quarter), "Quarters");
        Same("2026-01|2026-03|2026-04|2026-12|", per(GuidePeriod.Month), "Months");
        Same("2026|2026|2026|2026|", per(GuidePeriod.Year), "Years");
        Same("6 Saturday|2 Tuesday|3 Wednesday|4 Thursday|", per(GuidePeriod.Weekday), "Weekdays");
        Same("26/01/2026|30/03/2026|30/03/2026|28/12/2026|", per(GuidePeriod.Week), "Weeks");

        // Search: words in any order, other words for the same thing, topics, and what one result per file cannot do.
        Check(GuideCatalog.Search("vlookup", null, false).Count > 3 && GuideCatalog.Search("month total", null, false).Exists(r => r.Id == "total-month"), "Search by other words");
        Check(GuideCatalog.Search("DUPLICATES", GuideGroup.Colours, false).TrueForAll(r => r.Group == GuideGroup.Colours) && GuideCatalog.Search("zzz", null, false).Count == 0, "Search in a topic");
        Check(!GuideCatalog.Search("", null, true).Exists(r => r.OneTable), "Options for one table");
        Check(GuideCatalog.Groups(true)[0] == GuideGroup.Compare && GuideCatalog.Groups(false).Count == GuideCatalog.Groups(true).Count, "Topics");
        // A question without an answer is named, not guessed.
        string problem;
        Check(Session2(here).Try(0, Ready("dup-first", hereTable, null, null), out problem) == null && problem.Contains("Tick at least one column"), "Unanswered: " + problem);
        // An unsure guess stays open: two dates fit here.
        Check(Ready("sort-large", Table(new[] { "Order No", "X", "Y" }, R(1.0, 2.0, 3.0)), null, null).Sorts[0].Column == "", "No guess between two numbers");
        Check(Ready("sort-large", Table(new[] { "Order No", "X" }, R(1.0, 2.0)), null, null).Sorts[0].Column == "X", "The only number that is no code");
    }

    static void RecipePage(string pictures)
    {
        string a = Write(@"cards\Old.xlsx", Table(new[] { "Order No", "Customer", "Amount", "Due Date" }, R("1", "Ann", 5.0, DateTime.Today.AddDays(-2)), R("2", "Bob", 6.0, DateTime.Today.AddDays(4)), R("3", "Ann", 7.0, DateTime.Today)));
        string b = Write(@"cards\New.xlsx", Table(new[] { "Order No", "Amount" }, R("2", 6.5), R("3", 7.0), R("4", 9.0)));
        var page = new GuidePage();
        var window = new Window { Content = new Frame { Content = page }, Width = 1180, Height = 760, Left = -5000, Top = 0, ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual };
        window.Show();
        Pump();
        try
        {
            var session = (GuideSession)Field(page, "_session");
            var question = (StackPanel)Field(page, "Question");
            var finder = (StackPanel)Field(page, "Finder");
            var buttons = (StackPanel)Field(page, "Buttons");
            var preview = (DataGrid)Field(page, "Preview");
            Func<string, Button> option = id => All<Button>(question).Find(x => Equals(x.Tag, id));
            Action<string> click = id => { Check(option(id) != null, "Not in the menu: " + id); option(id).RaiseEvent(new RoutedEventArgs(Button.ClickEvent)); Pump(); };
            Call(page, "OpenFile", a);
            Pump();
            Card(page, "Two Excel files").IsChecked = true;
            Pump();
            Call(page, "OpenSecond", b);
            Picture(page, pictures, "c1-two-files");
            Press(buttons, "Next: what to do");
            Picture(page, pictures, "c2-menu");
            Check(All<Button>(question).Count == GuideCatalog.All.Count, "Every option is a card");
            // The second file and its matching column are known already: one click and a result.
            click("compare-a-only");
            Picture(page, pictures, "c3-a-only");
            Check(preview.Items.Count == 1 && ((TextBlock)Field(page, "Problem")).Text == "", "Rows only A has, without a question");
            Press(buttons, "Cancel");
            click("compare-b-only");
            Check(preview.Items.Count == 1, "Rows only B has");
            Press(buttons, "Cancel");
            click("compare-both");
            Check(preview.Items.Count == 2, "Rows both have");
            Press(question, "Swap the two files");
            Check(session.Source.File.Path == b && preview.Items.Count == 2, "Swapped inside a ready-made option");
            Press(question, "Swap the two files");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 1 && session.Result.Rows.Count == 2, "Added");

            // A special way to match stays with its own option.
            click("fill-band");
            var band = (GuideTask)Field(page, "_draft");
            Check(band.Pairs.Count == 1 && band.Pairs[0].Op == GuidePairOp.AtLeast, "A band matches from a number on");
            band.Pairs[0].Left = band.Pairs[0].Right = "Amount";
            Press(buttons, "Cancel");
            click("compare-both");
            Check(((GuideTask)Field(page, "_draft")).Pairs[0].Op == GuidePairOp.Same && ((GuideTask)Field(page, "_draft")).Pairs[0].Left == "Order No", "The next option matches by the key again");
            Press(buttons, "Cancel");

            // Search and topics.
            All<TextBox>(finder)[0].Text = "overdue";
            Pump();
            Picture(page, pictures, "c4-search");
            Check(option("date-overdue") != null && option("color-overdue") != null && option("sort-az") == null, "Search");
            All<RadioButton>(finder).Find(r => Equals(r.Content, "Rows by date")).IsChecked = true;
            Pump();
            Check(option("date-overdue") != null && option("color-overdue") == null, "Search in a topic");
            All<TextBox>(finder)[0].Text = "vlookup";
            Pump();
            Press(question, "Search in all topics");
            Check(option("fill-one") != null, "Search everywhere");
            Press(finder, "Clear");
            Check(All<Button>(question).Count == GuideCatalog.All.Count, "Cleared");

            // A few columns to choose, then reopen, then every question.
            click("total-each");
            Picture(page, pictures, "c5-total");
            Press(buttons, "Add this step");
            Same("7|6|13", Column(session.Result, "Sum of Amount"), "Totals by clicking");
            Call(page, "EditTask", 1);
            Pump();
            Check(All<ComboBox>(question).Count == 2 && All<ComboBox>(question)[0].SelectedIndex == 1, "Reopened with its few questions");
            Press(buttons, "All options...");
            Check(All<ComboBox>(question).Count > 4, "Every question");
            Picture(page, pictures, "c6-all-options");
            Press(buttons, "Keep the change");
            Same("7|6|13", Column(session.Result, "Sum of Amount"), "The same answers");
            click("color-due");
            Check(((GuideTask)Field(page, "_draft")).Kind == GuideTaskKind.Highlight, "Colours");
            Call(page, "CloseDraft");
            Call(page, "ShowMenu");
            click("chart-column");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 3, "Chart of the totals: " + ((TextBlock)Field(page, "Problem")).Text);

            // Every option opens without an error message and without leaving the page.
            foreach (var recipe in GuideCatalog.All)
            {
                Call(page, "NewTask", recipe);
                Pump();
                Check(((TextBlock)Field(page, "Problem")).Text == "", recipe.Id + " complains before an answer");
                Check(question.Children.Count > 1, recipe.Id + " shows nothing");
            }
            Call(page, "CloseDraft");
        }
        finally
        {
            window.Close();
        }
    }

    // ---------- the page ----------

    static object Call(object target, string method, params object[] args)
    {
        try { return target.GetType().GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(target, args); }
        catch (TargetInvocationException ex) { throw new Exception(method + ": " + ex.InnerException, ex); }
    }

    static object Field(object target, string name)
    {
        return target.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(target);
    }

    static void Pump()
    {
        var frame = new DispatcherFrame();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
        Dispatcher.PushFrame(frame);
    }

    static List<T> All<T>(DependencyObject root) where T : DependencyObject
    {
        var list = new List<T>();
        foreach (var child in LogicalTreeHelper.GetChildren(root))
        {
            var d = child as DependencyObject;
            if (d == null) continue;
            if (d is T) list.Add((T)d);
            list.AddRange(All<T>(d));
        }
        return list;
    }

    // The blank task of a kind, with every question.
    static void NewTask(GuidePage page, GuideTaskKind kind)
    {
        foreach (var recipe in GuideCatalog.All)
            if (recipe.Kind == kind && recipe.Full && recipe.Start == null && recipe.Id.StartsWith("own-", StringComparison.Ordinal))
            {
                Call(page, "NewTask", recipe);
                return;
            }
        throw new Exception("No blank option for " + kind);
    }

    static RadioButton Card(GuidePage page, string text)
    {
        var card = All<RadioButton>((StackPanel)Field(page, "Question")).Find(r => ((TextBlock)r.Content).Text == text);
        Check(card != null, "No answer \"" + text + "\"");
        return card;
    }

    static Button Press(DependencyObject root, string text)
    {
        var button = All<Button>(root).Find(b => Equals(b.Content, text));
        Check(button != null, "No button \"" + text + "\"");
        button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Pump();
        return button;
    }

    static void Picture(GuidePage page, string pictures, string name)
    {
        Picture2(page, pictures, name);
    }

    static void Picture2(Page page, string pictures, string name)
    {
        Pump();
        if (pictures == null) return;
        page.UpdateLayout();
        var bitmap = new RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(page);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(bitmap));
        using (var file = File.Create(Path.Combine(pictures, name + ".png"))) png.Save(file);
    }

    static void PageFlow(string pictures)
    {
        string path = Path.Combine(_folder, "page.xlsx");
        ExcelFile.Save(Table(new[] { "Order No", "Customer Name", "Order Date", "Unit Price", "Qty", "State" },
            R("a1", "Ann Lee", DateTime.Today, 2.0, 5.0, "Open"), R("a2", "Bob Ray", DateTime.Today.AddDays(-40), 3.0, 1.0, "Closed"),
            R("a3", "Cy Oh", DateTime.Today.AddDays(9), 4.0, 2.0, "On hold")), path);
        var page = new GuidePage();
        var window = new Window { Content = new Frame { Content = page }, Width = 1180, Height = 720, Left = -5000, Top = 0, ShowInTaskbar = false, ShowActivated = false, WindowStartupLocation = WindowStartupLocation.Manual };
        window.Show();
        Pump();
        try
        {
            Picture(page, pictures, "0-start");
            Call(page, "OpenFile", path);
            Pump();
            var session = (GuideSession)Field(page, "_session");
            Check(session.Table(0) != null && session.Table(0).Rows.Count == 3, "The page loads the file");
            Picture(page, pictures, "1-file");

            var question = (StackPanel)Field(page, "Question");
            var buttons = (StackPanel)Field(page, "Buttons");
            Press(buttons, "Next: what to do");
            Picture(page, pictures, "2-menu");

            // Every question opens, stays inside the page at its narrowest, and is not an error before it is answered.
            foreach (GuideTaskKind kind in Enum.GetValues(typeof(GuideTaskKind)))
            {
                NewTask(page, kind);
                Picture(page, pictures, "3-" + kind);
                Check(((TextBlock)Field(page, "Problem")).Text == "", kind + " complains before an answer");
                Check(question.Children.Count > 1, kind + " asks nothing");
                Call(page, "CloseDraft");
            }
            foreach (GuideCalcType type in Enum.GetValues(typeof(GuideCalcType)))
            {
                NewTask(page, GuideTaskKind.Calculate);
                ((GuideTask)Field(page, "_draft")).Calc.Type = type;
                Call(page, "ShowTask");
                Picture(page, pictures, "4-" + type);
                Call(page, "CloseDraft");
            }

            // Answer by clicking: keep the open orders.
            NewTask(page, GuideTaskKind.Filter);
            Pump();
            var column = All<ComboBox>(question)[0];
            column.SelectedIndex = 5;
            Pump();
            var open = All<CheckBox>(question).Find(c => c.Content is TextBlock && ((TextBlock)c.Content).Text == "Open");
            Check(open != null, "The column's values are offered as ticks");
            open.IsChecked = true;
            Call(page, "ShowDraft");
            Picture(page, pictures, "5-filter-answered");
            Check(((DataGrid)Field(page, "Preview")).Items.Count == 1, "The preview shows one row");
            Press(buttons, "Add this step");
            Check(session.Tasks.Count == 1 && session.Result.Rows.Count == 1, "The step is added");

            // A calculated column.
            NewTask(page, GuideTaskKind.Calculate);
            Pump();
            All<TextBox>(question)[0].Text = "Total";
            var boxes = All<ComboBox>(question);
            boxes[1].SelectedIndex = 3;
            boxes[2].SelectedIndex = 2;
            boxes[4].SelectedIndex = 4;
            Card(page, "Whole number").IsChecked = true;
            Call(page, "ShowDraft");
            Picture(page, pictures, "6-total");
            Press(buttons, "Add this step");
            Same("10", Column(session.Result, "Total"), "Total from clicks");

            // Reopening shows the same answers, and Cancel changes nothing.
            Call(page, "EditTask", 0);
            Pump();
            Check(All<ComboBox>(question)[0].SelectedIndex == 5, "The chosen column is shown again");
            Card(page, "Remove the rows that match").IsChecked = true;
            Press(buttons, "Cancel");
            Check(session.Result.Rows.Count == 1 && !session.Tasks[0].Exclude, "Cancel keeps the old answer");

            // Next file, save, review and run.
            Press(buttons, "That is all: choose where it goes");
            Picture(page, pictures, "7-save");
            Check(session.Save.Path.EndsWith("page - result.xlsx", StringComparison.Ordinal), "Suggested file: " + session.Save.Path);
            Press(buttons, "Next: review");
            Picture(page, pictures, "8-review");
            PipelineDefinition sent = null;
            page.OpenInBuilder = (def, saved) => { sent = def; Check(saved == null, "Not saved yet"); return true; };
            Press(buttons, "Open in Builder");
            Check(sent != null && sent.Nodes.Count == 4, "Builder gets four steps");
            Press(buttons, "Run now");
            Picture(page, pictures, "9-done");
            Same("10", Column(ExcelFile.Load(session.Save.Path, null).Table, "Total"), "The file Run now wrote");

            // Builder shows what it was given.
            var builder = new PipelinePage();
            window.Content = new Frame { Content = builder };
            Pump();
            Check(builder.Open(sent, null), "Builder opens it");
            Pump();
            Check(((PipelineDefinition)Field(builder, "_def")).Nodes.Count == 4, "Builder holds the steps");
            Check(PipelineStepEditor.Prepare(sent, sent.Nodes[2], x => { }) != null, "Builder can edit the calculated column");
        }
        finally
        {
            window.Close();
        }
    }

    [STAThread]
    static int Main(string[] args)
    {
        _folder = Path.Combine(Path.GetTempPath(), "Guide-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_folder);
        try
        {
            string pictures = args.Length > 0 && args[0].Length > 1 ? args[0] : null;
            // RunGuideTests.ps1 runs the parts next to each other; without a name all of them run.
            string part = args.Length > 1 ? args[1] : null;
            if (part == null || part == "logic")
            {
                Engine();
                Conditions();
                Calculations();
                Flow();
                SavedText();
                Order();
                ManyFiles();
            }
            if (part == null || part == "options")
                Recipes();
            if (part == null || part == "styles")
            {
                Styles();
                StylePage(pictures);
                RunList(pictures);
            }
            if (part == null || part == "pages")
            {
                PageFlow(pictures);
                ManyPage(pictures);
            }
            if (part == null || part == "menu")
                RecipePage(pictures);
            Console.WriteLine("Passed " + _checks + " Guided mode checks" + (part == null ? "." : " (" + part + ")."));
            return 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex);
            return 1;
        }
        finally
        {
            Directory.Delete(_folder, true);
        }
    }
}
