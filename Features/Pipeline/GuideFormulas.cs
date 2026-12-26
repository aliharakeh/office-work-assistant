using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public enum GuideOp
    {
        Is,
        IsNot,
        OneOf,
        NotOneOf,
        Contains,
        NotContains,
        StartsWith,
        EndsWith,
        Blank,
        NotBlank,
        Greater,
        AtLeast,
        Less,
        AtMost,
        Between,
        Today,
        BeforeToday,
        AfterToday,
        ThisWeek,
        ThisMonth,
        LastMonth,
        ThisYear,
        LastDays,
        NextDays,
        LastWeek,
        NextWeek,
        NextMonth,
        LastYear,
        // More than so many days ago.
        OlderDays,
        // Filled, but with something else than a number or a date.
        NotNumber,
        NotDate
    }

    // One condition picked by clicking: a column, a test, and what to test against.
    public sealed class GuideTest
    {
        // A name from ExcelColumns.StableName, so it survives columns moving.
        public string Column { get; set; }
        public GuideOp Op { get; set; }
        // One value; two for Between; any number for OneOf and NotOneOf; the day count for LastDays, NextDays and OlderDays.
        public List<string> Values { get; set; }
        // Compare with this column instead of a value.
        public bool UseColumn { get; set; }
        public string OtherColumn { get; set; }

        public GuideTest()
        {
            Column = "";
            OtherColumn = "";
            Values = new List<string>();
        }
    }

    public enum GuideOperandKind
    {
        Column,
        Value,
        Today
    }

    public sealed class GuideOperand
    {
        public GuideOperandKind Kind { get; set; }
        // A column's stable name, or the typed value.
        public string Text { get; set; }

        public GuideOperand()
        {
            Text = "";
        }

        public static GuideOperand Of(GuideOperandKind kind, string text)
        {
            return new GuideOperand { Kind = kind, Text = text };
        }
    }

    public enum GuideCalcType
    {
        Math,
        JoinText,
        TextPart,
        Date,
        If,
        Same,
        Formula
    }

    public enum GuideMath
    {
        Add,
        Subtract,
        Multiply,
        Divide,
        PercentOf,
        AddPercent,
        TakePercent,
        ShareOf
    }

    public enum GuideText
    {
        First,
        Last,
        Middle,
        FirstWord,
        LastWord,
        Replace,
        Upper,
        Lower,
        Proper,
        Length,
        NoDigits,
        NoSymbols
    }

    public enum GuideDate
    {
        DaysBetween,
        AddDays,
        AddWeeks,
        AddMonths,
        AddYears,
        Year,
        YearMonth,
        MonthName,
        WeekdayName,
        StartOfWeek,
        StartOfMonth,
        EndOfMonth
    }

    // The answers for one new column.
    public sealed class GuideCalc
    {
        public string Header { get; set; }
        public GuideCalcType Type { get; set; }
        public GuideOperand Left { get; set; }
        public GuideOperand Right { get; set; }
        public GuideMath Math { get; set; }
        // Decimals to round a math result to; -1 = as it is.
        public int Round { get; set; }
        public GuideText Text { get; set; }
        public int Start { get; set; }
        public int Count { get; set; }
        public string Find { get; set; }
        public string ReplaceWith { get; set; }
        public GuideDate Date { get; set; }
        // How many days, weeks... to add; below zero goes back.
        public int Amount { get; set; }
        public List<GuideOperand> Parts { get; set; }
        public List<GuideTest> Tests { get; set; }
        public bool MatchAll { get; set; }
        public GuideOperand Then { get; set; }
        public GuideOperand Else { get; set; }
        public string Formula { get; set; }

        public GuideCalc()
        {
            Header = "";
            Left = new GuideOperand();
            Right = new GuideOperand();
            Round = 2;
            Start = 1;
            Count = 3;
            Find = "";
            ReplaceWith = "";
            Amount = 7;
            Parts = new List<GuideOperand>();
            Tests = new List<GuideTest>();
            MatchAll = true;
            Then = new GuideOperand { Kind = GuideOperandKind.Value };
            Else = new GuideOperand { Kind = GuideOperandKind.Value };
            Formula = "";
        }
    }

    // Turns picked choices into formulas of the shared engine. Pure logic, no WPF.
    // Rows whose cell is blank (or is text where a number or date is tested) never pass a "less than" or
    // "before" test: the engine would compare such cells as text and let them through.
    public static class GuideFormulas
    {
        // ---------- names and values ----------

        public static string Ref(DataTable table, string column)
        {
            int index = GuideWork.IndexOf(table, column);
            if (index < 0)
                throw new InvalidOperationException(string.IsNullOrWhiteSpace(column)
                    ? "Choose a column." : "There is no column \"" + column + "\".");
            // With two files side by side a column says which one it is from: $2_[Unit Price].
            return table.Columns[index].ExtendedProperties[GuideFiles.RefKey] as string ?? ExcelColumns.FormulaRef(table, index);
        }

        // A number stays a number; anything else is quoted text.
        public static string Literal(string value)
        {
            double number;
            return IsNumber(value, out number) ? Number(number) : Quote(value ?? "");
        }

        // Codes such as 007 stay text. A comma is the decimal sign only where the computer uses it as one.
        public static bool IsNumber(string value, out double number)
        {
            number = 0;
            var text = (value ?? "").Trim();
            if (text.Length == 0)
                return false;
            var digits = text.TrimStart('-', '+');
            if (digits.Length > 1 && digits[0] == '0' && char.IsDigit(digits[1]))
                return false;
            const NumberStyles style = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;
            return (double.TryParse(text, style, CultureInfo.InvariantCulture, out number) ||
                double.TryParse(text, style, CultureInfo.CurrentCulture, out number)) &&
                Math.Abs(number) < 1e15;
        }

        static string Number(double number)
        {
            string text = number.ToString("0.###############", CultureInfo.InvariantCulture);
            return number < 0 ? "(" + text + ")" : text;
        }

        // The engine has no escapes, so text holding both kinds of quote is glued from pieces.
        public static string Quote(string text)
        {
            if (text.IndexOf('"') < 0)
                return "\"" + text + "\"";
            if (text.IndexOf('\'') < 0)
                return "'" + text + "'";
            return "(\"" + text.Replace("\"", "\" & '\"' & \"") + "\")";
        }

        static bool IsDate(string value)
        {
            double number;
            return !IsNumber(value, out number) && ExpressionEngine.IsDateLike(value);
        }

        // ---------- conditions ----------

        public static bool NeedsValue(GuideOp op)
        {
            switch (op)
            {
                case GuideOp.Is:
                case GuideOp.IsNot:
                case GuideOp.OneOf:
                case GuideOp.NotOneOf:
                case GuideOp.Contains:
                case GuideOp.NotContains:
                case GuideOp.StartsWith:
                case GuideOp.EndsWith:
                case GuideOp.Greater:
                case GuideOp.AtLeast:
                case GuideOp.Less:
                case GuideOp.AtMost:
                case GuideOp.Between:
                case GuideOp.LastDays:
                case GuideOp.NextDays:
                case GuideOp.OlderDays:
                    return true;
                default:
                    return false;
            }
        }

        // The value is a number of days.
        public static bool CountsDays(GuideOp op)
        {
            return op == GuideOp.LastDays || op == GuideOp.NextDays || op == GuideOp.OlderDays;
        }

        // Tests that can read their value from another column.
        public static bool TakesColumn(GuideOp op)
        {
            return op == GuideOp.Is || op == GuideOp.IsNot || op == GuideOp.Contains || op == GuideOp.NotContains ||
                op == GuideOp.StartsWith || op == GuideOp.EndsWith || op == GuideOp.Greater || op == GuideOp.AtLeast ||
                op == GuideOp.Less || op == GuideOp.AtMost;
        }

        // Null when the test is complete.
        public static string CheckTest(DataTable table, GuideTest test)
        {
            if (string.IsNullOrWhiteSpace(test.Column))
                return "Choose a column for the condition.";
            if (GuideWork.IndexOf(table, test.Column) < 0)
                return "There is no column \"" + test.Column + "\".";
            if (test.UseColumn && TakesColumn(test.Op))
            {
                if (string.IsNullOrWhiteSpace(test.OtherColumn))
                    return "Choose the column to compare \"" + test.Column + "\" with.";
                return GuideWork.IndexOf(table, test.OtherColumn) < 0 ? "There is no column \"" + test.OtherColumn + "\"." : null;
            }
            if (!NeedsValue(test.Op))
                return null;
            int filled = test.Values.FindAll(v => !string.IsNullOrWhiteSpace(v)).Count;
            if (filled == 0 || (test.Op == GuideOp.Between && filled < 2))
                return test.Op == GuideOp.Between ? "Choose both ends of the range for \"" + test.Column + "\"."
                    : "Choose a value for \"" + test.Column + "\".";
            double days;
            if (CountsDays(test.Op) &&
                (!IsNumber(test.Values[0], out days) || days < 0 || days > 100000))
                return "Enter the number of days for \"" + test.Column + "\".";
            return null;
        }

        public static string Test(DataTable table, GuideTest test)
        {
            string x = Ref(table, test.Column);
            string value = "";
            bool date = false;
            bool number = false;
            if (test.UseColumn && TakesColumn(test.Op))
                value = Ref(table, test.OtherColumn);
            else if (test.Values.Count > 0)
            {
                double parsed;
                value = Literal(test.Values[0]);
                number = IsNumber(test.Values[0], out parsed);
                date = IsDate(test.Values[0]);
            }
            string filled;
            if (test.UseColumn && TakesColumn(test.Op))
            {
                var type = GuideWork.ColumnType(table, GuideWork.IndexOf(table, test.Column));
                var other = GuideWork.ColumnType(table, GuideWork.IndexOf(table, test.OtherColumn));
                filled = Filled(x, type == other ? type : GuideColumnType.Text) + " && " + Filled(value, type == other ? type : GuideColumnType.Text);
            }
            else
                filled = Filled(x, number ? GuideColumnType.Number : date ? GuideColumnType.Date : GuideColumnType.Text);
            switch (test.Op)
            {
                case GuideOp.Is: return x + " == " + value;
                case GuideOp.IsNot: return x + " != " + value;
                case GuideOp.OneOf: return Any(x, test.Values);
                case GuideOp.NotOneOf: return "!(" + Any(x, test.Values) + ")";
                case GuideOp.Contains: return "CONTAINS(" + x + ", " + value + ")";
                case GuideOp.NotContains: return "!CONTAINS(" + x + ", " + value + ")";
                case GuideOp.StartsWith: return "STARTSWITH(" + x + ", " + value + ")";
                case GuideOp.EndsWith: return "ENDSWITH(" + x + ", " + value + ")";
                case GuideOp.Blank: return "ISBLANK(" + x + ")";
                case GuideOp.NotBlank: return "!ISBLANK(" + x + ")";
                // A date with a time still belongs to its day.
                case GuideOp.Greater: return filled + " && " + x + (date ? " >= ADDDAYS(" + value + ", 1)" : " > " + value);
                case GuideOp.AtLeast: return filled + " && " + x + " >= " + value;
                case GuideOp.Less: return filled + " && " + x + " < " + value;
                case GuideOp.AtMost: return filled + " && " + x + (date ? " < ADDDAYS(" + value + ", 1)" : " <= " + value);
                case GuideOp.Between:
                {
                    string to = Literal(test.Values[1]);
                    return filled + " && " + x + " >= " + value + " && " + x +
                        (IsDate(test.Values[1]) ? " < ADDDAYS(" + to + ", 1)" : " <= " + to);
                }
                case GuideOp.Today: return Range(x, "$Today", "$Tomorrow");
                case GuideOp.BeforeToday: return IsDateCell(x) + " && " + x + " < $Today";
                case GuideOp.AfterToday: return IsDateCell(x) + " && " + x + " >= $Tomorrow";
                case GuideOp.ThisWeek: return Range(x, "$StartOfWeek", "ADDDAYS($EndOfWeek, 1)");
                case GuideOp.ThisMonth: return Range(x, "$StartOfMonth", "ADDDAYS($EndOfMonth, 1)");
                case GuideOp.LastMonth: return Range(x, "$StartOfPrevMonth", "$StartOfMonth");
                case GuideOp.ThisYear: return Range(x, "$StartOfYear", "ADDDAYS($EndOfYear, 1)");
                case GuideOp.LastDays: return Range(x, "ADDDAYS($Today, -" + value + ")", "$Tomorrow");
                case GuideOp.NextDays: return Range(x, "$Today", "ADDDAYS($Tomorrow, " + value + ")");
                case GuideOp.LastWeek: return Range(x, "$StartOfPrevWeek", "$StartOfWeek");
                case GuideOp.NextWeek: return Range(x, "$StartOfNextWeek", "ADDDAYS($EndOfNextWeek, 1)");
                case GuideOp.NextMonth: return Range(x, "$StartOfNextMonth", "ADDDAYS($EndOfNextMonth, 1)");
                case GuideOp.LastYear: return Range(x, "ADDYEARS($StartOfYear, -1)", "$StartOfYear");
                case GuideOp.OlderDays: return IsDateCell(x) + " && " + x + " < ADDDAYS($Today, -" + value + ")";
                case GuideOp.NotNumber: return "!ISBLANK(" + x + ") && ISBLANK(" + x + " * 1)";
                case GuideOp.NotDate: return "!ISBLANK(" + x + ") && ISBLANK(" + x + " - $Today)";
                default: throw new InvalidOperationException("Choose a test.");
            }
        }

        // True for a cell that holds this type. The math is blank for a cell that is not a number (or not a
        // date), so ISBLANK catches both.
        internal static string Filled(string x, GuideColumnType type)
        {
            return type == GuideColumnType.Number ? "!ISBLANK(" + x + " * 1)" : type == GuideColumnType.Date ? IsDateCell(x) : "!ISBLANK(" + x + ")";
        }

        internal static string IsDateCell(string x)
        {
            return "!ISBLANK(" + x + " - $Today)";
        }

        static string Range(string x, string from, string before)
        {
            return IsDateCell(x) + " && " + x + " >= " + from + " && " + x + " < " + before;
        }

        static string Any(string x, List<string> values)
        {
            var parts = new List<string>();
            foreach (var value in values)
                if (!string.IsNullOrWhiteSpace(value))
                    parts.Add(x + " == " + Literal(value));
            return string.Join(" || ", parts.ToArray());
        }

        public static string Tests(DataTable table, IList<GuideTest> tests, bool matchAll)
        {
            var parts = new List<string>();
            foreach (var test in tests)
                parts.Add(Test(table, test));
            if (parts.Count == 1)
                return parts[0];
            return "(" + string.Join(matchAll ? ") && (" : ") || (", parts.ToArray()) + ")";
        }

        // ---------- new columns ----------

        // Null when every answer the formula needs is there.
        public static string CheckCalc(DataTable table, GuideCalc calc)
        {
            switch (calc.Type)
            {
                case GuideCalcType.Math:
                    return CheckOperand(table, calc.Left, true, true) ?? CheckOperand(table, calc.Right, true, true);
                case GuideCalcType.JoinText:
                    if (calc.Parts.Count == 0)
                        return "Add the columns and text to put together.";
                    foreach (var part in calc.Parts)
                    {
                        var error = CheckOperand(table, part, false, true);
                        if (error != null)
                            return error;
                    }
                    return null;
                case GuideCalcType.TextPart:
                    if ((calc.Text == GuideText.First || calc.Text == GuideText.Last || calc.Text == GuideText.Middle) && calc.Count < 1)
                        return "Enter how many characters to take.";
                    if (calc.Text == GuideText.Middle && calc.Start < 1)
                        return "Enter the character to start at: 1 is the first.";
                    if (calc.Text == GuideText.Replace && string.IsNullOrEmpty(calc.Find))
                        return "Enter the text to replace.";
                    return CheckOperand(table, calc.Left, false, true);
                case GuideCalcType.Date:
                    return CheckOperand(table, calc.Left, false, true) ??
                        (calc.Date == GuideDate.DaysBetween ? CheckOperand(table, calc.Right, false, true) : null);
                case GuideCalcType.If:
                    if (calc.Tests.Count == 0)
                        return "Add a condition.";
                    foreach (var test in calc.Tests)
                    {
                        var error = CheckTest(table, test);
                        if (error != null)
                            return error;
                    }
                    // A blank result is a fair choice for either outcome.
                    return CheckOperand(table, calc.Then, false, false) ?? CheckOperand(table, calc.Else, false, false);
                case GuideCalcType.Same:
                    return CheckOperand(table, calc.Left, false, true);
                default:
                    var problem = ExpressionEngine.Validate(calc.Formula);
                    return problem == null ? null : "Formula: " + problem;
            }
        }

        static string CheckOperand(DataTable table, GuideOperand operand, bool number, bool required)
        {
            if (operand.Kind == GuideOperandKind.Today)
                return null;
            if (operand.Kind == GuideOperandKind.Column)
            {
                if (string.IsNullOrWhiteSpace(operand.Text))
                    return "Choose a column.";
                return GuideWork.IndexOf(table, operand.Text) < 0 ? "There is no column \"" + operand.Text + "\"." : null;
            }
            double parsed;
            if (number && !IsNumber(operand.Text, out parsed))
                return "Enter a number.";
            // Spaces alone are fine: they can separate the parts of a text.
            return required && string.IsNullOrEmpty(operand.Text) ? "Enter a value." : null;
        }

        public static string Operand(DataTable table, GuideOperand operand)
        {
            if (operand.Kind == GuideOperandKind.Today)
                return "$Today";
            return operand.Kind == GuideOperandKind.Column ? Ref(table, operand.Text) : Literal(operand.Text);
        }

        // Every type except If, which the Add columns step stores as three formulas.
        public static string Calc(DataTable table, GuideCalc calc)
        {
            switch (calc.Type)
            {
                case GuideCalcType.Math: return MathFormula(table, calc);
                case GuideCalcType.JoinText:
                {
                    var parts = new List<string>();
                    foreach (var part in calc.Parts)
                        parts.Add(part.Kind == GuideOperandKind.Value ? Quote(part.Text) : Operand(table, part));
                    // Glue even a single part, so the result is text.
                    return parts.Count == 1 ? parts[0] + " & \"\"" : string.Join(" & ", parts.ToArray());
                }
                case GuideCalcType.TextPart: return TextFormula(Operand(table, calc.Left), calc);
                case GuideCalcType.Date: return DateFormula(table, calc);
                case GuideCalcType.Same: return Operand(table, calc.Left);
                case GuideCalcType.If:
                    return "IF(" + Tests(table, calc.Tests, calc.MatchAll) + ", " + Operand(table, calc.Then) + ", " + Operand(table, calc.Else) + ")";
                default: return calc.Formula.Trim();
            }
        }

        static string MathFormula(DataTable table, GuideCalc calc)
        {
            string a = Operand(table, calc.Left);
            string b = Operand(table, calc.Right);
            string formula;
            switch (calc.Math)
            {
                // As in Excel, a blank cell adds nothing; without this the engine would glue text.
                case GuideMath.Add: formula = ZeroIfBlank(calc.Left, a) + " + " + ZeroIfBlank(calc.Right, b); break;
                case GuideMath.Subtract: formula = ZeroIfBlank(calc.Left, a) + " - " + ZeroIfBlank(calc.Right, b); break;
                case GuideMath.Multiply: formula = a + " * " + b; break;
                case GuideMath.Divide: formula = a + " / " + b; break;
                case GuideMath.PercentOf: formula = a + " * " + b + " / 100"; break;
                case GuideMath.AddPercent: formula = a + " * (1 + " + ZeroIfBlank(calc.Right, b) + " / 100)"; break;
                case GuideMath.TakePercent: formula = a + " * (1 - " + ZeroIfBlank(calc.Right, b) + " / 100)"; break;
                default: formula = a + " / " + b + " * 100"; break;
            }
            return calc.Round < 0 ? formula : "ROUND(" + formula + ", " + calc.Round.ToString(CultureInfo.InvariantCulture) + ")";
        }

        internal static string ZeroIfBlank(GuideOperand operand, string text)
        {
            return operand.Kind == GuideOperandKind.Column ? "IF(ISBLANK(" + text + "), 0, " + text + ")" : text;
        }

        static string TextFormula(string x, GuideCalc calc)
        {
            string count = calc.Count.ToString(CultureInfo.InvariantCulture);
            switch (calc.Text)
            {
                case GuideText.First: return "LEFT(" + x + ", " + count + ")";
                case GuideText.Last: return "RIGHT(" + x + ", " + count + ")";
                case GuideText.Middle: return "MID(" + x + ", " + calc.Start.ToString(CultureInfo.InvariantCulture) + ", " + count + ")";
                case GuideText.FirstWord: return "FIRSTWORD(" + x + ")";
                case GuideText.LastWord: return "LASTWORD(" + x + ")";
                case GuideText.Replace: return "SUBSTITUTE(" + x + ", " + Quote(calc.Find) + ", " + Quote(calc.ReplaceWith ?? "") + ")";
                case GuideText.Upper: return "UPPER(" + x + ")";
                case GuideText.Lower: return "LOWER(" + x + ")";
                case GuideText.Proper: return "PROPER(" + x + ")";
                case GuideText.Length: return "LEN(" + x + ")";
                case GuideText.NoDigits: return "REMOVEDIGITS(" + x + ")";
                default: return "CLEARSYMBOLS(" + x + ")";
            }
        }

        // A row without a date there gets a blank. Without the test, Fill columns would stop at that row.
        static string DateFormula(DataTable table, GuideCalc calc)
        {
            string formula = DatePart(table, calc);
            if (calc.Left.Kind != GuideOperandKind.Column || calc.Date == GuideDate.DaysBetween)
                return formula;
            return "IF(" + IsDateCell(Operand(table, calc.Left)) + ", " + formula + ", \"\")";
        }

        static string DatePart(DataTable table, GuideCalc calc)
        {
            string x = Operand(table, calc.Left);
            string amount = calc.Amount.ToString(CultureInfo.InvariantCulture);
            switch (calc.Date)
            {
                case GuideDate.DaysBetween: return Operand(table, calc.Right) + " - " + x;
                case GuideDate.AddDays: return "ADDDAYS(" + x + ", " + amount + ")";
                case GuideDate.AddWeeks: return "ADDWEEKS(" + x + ", " + amount + ")";
                case GuideDate.AddMonths: return "ADDMONTHS(" + x + ", " + amount + ")";
                case GuideDate.AddYears: return "ADDYEARS(" + x + ", " + amount + ")";
                case GuideDate.Year: return "YEAR(" + x + ")";
                case GuideDate.YearMonth: return "FORMAT(" + x + ", \"yyyy-MM\")";
                case GuideDate.MonthName: return "FORMAT(" + x + ", \"MMMM\")";
                case GuideDate.WeekdayName: return "FORMAT(" + x + ", \"dddd\")";
                case GuideDate.StartOfWeek: return "STARTOFWEEK(" + x + ")";
                case GuideDate.StartOfMonth: return "STARTOFMONTH(" + x + ")";
                default: return "ENDOFMONTH(" + x + ")";
            }
        }
    }
}
