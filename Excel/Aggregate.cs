using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Excel
{
    // How several cells become one: shared by Group rows and Summarize.
    public enum AggregateKind
    {
        FirstNonBlank,
        First,
        Last,
        LastNonBlank,
        Sum,
        // Cells that are not blank.
        Count,
        // Every row, blank or not.
        CountRows,
        CountDistinct,
        Average,
        Min,
        Max,
        Join,
        JoinDistinct
    }

    public static class Aggregate
    {
        static Aggregate()
        {
            var values = new List<object> { "3", 4.0, DBNull.Value, " ", "x", 4.0 };
            if (!Equals(Compute(AggregateKind.Sum, values, null), 11.0) ||
                !Equals(Compute(AggregateKind.Count, values, null), 4.0) ||
                !Equals(Compute(AggregateKind.CountRows, values, null), 6.0) ||
                !Equals(Compute(AggregateKind.CountDistinct, values, null), 3.0) ||
                !Equals(Compute(AggregateKind.Max, values, null), 4.0) ||
                !Equals(Compute(AggregateKind.FirstNonBlank, values, null), "3") ||
                (string)Compute(AggregateKind.JoinDistinct, values, ", ") != "3, 4, x")
                throw new InvalidOperationException("Aggregate check failed.");
        }

        public static string Label(AggregateKind kind)
        {
            switch (kind)
            {
                case AggregateKind.First: return "First";
                case AggregateKind.Last: return "Last";
                case AggregateKind.LastNonBlank: return "Last non-blank";
                case AggregateKind.Sum: return "Sum";
                case AggregateKind.Count: return "Count (non-blank)";
                case AggregateKind.CountRows: return "Count rows";
                case AggregateKind.CountDistinct: return "Count distinct";
                case AggregateKind.Average: return "Average";
                case AggregateKind.Min: return "Smallest";
                case AggregateKind.Max: return "Largest";
                case AggregateKind.Join: return "Join all";
                case AggregateKind.JoinDistinct: return "Join distinct";
                default: return "First non-blank";
            }
        }

        public static bool IsBlank(object value)
        {
            if (value == null || value == DBNull.Value)
                return true;
            var text = value as string;
            return text != null && text.Trim().Length == 0;
        }

        // Text used to tell values apart: trimmed and ignoring case.
        public static string DistinctKey(object value)
        {
            return ExpressionEngine.ToText(value).Trim().ToUpperInvariant();
        }

        // Numbers come back as double, Count* as double, Min/Max keep the cell's type.
        // Blank when there is nothing to work out (no number for Sum/Average, no value for Min/Max).
        public static object Compute(AggregateKind kind, IList<object> values, string separator)
        {
            switch (kind)
            {
                case AggregateKind.First:
                    return values.Count == 0 ? DBNull.Value : values[0] ?? DBNull.Value;
                case AggregateKind.Last:
                    return values.Count == 0 ? DBNull.Value : values[values.Count - 1] ?? DBNull.Value;
                case AggregateKind.FirstNonBlank:
                    foreach (var v in values)
                        if (!IsBlank(v))
                            return v;
                    return DBNull.Value;
                case AggregateKind.LastNonBlank:
                    for (var i = values.Count - 1; i >= 0; i--)
                        if (!IsBlank(values[i]))
                            return values[i];
                    return DBNull.Value;
                case AggregateKind.CountRows:
                    return (double)values.Count;
                case AggregateKind.Count:
                {
                    int n = 0;
                    foreach (var v in values)
                        if (!IsBlank(v))
                            n++;
                    return (double)n;
                }
                case AggregateKind.CountDistinct:
                    return (double)Distinct(values).Count;
                case AggregateKind.Sum:
                case AggregateKind.Average:
                {
                    double sum = 0;
                    int n = 0;
                    foreach (var v in values)
                    {
                        double d;
                        if (!IsBlank(v) && !(v is DateTime) && ExpressionEngine.TryToNumber(v, out d))
                        {
                            sum += d;
                            n++;
                        }
                    }
                    if (kind == AggregateKind.Sum)
                        return sum;
                    return n == 0 ? (object)DBNull.Value : sum / n;
                }
                case AggregateKind.Min:
                case AggregateKind.Max:
                {
                    // Like Excel's MIN and MAX: numbers when there are any, then dates, then text.
                    object best = null;
                    for (int pass = 0; pass < 3 && best == null; pass++)
                    {
                        foreach (var v in values)
                        {
                            if (IsBlank(v) || KindRank(v) != pass)
                                continue;
                            if (best == null || (kind == AggregateKind.Min ? CompareValues(v, best) < 0 : CompareValues(v, best) > 0))
                                best = v;
                        }
                    }
                    return best ?? DBNull.Value;
                }
                case AggregateKind.Join:
                case AggregateKind.JoinDistinct:
                {
                    var parts = new List<string>();
                    var list = kind == AggregateKind.Join ? (IList<object>)values : Distinct(values);
                    foreach (var v in list)
                        if (!IsBlank(v))
                            parts.Add(ExpressionEngine.ToText(v).Trim());
                    return string.Join(separator ?? ", ", parts.ToArray());
                }
                default:
                    throw new InvalidOperationException("Unknown way to combine values: " + kind);
            }
        }

        // Non-blank values, the first of each, in order.
        public static List<object> Distinct(IList<object> values)
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var list = new List<object>();
            foreach (var v in values)
            {
                if (IsBlank(v))
                    continue;
                if (seen.Add(DistinctKey(v)))
                    list.Add(v);
            }
            return list;
        }

        // 0 = number, 1 = date, 2 = text.
        static int KindRank(object value)
        {
            if (value is DateTime)
                return 1;
            double d;
            return ExpressionEngine.TryToNumber(value, out d) ? 0 : 2;
        }

        // Numbers by value, dates by date, anything else as text ignoring case. Numbers sort before
        // dates and dates before text, so a column with a few stray words still orders sensibly.
        // Blanks go last.
        public static int CompareValues(object a, object b)
        {
            bool aBlank = IsBlank(a), bBlank = IsBlank(b);
            if (aBlank || bBlank)
                return aBlank == bBlank ? 0 : aBlank ? 1 : -1;
            int ra = KindRank(a), rb = KindRank(b);
            if (ra != rb)
                return ra.CompareTo(rb);
            if (ra == 1)
                return ((DateTime)a).CompareTo((DateTime)b);
            if (ra == 0)
            {
                double x, y;
                ExpressionEngine.TryToNumber(a, out x);
                ExpressionEngine.TryToNumber(b, out y);
                return x.CompareTo(y);
            }
            return string.Compare(ExpressionEngine.ToText(a).Trim(), ExpressionEngine.ToText(b).Trim(), StringComparison.OrdinalIgnoreCase);
        }

        // "Sum of Qty"
        public static string DefaultHeader(AggregateKind kind, string column)
        {
            if (kind == AggregateKind.CountRows || string.IsNullOrEmpty(column))
                return "Rows";
            var sb = new StringBuilder();
            switch (kind)
            {
                case AggregateKind.Sum: sb.Append("Sum of "); break;
                case AggregateKind.Average: sb.Append("Average of "); break;
                case AggregateKind.Count: sb.Append("Count of "); break;
                case AggregateKind.CountDistinct: sb.Append("Distinct "); break;
                case AggregateKind.Min: sb.Append("Smallest "); break;
                case AggregateKind.Max: sb.Append("Largest "); break;
                default: break;
            }
            sb.Append(column);
            return sb.ToString();
        }

        public static string Number(int n)
        {
            return n.ToString("N0", CultureInfo.InvariantCulture);
        }
    }
}
