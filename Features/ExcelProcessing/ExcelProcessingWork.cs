using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Xml.Serialization;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.ExcelProcessing
{
    public sealed class ExcelProcessingCompareResult
    {
        public DataTable Table { get; set; }
        public char[] Sources { get; set; }
        public string[] Originals { get; set; }
    }

    public sealed class ExcelProcessingMatch
    {
        public string ColumnA { get; set; }
        public string ColumnB { get; set; }
        public string ExpressionA { get; set; }
        public string ExpressionB { get; set; }
        public string Operator { get; set; }
        public string SplitA { get; set; }
        public string SplitB { get; set; }
    }

    // One output column: which file it came from ("A" or "B") and its header there.
    public sealed class ExcelProcessingColumn
    {
        [XmlAttribute]
        public string Side { get; set; }
        [XmlAttribute]
        public string Header { get; set; }
    }

    // Everything one compare needs, so it can be stored (XML) and run again.
    public sealed class ExcelProcessingSettings
    {
        // "AOnly", "BOnly" or "Common", the same tags as the page's output list.
        public string Operation { get; set; }
        public List<ExcelProcessingMatch> Matches { get; set; }
        public bool MatchAll { get; set; }
        public bool AllColumns { get; set; }
        public List<ExcelProcessingColumn> Columns { get; set; }

        public ExcelProcessingSettings()
        {
            Operation = "Common";
            MatchAll = true;
            Matches = new List<ExcelProcessingMatch>();
            AllColumns = true;
            Columns = new List<ExcelProcessingColumn>();
        }
    }

    public static class ExcelProcessingWork
    {
        public static ExcelProcessingCompareResult OnlyInA(DataTable a, DataTable b, IList<ExcelProcessingMatch> extra)
        {
            return FromOne(CopyUnmatched(a, b, extra, true), 'A');
        }

        public static ExcelProcessingCompareResult OnlyInB(DataTable a, DataTable b, IList<ExcelProcessingMatch> extra)
        {
            return FromOne(CopyUnmatched(b, a, extra, false), 'B');
        }

        public static ExcelProcessingCompareResult Common(DataTable a, DataTable b, IList<ExcelProcessingMatch> extra)
        {
            string[] originals;
            char[] sources;
            var result = NewJoinTable(a, b, out originals, out sources);
            var lookup = BuildLookup(b, extra, false);

            foreach (DataRow rowA in a.Rows)
            {
                if (!RowFilter(a, rowA, extra, true))
                    continue;
                var k = FullKey(a, rowA, extra, true);
                List<DataRow> hits;
                if (k.Length == 0 || !lookup.TryGetValue(k, out hits))
                    continue;
                foreach (var rowB in hits)
                {
                    if (!PairFilter(a, rowA, b, rowB, extra))
                        continue;
                    result.Rows.Add(FillJoin(result, a, b, rowA, rowB));
                }
            }

            return new ExcelProcessingCompareResult { Table = result, Sources = sources, Originals = originals };
        }

        public static ExcelProcessingCompareResult Compare(DataTable a, DataTable b, string operation, IList<ExcelProcessingMatch> extra, bool matchAll = true)
        {
            if (!matchAll)
                return CompareAny(a, b, operation, extra);
            if (operation == "AOnly")
                return OnlyInA(a, b, extra);
            if (operation == "BOnly")
                return OnlyInB(a, b, extra);
            if (operation == "Common")
                return Common(a, b, extra);
            throw new InvalidOperationException("Choose an output operation first.");
        }

        // OR cannot use the composite AND key: a pair may match any one rule.
        static ExcelProcessingCompareResult CompareAny(DataTable a, DataTable b, string operation, IList<ExcelProcessingMatch> rules)
        {
            if (operation != "Common" && operation != "AOnly" && operation != "BOnly")
                throw new InvalidOperationException("Choose an output operation first.");
            string[] originals;
            char[] sources;
            var joined = NewJoinTable(a, b, out originals, out sources);
            var hitA = new HashSet<DataRow>();
            var hitB = new HashSet<DataRow>();
            var list = rules ?? new List<ExcelProcessingMatch>();
            var index = OrIndex(b, list);
            foreach (DataRow rowA in a.Rows)
            {
                foreach (var rowB in OrCandidates(a, rowA, b, list, index))
                {
                    if (!PairMatchesAny(a, rowA, b, rowB, list)) continue;
                    hitA.Add(rowA);
                    hitB.Add(rowB);
                    if (operation == "Common")
                        joined.Rows.Add(FillJoin(joined, a, b, rowA, rowB));
                }
            }
            if (operation == "Common")
                return new ExcelProcessingCompareResult { Table = joined, Sources = sources, Originals = originals };
            var source = operation == "AOnly" ? a : b;
            var hits = operation == "AOnly" ? hitA : hitB;
            var result = source.Clone();
            foreach (DataRow row in source.Rows)
                if (!hits.Contains(row)) result.ImportRow(row);
            return FromOne(result, operation == "AOnly" ? 'A' : 'B');
        }

        // True when any one rule matches the pair (OR).
        static bool PairMatchesAny(DataTable a, DataRow rowA, DataTable b, DataRow rowB, IList<ExcelProcessingMatch> rules)
        {
            foreach (var rule in rules)
            {
                bool matches = false;
                if (IsJoin(rule))
                {
                    var va = SideValue(a, rowA, rule, true);
                    var vb = SideValue(b, rowB, rule, false);
                    // Keep the existing case-insensitive, nonblank equality semantics.
                    matches = Op(rule) == "=="
                        ? NormKey(va).Length > 0 && NormKey(va) == NormKey(vb)
                        : ExpressionEngine.Compare(Op(rule), va, vb);
                }
                else if (HasA(rule))
                    matches = PassSide(a, rowA, rule, true);
                else if (HasB(rule))
                    matches = PassSide(b, rowB, rule, false);
                if (matches)
                    return true;
            }
            return false;
        }

        // When every OR rule is an == join, a B row can only match an A row that shares one rule's key, so each
        // rule gets a lookup of B rows by key. Null (check every pair) when any rule is a one-sided test or another
        // comparison, or a B value cannot be worked out (the full check then reports it as before).
        static Dictionary<string, List<int>>[] OrIndex(DataTable b, IList<ExcelProcessingMatch> rules)
        {
            if (rules.Count == 0)
                return null;
            foreach (var rule in rules)
                if (!IsJoin(rule) || Op(rule) != "==")
                    return null;
            var index = new Dictionary<string, List<int>>[rules.Count];
            try
            {
                for (var i = 0; i < rules.Count; i++)
                {
                    index[i] = new Dictionary<string, List<int>>(StringComparer.Ordinal);
                    for (var r = 0; r < b.Rows.Count; r++)
                    {
                        var key = NormKey(SideValue(b, b.Rows[r], rules[i], false));
                        if (key.Length == 0)
                            continue;
                        List<int> rows;
                        if (!index[i].TryGetValue(key, out rows))
                            index[i].Add(key, rows = new List<int>());
                        rows.Add(r);
                    }
                }
            }
            catch
            {
                return null;
            }
            return index;
        }

        // The B rows worth checking for this A row, in B order (every row without an index).
        static IEnumerable<DataRow> OrCandidates(DataTable a, DataRow rowA, DataTable b, IList<ExcelProcessingMatch> rules,
            Dictionary<string, List<int>>[] index)
        {
            SortedSet<int> found = null;
            if (index != null)
            {
                try
                {
                    found = new SortedSet<int>();
                    for (var i = 0; i < rules.Count; i++)
                    {
                        var key = NormKey(SideValue(a, rowA, rules[i], true));
                        List<int> rows;
                        if (key.Length > 0 && index[i].TryGetValue(key, out rows))
                            found.UnionWith(rows);
                    }
                }
                catch
                {
                    found = null;
                }
            }
            if (found == null)
            {
                foreach (DataRow row in b.Rows)
                    yield return row;
                yield break;
            }
            foreach (var r in found)
                yield return b.Rows[r];
        }

        // Keeps the result columns at these positions, named the way the page labels them
        // (a header both files share gets _A / _B when both copies are kept).
        public static DataTable ProjectColumns(ExcelProcessingCompareResult result, IList<int> columns, int maxRows)
        {
            var internals = new string[columns.Count];
            var originals = new string[columns.Count];
            var sources = new char[columns.Count];
            for (var i = 0; i < columns.Count; i++)
            {
                internals[i] = result.Table.Columns[columns[i]].ColumnName;
                originals[i] = result.Originals[columns[i]];
                sources[i] = result.Sources[columns[i]];
            }

            var outputs = new string[columns.Count];
            for (var i = 0; i < columns.Count; i++)
                outputs[i] = OutputName(originals[i], sources[i], originals, sources);

            return Project(result.Table, internals, outputs, maxRows);
        }

        public static DataTable Run(DataTable a, DataTable b, ExcelProcessingSettings settings)
        {
            if (settings == null)
                throw new InvalidOperationException("Set up the compare first.");
            if (!HasJoin(settings.Matches))
                throw new InvalidOperationException("Set a match rule that uses both A and B.");

            var result = Compare(a, b, settings.Operation, settings.Matches, settings.MatchAll);
            var columns = new List<int>();
            if (settings.AllColumns)
            {
                for (var i = 0; i < result.Table.Columns.Count; i++)
                    columns.Add(i);
            }
            else
            {
                // Columns are stored by file and header, so they still match after the inputs change shape.
                var used = new HashSet<int>();
                foreach (var want in settings.Columns ?? new List<ExcelProcessingColumn>())
                {
                    var side = string.IsNullOrEmpty(want.Side) ? 'A' : char.ToUpperInvariant(want.Side[0]);
                    var at = -1;
                    for (var i = 0; i < result.Originals.Length && at < 0; i++)
                    {
                        if (!used.Contains(i) && result.Sources[i] == side &&
                            string.Equals(result.Originals[i], want.Header, StringComparison.OrdinalIgnoreCase))
                            at = i;
                    }
                    if (at < 0)
                        throw new InvalidOperationException("Column '" + want.Header + "' is not in input " + side + ".");
                    used.Add(at);
                    columns.Add(at);
                }
                if (columns.Count == 0)
                    throw new InvalidOperationException("Select at least one column.");
            }
            return ProjectColumns(result, columns, 0);
        }

        static bool HasJoin(IList<ExcelProcessingMatch> extra)
        {
            if (extra == null)
                return false;
            for (var i = 0; i < extra.Count; i++)
            {
                if (IsJoin(extra[i]))
                    return true;
            }
            return false;
        }

        public static DataTable Project(DataTable source, IList<string> internals, IList<string> outputs)
        {
            return Project(source, internals, outputs, 0);
        }

        // maxRows <= 0 projects everything (used for saving); a positive value keeps the grid preview small.
        public static DataTable Project(DataTable source, IList<string> internals, IList<string> outputs, int maxRows)
        {
            var table = new DataTable();
            table.Locale = CultureInfo.InvariantCulture;
            if (outputs != null)
            {
                for (var i = 0; i < outputs.Count; i++)
                    ExcelFile.AddColumn(table, outputs[i]);
            }

            if (internals == null || internals.Count == 0)
                return table;

            foreach (DataRow row in source.Rows)
            {
                if (maxRows > 0 && table.Rows.Count >= maxRows)
                    break;
                var dest = table.NewRow();
                for (var i = 0; i < internals.Count; i++)
                    dest[i] = row[internals[i]];
                table.Rows.Add(dest);
            }
            return table;
        }

        public static string OutputName(string original, char source, IList<string> selectedOriginals, IList<char> selectedSources)
        {
            var mixed = false;
            var hasA = false;
            var hasB = false;
            if (selectedSources != null)
            {
                for (var i = 0; i < selectedSources.Count; i++)
                {
                    if (selectedSources[i] == 'A')
                        hasA = true;
                    else if (selectedSources[i] == 'B')
                        hasB = true;
                }
                mixed = hasA && hasB;
            }

            if (!mixed)
                return original;

            var hits = 0;
            if (selectedOriginals != null)
            {
                for (var i = 0; i < selectedOriginals.Count; i++)
                {
                    if (string.Equals(selectedOriginals[i], original, StringComparison.OrdinalIgnoreCase))
                        hits++;
                }
            }

            if (hits > 1)
                return original + "_" + source;
            return original;
        }

        static ExcelProcessingCompareResult FromOne(DataTable table, char source)
        {
            var sources = new char[table.Columns.Count];
            var originals = new string[table.Columns.Count];
            for (var i = 0; i < sources.Length; i++)
            {
                sources[i] = source;
                originals[i] = ExcelFile.Header(table.Columns[i]);
            }
            return new ExcelProcessingCompareResult { Table = table, Sources = sources, Originals = originals };
        }

        static string NormKey(object value)
        {
            if (value == null || value == DBNull.Value)
                return "";
            return Convert.ToString(value, CultureInfo.InvariantCulture).Trim().ToLowerInvariant();
        }

        static Dictionary<string, List<DataRow>> BuildLookup(DataTable table, IList<ExcelProcessingMatch> extra, bool isA)
        {
            var map = new Dictionary<string, List<DataRow>>(StringComparer.Ordinal);
            foreach (DataRow row in table.Rows)
            {
                if (!RowFilter(table, row, extra, isA))
                    continue;
                var k = FullKey(table, row, extra, isA);
                if (k.Length == 0)
                    continue;
                List<DataRow> list;
                if (!map.TryGetValue(k, out list))
                {
                    list = new List<DataRow>();
                    map[k] = list;
                }
                list.Add(row);
            }
            return map;
        }

        static string FullKey(DataTable table, DataRow row, IList<ExcelProcessingMatch> extra, bool isA)
        {
            var k = "";
            if (extra != null)
            {
                for (var i = 0; i < extra.Count; i++)
                {
                    var m = extra[i];
                    if (!IsJoin(m) || Op(m) != "==")
                        continue;
                    var part = NormKey(SideValue(table, row, m, isA));
                    if (part.Length == 0)
                        return "";
                    if (k.Length > 0)
                        k += "\x1f";
                    k += part;
                }
            }
            if (k.Length == 0)
                return HasEquality(extra) ? "" : "\x1e"; // ponytail: one bucket, nested PairFilter if no == key
            return k;
        }

        static bool RowFilter(DataTable table, DataRow row, IList<ExcelProcessingMatch> extra, bool isA)
        {
            if (extra == null)
                return true;
            for (var i = 0; i < extra.Count; i++)
            {
                var m = extra[i];
                if (IsJoin(m))
                    continue;
                if (isA ? !HasA(m) : !HasB(m))
                    continue;
                if (!PassSide(table, row, m, isA))
                    return false;
            }
            return true;
        }

        static bool PairFilter(DataTable a, DataRow rowA, DataTable b, DataRow rowB, IList<ExcelProcessingMatch> extra)
        {
            if (extra == null)
                return true;
            for (var i = 0; i < extra.Count; i++)
            {
                var m = extra[i];
                if (!IsJoin(m) || Op(m) == "==")
                    continue;
                if (!ExpressionEngine.Compare(Op(m), SideValue(a, rowA, m, true), SideValue(b, rowB, m, false)))
                    return false;
            }
            return true;
        }

        static DataTable NewJoinTable(DataTable a, DataTable b, out string[] originals, out char[] sources)
        {
            var result = new DataTable();
            var orig = new List<string>();
            var src = new List<char>();

            foreach (DataColumn col in a.Columns)
            {
                result.Columns.Add("c" + result.Columns.Count, typeof(object));
                orig.Add(ExcelFile.Header(col));
                src.Add('A');
            }

            foreach (DataColumn col in b.Columns)
            {
                result.Columns.Add("c" + result.Columns.Count, typeof(object));
                orig.Add(ExcelFile.Header(col));
                src.Add('B');
            }

            originals = orig.ToArray();
            sources = src.ToArray();
            return result;
        }

        static object[] FillJoin(DataTable result, DataTable a, DataTable b, DataRow rowA, DataRow rowB)
        {
            var values = new object[result.Columns.Count];
            var i = 0;
            foreach (DataColumn col in a.Columns)
                values[i++] = rowA[col.ColumnName];
            foreach (DataColumn col in b.Columns)
                values[i++] = rowB[col.ColumnName];
            return values;
        }

        static DataTable CopyUnmatched(DataTable source, DataTable other, IList<ExcelProcessingMatch> extra, bool isA)
        {
            var result = source.Clone();
            foreach (DataColumn col in result.Columns)
                col.DataType = typeof(object);

            var lookup = BuildLookup(other, extra, !isA);
            foreach (DataRow row in source.Rows)
            {
                if (!RowFilter(source, row, extra, isA))
                    continue;
                if (HasPair(source, row, other, lookup, extra, isA))
                    continue;
                result.ImportRow(row);
            }
            return result;
        }

        static bool HasPair(DataTable source, DataRow row, DataTable other, Dictionary<string, List<DataRow>> lookup, IList<ExcelProcessingMatch> extra, bool isA)
        {
            var k = FullKey(source, row, extra, isA);
            if (k.Length == 0)
                return false;
            List<DataRow> hits;
            if (!lookup.TryGetValue(k, out hits))
                return false;
            for (var i = 0; i < hits.Count; i++)
            {
                if (isA)
                {
                    if (PairFilter(source, row, other, hits[i], extra))
                        return true;
                }
                else if (PairFilter(other, hits[i], source, row, extra))
                    return true;
            }
            return false;
        }

        static bool HasEquality(IList<ExcelProcessingMatch> extra)
        {
            if (extra == null)
                return false;
            for (var i = 0; i < extra.Count; i++)
            {
                if (IsJoin(extra[i]) && Op(extra[i]) == "==")
                    return true;
            }
            return false;
        }

        static string Op(ExcelProcessingMatch m)
        {
            if (m == null || string.IsNullOrWhiteSpace(m.Operator))
                return "==";
            return m.Operator.Trim();
        }

        static bool HasA(ExcelProcessingMatch m)
        {
            return m != null && !string.IsNullOrWhiteSpace(m.ExpressionA);
        }

        static bool HasB(ExcelProcessingMatch m)
        {
            return m != null && !string.IsNullOrWhiteSpace(m.ExpressionB);
        }

        static bool IsJoin(ExcelProcessingMatch m)
        {
            return HasA(m) && HasB(m);
        }

        static bool PassSide(DataTable table, DataRow row, ExcelProcessingMatch m, bool isA)
        {
            return ExpressionEngine.ToBool(SideValue(table, row, m, isA));
        }

        static object SideValue(DataTable table, DataRow row, ExcelProcessingMatch m, bool isA)
        {
            return EvalExpr(table, row, isA ? m.ExpressionA : m.ExpressionB, isA ? m.ColumnA : m.ColumnB, PartsFor(table, row, m, isA));
        }

        static string[] PartsFor(DataTable table, DataRow row, ExcelProcessingMatch m, bool isA)
        {
            var sep = isA ? m.SplitA : m.SplitB;
            var col = isA ? m.ColumnA : m.ColumnB;
            var column = ExcelFile.FindColumn(table, col);
            if (string.IsNullOrEmpty(sep) || column == null)
                return new string[0];
            return SplitParts(ExpressionEngine.ToText(row[column]), sep[0]);
        }

        static string[] SplitParts(string text, char separator)
        {
            if (string.IsNullOrEmpty(text))
                return new string[0];
            var raw = text.Split(new[] { separator }, StringSplitOptions.RemoveEmptyEntries);
            var parts = new List<string>(raw.Length);
            for (var i = 0; i < raw.Length; i++)
            {
                var t = raw[i].Trim();
                if (t.Length > 0)
                    parts.Add(t);
            }
            return parts.ToArray();
        }

        // $1 $2 reference split parts; the parser hands over the name without the $.
        static bool IsPartName(string name)
        {
            if (string.IsNullOrEmpty(name))
                return false;
            for (var i = 0; i < name.Length; i++)
            {
                if (!char.IsDigit(name[i]))
                    return false;
            }
            return true;
        }

        static object LookupPart(string[] parts, string token)
        {
            if (parts == null || string.IsNullOrWhiteSpace(token))
                return "";
            var t = token.Trim();
            if (t.Length > 0 && t[0] == '$')
                t = t.Substring(1);
            int n;
            if (!int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out n))
                return "";
            if (n < 1 || n > parts.Length)
                return "";
            return parts[n - 1];
        }

        static object EvalExpr(DataTable table, DataRow row, string expression, string selected, string[] parts)
        {
            return ExpressionEngine.Evaluate(expression, delegate(string name) { return FindValue(table, row, selected, parts, name); });
        }

        static object FindValue(DataTable table, DataRow row, string selected, string[] parts, string name)
        {
            if (string.IsNullOrEmpty(name))
                return null;
            if (IsPartName(name))
                return LookupPart(parts, name);
            object builtin;
            if (ExpressionEngine.TryGetVariable(name, out builtin))
                return builtin;
            if (table == null)
                return null;
            var selectedCol = ExcelFile.FindColumn(table, selected);
            if (string.Equals(name, "Value", StringComparison.OrdinalIgnoreCase) && selectedCol != null)
                return row[selectedCol];
            int letter;
            if (TryParseColumnLetter(name, out letter) && letter >= 0 && letter < table.Columns.Count)
                return row[letter];
            var col = ExcelFile.FindColumn(table, name);
            if (col != null)
                return row[col];
            return null;
        }

        static bool TryParseColumnLetter(string text, out int index)
        {
            index = -1;
            if (string.IsNullOrWhiteSpace(text))
                return false;
            var t = text.Trim();
            var n = 0;
            for (var i = 0; i < t.Length; i++)
            {
                var c = t[i];
                if (c >= 'a' && c <= 'z')
                    c = (char)(c - 'a' + 'A');
                if (c < 'A' || c > 'Z')
                    return false;
                n = n * 26 + (c - 'A' + 1);
            }
            if (n < 1 || n > 16384)
                return false;
            index = n - 1;
            return true;
        }
    }
}
