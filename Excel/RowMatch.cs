using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;

using System.Text.RegularExpressions;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Excel
{
    // Pairs each row of one sheet (the output) with rows of the other connected sheets, for steps that read
    // several sheets at once (Fill columns, Highlight). Inputs are numbered from 1 in connection order.
    //
    // Without a match formula, rows pair by position. With one (such as $1_ID == $2_Code), the first rows of
    // the sheets it names that make it true are used, in input and row order; sheets it does not name still
    // pair by position. "Last match" takes the last such rows instead.
    //
    // Names it answers in formulas:
    //   $2_Name / $2_C        input 2's chosen row, by header or letter (blank when none)
    //   $Matched              TRUE when the rows were found (only with more than one sheet)
    //   $MatchCount           how many row combinations made the match formula true
    //   $MatchCount2          how many rows of input 2 matched
    //   $Sum2_Qty, $Avg2_Qty, $Min2_Qty, $Max2_Qty, $Join2_Name
    //                         over every matched row of input 2 (Join: text joined with ", ")
    //
    // Match formulas made of `==` tests joined by && are sped up with a lookup index on the other sheet.
    // The index only narrows down candidate rows; each candidate is still checked with the full formula,
    // so the result is the same as checking every row.
    public sealed class RowMatcher
    {
        static readonly Regex Aggregate = new Regex("^(Sum|Avg|Min|Max|Join)([0-9]+)_(.+)$", RegexOptions.IgnoreCase);
        static readonly Regex Count = new Regex("^MatchCount([0-9]*)$", RegexOptions.IgnoreCase);

        readonly IList<DataTable> _inputs;
        readonly int _output;
        readonly bool _last;
        readonly Func<DataRow, string, object> _own;
        readonly Func<Func<string, object>, object> _match;
        readonly List<int> _searched = new List<int>();
        readonly MatchIndex[] _indexes;

        readonly DataRow[] _scratch;
        readonly DataRow[] _chosen;
        int _row = -1;
        bool _matched;
        bool _allKnown;
        int _combos;
        HashSet<DataRow>[] _all;

        // own reads a name of the output row when it has no input number; null uses letters, then headers,
        // then built-ins such as $Today.
        public RowMatcher(IList<DataTable> inputs, int output, string matchFormula, bool lastMatch,
            Func<DataRow, string, object> own = null)
        {
            if (inputs == null || inputs.Count == 0)
                throw new InvalidOperationException("Connect an input first.");
            if (output < 1 || output > inputs.Count)
                throw new InvalidOperationException("Select a connected sheet.");
            _inputs = inputs;
            _output = output;
            _last = lastMatch;
            _scratch = new DataRow[inputs.Count];
            _chosen = new DataRow[inputs.Count];
            _indexes = new MatchIndex[inputs.Count];
            if (own == null)
            {
                var lookup = new RowLookup(inputs[output - 1]);
                own = (row, name) =>
                {
                    lookup.Row = row;
                    return lookup.Find(name);
                };
            }
            _own = own;
            if (string.IsNullOrWhiteSpace(matchFormula))
                return;
            string err = ExpressionEngine.Validate(matchFormula);
            if (err != null)
                throw new InvalidOperationException("Match formula: " + err);
            _match = ExpressionEngine.Compile(matchFormula);
            var named = new SortedSet<int>();
            foreach (var input in Uses(matchFormula, "Match formula"))
                if (input != output)
                    named.Add(input - 1);
            foreach (var name in Names(matchFormula))
                if (IsMatchResult(name))
                    throw new InvalidOperationException("Match formula: $" + name + " is a result of matching and cannot be used to match.");
            _searched.AddRange(named);
            BuildIndexes(matchFormula);
        }

        public bool HasFormula
        {
            get { return _match != null; }
        }

        // Whether the rows were found: the formula was true, or (without one) every other sheet has this row.
        public bool Matched
        {
            get { return _matched; }
        }

        // How many row combinations made the match formula true (0 or 1 without a formula).
        public int MatchCount
        {
            get
            {
                EnsureAll();
                return _combos;
            }
        }

        // input is 1-based; null when that sheet has no row for this one.
        public DataRow RowOf(int input)
        {
            return _chosen[input - 1];
        }

        // The inputs a formula names as $2_Name; a missing input or column is an error rather than a silent blank.
        public IList<int> Uses(string formula, string where)
        {
            var found = new List<int>();
            foreach (var name in Names(formula))
            {
                string column;
                int input = Numbered(name, out column);
                if (input == 0)
                {
                    var aggregate = Aggregate.Match(name);
                    var count = Count.Match(name);
                    if (aggregate.Success)
                    {
                        input = ParseInput(aggregate.Groups[2].Value);
                        column = aggregate.Groups[3].Value;
                    }
                    else if (count.Success && count.Groups[1].Value.Length > 0)
                        input = ParseInput(count.Groups[1].Value);
                    else
                        continue;
                }
                if (input < 1 || input > _inputs.Count)
                    throw new InvalidOperationException(where + ": $" + name + " refers to input " + input + ", which is not connected.");
                if (column != null && ExcelColumns.IndexOf(_inputs[input - 1], column) < 0)
                    throw new InvalidOperationException(where + ": input " + input + " has no column '" + column + "'.");
                found.Add(input);
            }
            return found;
        }

        public void MoveTo(int row)
        {
            _row = row;
            _allKnown = false;
            _all = null;
            bool all = true;
            for (var i = 0; i < _inputs.Count; i++)
            {
                _scratch[i] = row < _inputs[i].Rows.Count ? _inputs[i].Rows[row] : null;
                if (i != _output - 1 && _scratch[i] == null)
                    all = false;
            }
            if (_match == null)
            {
                Array.Copy(_scratch, _chosen, _chosen.Length);
                _matched = all;
                return;
            }
            if (_last)
            {
                EnsureAll();
                return;
            }
            DataRow[] first = null;
            Search(0, () =>
            {
                first = (DataRow[])_scratch.Clone();
                return true;
            });
            Choose(first);
        }

        void Choose(DataRow[] rows)
        {
            _matched = rows != null;
            for (var i = 0; i < _inputs.Count; i++)
                _chosen[i] = rows != null ? rows[i] : _searched.Contains(i) ? null : _scratch[i];
        }

        // Finds every combination for this row; counts and totals need them.
        void EnsureAll()
        {
            if (_allKnown || _row < 0)
                return;
            _allKnown = true;
            _all = new HashSet<DataRow>[_inputs.Count];
            for (var i = 0; i < _all.Length; i++)
                _all[i] = new HashSet<DataRow>();
            if (_match == null)
            {
                _combos = _matched ? 1 : 0;
                for (var i = 0; i < _inputs.Count; i++)
                    if (_chosen[i] != null)
                        _all[i].Add(_chosen[i]);
                return;
            }
            var unsearched = (DataRow[])_scratch.Clone();
            _combos = 0;
            DataRow[] last = null;
            Search(0, () =>
            {
                _combos++;
                for (var i = 0; i < _scratch.Length; i++)
                    if (_scratch[i] != null)
                        _all[i].Add(_scratch[i]);
                last = (DataRow[])_scratch.Clone();
                return false;
            });
            Array.Copy(unsearched, _scratch, _scratch.Length);
            if (_last)
                Choose(last);
        }

        // Tries rows of each named sheet in order; found returns true to stop.
        bool Search(int depth, Func<bool> found)
        {
            if (depth == _searched.Count)
                return ExpressionEngine.ToBool(_match(MatchName)) && found();
            int input = _searched[depth];
            var table = _inputs[input];
            if (table.Rows.Count == 0)
            {
                _scratch[input] = null;
                return Search(depth + 1, found);
            }
            foreach (var r in Candidates(input))
            {
                _scratch[input] = table.Rows[r];
                if (Search(depth + 1, found))
                    return true;
            }
            _scratch[input] = null;
            return false;
        }

        object MatchName(string name)
        {
            string column;
            int input = Numbered(name, out column);
            if (input == 0)
                return _own(_scratch[_output - 1], name);
            if (input > _inputs.Count)
                throw new InvalidOperationException("Input " + input + " is not connected.");
            return Cell(input, _scratch[input - 1], column);
        }

        object Cell(int input, DataRow row, string column)
        {
            int index = ExcelColumns.IndexOf(_inputs[input - 1], column);
            return index >= 0 && row != null ? row[index] : null;
        }

        // $2_Name and the match results. $Matched is left to the caller when includeMatched is false.
        public bool TryFind(string name, out object value, bool includeMatched = true)
        {
            value = null;
            if (string.IsNullOrEmpty(name))
                return false;
            // One sheet alone keeps a column named Matched readable.
            if (includeMatched && _inputs.Count > 1 && string.Equals(name, "Matched", StringComparison.OrdinalIgnoreCase))
            {
                value = _matched;
                return true;
            }
            string column;
            int input = Numbered(name, out column);
            if (input > 0)
            {
                if (input > _inputs.Count)
                    throw new InvalidOperationException("Input " + input + " is not connected.");
                value = Cell(input, _chosen[input - 1], column);
                return true;
            }
            var count = Count.Match(name);
            if (count.Success)
            {
                EnsureAll();
                if (count.Groups[1].Value.Length == 0)
                    value = (double)_combos;
                else
                    value = (double)_all[CheckedInput(count.Groups[1].Value) - 1].Count;
                return true;
            }
            var aggregate = Aggregate.Match(name);
            if (aggregate.Success)
            {
                input = CheckedInput(aggregate.Groups[2].Value);
                int index = ExcelColumns.IndexOf(_inputs[input - 1], aggregate.Groups[3].Value);
                if (index < 0)
                    return false;
                EnsureAll();
                var rows = new List<DataRow>(_all[input - 1]);
                rows.Sort((a, b) => _inputs[input - 1].Rows.IndexOf(a).CompareTo(_inputs[input - 1].Rows.IndexOf(b)));
                value = Total(aggregate.Groups[1].Value.ToUpperInvariant(), rows, index);
                return true;
            }
            return false;
        }

        int CheckedInput(string digits)
        {
            int input = ParseInput(digits);
            if (input < 1 || input > _inputs.Count)
                throw new InvalidOperationException("Input " + digits + " is not connected.");
            return input;
        }

        static object Total(string kind, List<DataRow> rows, int column)
        {
            if (kind == "JOIN")
            {
                var parts = new List<string>();
                foreach (var row in rows)
                {
                    var text = ExpressionEngine.ToText(row[column]).Trim();
                    if (text.Length > 0)
                        parts.Add(text);
                }
                return string.Join(", ", parts.ToArray());
            }
            double sum = 0;
            double min = double.MaxValue;
            double max = double.MinValue;
            int n = 0;
            foreach (var row in rows)
            {
                double d;
                if (!ExpressionEngine.TryToNumber(row[column], out d))
                    continue;
                sum += d;
                min = Math.Min(min, d);
                max = Math.Max(max, d);
                n++;
            }
            if (kind == "SUM")
                return sum;
            if (n == 0)
                return null;
            if (kind == "AVG")
                return sum / n;
            return kind == "MIN" ? min : max;
        }

        static bool IsMatchResult(string name)
        {
            return Count.IsMatch(name) || Aggregate.IsMatch(name) ||
                string.Equals(name, "Matched", StringComparison.OrdinalIgnoreCase);
        }

        // 2 for "2_Name" (column "Name"); 0 when the name has no input number.
        public static int Numbered(string name, out string column)
        {
            column = null;
            if (string.IsNullOrEmpty(name) || !char.IsDigit(name[0]))
                return 0;
            int split = name.IndexOf('_');
            if (split < 1 || split == name.Length - 1)
                return 0;
            int input = ParseInput(name.Substring(0, split));
            if (input < 1)
                return 0;
            column = name.Substring(split + 1);
            return input;
        }

        static int ParseInput(string digits)
        {
            int input;
            return int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out input) ? input : -1;
        }

        // Every $name in a formula, outside quoted text.
        public static List<string> Names(string formula)
        {
            return FormulaIndex.Names(formula);
        }

        // ---- Lookup index (see FormulaIndex) ----

        // One `lookup side == probe side` test for a sheet: the lookup side reads only that sheet, the probe side
        // reads the output row and sheets searched before it.
        sealed class MatchIndex
        {
            public Func<Func<string, object>, object> Probe;
            public readonly ValueIndex Rows = new ValueIndex();
        }

        IEnumerable<int> Candidates(int input)
        {
            var index = _indexes[input];
            int count = _inputs[input].Rows.Count;
            SortedSet<int> found = null;
            if (index != null)
            {
                try
                {
                    found = index.Rows.Candidates(index.Probe(MatchName));
                }
                catch
                {
                    // The probe cannot be worked out here; check every row as the formula would.
                    found = null;
                }
            }
            if (found == null)
            {
                for (var r = 0; r < count; r++)
                    yield return r;
                yield break;
            }
            foreach (var r in found)
                yield return r;
        }

        void BuildIndexes(string formula)
        {
            var known = new HashSet<int> { _output - 1 };
            foreach (var input in _searched)
            {
                string probe;
                string lookup;
                int searched = input;
                if (FormulaIndex.FindEquality(formula, name => Classify(name, searched, known), out probe, out lookup))
                    _indexes[input] = Build(input, lookup, probe);
                known.Add(input);
            }
        }

        // For indexing input (0-based): its own columns are the item, the output row, earlier sheets and
        // built-ins are known when it is searched, and match results cannot be indexed.
        int Classify(string name, int input, HashSet<int> known)
        {
            string column;
            int n = Numbered(name, out column);
            if (n == input + 1)
                return FormulaIndex.Item;
            if (n != 0)
                return known.Contains(n - 1) ? FormulaIndex.Probe : FormulaIndex.Other;
            if (IsMatchResult(name))
                return FormulaIndex.Other;
            object v;
            return ExpressionEngine.TryGetVariable(name, out v) ? FormulaIndex.Neutral : FormulaIndex.Probe;
        }

        MatchIndex Build(int input, string lookup, string probe)
        {
            var index = new MatchIndex
            {
                Probe = ExpressionEngine.Compile(probe)
            };
            var side = ExpressionEngine.Compile(lookup);
            var table = _inputs[input];
            for (var r = 0; r < table.Rows.Count; r++)
            {
                var row = table.Rows[r];
                try
                {
                    index.Rows.Add(r, side(name =>
                    {
                        string column;
                        if (Numbered(name, out column) == input + 1)
                            return Cell(input + 1, row, column);
                        object v;
                        return ExpressionEngine.TryGetVariable(name, out v) ? v : null;
                    }));
                }
                catch
                {
                    index.Rows.AddAlways(r);
                }
            }
            return index;
        }
    }
}
