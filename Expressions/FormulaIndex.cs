using System;
using System.Collections.Generic;
using System.Globalization;

namespace OfficeWorkAssistant.Expressions
{
    // Speeds up "which items make this formula true for this key/row" without changing the answer.
    //
    // FindEquality looks for one `a == b` test among a formula's top-level && parts, where one side reads only the
    // thing being looked up (the probe: a key, the current row) and the other only the items searched (a file,
    // another row). ValueIndex then maps each item's value of that side to the item, so a probe only tries the
    // items whose value can equal its own. Callers still check every candidate with the full formula, so the
    // index only skips items that could never match.
    public static class FormulaIndex
    {
        // How a name in a formula is used: 0 = the same for every item and probe (built-ins), 1 = the probe,
        // 2 = the item searched, -1 = anything else (the side cannot be indexed).
        public const int Neutral = 0;
        public const int Probe = 1;
        public const int Item = 2;
        public const int Other = -1;

        // probeSide / itemSide: the two halves of the test, ready to Compile. False when nothing can be indexed.
        public static bool FindEquality(string formula, Func<string, int> classify, out string probeSide, out string itemSide)
        {
            probeSide = itemSide = null;
            var parts = AndParts(formula ?? "");
            if (parts == null)
                return false;
            foreach (var part in parts)
            {
                string left;
                string right;
                if (!SplitEquals(part, out left, out right))
                    continue;
                if (Reads(left, classify, Item) && Reads(right, classify, Probe))
                {
                    itemSide = left;
                    probeSide = right;
                    return true;
                }
                if (Reads(right, classify, Item) && Reads(left, classify, Probe))
                {
                    itemSide = right;
                    probeSide = left;
                    return true;
                }
            }
            return false;
        }

        // True when every name is neutral or of this kind; an item side must read the item at least once.
        static bool Reads(string side, Func<string, int> classify, int kind)
        {
            bool any = false;
            foreach (var name in Names(side))
            {
                int k = classify(name);
                if (k == kind)
                    any = true;
                else if (k != Neutral)
                    return false;
            }
            return any || kind == Probe;
        }

        // Every way a value can equal another under the formula's ==: as a number, as a date, or as text
        // ignoring case. Two values that are equal always share at least one key.
        public static IEnumerable<string> Keys(object value)
        {
            double d;
            if (ExpressionEngine.TryToNumber(value, out d))
                yield return "n:" + d.ToString("R", CultureInfo.InvariantCulture);
            DateTime date;
            if (ExpressionEngine.TryToDate(value, out date))
                yield return "d:" + date.Ticks.ToString(CultureInfo.InvariantCulture);
            yield return "t:" + ExpressionEngine.ToText(value).ToUpperInvariant();
        }

        // Every $name in a formula, outside quoted text.
        public static List<string> Names(string formula)
        {
            var names = new List<string>();
            var text = formula ?? "";
            for (var i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '"' || c == '\'')
                {
                    int end = text.IndexOf(c, i + 1);
                    i = end < 0 ? text.Length : end;
                    continue;
                }
                if (c != '$')
                    continue;
                int start = i + 1;
                int pos = start;
                while (pos < text.Length && (char.IsLetterOrDigit(text[pos]) || text[pos] == '_'))
                    pos++;
                if (pos > start)
                    names.Add(text.Substring(start, pos - start));
                i = pos - 1;
            }
            return names;
        }

        // The pieces of text between top-level ops (outside quotes and parentheses), each without wrapping parentheses.
        public static List<string> SplitTopLevel(string text, string op)
        {
            text = StripParens((text ?? "").Trim());
            var parts = new List<string>();
            int start = 0;
            foreach (var at in TopLevel(text, op))
            {
                parts.Add(StripParens(text.Substring(start, at - start).Trim()));
                start = at + op.Length;
            }
            parts.Add(StripParens(text.Substring(start).Trim()));
            return parts;
        }

        // The parts of `a && b && c` at the top level; null when an || there makes the whole formula an OR.
        static List<string> AndParts(string formula)
        {
            var text = StripParens(formula.Trim());
            if (TopLevel(text, "||").Count > 0)
                return null;
            var parts = new List<string>();
            int start = 0;
            foreach (var at in TopLevel(text, "&&"))
            {
                AddPart(parts, text.Substring(start, at - start));
                start = at + 2;
            }
            AddPart(parts, text.Substring(start));
            return parts;
        }

        static void AddPart(List<string> parts, string part)
        {
            part = StripParens(part.Trim());
            var inner = TopLevel(part, "&&").Count > 0 && TopLevel(part, "||").Count == 0 ? AndParts(part) : null;
            if (inner != null)
                parts.AddRange(inner);
            else
                parts.Add(part);
        }

        // "a == b" with exactly one comparison at the top level, and no leading ! that could cover it.
        static bool SplitEquals(string part, out string left, out string right)
        {
            left = right = null;
            var equals = TopLevel(part, "==");
            if (equals.Count != 1 || part.StartsWith("!", StringComparison.Ordinal))
                return false;
            // Any other comparison (including >= and <=) or logic at the top level: leave it to the full check.
            foreach (var other in new[] { "!=", ">", "<", "&&", "||" })
                if (TopLevel(part, other).Count > 0)
                    return false;
            left = part.Substring(0, equals[0]).Trim();
            right = part.Substring(equals[0] + 2).Trim();
            return left.Length > 0 && right.Length > 0;
        }

        // Positions of op outside quotes and parentheses.
        static List<int> TopLevel(string text, string op)
        {
            var found = new List<int>();
            int depth = 0;
            for (var i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '"' || c == '\'')
                {
                    int end = text.IndexOf(c, i + 1);
                    i = end < 0 ? text.Length : end;
                    continue;
                }
                if (c == '(')
                    depth++;
                else if (c == ')')
                    depth--;
                else if (depth == 0 && string.CompareOrdinal(text, i, op, 0, op.Length) == 0)
                {
                    found.Add(i);
                    i += op.Length - 1;
                }
            }
            return found;
        }

        // "(a == b)" -> "a == b", only when the outer pair wraps the whole text.
        static string StripParens(string text)
        {
            while (text.Length >= 2 && text[0] == '(' && text[text.Length - 1] == ')')
            {
                int depth = 0;
                bool wraps = true;
                for (var i = 0; i < text.Length; i++)
                {
                    char c = text[i];
                    if (c == '"' || c == '\'')
                    {
                        int end = text.IndexOf(c, i + 1);
                        i = end < 0 ? text.Length : end;
                        continue;
                    }
                    if (c == '(')
                        depth++;
                    else if (c == ')')
                    {
                        depth--;
                        if (depth == 0 && i < text.Length - 1)
                        {
                            wraps = false;
                            break;
                        }
                    }
                }
                if (!wraps)
                    break;
                text = text.Substring(1, text.Length - 2).Trim();
            }
            return text;
        }
    }

    // Items (by position) grouped by every key their value has. Candidates come back in item order.
    public sealed class ValueIndex
    {
        readonly Dictionary<string, List<int>> _items = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        // Items whose value could not be worked out; always tried.
        readonly List<int> _always = new List<int>();
        readonly Func<object, IEnumerable<string>> _keys;

        // keys: how a value is grouped; FormulaIndex.Keys (the formula's ==) when null.
        public ValueIndex(Func<object, IEnumerable<string>> keys = null)
        {
            _keys = keys ?? FormulaIndex.Keys;
        }

        public void Add(int item, object value)
        {
            foreach (var key in _keys(value))
            {
                List<int> list;
                if (!_items.TryGetValue(key, out list))
                    _items.Add(key, list = new List<int>());
                if (list.Count == 0 || list[list.Count - 1] != item)
                    list.Add(item);
            }
        }

        public void AddAlways(int item)
        {
            _always.Add(item);
        }

        public SortedSet<int> Candidates(object probe)
        {
            var found = new SortedSet<int>(_always);
            foreach (var key in _keys(probe))
            {
                List<int> list;
                if (_items.TryGetValue(key, out list))
                    found.UnionWith(list);
            }
            return found;
        }
    }
}
