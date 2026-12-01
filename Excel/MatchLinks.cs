using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Excel
{
    // One link of the match builder: a column of one sheet tested against a column of another.
    public sealed class MatchLink
    {
        // 1-based input numbers and the column's formula name (header, or letter when the header cannot be one).
        public int LeftInput { get; set; }
        public string LeftColumn { get; set; }
        public int RightInput { get; set; }
        public string RightColumn { get; set; }
        // "==", "!=", ">", "<", ">=", "<=", "contains", "startsWith"
        public string Op { get; set; }
        // Compare without spaces around the values: TRIM() on both sides.
        public bool Trim { get; set; }
        // 0-based OR group; every link in one group must match.
        public int Group { get; set; }

        public MatchLink()
        {
            Op = "==";
        }
    }

    // Turns match-builder links into a match formula and back. Pure logic, no WPF.
    //   one group:   $1_ID == $2_Code && TRIM($1_Region) == TRIM($2_Region)
    //   two groups:  ($1_ID == $2_Code) || ($1_Email == $2_Mail)
    public static class MatchLinks
    {
        public static readonly string[] Ops = { "==", "!=", ">", "<", ">=", "<=", "contains", "startsWith" };

        static readonly Regex Compare = new Regex(
            @"^(TRIM\(\s*)?\$([0-9]+)_([A-Za-z0-9_]+)(\s*\))?\s*(==|!=|>=|<=|>|<)\s*(TRIM\(\s*)?\$([0-9]+)_([A-Za-z0-9_]+)(\s*\))?$",
            RegexOptions.IgnoreCase);
        static readonly Regex Call = new Regex(
            @"^(CONTAINS|STARTSWITH)\(\s*(TRIM\(\s*)?\$([0-9]+)_([A-Za-z0-9_]+)(\s*\))?\s*,\s*(TRIM\(\s*)?\$([0-9]+)_([A-Za-z0-9_]+)(\s*\))?\s*\)$",
            RegexOptions.IgnoreCase);

        public static string OpLabel(string op)
        {
            switch (op)
            {
                case "==": return "=";
                case "!=": return "≠";
                case ">=": return "≥";
                case "<=": return "≤";
                case "contains": return "contains";
                case "startsWith": return "starts with";
                default: return op;
            }
        }

        // Blank when there are no links (rows then pair by position).
        public static string ToFormula(IList<MatchLink> links)
        {
            var groups = new SortedDictionary<int, List<string>>();
            foreach (var link in links)
            {
                List<string> parts;
                if (!groups.TryGetValue(link.Group, out parts))
                    groups.Add(link.Group, parts = new List<string>());
                parts.Add(Part(link));
            }
            var texts = new List<string>();
            foreach (var g in groups.Values)
                texts.Add(string.Join(" && ", g.ToArray()));
            if (texts.Count <= 1)
                return texts.Count == 0 ? "" : texts[0];
            for (var i = 0; i < texts.Count; i++)
                texts[i] = "(" + texts[i] + ")";
            return string.Join(" || ", texts.ToArray());
        }

        static string Part(MatchLink link)
        {
            string a = Side(link.LeftInput, link.LeftColumn, link.Trim);
            string b = Side(link.RightInput, link.RightColumn, link.Trim);
            if (link.Op == "contains")
                return "CONTAINS(" + a + ", " + b + ")";
            if (link.Op == "startsWith")
                return "STARTSWITH(" + a + ", " + b + ")";
            return a + " " + link.Op + " " + b;
        }

        static string Side(int input, string column, bool trim)
        {
            string name = "$" + input + "_" + column;
            return trim ? "TRIM(" + name + ")" : name;
        }

        // The links a formula is made of, or null when it is anything else (typed by hand).
        public static List<MatchLink> FromFormula(string formula)
        {
            var links = new List<MatchLink>();
            if (string.IsNullOrWhiteSpace(formula))
                return links;
            var groups = FormulaIndex.SplitTopLevel(formula, "||");
            for (var g = 0; g < groups.Count; g++)
            {
                foreach (var part in FormulaIndex.SplitTopLevel(groups[g], "&&"))
                {
                    // Inside one group no || is allowed: (a || b) && c is not a list of groups.
                    if (FormulaIndex.SplitTopLevel(part, "||").Count > 1)
                        return null;
                    var link = ParsePart(part);
                    if (link == null)
                        return null;
                    link.Group = g;
                    links.Add(link);
                }
            }
            return links;
        }

        static MatchLink ParsePart(string part)
        {
            var m = Compare.Match(part.Trim());
            if (m.Success)
                return Link(m, 1, m.Groups[5].Value);
            m = Call.Match(part.Trim());
            if (m.Success)
                return Link(m, 2, m.Groups[1].Value.ToUpperInvariant() == "CONTAINS" ? "contains" : "startsWith");
            return null;
        }

        // first: the group number of the left side's "TRIM(" in the pattern.
        static MatchLink Link(Match m, int first, string op)
        {
            int rightAt = op == "contains" || op == "startsWith" ? first + 4 : first + 5;
            bool leftTrim = m.Groups[first].Success && m.Groups[first + 3].Success;
            bool rightTrim = m.Groups[rightAt].Success && m.Groups[rightAt + 3].Success;
            // TRIM( without its ) (or the reverse), or TRIM on one side only: not something links can show.
            if (m.Groups[first].Success != m.Groups[first + 3].Success || m.Groups[rightAt].Success != m.Groups[rightAt + 3].Success ||
                leftTrim != rightTrim)
                return null;
            int left;
            int right;
            if (!int.TryParse(m.Groups[first + 1].Value, out left) || !int.TryParse(m.Groups[rightAt + 1].Value, out right) ||
                left < 1 || right < 1)
                return null;
            return new MatchLink
            {
                LeftInput = left,
                LeftColumn = m.Groups[first + 2].Value,
                RightInput = right,
                RightColumn = m.Groups[rightAt + 2].Value,
                Op = op,
                Trim = leftTrim
            };
        }
    }
}
