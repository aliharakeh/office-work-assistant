using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.FillColumns;
using OfficeWorkAssistant.Features.Highlight;
using OfficeWorkAssistant.Features.Pipeline;

// The shared RowMatcher (Fill columns and Highlight): the lookup index gives exactly what checking every row
// gives, counts and totals, last match, and that older Fill match keys convert to the same result.
internal static class MatchSmokeTests
{
    static int _checks;

    static void Check(bool ok, string message)
    {
        _checks++;
        if (!ok) throw new Exception(message);
    }

    static DataTable Table(string[] headers, params object[][] rows)
    {
        var table = new DataTable();
        foreach (var h in headers)
            ExcelFile.AddColumn(table, h);
        foreach (var r in rows)
            table.Rows.Add(r);
        return table;
    }

    static void Main()
    {
        IndexMatchesScan();
        CountsAndTotals();
        LastMatch();
        FillUsesMatcher();
        HighlightReportsFailures();
        Speed();
        LegacyKeysConvert();
        BuilderLinks();
        CompareOrIndex();
        FindFilesIndex();
        MergeFoldersIndex();
        Console.WriteLine("Passed " + _checks + " matching checks.");
    }

    // Values that are equal in several ways: numbers vs numeric text, case, dates vs date text, blanks.
    static readonly object[] Values =
    {
        5, "5", " 5", "05", 5.0, "5.0", "abc", "ABC", "Abc ", "", null, DBNull.Value, new DateTime(2024, 1, 5),
        "2024-01-05", "2024-1-5", 7, "x7", "true", true, 0, "0", "-", "a/b"
    };

    static void IndexMatchesScan()
    {
        var rnd = new Random(7);
        var output = new DataTable();
        ExcelFile.AddColumn(output, "Key");
        ExcelFile.AddColumn(output, "Other");
        var lookup = new DataTable();
        ExcelFile.AddColumn(lookup, "Code");
        ExcelFile.AddColumn(lookup, "Other");
        var third = new DataTable();
        ExcelFile.AddColumn(third, "Ref");
        for (var i = 0; i < 120; i++)
        {
            output.Rows.Add(Values[rnd.Next(Values.Length)] ?? DBNull.Value, rnd.Next(3));
            lookup.Rows.Add(Values[rnd.Next(Values.Length)] ?? DBNull.Value, rnd.Next(3));
            third.Rows.Add(Values[rnd.Next(Values.Length)] ?? DBNull.Value);
        }
        var inputs = new List<DataTable> { output, lookup, third };
        var formulas = new[]
        {
            "$1_Key == $2_Code",
            "$2_Code == $Key",
            "TRIM($1_Key) == TRIM($2_Code) && $1_Other == $2_Other",
            "($1_Key == $2_Code) && ($2_Code == $3_Ref)",
            "\"#\" & TRIM($2_Code) == \"#\" & TRIM($1_Key) && TRIM($2_Code) != \"\"",
            "$2_Other + 1 == $1_Other * 1",
            "$2_Code == $3_Ref && $1_Other == $2_Other"
        };
        foreach (var formula in formulas)
        {
            foreach (var last in new[] { false, true })
            {
                // A top-level || turns the index off, so this checks every row.
                var fast = new RowMatcher(inputs, 1, formula, last);
                var slow = new RowMatcher(inputs, 1, "(" + formula + ") || FALSE", last);
                for (var r = 0; r < output.Rows.Count; r++)
                {
                    fast.MoveTo(r);
                    slow.MoveTo(r);
                    Check(fast.Matched == slow.Matched && fast.RowOf(2) == slow.RowOf(2) && fast.RowOf(3) == slow.RowOf(3) &&
                        fast.MatchCount == slow.MatchCount,
                        "Index and full check differ for " + formula + (last ? " (last)" : "") + " on row " + (r + 1));
                }
            }
        }
    }

    static void CountsAndTotals()
    {
        var orders = Table(new[] { "ID", "Qty" }, new object[] { "A", 5 }, new object[] { "B", 3 }, new object[] { "C", 1 });
        var stock = Table(new[] { "Code", "Qty", "Bin" },
            new object[] { "A", 2, "X1" }, new object[] { "A", 4, "X2" }, new object[] { "B", 3, "Y" }, new object[] { "A", "n/a", "X3" });
        var m = new RowMatcher(new List<DataTable> { orders, stock }, 1, "$1_ID == $2_Code", false);
        Func<string, object> get = name =>
        {
            object v;
            Check(m.TryFind(name, out v), "Unknown name " + name);
            return v;
        };
        m.MoveTo(0);
        Check(m.Matched && (double)get("MatchCount2") == 3 && (double)get("MatchCount") == 3, "Count of A's matches.");
        Check((double)get("Sum2_Qty") == 6 && (double)get("Avg2_Qty") == 3 && (double)get("Min2_Qty") == 2 && (double)get("Max2_Qty") == 4,
            "Totals skip text and cover every match.");
        Check((string)get("Join2_Bin") == "X1, X2, X3" && (string)get("join2_C") == "X1, X2, X3", "Join in row order, by header or letter.");
        Check(Convert.ToInt32(get("2_Qty")) == 2, "The first match is used.");
        m.MoveTo(2);
        Check(!m.Matched && (double)get("MatchCount2") == 0 && (double)get("Sum2_Qty") == 0 && get("Avg2_Qty") == null && get("2_Qty") == null,
            "No match gives zero counts and blanks.");

        bool threw = false;
        try { new RowMatcher(new List<DataTable> { orders, stock }, 1, "$MatchCount2 > 0", false); }
        catch (InvalidOperationException) { threw = true; }
        Check(threw, "Match results cannot be used to match.");
        threw = false;
        try { m.Uses("$Sum2_Nope > 1", "Rule 1"); }
        catch (InvalidOperationException ex) { threw = ex.Message.Contains("Nope"); }
        Check(threw, "A total over a missing column is reported.");
    }

    static void LastMatch()
    {
        var orders = Table(new[] { "ID" }, new object[] { "A" });
        var stock = Table(new[] { "Code", "Qty" }, new object[] { "A", 1 }, new object[] { "B", 2 }, new object[] { "A", 3 });
        var m = new RowMatcher(new List<DataTable> { orders, stock }, 1, "$1_ID == $2_Code", true);
        m.MoveTo(0);
        Check(Convert.ToInt32(m.RowOf(2)["Qty"]) == 3, "Last match takes the last matching row.");
    }

    static void FillUsesMatcher()
    {
        var orders = Table(new[] { "ID", "Total" }, new object[] { "A", null }, new object[] { "B", null }, new object[] { "Z", null });
        var stock = Table(new[] { "Code", "Qty" }, new object[] { "A", 2 }, new object[] { "A", 4 }, new object[] { "B", 3 });
        var rules = new List<FillColumnsRule>
        {
            new FillColumnsRule { Target = "Total", When = "$MatchCount2 > 1", Value = "$Sum2_Qty" },
            new FillColumnsRule { Target = "Total", Value = "$2_Qty" },
            new FillColumnsRule { Target = "Last", Value = "$2_Qty" }
        };
        var r = FillColumnsWork.Fill(new[] { stock }, orders, null, rules, 0, true, 1, "$1_ID == $2_Code", false, true);
        Check(Convert.ToInt32(r.Table.Rows[0]["Total"]) == 6 && Convert.ToInt32(r.Table.Rows[1]["Total"]) == 3 && r.Table.Rows[2].IsNull("Total"),
            "Fill rules read counts, totals and the matched row.");
        Check(r.Matched == 2 && r.Unmatched == 1 && r.Ambiguous == 1 && r.HasFormula, "Fill counts matched and ambiguous rows.");
        Check(FillColumnsWork.Describe(r, 3, true, false).StartsWith("2 of 3 rows matched; 1 matched more than one row (first used)."),
            "Fill summary: " + FillColumnsWork.Describe(r, 3, true, false));
        r = FillColumnsWork.Fill(new[] { stock }, orders, null, rules, 0, true, 1, "$1_ID == $2_Code", true);
        Check(Convert.ToInt32(r.Table.Rows[0]["Last"]) == 4, "Fill uses the last match when asked.");
    }

    static void HighlightReportsFailures()
    {
        var orders = Table(new[] { "ID", "Qty" }, new object[] { "A", 5 }, new object[] { "B", 3 });
        var stock = Table(new[] { "Code" }, new object[] { "A" }, new object[] { "A" });
        var s = new HighlightSettings { OutputInput = 1, MatchFormula = "$1_ID == $2_Code" };
        s.Rules.Add(new HighlightRule { Condition = "DATE($Qty, \"x\", 1) > $Today", Style = new CellStyle { Bold = true } });
        s.Rules.Add(new HighlightRule { Condition = "$MatchCount2 == 0", Style = new CellStyle { Bold = true } });
        var result = HighlightWork.Apply(new List<DataTable> { orders, stock }, 1, s, true);
        Check(result.Failed[0] == 2 && result.FirstError[0] != null && result.Failed[1] == 0, "Failed checks are counted per rule.");
        var text = HighlightWork.Describe(result, false);
        Check(text.Contains("1 of 2 rows matched; 1 matched more than one row (first used)") && text.Contains("Rule 1 could not be checked on 2 rows"),
            "Highlight summary: " + text);
    }

    // 20,000 rows against 20,000: the index keeps this well under a second or two; a scan would take minutes.
    static void Speed()
    {
        var a = new DataTable();
        ExcelFile.AddColumn(a, "ID");
        var b = new DataTable();
        ExcelFile.AddColumn(b, "Code");
        for (var i = 0; i < 20000; i++)
        {
            a.Rows.Add("K" + i);
            b.Rows.Add("k" + (19999 - i));
        }
        var watch = Stopwatch.StartNew();
        var m = new RowMatcher(new List<DataTable> { a, b }, 1, "TRIM($1_ID) == TRIM($2_Code)", false);
        int matched = 0;
        for (var r = 0; r < a.Rows.Count; r++)
        {
            m.MoveTo(r);
            if (m.Matched)
                matched++;
        }
        Check(matched == 20000, "Every row should match (case-insensitive).");
        Check(watch.ElapsedMilliseconds < 10000, "Indexed matching took " + watch.ElapsedMilliseconds + " ms.");
        Console.WriteLine("20,000 x 20,000 rows matched in " + watch.ElapsedMilliseconds + " ms.");
    }

    // The match builder's links turn into a formula and back without loss; anything else is left as typed.
    static void BuilderLinks()
    {
        var links = new List<MatchLink>
        {
            new MatchLink { LeftInput = 1, LeftColumn = "ID", RightInput = 2, RightColumn = "Code" },
            new MatchLink { LeftInput = 1, LeftColumn = "Region", RightInput = 3, RightColumn = "C", Trim = true },
            new MatchLink { LeftInput = 1, LeftColumn = "Email", RightInput = 2, RightColumn = "Mail", Op = "contains", Group = 1 },
            new MatchLink { LeftInput = 2, LeftColumn = "Qty", RightInput = 3, RightColumn = "Max", Op = "<=", Group = 1, Trim = true },
            new MatchLink { LeftInput = 1, LeftColumn = "Name", RightInput = 2, RightColumn = "Label", Op = "startsWith", Group = 2 }
        };
        var formula = MatchLinks.ToFormula(links);
        Check(formula == "($1_ID == $2_Code && TRIM($1_Region) == TRIM($3_C)) || (CONTAINS($1_Email, $2_Mail) && TRIM($2_Qty) <= TRIM($3_Max)) || (STARTSWITH($1_Name, $2_Label))",
            "Builder formula: " + formula);
        var back = MatchLinks.FromFormula(formula);
        Check(back != null && MatchLinks.ToFormula(back) == formula && back.Count == 5 && back[3].Group == 1 && back[3].Trim && back[3].Op == "<=",
            "Builder links did not survive a round trip.");
        Check(MatchLinks.ToFormula(new List<MatchLink> { links[0] }) == "$1_ID == $2_Code", "One link needs no parentheses.");
        Check(MatchLinks.FromFormula("").Count == 0 && MatchLinks.FromFormula("  $1_ID==$2_Code ").Count == 1, "Blank and tight formulas read back.");
        foreach (var typed in new[] { "$1_ID == $2_Code && $1_Qty > 5", "UPPER($1_ID) == $2_Code", "TRIM($1_ID) == $2_Code",
            "($1_A == $2_A || $1_B == $2_B) && $1_C == $2_C", "$Qty == $2_Qty" })
            Check(MatchLinks.FromFormula(typed) == null, "A typed formula must not be read as links: " + typed);
        // The formula the builder writes runs, with the lookup index for a single group.
        var a = Table(new[] { "ID", "Region" }, new object[] { "A", "North" }, new object[] { "B", "South" });
        var b = Table(new[] { "Code", "Region" }, new object[] { "B", " south " }, new object[] { "A", "North" });
        var m = new RowMatcher(new List<DataTable> { a, b }, 1, MatchLinks.ToFormula(new List<MatchLink>
        {
            new MatchLink { LeftInput = 1, LeftColumn = "ID", RightInput = 2, RightColumn = "Code" },
            new MatchLink { LeftInput = 1, LeftColumn = "Region", RightInput = 2, RightColumn = "Region", Trim = true }
        }), false);
        m.MoveTo(1);
        Check(m.Matched && m.RowOf(2) == b.Rows[0], "A builder formula with ignore spaces matched the wrong row.");
    }

    static string Dump(DataTable t)
    {
        var sb = new System.Text.StringBuilder();
        foreach (DataRow row in t.Rows)
        {
            foreach (var v in row.ItemArray)
                sb.Append(Convert.ToString(v)).Append('|');
            sb.Append('\n');
        }
        return t.Columns.Count + ":" + sb;
    }

    // Compare in OR mode: all-== rules use a lookup; an extra rule that never matches turns it off.
    static void CompareOrIndex()
    {
        var rnd = new Random(3);
        var keys = new object[] { "A1", "a1", " A1 ", "B2", "b2", "", null, 5, "5", "5.0", "C3", "x" };
        var a = new DataTable();
        ExcelFile.AddColumn(a, "Key");
        ExcelFile.AddColumn(a, "Name");
        var b = new DataTable();
        ExcelFile.AddColumn(b, "Code");
        ExcelFile.AddColumn(b, "Label");
        for (var i = 0; i < 150; i++)
        {
            a.Rows.Add(keys[rnd.Next(keys.Length)] ?? DBNull.Value, "n" + rnd.Next(10));
            b.Rows.Add(keys[rnd.Next(keys.Length)] ?? DBNull.Value, "N" + rnd.Next(10));
        }
        var rules = new List<OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingMatch>
        {
            new OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingMatch { ExpressionA = "$Key", ExpressionB = "$Code", Operator = "==" },
            new OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingMatch { ExpressionA = "$Name", ExpressionB = "$Label", Operator = "==" }
        };
        var slow = new List<OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingMatch>(rules);
        slow.Add(new OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingMatch { ExpressionA = "0", ExpressionB = "1", Operator = ">" });
        foreach (var op in new[] { "Common", "AOnly", "BOnly" })
        {
            var fast = OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingWork.Compare(a, b, op, rules, false);
            var full = OfficeWorkAssistant.Features.ExcelProcessing.ExcelProcessingWork.Compare(a, b, op, slow, false);
            Check(Dump(fast.Table) == Dump(full.Table) && (op != "Common" || fast.Table.Rows.Count > 0), "Compare OR " + op + " differs with the lookup.");
        }
    }

    // Find files in Formula mode: $Key == $Stem style formulas use a lookup; adding || FALSE checks every file.
    static void FindFilesIndex()
    {
        string folder = Path.Combine(Path.GetTempPath(), "owa-find-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(folder, "sub"));
        try
        {
            var names = new[] { "Inv-001.pdf", "inv-001.txt", "INV-002.pdf", "Inv-003_old.pdf", "5.pdf", "05.pdf", "readme.md" };
            foreach (var n in names)
            {
                File.WriteAllText(Path.Combine(folder, n), "x");
                File.WriteAllText(Path.Combine(folder, "sub", n), "x");
            }
            Directory.CreateDirectory(Path.Combine(folder, "Inv-001"));
            var keys = Table(new[] { "Key" }, new object[] { "inv-001" }, new object[] { "INV-002" }, new object[] { "Inv-003" },
                new object[] { "5" }, new object[] { "missing" });
            var formulas = new[]
            {
                "$Key == $Stem",
                "$Stem == $Key && $Ext == \".pdf\"",
                "$1 == $Key",
                "UPPER($Key) == UPPER($Stem)"
            };
            foreach (var f in formulas)
            {
                foreach (var include in new[] { OfficeWorkAssistant.Features.FileOps.FileInclude.Files, OfficeWorkAssistant.Features.FileOps.FileInclude.Both })
                {
                    Func<string, DataTable> run = formula => OfficeWorkAssistant.Features.FileOps.FileOpsWork.FindFiles(keys,
                        new OfficeWorkAssistant.Features.FileOps.FindFilesSettings
                        {
                            Match = OfficeWorkAssistant.Features.FileOps.FileMatchMode.Formula,
                            FileFormula = formula,
                            FolderFormula = include == OfficeWorkAssistant.Features.FileOps.FileInclude.Both ? formula : "",
                            Scan = new OfficeWorkAssistant.Features.FileOps.FolderScanSettings { Folder = folder, Recursive = true, Include = include, Separator = "_" }
                        });
                    var fast = run(f);
                    var full = run("(" + f + ") || FALSE");
                    Check(Dump(fast) == Dump(full) && fast.Rows.Count > 0, "Find files differs with the lookup for " + f);
                }
            }
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    // Merge folders: $A1 == $B1 style conditions use a lookup; adding || FALSE tests every pair.
    static void MergeFoldersIndex()
    {
        string folder = Path.Combine(Path.GetTempPath(), "owa-merge-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            foreach (var n in new[] { "Acme_2023", "acme_2024", "ACME_old", "Globex_2024", "Globex", "Initech_2024", "5_x", "05_y", "Solo" })
                Directory.CreateDirectory(Path.Combine(folder, n));
            foreach (var condition in new[] { "$A1 == $B1", "$B1 == $A1 && $A != $B", "$A2 == $B2", "LOWER($A1) == LOWER($B1)" })
            {
                Func<string, string> run = c =>
                {
                    var text = "";
                    foreach (var g in OfficeWorkAssistant.Features.MergeDuplicates.MergeDuplicatesWork.FindGroups(folder, '_', c))
                    {
                        foreach (var m in g.Members)
                            text += m.Name + ",";
                        text += ";";
                    }
                    return text;
                };
                var fast = run(condition);
                Check(fast == run("(" + condition + ") || FALSE") && fast.Length > 0, "Merge folders differs with the lookup for " + condition);
            }
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    // An older keyed Fill gives the same table before and after it is converted to a match formula on load.
    static void LegacyKeysConvert()
    {
        string folder = Path.Combine(Path.GetTempPath(), "owa-match-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var target = Table(new[] { "ID", "Name", "Price" },
                new object[] { "a1", "Pen", null }, new object[] { " A2 ", "Ink", null }, new object[] { "5", "Pad", null },
                new object[] { "", "Blank", null }, new object[] { "Z9", "None", null }, new object[] { "5.0", "Five", null });
            var lookup = Table(new[] { "Code", "Cost", "Kind" },
                new object[] { "A1", 1.5, "Pen" }, new object[] { "a2", 2, "Ink" }, new object[] { "5", 3, "Pad" },
                new object[] { "", 9, "Blank" }, new object[] { "A1", 7, "Pen" });
            string targetPath = Path.Combine(folder, "Target.xlsx");
            string lookupPath = Path.Combine(folder, "Lookup.xlsx");
            ExcelFile.Save(target, targetPath);
            ExcelFile.Save(lookup, lookupPath);

            var keySets = new[]
            {
                new { All = true, Keys = new[] { new FillColumnsKey { FormulaA = "$A_Code", FormulaB = "$ID" } } },
                new { All = true, Keys = new[] { new FillColumnsKey { FormulaA = "TRIM($Code)", FormulaB = "$B_ID" },
                    new FillColumnsKey { FormulaA = "$C", FormulaB = "$Name" } } },
                new { All = false, Keys = new[] { new FillColumnsKey { FormulaA = "$Code", FormulaB = "$ID" },
                    new FillColumnsKey { FormulaA = "$Kind", FormulaB = "$Name" } } }
            };
            int n = 0;
            foreach (var set in keySets)
            {
                var def = new PipelineDefinition();
                var load = PipelineWork.AddNode(def, PipelineStepKind.Load, 0, 0);
                load.Settings = new LoadStepSettings { Path = targetPath };
                var look = PipelineWork.AddNode(def, PipelineStepKind.Load, 0, 0);
                look.Settings = new LoadStepSettings { Path = lookupPath };
                var fill = PipelineWork.AddNode(def, PipelineStepKind.FillColumns, 0, 0);
                fill.Settings = new FillColumnsSettings
                {
                    OutputInput = 0,
                    JointLookups = true,
                    MatchAll = set.All,
                    Keys = new List<FillColumnsKey>(set.Keys),
                    Rules = new List<FillColumnsRule>
                    {
                        new FillColumnsRule { Target = "Price", When = "$Matched", Value = "$A_Cost" },
                        new FillColumnsRule { Target = "Note", Value = "IF($Matched, \"found\", \"missing\")" }
                    }
                };
                def.Links.Add(new PipelineLink { From = load.Id, To = fill.Id, Port = PipelineWork.PortIn });
                def.Links.Add(new PipelineLink { From = look.Id, To = fill.Id, Port = PipelineWork.PortA });

                var before = new Dictionary<string, DataTable>();
                var run = PipelineWork.Run(def, before, fill.Id, false);
                Check(run.Error == null, "Old keyed fill failed: " + run.Error);

                string xml = Path.Combine(folder, "keys" + (n++) + ".xml");
                PipelineWork.SaveFile(def, xml);
                var loaded = PipelineWork.LoadFile(xml);
                var converted = (FillColumnsSettings)PipelineWork.Find(loaded, fill.Id).Settings;
                Check(converted.OutputInput == 1 && converted.Keys.Count == 0 && !string.IsNullOrEmpty(converted.MatchFormula),
                    "Keys were not converted to a match formula.");
                var after = new Dictionary<string, DataTable>();
                run = PipelineWork.Run(loaded, after, fill.Id, false);
                Check(run.Error == null, "Converted fill failed: " + run.Error + " (" + converted.MatchFormula + ")");
                var x = before[fill.Id];
                var y = after[fill.Id];
                Check(x.Rows.Count == y.Rows.Count && x.Columns.Count == y.Columns.Count, "Converted fill changed the table shape.");
                for (var r = 0; r < x.Rows.Count; r++)
                    for (var c = 0; c < x.Columns.Count; c++)
                        Check(Equals(x.Rows[r][c], y.Rows[r][c]) || (x.Rows[r].IsNull(c) && y.Rows[r].IsNull(c)),
                            "Converted fill differs at row " + (r + 1) + ", column " + (c + 1) + " for " + converted.MatchFormula);
            }

            // Two lookup tables with keys on each matched separately before: those stay as they are.
            var multi = new PipelineDefinition();
            var t = PipelineWork.AddNode(multi, PipelineStepKind.Load, 0, 0);
            t.Settings = new LoadStepSettings { Path = targetPath };
            var l = PipelineWork.AddNode(multi, PipelineStepKind.Load, 0, 0);
            l.Settings = new LoadStepSettings { Path = lookupPath };
            var f = PipelineWork.AddNode(multi, PipelineStepKind.FillColumns, 0, 0);
            f.Settings = new FillColumnsSettings
            {
                OutputInput = 0,
                JointLookups = true,
                Keys = new List<FillColumnsKey> { new FillColumnsKey { FormulaA = "$Code", FormulaB = "$ID" },
                    new FillColumnsKey { Source = 1, FormulaA = "$Code", FormulaB = "$ID" } },
                Rules = new List<FillColumnsRule> { new FillColumnsRule { Target = "Price", Value = "$A_Cost" } }
            };
            multi.Links.Add(new PipelineLink { From = t.Id, To = f.Id, Port = PipelineWork.PortIn });
            multi.Links.Add(new PipelineLink { From = l.Id, To = f.Id, Port = PipelineWork.PortA });
            multi.Links.Add(new PipelineLink { From = l.Id, To = f.Id, Port = "A2" });
            string multiXml = Path.Combine(folder, "multi.xml");
            PipelineWork.SaveFile(multi, multiXml);
            var kept = (FillColumnsSettings)PipelineWork.Find(PipelineWork.LoadFile(multiXml), f.Id).Settings;
            Check(kept.OutputInput == 0 && kept.Keys.Count == 2, "Keys on two lookups must not be converted.");
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }
}
