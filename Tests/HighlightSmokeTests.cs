using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.Highlight;
using OfficeWorkAssistant.Features.Pipeline;

internal static class HighlightSmokeTests
{
    static void Check(bool ok, string message)
    {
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

    static HighlightRule RowRule(string condition)
    {
        return new HighlightRule { Condition = condition, Style = new CellStyle { Fill = "#FFC7CE" } };
    }

    static HashSet<int> StyledRows(DataTable result)
    {
        var rows = new HashSet<int>();
        var style = ExcelFile.GetStyle(result);
        if (style != null)
            foreach (var pair in style.Rows)
                rows.Add(pair.Key);
        return rows;
    }

    static void Main()
    {
        var orders = Table(new[] { "ID", "Qty" }, new object[] { "A1", 5 }, new object[] { "B2", 3 }, new object[] { "C3", 7 });
        var stock = Table(new[] { "Code", "Qty" }, new object[] { "C3", 7 }, new object[] { "A1", 4 });

        // One sheet: unchanged behaviour, and a column named Matched stays readable.
        var single = new HighlightSettings();
        single.Rules.Add(RowRule("$Qty > 4"));
        var rows = StyledRows(HighlightWork.Run(orders, single));
        Check(rows.Count == 2 && rows.Contains(0) && rows.Contains(2), "Single-sheet highlight changed.");

        // Match formula: rows missing on the stock sheet, and quantities that differ.
        var s = new HighlightSettings { OutputInput = 1, MatchFormula = "$1_ID == $2_Code" };
        s.Rules.Add(RowRule("!$Matched"));
        var inputs = new List<DataTable> { orders, stock };
        rows = StyledRows(HighlightWork.Run(inputs, 1, s));
        Check(rows.Count == 1 && rows.Contains(1), "!$Matched did not style only B2.");

        s.Rules[0] = RowRule("$Matched && $Qty != $2_Qty");
        rows = StyledRows(HighlightWork.Run(inputs, 1, s));
        Check(rows.Count == 1 && rows.Contains(0), "$2_Qty did not read the matched row.");

        // Letters work on lookups too, and the styled sheet can be the second input.
        var back = new HighlightSettings { OutputInput = 2, MatchFormula = "$2_A == $1_A" };
        back.Rules.Add(RowRule("$1_B > $2_B"));
        rows = StyledRows(HighlightWork.Run(inputs, 2, back));
        Check(rows.Count == 1 && rows.Contains(1), "Styling input 2 with lookups on input 1 failed.");

        // Without a match formula rows pair by position.
        var byRow = new HighlightSettings { OutputInput = 1 };
        byRow.Rules.Add(new HighlightRule
        {
            Condition = "$Value != $2_Qty",
            Target = HighlightTarget.Cells,
            Columns = new List<string> { "B" },
            Style = new CellStyle { Bold = true }
        });
        var cells = ExcelFile.GetStyle(HighlightWork.Run(inputs, 1, byRow));
        Check(cells.CellOnly(0, 1) != null && cells.CellOnly(1, 1) != null && cells.CellOnly(2, 1) != null,
            "Positional pairing did not style the differing cells (row 3 has no partner).");

        // Mistakes are reported, not silently false.
        foreach (var bad in new[] { "$3_Qty > 1", "$2_Missing > 1" })
        {
            var wrong = new HighlightSettings { OutputInput = 1 };
            wrong.Rules.Add(RowRule(bad));
            bool threw = false;
            try { HighlightWork.Run(inputs, 1, wrong); }
            catch (InvalidOperationException) { threw = true; }
            Check(threw, "No error for " + bad);
        }

        // The data and the inputs never change.
        Check(ExcelFile.GetStyle(orders) == null && orders.Rows.Count == 3, "An input table was changed.");

        CheckPipeline();
        Console.WriteLine("Highlight smoke tests passed.");
    }

    static void CheckPipeline()
    {
        string folder = Path.Combine(Path.GetTempPath(), "owa-highlight-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var pipeline = new PipelineDefinition();
            var first = PipelineWork.AddNode(pipeline, PipelineStepKind.Load, 0, 0);
            var second = PipelineWork.AddNode(pipeline, PipelineStepKind.Load, 0, 0);
            var ordersPath = Path.Combine(folder, "Orders.xlsx");
            var stockPath = Path.Combine(folder, "Stock.xlsx");
            ExcelFile.Save(Table(new[] { "ID", "Qty" }, new object[] { "A1", 5 }, new object[] { "B2", 3 }), ordersPath);
            ExcelFile.Save(Table(new[] { "Code", "Qty" }, new object[] { "A1", 5 }), stockPath);
            first.Settings = new LoadStepSettings { Path = ordersPath };
            second.Settings = new LoadStepSettings { Path = stockPath };

            var highlight = PipelineWork.AddNode(pipeline, PipelineStepKind.Highlight, 0, 0);
            var settings = new HighlightSettings { OutputInput = 1, MatchFormula = "$1_ID == $2_Code" };
            settings.Rules.Add(new HighlightRule
            {
                Condition = "!$Matched",
                Target = HighlightTarget.Columns,
                Columns = new List<string> { "Qty" },
                Style = new CellStyle { Fill = "#FFC7CE" }
            });
            highlight.Settings = settings;
            pipeline.Links.Add(new PipelineLink { From = first.Id, To = highlight.Id, Port = "In" });
            pipeline.Links.Add(new PipelineLink { From = second.Id, To = highlight.Id, Port = "In2" });

            var xml = Path.Combine(folder, "p.xml");
            PipelineWork.SaveFile(pipeline, xml);
            pipeline = PipelineWork.LoadFile(xml);
            var cache = new Dictionary<string, DataTable>();
            var run = PipelineWork.Run(pipeline, cache, highlight.Id, false);
            Check(run.Error == null, "Pipeline run failed: " + run.Error);
            Check(PipelineWork.ResultItems(cache[highlight.Id]).Count == 1 &&
                PipelineWork.ResultLayout(pipeline)[highlight.Id].Length == 1, "Joint highlight must give one result.");
            var style = ExcelFile.GetStyle(cache[highlight.Id]);
            Check(style != null && style.CellOnly(1, 1) != null && style.CellOnly(0, 1) == null,
                "Pipeline did not style the unmatched Qty cell.");

            // Older steps (no OutputInput) style each connected sheet on its own.
            ((HighlightSettings)PipelineWork.Find(pipeline, highlight.Id).Settings).OutputInput = 0;
            ((HighlightSettings)PipelineWork.Find(pipeline, highlight.Id).Settings).Rules[0].Condition = "$Qty > 4";
            cache = new Dictionary<string, DataTable>();
            run = PipelineWork.Run(pipeline, cache, highlight.Id, false);
            Check(run.Error == null && PipelineWork.ResultItems(cache[highlight.Id]).Count == 2,
                "Each-input-on-its-own mode did not keep two results: " + run.Error);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }
}
