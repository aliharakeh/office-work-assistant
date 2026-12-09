using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.Chart;
using OfficeWorkAssistant.Features.FileOps;
using OfficeWorkAssistant.Features.GroupRows;
using OfficeWorkAssistant.Features.LoadFolder;
using OfficeWorkAssistant.Features.Pipeline;
using OfficeWorkAssistant.Features.RemoveDuplicates;
using OfficeWorkAssistant.Features.Summarize;

// Load folder, Group rows, Summarize and Chart, on their own and in pipelines.
internal static class AnalysisSmokeTests
{
    static int checks;

    static void Check(bool ok, string message)
    {
        if (!ok) throw new Exception(message);
        checks++;
    }

    static void Main()
    {
        string folder = Path.Combine(Path.GetTempPath(), "AnalysisTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            string data = Path.Combine(folder, "data");
            Directory.CreateDirectory(data);
            Workbooks(data);
            LoadFolderStacked(folder, data);
            LoadFolderPerFile(folder, data);
            LoadFolderOutputs(folder, data);
            LoadFolderFromList(folder, data);
            LoadFolderFailures(folder, data);
            GroupThenSave(folder, data);
            Summaries();
            Charts(folder);
            ChartRules(folder);
            XmlRoundTrip();
            RunMode(data);
            Console.WriteLine("Passed " + checks + " load folder, group, summarize and chart checks.");
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    // Three branch exports: the same customers appear in several, one file has an extra column.
    static void Workbooks(string data)
    {
        Write(Path.Combine(data, "Beirut.xlsx"), new[] { "ID", "Name", "Qty", "Price", "Date" },
            new object[] { "C1", "Alice", 2, 10, new DateTime(2026, 1, 5) },
            new object[] { "C2", "Bob", 1, 7, new DateTime(2026, 1, 6) });
        Write(Path.Combine(data, "Tripoli.xlsx"), new[] { "ID", "Name", "Qty", "Price", "Date", "Note" },
            new object[] { "c1 ", "Alice", 3, 12, new DateTime(2026, 2, 1), "vip" },
            new object[] { "C3", "Carol", 5, 4, new DateTime(2026, 2, 2), "" });
        Write(Path.Combine(data, "Sidon.xlsx"), new[] { "ID", "Name", "Qty", "Price", "Date" },
            new object[] { "C2", "Bobby", 4, 8, new DateTime(2026, 3, 1) });
        // Excel's lock file and a file of another type are never read.
        File.WriteAllText(Path.Combine(data, "~$Beirut.xlsx"), "lock");
        File.WriteAllText(Path.Combine(data, "readme.txt"), "not a workbook");
    }

    static void Write(string path, string[] headers, params object[][] rows)
    {
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Sales");
            for (int c = 0; c < headers.Length; c++)
                sheet.Cell(1, c + 1).Value = headers[c];
            for (int r = 0; r < rows.Length; r++)
                for (int c = 0; c < rows[r].Length; c++)
                    sheet.Cell(r + 2, c + 1).Value = rows[r][c];
            book.SaveAs(path);
        }
    }

    static PipelineNode Add(PipelineDefinition def, PipelineStepKind kind, object settings)
    {
        var node = PipelineWork.AddNode(def, kind, 0, 0);
        node.Settings = settings;
        return node;
    }

    static void Link(PipelineDefinition def, PipelineNode from, PipelineNode to)
    {
        // Like the canvas: a link from a step that maps outputs names its first output.
        var layout = PipelineWork.ResultLayout(def);
        var outputs = PipelineWork.OutputPorts(from, layout);
        def.Links.Add(new PipelineLink { From = from.Id, FromPort = outputs[0], To = to.Id, Port = PipelineWork.PortIn });
    }

    static IList<PipelineItem> Run(PipelineDefinition def, PipelineNode node, bool write = false)
    {
        var cache = new Dictionary<string, DataTable>();
        var result = PipelineWork.Run(def, cache, write ? null : node.Id, write);
        Check(result.Error == null, "Pipeline failed: " + result.Error);
        return PipelineWork.ResultItems(cache[node.Id]);
    }

    static string Error(PipelineDefinition def, bool write = false)
    {
        var result = PipelineWork.Run(def, new Dictionary<string, DataTable>(), null, write);
        return result.Error;
    }

    static int Col(DataTable t, string header)
    {
        var c = ExcelFile.FindColumn(t, header);
        Check(c != null, "Missing column " + header);
        return c.Ordinal;
    }

    static void LoadFolderStacked(string folder, string data)
    {
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data });
        var items = Run(def, load);
        Check(items.Count == 1, "Stacked Load folder should give one table.");
        var t = items[0].Table;
        Check(t.Rows.Count == 5, "Stacked rows: expected 5, got " + t.Rows.Count);
        Check(ExcelFile.Header(t.Columns[0]) == "File", "Source column first.");
        Check(t.Columns.Count == 7, "File + 5 shared columns + Note.");
        // Sorted by path: Beirut, Sidon, Tripoli.
        Check((string)t.Rows[0][0] == "Beirut" && (string)t.Rows[2][0] == "Sidon" && (string)t.Rows[3][0] == "Tripoli", "File order or names.");
        Check(t.Rows[0][Col(t, "Note")] == DBNull.Value && (string)t.Rows[3][Col(t, "Note")] == "vip", "Extra column filled only where present.");
        // Every row remembers its sheet, so Update sheet can write back.
        Check(SheetOrigin.Of(t.Rows[3]) != null, "Stacked rows lost their origin.");

        var common = Add(new PipelineDefinition(), PipelineStepKind.LoadFolder,
            new LoadFolderSettings { Folder = data, CommonOnly = true, SourceHeader = "" });
        var def2 = new PipelineDefinition();
        def2.Nodes.Add(common);
        var t2 = Run(def2, common)[0].Table;
        Check(t2.Columns.Count == 5 && ExcelFile.FindColumn(t2, "Note") == null, "Common only drops Note and the source column.");

        var named = new PipelineDefinition();
        var n = Add(named, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Pattern = "S*.xlsx;T*.xlsx" });
        Check(Run(named, n)[0].Table.Rows.Count == 3, "Patterns pick Sidon and Tripoli.");

        var empty = new PipelineDefinition();
        Add(empty, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Pattern = "*.csv" });
        Check((Error(empty) ?? "").Contains("No files"), "A folder with no matching file says so.");
    }

    static void LoadFolderPerFile(string folder, string data)
    {
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Output = LoadFolderOutput.PerFile });
        var dedupe = Add(def, PipelineStepKind.RemoveDuplicates, new RemoveDuplicatesSettings());
        Link(def, load, dedupe);
        string output = Path.Combine(folder, "per-file.xlsx");
        var save = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = output, SheetName = "Clean" });
        Link(def, dedupe, save);
        var items = Run(def, load);
        Check(items.Count == 3 && items[0].Name == "Beirut", "One result per file, named after it.");
        // The step after a per-file load maps one output; every file must still reach the save.
        var saved = Run(def, save, true);
        Check(saved.Count == 3, "Every file reaches Save, got " + saved.Count);
        foreach (var name in new[] { "Beirut", "Sidon", "Tripoli" })
            Check(File.Exists(Path.Combine(folder, "per-file-" + name + ".xlsx")), "Missing per-file output for " + name);

        // A single file still appends.
        var one = new PipelineDefinition();
        var l = Add(one, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Pattern = "Sidon.xlsx", Output = LoadFolderOutput.PerFile });
        var append = Add(one, PipelineStepKind.Append, new OfficeWorkAssistant.Features.Append.AppendSettings());
        one.Links.Add(new PipelineLink { From = l.Id, FromPort = PipelineWork.PortOut, To = append.Id, Port = "In1" });
        Check(Run(one, append)[0].Table.Rows.Count == 1, "Append of a single table.");

        var all = new PipelineDefinition();
        var sheets = Add(all, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Sheets = LoadFolderSheets.All, Output = LoadFolderOutput.PerFile });
        Check(Run(all, sheets)[0].Name == "Beirut - Sales", "Every sheet names file and sheet.");
    }

    // One result per file: an All output, then one output per file the last run found.
    static void LoadFolderOutputs(string folder, string data)
    {
        var def = new PipelineDefinition();
        var settings = new LoadFolderSettings { Folder = data, Output = LoadFolderOutput.PerFile };
        var load = Add(def, PipelineStepKind.LoadFolder, settings);
        var ports = PipelineWork.OutputPorts(load, PipelineWork.ResultLayout(def));
        Check(ports.Length == 1 && ports[0] == PipelineWork.PortOut, "Before a run there is only All.");

        var cache = new Dictionary<string, DataTable>();
        Check(PipelineWork.Run(def, cache, load.Id, false).Error == null, "Load folder run failed.");
        Check(PipelineWork.SyncFolderOutputs(def, cache), "The run should add file outputs.");
        Check(!PipelineWork.SyncFolderOutputs(def, cache), "A second sync changes nothing.");
        ports = PipelineWork.OutputPorts(load, PipelineWork.ResultLayout(def));
        Check(string.Join("|", ports) == "Out|File:Beirut|File:Sidon|File:Tripoli", "Outputs: " + string.Join("|", ports));
        Check(PipelineWork.FolderOutputLabel(ports[0]) == "All" && PipelineWork.FolderOutputLabel(ports[2]) == "Sidon", "Output labels.");

        // One file's output carries only that file, and Save names its file as chosen.
        var one = Add(def, PipelineStepKind.RemoveDuplicates, new RemoveDuplicatesSettings());
        def.Links.Add(new PipelineLink { From = load.Id, FromPort = "File:Sidon", To = one.Id, Port = PipelineWork.PortIn });
        string sidon = Path.Combine(folder, "only-sidon.xlsx");
        var save = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = sidon, SheetName = "Sidon" });
        Link(def, one, save);
        // All carries every file to the next step, which keeps a single output.
        var all = Add(def, PipelineStepKind.RemoveDuplicates, new RemoveDuplicatesSettings());
        def.Links.Add(new PipelineLink { From = load.Id, FromPort = PipelineWork.PortOut, To = all.Id, Port = PipelineWork.PortIn });
        var items = Run(def, one);
        Check(items.Count == 1 && items[0].Name == "Sidon" && items[0].Table.Rows.Count == 1, "The Sidon output carries Sidon only.");
        Check(Run(def, all).Count == 3, "All carries every file.");
        Check(PipelineWork.OutputPorts(all, PipelineWork.ResultLayout(def)).Length == 1, "A step after All keeps one output.");
        Run(def, save, true);
        Check(File.Exists(sidon), "Save after one file's output uses the chosen file name.");

        // Sidon leaves the folder: its output stays while linked, and the run says what is wrong.
        settings.Pattern = "B*.xlsx;T*.xlsx";
        cache.Clear();
        PipelineWork.Run(def, cache, load.Id, false);
        Check(PipelineWork.SyncFolderOutputs(def, cache) && settings.Files.Count == 2, "Outputs follow the files found.");
        PipelineWork.RemoveDisconnectedOutputs(def);
        ports = PipelineWork.OutputPorts(load, PipelineWork.ResultLayout(def));
        Check(Array.IndexOf(ports, "File:Sidon") > 0 && def.Links.Exists(l => l.FromPort == "File:Sidon"), "A linked output of a missing file stays.");
        Check((Error(def) ?? "").Contains("'Sidon' is not among the files"), "A missing file's link fails clearly.");

        // A stacked load has only All; a file link says so.
        settings.Pattern = "*.xlsx";
        settings.Output = LoadFolderOutput.Stacked;
        Check((Error(def) ?? "").Contains("stacks its files"), "A file link from a stacked load fails clearly.");

        // Two files with the same name in different folders get different outputs.
        string twins = Path.Combine(folder, "twins");
        Directory.CreateDirectory(Path.Combine(twins, "a"));
        Directory.CreateDirectory(Path.Combine(twins, "b"));
        File.Copy(Path.Combine(data, "Sidon.xlsx"), Path.Combine(twins, "a", "Sales.xlsx"));
        File.Copy(Path.Combine(data, "Sidon.xlsx"), Path.Combine(twins, "b", "Sales.xlsx"));
        var dup = new PipelineDefinition();
        var twin = Add(dup, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = twins, IncludeSubfolders = true, Output = LoadFolderOutput.PerFile });
        var dupCache = new Dictionary<string, DataTable>();
        PipelineWork.Run(dup, dupCache, twin.Id, false);
        PipelineWork.SyncFolderOutputs(dup, dupCache);
        Check(string.Join("|", ((LoadFolderSettings)twin.Settings).Files) == "Sales|Sales (2)", "Repeated file names are numbered.");
    }

    static void LoadFolderFromList(string folder, string data)
    {
        var def = new PipelineDefinition();
        var list = Add(def, PipelineStepKind.ListFolder, new FolderScanSettings { Folder = data, Include = FileInclude.Files,
            FileFilter = "ENDSWITH($Name, \".xlsx\") && !STARTSWITH($Name, \"S\")" });
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings());
        Link(def, list, load);
        var t = Run(def, load)[0].Table;
        // Beirut and Tripoli (the lock file starts with ~$ and is skipped).
        Check(t.Rows.Count == 4, "Load folder from a file list: expected 4 rows, got " + t.Rows.Count);
    }

    static void LoadFolderFailures(string folder, string data)
    {
        string broken = Path.Combine(folder, "broken");
        Directory.CreateDirectory(broken);
        File.Copy(Path.Combine(data, "Beirut.xlsx"), Path.Combine(broken, "Good.xlsx"));
        File.WriteAllText(Path.Combine(broken, "Bad.xlsx"), "not really a workbook");
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = broken });
        Check((Error(def) ?? "").Contains("Bad.xlsx"), "A broken file stops the step and is named.");
        ((LoadFolderSettings)load.Settings).SkipFailed = true;
        Check(Run(def, load)[0].Table.Rows.Count == 2, "Skip failed reads the good file.");

        var named = new PipelineDefinition();
        Add(named, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data, Sheets = LoadFolderSheets.Named, Sheet = "Missing" });
        Check((Error(named) ?? "").Contains("Missing"), "A missing sheet is an error.");
    }

    // The case from the request: many similar files, one row per customer with rules per column.
    static void GroupThenSave(string folder, string data)
    {
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data });
        var settings = new GroupRowsSettings { ConflictHeader = "Conflicts" };
        settings.Keys.Add("ID");
        settings.Columns.Add(new GroupColumn { Column = "Qty", Rule = GroupRule.Sum });
        settings.Columns.Add(new GroupColumn { Column = "Price", Rule = GroupRule.FromLargest, Formula = "$Date" });
        settings.Columns.Add(new GroupColumn { Column = "Name", Rule = GroupRule.FromLargest, Formula = "$Date" });
        settings.Columns.Add(new GroupColumn { Column = "File", Rule = GroupRule.JoinDistinct, Separator = " + " });
        settings.Columns.Add(new GroupColumn { Column = "Date", Rule = GroupRule.Max });
        settings.Columns.Add(new GroupColumn { Header = "Total", Rule = GroupRule.Formula, Formula = "$Qty * $Price" });
        var group = Add(def, PipelineStepKind.GroupRows, settings);
        Link(def, load, group);
        string output = Path.Combine(folder, "customers.xlsx");
        var save = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = output, SheetName = "Customers" });
        Link(def, group, save);
        Run(def, save, true);

        var t = ExcelFile.Load(output, "Customers").Table;
        Check(t.Rows.Count == 3, "One row per customer: expected 3, got " + t.Rows.Count);
        // Groups in order of first appearance: C1 (Beirut), C2 (Beirut), C3 (Tripoli). " c1 " joins C1.
        Check(Convert.ToString(t.Rows[0][Col(t, "ID")]) == "C1", "First group is C1.");
        Check(Convert.ToDouble(t.Rows[0][Col(t, "Qty")]) == 5, "C1 quantity summed.");
        Check(Convert.ToDouble(t.Rows[0][Col(t, "Price")]) == 12, "C1 price from the latest row.");
        Check(Convert.ToDouble(t.Rows[0][Col(t, "Total")]) == 60, "Formula on the grouped row.");
        Check(Convert.ToString(t.Rows[0][Col(t, "File")]) == "Beirut + Tripoli", "Files joined.");
        Check(Convert.ToString(t.Rows[1][Col(t, "Name")]) == "Bobby", "C2 name from the latest row.");
        Check(Convert.ToString(t.Rows[1][Col(t, "Conflicts")]).Contains("Name"), "Conflict on C2's name.");
        Check(Convert.ToString(t.Rows[2][Col(t, "Note")]) == "", "C3 has an empty note.");
        Check(Convert.ToDouble(t.Rows[1][Col(t, "Rows")]) == 2, "Row count column.");

        // A rule for a column that is gone upstream is dropped, the key is not.
        var missing = PipelineWork.Clone(settings);
        missing.Columns.Add(new GroupColumn { Column = "Gone", Rule = GroupRule.Sum });
        group.Settings = missing;
        Check(Error(def) == null, "A rule for a missing column is ignored.");
        missing.Keys[0] = "Nope";
        Check((Error(def) ?? "").Contains("Nope"), "A missing key column is an error.");

        var formulaKey = new GroupRowsSettings { UseFormula = true, KeyFormula = "LEFT(TRIM($ID), 1)", CountHeader = "" };
        var keyed = GroupRowsWork.Run(ExcelFile.Load(Path.Combine(data, "Beirut.xlsx"), null).Table, formulaKey);
        Check(keyed.Rows.Count == 1 && ExcelFile.FindColumn(keyed, "Rows") == null, "Formula key groups C1 and C2.");
    }

    static DataTable Sales()
    {
        var t = new DataTable();
        foreach (var h in new[] { "Region", "Year", "Sales", "Date" })
            ExcelFile.AddColumn(t, h);
        t.Rows.Add("North", 2025.0, 10.0, new DateTime(2025, 1, 3));
        t.Rows.Add("South", 2025.0, 4.0, new DateTime(2025, 1, 20));
        t.Rows.Add("North", 2026.0, 5.0, new DateTime(2026, 2, 1));
        t.Rows.Add("East", 2026.0, 8.0, new DateTime(2026, 2, 9));
        t.Rows.Add("", 2026.0, 1.0, new DateTime(2026, 3, 1));
        return t;
    }

    static void Summaries()
    {
        var t = Sales();
        var s = new SummarizeSettings { GroupBy = "A", Sort = SummarySort.ValueDescending, Top = 2, TotalRow = true };
        s.Values.Add(new SummaryValue { Column = "C", Function = SummaryFunction.Sum });
        s.Values.Add(new SummaryValue { Function = SummaryFunction.CountRows, Header = "Orders" });
        s.Values.Add(new SummaryValue { Column = "C", Function = SummaryFunction.Average });
        var r = SummarizeWork.Run(t, s);
        Check(r.Columns.Count == 4 && ExcelFile.Header(r.Columns[1]) == "Sum of Sales" && ExcelFile.Header(r.Columns[2]) == "Orders", "Summary headers.");
        Check(r.Rows.Count == 3 && (string)r.Rows[0][0] == "North" && (string)r.Rows[1][0] == "East", "Top 2 by sales, then Total.");
        Check(Equals(r.Rows[2][1], 28.0) && Equals(r.Rows[2][2], 5.0) && Equals(r.Rows[2][3], 5.6), "Total row covers every row.");

        var byMonth = new SummarizeSettings { UseGroupFormula = true, GroupFormula = "FORMAT($Date, \"yyyy-MM\")", GroupHeader = "Month", Sort = SummarySort.GroupAscending };
        byMonth.Values.Add(new SummaryValue { Column = "C", Function = SummaryFunction.Max });
        var m = SummarizeWork.Run(t, byMonth);
        Check(ExcelFile.Header(m.Columns[0]) == "Month" && (string)m.Rows[0][0] == "2025-01" && Equals(m.Rows[0][1], 10.0), "Group by formula.");

        var blank = new SummarizeSettings { GroupBy = "A" };
        blank.Values.Add(new SummaryValue { Function = SummaryFunction.CountRows });
        var b = SummarizeWork.Run(t, blank);
        Check((string)b.Rows[3][0] == "(blank)", "Blank group is labelled.");

        var whole = new SummarizeSettings();
        whole.Values.Add(new SummaryValue { Column = "C", Function = SummaryFunction.Sum });
        var w = SummarizeWork.Run(t, whole);
        Check(w.Rows.Count == 1 && w.Columns.Count == 1 && Equals(w.Rows[0][0], 28.0), "No group: one row for the table.");

        var profile = SummarizeWork.Run(t, new SummarizeSettings { Mode = SummarizeMode.ColumnProfile });
        Check(profile.Rows.Count == 4 && (string)profile.Rows[0][0] == "A - Region", "Profile has a row per column.");
        Check(Equals(profile.Rows[0][1], 4.0) && Equals(profile.Rows[0][2], 1.0) && Equals(profile.Rows[0][3], 3.0), "Region filled, blank, distinct.");
        Check(Equals(profile.Rows[2][5], 28.0) && Equals(profile.Rows[2][8], 10.0), "Sales sum and largest.");
        Check((string)profile.Rows[0][9] == "North" && Equals(profile.Rows[0][10], 2.0), "Most common value.");
    }

    static void Charts(string folder)
    {
        // Summarize -> Chart (columns, beside) -> Chart (pie, own sheet) -> Save new file,
        // and a second Save that adds a sheet with a line chart to the same workbook.
        string source = Path.Combine(folder, "sales.xlsx");
        ExcelFile.Save(Sales(), source);
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.Load, new LoadStepSettings { Path = source });
        var sum = new SummarizeSettings { GroupBy = "Region", SplitBy = "Year", TotalRow = true };
        sum.Values.Add(new SummaryValue { Column = "Sales", Function = SummaryFunction.Sum });
        var summarize = Add(def, PipelineStepKind.Summarize, sum);
        Link(def, load, summarize);
        var columns = new ChartSettings { Type = ChartType.Column, Title = "Sales by region", Category = "Region", SkipLastRow = true, Stacked = true };
        columns.Values.Add("2025");
        columns.Values.Add("2026");
        var chart1 = Add(def, PipelineStepKind.Chart, columns);
        Link(def, summarize, chart1);
        var pie = new ChartSettings { Type = ChartType.Pie, Category = "Region", Placement = ChartPlacement.OwnSheet, DataLabels = true, SkipLastRow = true };
        pie.Values.Add("2026");
        var chart2 = Add(def, PipelineStepKind.Chart, pie);
        Link(def, chart1, chart2);
        var format = Add(def, PipelineStepKind.FormatSheet, new OfficeWorkAssistant.Features.FormatSheet.FormatSheetSettings());
        Link(def, chart2, format);
        string output = Path.Combine(folder, "report.xlsx");
        var save = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = output, SheetName = "Summary" });
        Link(def, format, save);

        var line = new ChartSettings { Type = ChartType.Line, Category = "Date", CategoryTitle = "Day", ValueTitle = "Sales" };
        line.Values.Add("Sales");
        var chart3 = Add(def, PipelineStepKind.Chart, line);
        Link(def, load, chart3);
        var save2 = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = output, SheetName = "Raw", Mode = SaveStepMode.NewSheet });
        Link(def, chart3, save2);

        Check(ExcelFile.GetCharts(Run(def, format)[0].Table).Count == 2, "Charts survive a style step.");
        Run(def, save, true);

        var sheets = ExcelFile.Load(output, null, 1).Sheets;
        Check(string.Join("|", sheets) == "Summary|Summary chart|Raw", "Sheets: " + string.Join("|", sheets));
        var parts = new List<string>();
        using (var zip = ZipFile.OpenRead(output))
            foreach (var e in zip.Entries)
                if (e.FullName.StartsWith("xl/charts/") || e.FullName.Contains("/charts/chart"))
                    parts.Add(e.FullName);
        Check(parts.Count == 3, "Three chart parts expected, found " + parts.Count);
        using (var doc = SpreadsheetDocument.Open(output, false))
        {
            int errors = 0;
            string first = null;
            // The chart and drawing parts are ours; the rest is ClosedXML's.
            foreach (var error in new OpenXmlValidator().Validate(doc))
            {
                string uri = error.Part == null ? "" : error.Part.Uri.ToString();
                if (!uri.Contains("chart") && !uri.Contains("drawing") && !uri.Contains("worksheets"))
                    continue;
                errors++;
                first = first ?? error.Part.Uri + ": " + error.Description;
            }
            Check(errors == 0, "The workbook does not validate: " + first);
            string chartXml = null;
            foreach (var ws in doc.WorkbookPart.WorksheetParts)
                if (ws.DrawingsPart != null)
                    foreach (var cp in ws.DrawingsPart.ChartParts)
                        using (var reader = new StreamReader(cp.GetStream()))
                        {
                            string x = reader.ReadToEnd();
                            if (x.Contains("barChart")) chartXml = x;
                        }
            Check(chartXml != null && chartXml.Replace("&apos;", "'").Contains("'Summary'!$B$2:$B$5") && chartXml.Contains("stacked"),
                "The column chart reads the summary rows without the Total row.");
        }

        // A step that rebuilds the table drops the charts.
        var plain = new PipelineDefinition();
        var l = Add(plain, PipelineStepKind.Load, new LoadStepSettings { Path = source });
        var c = Add(plain, PipelineStepKind.Chart, line);
        Link(plain, l, c);
        var d = Add(plain, PipelineStepKind.RemoveDuplicates, new RemoveDuplicatesSettings());
        Link(plain, c, d);
        Check(ExcelFile.GetCharts(Run(plain, d)[0].Table).Count == 0, "Remove duplicates drops the chart.");
    }

    static void ChartRules(string folder)
    {
        string source = Path.Combine(folder, "sales.xlsx");
        var line = new ChartSettings { Type = ChartType.Line, Category = "Region" };
        line.Values.Add("Sales");

        var update = new PipelineDefinition();
        var load = Add(update, PipelineStepKind.Load, new LoadStepSettings { Path = source });
        var chart = Add(update, PipelineStepKind.Chart, line);
        Link(update, load, chart);
        var save = Add(update, PipelineStepKind.Save, new SaveStepSettings { Mode = SaveStepMode.UpdateSheet });
        Link(update, chart, save);
        Check((Error(update) ?? "").Contains("New file or New sheet"), "Update mode refuses charts.");

        var own = PipelineWork.Clone(line);
        own.Placement = ChartPlacement.OwnSheet;
        own.SheetName = "Sheet1";
        chart.Settings = own;
        ((SaveStepSettings)save.Settings).Mode = SaveStepMode.NewSheet;
        ((SaveStepSettings)save.Settings).Path = source;
        ((SaveStepSettings)save.Settings).SheetName = "Extra";
        // sales.xlsx was written with one sheet named Result; Sheet1 is new, Result is taken.
        Check(Error(update, true) == null, "A new chart sheet goes into the workbook.");
        Check(ExcelFile.Load(source, null, 1).Sheets.Length == 3, "Data and chart sheet added.");
        own.SheetName = "Result";
        ((SaveStepSettings)save.Settings).SheetName = "Extra2";
        Check((Error(update, true) ?? "").Contains("already has a sheet named 'Result'"), "An existing sheet name is refused before writing.");
        own.SheetName = "Extra2";
        Check((Error(update, true) ?? "").Contains("like the data sheet"), "A chart sheet named like the data sheet is refused.");

        var bad = new ChartSettings { Category = "Region" };
        bad.Values.Add("Region");
        Check(Throws(() => ChartWork.Run(Sales(), PipelineWork.ChartToLetters(bad, Sales(), true))).Contains("no numbers"), "Text column refused as values.");
        Check(Throws(() => ChartWork.Run(Sales(), new ChartSettings())).Contains("at least one"), "A chart needs values.");
    }

    static string Throws(Action action)
    {
        try
        {
            action();
        }
        catch (Exception ex)
        {
            return ex.Message;
        }
        return "";
    }

    static void XmlRoundTrip()
    {
        var def = new PipelineDefinition();
        var lf = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = "C:\\x", Output = LoadFolderOutput.PerFile, Sheets = LoadFolderSheets.Named, Sheet = "Data" });
        var g = new GroupRowsSettings();
        g.Keys.Add("ID");
        g.Columns.Add(new GroupColumn { Column = "Qty", Rule = GroupRule.Sum });
        Add(def, PipelineStepKind.GroupRows, g);
        var s = new SummarizeSettings { GroupBy = "Region", Top = 5 };
        s.Values.Add(new SummaryValue { Column = "Sales", Function = SummaryFunction.Average });
        Add(def, PipelineStepKind.Summarize, s);
        var c = new ChartSettings { Type = ChartType.Pie, Placement = ChartPlacement.OwnSheet, SheetName = "Pie" };
        c.Values.Add("Sales");
        Add(def, PipelineStepKind.Chart, c);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xml");
        PipelineWork.SaveFile(def, path);
        var back = PipelineWork.LoadFile(path);
        File.Delete(path);
        var lf2 = (LoadFolderSettings)back.Nodes[0].Settings;
        Check(lf2.Output == LoadFolderOutput.PerFile && lf2.Sheet == "Data" && lf2.Folder == "C:\\x", "Load folder settings round trip.");
        var g2 = (GroupRowsSettings)back.Nodes[1].Settings;
        Check(g2.Keys[0] == "ID" && g2.Columns[0].Rule == GroupRule.Sum, "Group settings round trip.");
        var s2 = (SummarizeSettings)back.Nodes[2].Settings;
        Check(s2.Top == 5 && s2.Values[0].Function == SummaryFunction.Average, "Summarize settings round trip.");
        var c2 = (ChartSettings)back.Nodes[3].Settings;
        Check(c2.Type == ChartType.Pie && c2.SheetName == "Pie" && c2.Values[0] == "Sales", "Chart settings round trip.");
        foreach (var node in back.Nodes)
            Check(PipelineWork.Summary(node).Length > 0, node.Kind + " has a summary.");
    }

    static void RunMode(string data)
    {
        var def = new PipelineDefinition();
        var load = Add(def, PipelineStepKind.LoadFolder, new LoadFolderSettings { Folder = data });
        var save = Add(def, PipelineStepKind.Save, new SaveStepSettings { Path = "C:\\out.xlsx" });
        Link(def, load, save);
        var inputs = RunnerWork.Inputs(def);
        var folderInput = inputs.Find(i => i.NodeId == load.Id);
        Check(folderInput != null && folderInput.Kind == RunnerInputKind.Folder, "Run mode asks for the Load folder folder.");

        var listed = new PipelineDefinition();
        var list = Add(listed, PipelineStepKind.ListFolder, new FolderScanSettings { Folder = data });
        var load2 = Add(listed, PipelineStepKind.LoadFolder, new LoadFolderSettings());
        Link(listed, list, load2);
        Check(RunnerWork.Inputs(listed).Find(i => i.NodeId == load2.Id) == null, "A Load folder fed by a list asks for nothing.");
    }
}
