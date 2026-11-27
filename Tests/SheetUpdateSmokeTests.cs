using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Serialization;
using ClosedXML.Excel;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.CleanText;
using OfficeWorkAssistant.Features.FillColumns;
using OfficeWorkAssistant.Features.FilterSort;
using OfficeWorkAssistant.Features.Pipeline;

// Header rows, letter names for missing headers, and Save "Update original sheet".
internal static class SheetUpdateSmokeTests
{
    static int checks;

    static void Check(bool ok, string message)
    {
        if (!ok) throw new Exception(message);
        checks++;
    }

    static void Main()
    {
        string folder = Path.Combine(Path.GetTempPath(), "SheetUpdateTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            Headers(folder);
            Migration();
            UpdateInPlace(folder);
            ReorderedRows(folder);
            Console.WriteLine("Passed " + checks + " header and in-place update checks.");
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    static void Headers(string folder)
    {
        string path = Path.Combine(folder, "headers.xlsx");
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Data");
            sheet.Cell(1, 2).Value = "Title";
            sheet.Cell(3, 2).Value = "Name";
            sheet.Cell(3, 4).Value = "Qty";
            sheet.Cell(3, 5).Value = "C";
            sheet.Cell(4, 2).Value = "Apple";
            sheet.Cell(4, 3).Value = "x";
            sheet.Cell(4, 4).Value = 3;
            sheet.Cell(6, 2).Value = "Pear";
            book.SaveAs(path);
        }

        var table = ExcelFile.Load(path, null, 0, 3, true).Table;
        Check(table.Columns.Count == 5, "Columns must start at sheet column A.");
        Check(ExcelFile.Header(table.Columns[0]) == "A" && ExcelFile.IsGeneratedHeader(table.Columns[0]), "Blank A3 was not named A.");
        Check(ExcelFile.Header(table.Columns[1]) == "Name" && ExcelFile.Header(table.Columns[2]) == "C", "Header row 3 was not used.");
        Check(table.Rows.Count == 2 && (string)table.Rows[1][1] == "Pear", "Rows below the header were not loaded.");
        Check(SheetOrigin.Of(table.Rows[0]).Row == 4 && SheetOrigin.Of(table.Rows[1]).Row == 6, "Row origins are wrong.");
        Check(ExcelFile.FindColumn(table, "C") == table.Columns[4], "A real header 'C' must win over the made-up name.");
        Check(ExcelFile.FindColumn(table, "Column3") == table.Columns[2], "An old ColumnN name no longer resolves.");

        var off = ExcelFile.Load(path, null, 0, 3, false).Table;
        Check(ExcelFile.Header(off.Columns[2]) == "" && !ExcelFile.IsGeneratedHeader(off.Columns[2]), "Option off still named the blank header.");
        Check(ExcelFile.FindColumn(off, "Column3") == off.Columns[2], "ColumnN with the option off failed.");

        var none = ExcelFile.Load(path, null, 0, 0, false).Table;
        Check(none.Rows.Count == 4 && ExcelFile.Header(none.Columns[3]) == "D", "No header row must name every column by letter.");

        string saved = Path.Combine(folder, "headerless.xlsx");
        ExcelFile.Save(none, saved);
        var back = ExcelFile.Load(saved, null, 0, 0, true);
        Check(back.Table.Rows.Count == 4 && (string)back.Table.Rows[0][1] == "Title", "A table with no header row was saved with one.");
        string mixed = Path.Combine(folder, "mixed.xlsx");
        ExcelFile.Save(table, mixed);
        using (var book = new XLWorkbook(mixed))
        {
            var ws = book.Worksheet(1);
            Check(ws.Cell(1, 1).IsEmpty() && ws.Cell(1, 2).GetString() == "Name" && ws.Cell(1, 3).IsEmpty(),
                "Made-up names were written as headers.");
        }
    }

    static void Migration()
    {
        var ser = new XmlSerializer(typeof(LoadStepSettings));
        var old = (LoadStepSettings)ser.Deserialize(new StringReader(
            "<LoadStepSettings><Path>x.xlsx</Path><FirstRowIsData>true</FirstRowIsData></LoadStepSettings>"));
        Check(old.HeaderRow == 0 && old.NameBlankHeaders, "An old 'first row is data' setting did not become header row 0.");
        var plain = (LoadStepSettings)ser.Deserialize(new StringReader("<LoadStepSettings><Path>x.xlsx</Path></LoadStepSettings>"));
        Check(plain.HeaderRow == 1 && plain.NameBlankHeaders, "Defaults changed for old pipelines.");
        var writer = new StringWriter();
        ser.Serialize(writer, new LoadStepSettings { HeaderRow = 4 });
        Check(!writer.ToString().Contains("FirstRowIsData") && writer.ToString().Contains("<HeaderRow>4</HeaderRow>"),
            "The old setting is still written.");
    }

    static string MakeBook(string folder, string name)
    {
        string path = Path.Combine(folder, name);
        using (var book = new XLWorkbook())
        {
            var ws = book.AddWorksheet("Data");
            ws.Cell(1, 1).Value = "Inventory";
            ws.Range(1, 1, 1, 4).Merge();
            string[] headers = { "Id", "Name", "Price", "Total", "", "Memo" };
            for (var c = 0; c < headers.Length; c++)
                if (headers[c].Length > 0) ws.Cell(3, c + 1).Value = headers[c];
            object[][] rows =
            {
                new object[] { 1, "Apple", 1.5 },
                new object[] { 2, "Pear", 2.0 },
                null,
                new object[] { 3, " Fig ", 3.0 }
            };
            for (var r = 0; r < rows.Length; r++)
            {
                if (rows[r] == null) continue;
                int row = r + 4;
                ws.Cell(row, 1).Value = rows[r][0];
                ws.Cell(row, 2).Value = rows[r][1];
                ws.Cell(row, 3).Value = rows[r][2];
                ws.Cell(row, 4).FormulaA1 = "C" + row + "*2";
                ws.Cell(row, 5).Value = "x";
                ws.Cell(row, 6).Value = "keep";
            }
            ws.Cell(4, 2).Style.Font.Bold = true;
            ws.Cell(4, 2).Style.Fill.BackgroundColor = XLColor.Yellow;
            ws.Column(2).Width = 30;
            var other = book.AddWorksheet("Other");
            other.Cell(1, 1).Value = "untouched";
            book.NamedRanges.Add("Prices", ws.Range("C4:C7"));
            book.SaveAs(path);
        }
        return path;
    }

    static PipelineNode Load(PipelineDefinition def, string path, int headerRow)
    {
        var node = PipelineWork.AddNode(def, PipelineStepKind.Load, 0, 0);
        node.Settings = new LoadStepSettings { Path = path, HeaderRow = headerRow };
        return node;
    }

    static void Link(PipelineDefinition def, PipelineNode from, PipelineNode to, string port)
    {
        def.Links.Add(new PipelineLink { From = from.Id, To = to.Id, Port = port });
    }

    static PipelineDefinition Reload(PipelineDefinition def, string folder)
    {
        string xml = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".xml");
        PipelineWork.SaveFile(def, xml);
        return PipelineWork.LoadFile(xml);
    }

    static void UpdateInPlace(string folder)
    {
        string bookPath = MakeBook(folder, "book.xlsx");
        string prices = Path.Combine(folder, "prices.xlsx");
        using (var book = new XLWorkbook())
        {
            var ws = book.AddWorksheet("Sheet1");
            ws.Cell(1, 1).Value = "Id";
            ws.Cell(1, 2).Value = "NewPrice";
            ws.Cell(1, 3).Value = "Note";
            ws.Cell(2, 1).Value = 1; ws.Cell(2, 2).Value = 9.5; ws.Cell(2, 3).Value = "cheap";
            ws.Cell(3, 1).Value = 3; ws.Cell(3, 2).Value = 3.0; ws.Cell(3, 3).Value = "same";
            ws.Cell(4, 1).Value = 2; ws.Cell(4, 2).Value = 7;
            book.SaveAs(prices);
        }

        var def = new PipelineDefinition();
        var data = Load(def, bookPath, 3);
        var lookup = Load(def, prices, 1);
        var fill = PipelineWork.AddNode(def, PipelineStepKind.FillColumns, 0, 0);
        var settings = (FillColumnsSettings)fill.Settings;
        settings.MatchFormula = "$1_Id == $2_Id";
        settings.Rules.Add(new FillColumnsRule { Target = "Price", Value = "$2_NewPrice" });
        settings.Rules.Add(new FillColumnsRule { Target = "Note", Value = "$2_Note" });
        settings.Rules.Add(new FillColumnsRule { Target = "Total", Value = "99" });
        var save = PipelineWork.AddNode(def, PipelineStepKind.Save, 0, 0);
        save.Settings = new SaveStepSettings { Mode = SaveStepMode.UpdateSheet };
        Link(def, data, fill, PipelineWork.PortIn);
        Link(def, lookup, fill, "A");
        Link(def, fill, save, PipelineWork.PortIn);
        def = Reload(def, folder);
        save = PipelineWork.Find(def, save.Id);
        Check(PipelineWork.CheckSave((SaveStepSettings)save.Settings) == null, "An update must not ask for a path.");
        Check(RunnerWork.Inputs(def).TrueForAll(input => input.NodeId != save.Id), "Run mode asked where to save an update.");

        string before = Hash(bookPath);
        var cache = new Dictionary<string, DataTable>();
        var preview = PipelineWork.Run(def, cache, null, false);
        Check(preview.Error == null, "Preview failed: " + preview.Error);
        Check(Hash(bookPath) == before, "Preview changed the workbook.");
        var plan = cache[save.Id];
        Check(Status(plan, "C4") == SheetUpdate.StatusChange && Status(plan, "C5") == SheetUpdate.StatusChange,
            "Changed prices are not planned.");
        Check(Status(plan, "C7") == null, "An unchanged cell is planned.");
        Check(Status(plan, "D4") == SheetUpdate.StatusKeptFormula, "A formula cell was not kept.");
        Check(Status(plan, "G3") == SheetUpdate.StatusNewHeader && Status(plan, "G4") == SheetUpdate.StatusNewColumn &&
            Status(plan, "G5") == null, "The new column was not planned after the last column.");
        var lines = PipelineWork.UpdateLines(save, cache);
        Check(lines.Count > 0 && lines[0].StartsWith("5 cells in "), "Confirmation lines are wrong: " + string.Join(" | ", lines.ToArray()));
        Check(PipelineWork.ReplacementPaths(save, cache).GetEnumerator().MoveNext() == false, "An update counts as a replaced file.");

        Dictionary<string, byte[]> partsBefore = Parts(bookPath);
        // Excel keeps an open workbook locked: nothing may be written.
        using (new FileStream(bookPath, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var locked = PipelineWork.Run(def, new Dictionary<string, DataTable>(), null, true);
            Check(locked.Error != null && locked.Error.Contains("Close"), "A locked workbook did not stop the update: " + locked.Error);
        }
        Check(Hash(bookPath) == before, "A failed update changed the workbook.");

        var run = PipelineWork.Run(def, new Dictionary<string, DataTable>(), null, true);
        Check(run.Error == null && run.Written.Count == 1 && run.Written[0].StartsWith("Updated 5 cells"), "Update failed: " + run.Error +
            " " + string.Join(" | ", run.Written.ToArray()));
        Check(Directory.GetFiles(folder, ".*").Length == 0, "A temporary file was left behind.");

        using (var book = new XLWorkbook(bookPath))
        {
            var ws = book.Worksheet("Data");
            Check(ws.Cell(4, 3).GetDouble() == 9.5 && ws.Cell(5, 3).GetDouble() == 7 && ws.Cell(7, 3).GetDouble() == 3,
                "Prices were not written in place.");
            Check(ws.Cell(4, 4).HasFormula && ws.Cell(4, 4).FormulaA1 == "C4*2", "A formula was overwritten.");
            Check(ws.Cell(3, 7).GetString() == "Note" && ws.Cell(4, 7).GetString() == "cheap" && ws.Cell(7, 7).GetString() == "same" &&
                ws.Cell(5, 7).IsEmpty(), "The new column is wrong.");
            Check(ws.Cell(3, 5).IsEmpty() && ws.Cell(4, 5).GetString() == "x" && ws.Cell(7, 2).GetString() == " Fig ",
                "Cells that were not changed did change.");
            Check(ws.Cell(4, 2).Style.Font.Bold && ws.Cell(4, 2).Style.Fill.BackgroundColor.Color.ToArgb() == XLColor.Yellow.Color.ToArgb(),
                "A cell lost its style.");
            Check(Math.Abs(ws.Column(2).Width - 30) < 0.01 && ws.Range(1, 1, 1, 4).IsMerged(), "Sheet layout changed.");
            Check(ws.Row(6).IsEmpty() && ws.Cell(1, 1).GetString() == "Inventory", "Rows around the data changed.");
            Check(book.Worksheet("Other").Cell(1, 1).GetString() == "untouched" && book.NamedRange("Prices") != null,
                "The rest of the workbook changed.");
        }
        var partsAfter = Parts(bookPath);
        foreach (var part in partsBefore)
        {
            if (part.Key == "xl/worksheets/sheet1.xml" || part.Key == "xl/workbook.xml")
                continue;
            byte[] after;
            Check(partsAfter.TryGetValue(part.Key, out after), "Part " + part.Key + " was removed.");
            if (part.Key.EndsWith(".rels") || part.Key == "[Content_Types].xml")
                continue;
            Check(Same(part.Value, after), "Part " + part.Key + " changed.");
        }

        // A second run finds nothing left to change.
        cache = new Dictionary<string, DataTable>();
        var again = PipelineWork.Run(def, cache, null, false);
        Check(again.Error == null && PipelineWork.UpdateLines(save, cache)[0] == "No cell changes.",
            "The update is not idempotent: " + again.Error + " " + string.Join(" | ", PipelineWork.UpdateLines(save, cache).ToArray()));

        // A new file and an update may not share a workbook.
        var replace = PipelineWork.AddNode(def, PipelineStepKind.Save, 0, 0);
        replace.Settings = new SaveStepSettings { Path = bookPath };
        Link(def, fill, replace, PipelineWork.PortIn);
        var clash = PipelineWork.Run(def, new Dictionary<string, DataTable>(), null, false);
        Check(clash.Error != null && clash.Error.Contains("replaces the workbook"), "A replace of an updated workbook was allowed: " + clash.Error);
    }

    static void ReorderedRows(string folder)
    {
        string bookPath = MakeBook(folder, "reorder.xlsx");
        var def = new PipelineDefinition();
        var data = Load(def, bookPath, 3);
        var sort = PipelineWork.AddNode(def, PipelineStepKind.FilterSort, 0, 0);
        var filter = new FilterSortSettings();
        filter.Sorts.Add(new SortKey { Column = "Id", Descending = true });
        sort.Settings = filter;
        var clean = PipelineWork.AddNode(def, PipelineStepKind.CleanText, 0, 0);
        clean.Settings = new CleanTextSettings { Columns = { "Name" } };
        var save = PipelineWork.AddNode(def, PipelineStepKind.Save, 0, 0);
        save.Settings = new SaveStepSettings { Mode = SaveStepMode.UpdateSheet };
        Link(def, data, sort, PipelineWork.PortIn);
        Link(def, sort, clean, PipelineWork.PortIn);
        Link(def, clean, save, PipelineWork.PortIn);
        def = Reload(def, folder);
        var run = PipelineWork.Run(def, new Dictionary<string, DataTable>(), null, true);
        Check(run.Error == null && run.Written.Count == 1 && run.Written[0].StartsWith("Updated 1 cell in"),
            "Sorted, cleaned rows did not update their own cells: " + run.Error + " " + string.Join(" | ", run.Written.ToArray()));
        using (var book = new XLWorkbook(bookPath))
        {
            var ws = book.Worksheet("Data");
            Check(ws.Cell(7, 2).GetString() == "Fig" && ws.Cell(4, 2).GetString() == "Apple" && ws.Cell(4, 1).GetDouble() == 1,
                "Sorted rows went to the wrong sheet rows.");
        }
    }

    static string Status(DataTable plan, string cell)
    {
        foreach (DataRow row in plan.Rows)
            if ((string)row["Cell"] == cell)
                return (string)row["Status"];
        return null;
    }

    static string Hash(string path)
    {
        using (var sha = SHA256.Create())
        using (var stream = File.OpenRead(path))
            return Convert.ToBase64String(sha.ComputeHash(stream));
    }

    static Dictionary<string, byte[]> Parts(string path)
    {
        var parts = new Dictionary<string, byte[]>();
        using (var zip = ZipFile.OpenRead(path))
            foreach (var entry in zip.Entries)
                using (var stream = entry.Open())
                using (var copy = new MemoryStream())
                {
                    stream.CopyTo(copy);
                    parts[entry.FullName] = copy.ToArray();
                }
        return parts;
    }

    static bool Same(byte[] a, byte[] b)
    {
        if (a.Length != b.Length) return false;
        for (var i = 0; i < a.Length; i++)
            if (a[i] != b[i]) return false;
        return true;
    }
}
