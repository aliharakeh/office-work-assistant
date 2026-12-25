using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.Append;
using OfficeWorkAssistant.Features.FileOps;
using OfficeWorkAssistant.Features.FillColumns;
using OfficeWorkAssistant.Features.Highlight;
using OfficeWorkAssistant.Features.LoadFolder;
using OfficeWorkAssistant.Features.MergeDuplicates;
using OfficeWorkAssistant.Features.Pdf;
using OfficeWorkAssistant.Features.SaveText;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public sealed class PipelineItem
    {
        public DataTable Table { get; private set; }
        public string Name { get; private set; }
        public string TargetPath { get; private set; }

        internal PipelineItem(DataTable table, string name, string targetPath = null)
        {
            Table = table;
            Name = name;
            TargetPath = targetPath;
        }
    }

    public static partial class PipelineWork
    {
        public const string PortOut = "Out";

        static bool MapsOutputs(PipelineStepKind kind)
        {
            // Load folder's results depend on the files found, so they always travel together.
            return Ports(kind).Length != 0 && !CombinesInputs(kind) && kind != PipelineStepKind.Compare &&
                kind != PipelineStepKind.LoadFolder;
        }

        public static string[] OutputPorts(PipelineNode node, IDictionary<string, string[]> layout)
        {
            return MapsOutputs(node.Kind) || node.Kind == PipelineStepKind.LoadFolder ? layout[node.Id] : new[] { PortOut };
        }

        // Each key follows the incoming link that produced the result. Old links may carry
        // several results, so their keys also include the upstream result's identity.
        public static Dictionary<string, string[]> ResultLayout(PipelineDefinition def)
        {
            return ResultLayout(def, Order(def));
        }

        static Dictionary<string, string[]> ResultLayout(PipelineDefinition def, List<PipelineNode> order,
            bool removeDisconnected = false)
        {
            var layout = new Dictionary<string, string[]>();
            foreach (var node in order)
            {
                if (removeDisconnected)
                {
                    var links = def.Links.FindAll(link => link.To == node.Id);
                    foreach (var link in links)
                    {
                        if (string.IsNullOrEmpty(link.FromPort))
                            continue;
                        var source = Find(def, link.From);
                        var keys = OutputPorts(source, layout);
                        if (link.FromPort == PortOut && MapsOutputs(source.Kind))
                            link.FromPort = keys[0];
                        else if (Array.IndexOf(keys, link.FromPort) < 0)
                            def.Links.Remove(link);
                    }
                    CompactPorts(def, node.Id);
                }

                if (node.Kind == PipelineStepKind.LoadFolder)
                {
                    layout.Add(node.Id, FolderOutputs(def, node));
                    continue;
                }
                var ports = Ports(node.Kind);
                if (ports.Length == 0 || CombinesInputs(node.Kind) || UsesStoredValues(node))
                {
                    layout.Add(node.Id, new[] { PortOut });
                    continue;
                }

                var first = InputKeys(def, node, ports[0], layout);
                var second = ports.Length == 2 ? InputKeys(def, node, ports[1], layout) : new List<string>();
                var fill = node.Settings as FillColumnsSettings;
                if (fill != null && fill.OutputInput > 0 && !fill.FillEach)
                {
                    layout.Add(node.Id, new[] { second.Count == 0 ? PortOut : second[0] });
                    continue;
                }
                // Highlight with lookup sheets styles one of them: one result, keyed by the first link so it
                // stays put when another sheet is picked.
                if (JointHighlight(node))
                {
                    layout.Add(node.Id, new[] { first.Count == 0 ? PortOut : first[0] });
                    continue;
                }
                var keysForOutputs = JointFill(node) || PreferSecond(node.Kind, first.Count, second.Count) ? second : first;
                layout.Add(node.Id, keysForOutputs.Count == 0 ? new[] { PortOut } : keysForOutputs.ToArray());
            }
            return layout;
        }

        public static void RemoveDisconnectedOutputs(PipelineDefinition def)
        {
            ResultLayout(def, Order(def), true);
        }

        static List<string> InputKeys(PipelineDefinition def, PipelineNode node, string role,
            IDictionary<string, string[]> layout)
        {
            var keys = new List<string>();
            foreach (var link in BatchLinks(def, node, role))
            {
                var source = Find(def, link.From);
                var upstream = layout[link.From];
                int index = OutputIndex(source, link, upstream);
                // Load folder's All output is one batch, however many files it holds.
                if (index >= 0 || (index == -1 && source.Kind == PipelineStepKind.LoadFolder))
                    keys.Add(link.Id);
                else if (index == -1)
                    foreach (var key in upstream)
                        keys.Add(key == PortOut ? link.Id : link.Id + "/" + key);
            }
            return keys;
        }

        // -1 carries the entire result, and -2 refers to a missing socket.
        static int OutputIndex(PipelineNode source, PipelineLink link, string[] keys)
        {
            if (source.Kind == PipelineStepKind.LoadFolder)
            {
                if (string.IsNullOrEmpty(link.FromPort) || link.FromPort == PortOut)
                    return -1;
                int at = Array.IndexOf(keys, link.FromPort);
                return at < 0 ? -2 : at;
            }
            if (string.IsNullOrEmpty(link.FromPort) || (link.FromPort == PortOut && !MapsOutputs(source.Kind)))
                return -1;
            if (!MapsOutputs(source.Kind))
                return -2;
            if (link.FromPort == PortOut)
                return 0;
            int index = Array.IndexOf(keys, link.FromPort);
            return index < 0 ? -2 : index;
        }

        public static DataTable LinkedResult(PipelineDefinition def, PipelineLink link, DataTable table,
            IDictionary<string, string[]> layout)
        {
            var selected = LinkedItems(def, link, table, layout);
            return selected.Count == ResultItems(table).Count ? table : Pack(new List<PipelineItem>(selected));
        }

        static IList<PipelineItem> LinkedItems(PipelineDefinition def, PipelineLink link, DataTable table,
            IDictionary<string, string[]> layout)
        {
            var source = Find(def, link.From);
            var keys = layout[link.From];
            int index = OutputIndex(source, link, keys);
            var items = ResultItems(table);
            if (source.Kind == PipelineStepKind.LoadFolder && index >= 0)
                return new[] { FolderItem(source, link.FromPort, items) };
            if (index < -1 || index >= items.Count)
                throw new InvalidOperationException("Reconnect the output from '" + source.Title + "'. It no longer has that result.");
            // One output standing for a batch whose size is only known when it runs (Load folder): all of it.
            return index == -1 || items.Count == 1 || keys.Length == 1 ? items : new[] { items[index] };
        }

        static bool UsesStoredValues(PipelineNode node)
        {
            var list = node.Settings as ValueListSettings;
            return list != null && list.Source == ValueListSource.Stored;
        }

        static bool PreferSecond(PipelineStepKind kind, int firstCount, int secondCount)
        {
            return secondCount > 0 && (firstCount < secondCount ||
                (firstCount == secondCount && kind == PipelineStepKind.FillColumns));
        }

        internal static bool JointFill(PipelineNode node)
        {
            var settings = node.Settings as FillColumnsSettings;
            return settings != null && settings.JointLookups;
        }

        // Older Fill steps matched with keys (a lookup formula and an input formula, compared as trimmed text
        // ignoring case). Where it gives exactly the same result, turn them into the match formula newer steps use,
        // so one matching model (and its lookup index) serves every step:
        //  - one sheet to fill, carrying one table (several were filled one by one);
        //  - with keys, one lookup table and every key on it (each lookup matched on its own before, so a miss on
        //    one still filled from the others; a match formula needs all of them).
        // Anything else keeps its keys and runs as before.
        internal static bool ConvertFillKeys(PipelineDefinition def, PipelineNode node)
        {
            var fill = node.Settings as FillColumnsSettings;
            if (node.Kind != PipelineStepKind.FillColumns || fill == null || fill.OutputInput != 0)
                return false;
            // A Load folder with one result per file carries a batch that the links do not show. A match formula
            // would fill only its first file.
            foreach (var id in Upstream(def, node.Id))
            {
                var folder = Find(def, id).Settings as LoadFolderSettings;
                if (folder != null && folder.Output == LoadFolderOutput.PerFile)
                    return false;
            }
            var keys = fill.Keys ?? new List<FillColumnsKey>();
            var layout = ResultLayout(def);
            var targets = BatchLinks(def, node, PortIn);
            var lookups = BatchLinks(def, node, PortA);
            if (targets.Count != 1 || ResultCount(def, targets[0], layout) != 1)
                return false;
            int lookupTables = 0;
            foreach (var link in lookups)
                lookupTables += ResultCount(def, link, layout);
            if (!fill.JointLookups && lookupTables > 1)
                return false;
            string formula = null;
            if (keys.Count > 0)
            {
                if (lookupTables != 1)
                    return false;
                var parts = new List<string>();
                foreach (var key in keys)
                {
                    if (key == null || key.Source != 0 || string.IsNullOrWhiteSpace(key.FormulaA) || string.IsNullOrWhiteSpace(key.FormulaB))
                        return false;
                    string a = "TRIM(" + LookupSide(key.FormulaA.Trim()) + ")";
                    string b = "TRIM(" + key.FormulaB.Trim() + ")";
                    parts.Add("(" + a + " != \"\" && \"#\" & " + a + " == \"#\" & " + b + ")");
                }
                formula = string.Join(fill.MatchAll ? " && " : " || ", parts.ToArray());
                if (ExpressionEngine.Validate(formula) != null)
                    return false;
            }
            fill.OutputInput = 1;
            fill.JointLookups = true;
            fill.MatchFormula = formula;
            fill.Keys = new List<FillColumnsKey>();
            fill.MatchAll = true;
            // Keys ran the rules on rows with no match too.
            fill.FillUnmatched = formula != null;
            return true;
        }

        static int ResultCount(PipelineDefinition def, PipelineLink link, IDictionary<string, string[]> layout)
        {
            var source = Find(def, link.From);
            int index = OutputIndex(source, link, layout[link.From]);
            return index >= 0 ? 1 : index == -1 ? layout[link.From].Length : 0;
        }

        // A key's lookup formula read only the lookup row: $A_Code and $Code both meant its Code column.
        // In a match formula that sheet is input 2.
        static string LookupSide(string formula)
        {
            var text = new System.Text.StringBuilder();
            for (var i = 0; i < formula.Length; i++)
            {
                char c = formula[i];
                if (c == '"' || c == '\'')
                {
                    int end = formula.IndexOf(c, i + 1);
                    end = end < 0 ? formula.Length - 1 : end;
                    text.Append(formula, i, end - i + 1);
                    i = end;
                    continue;
                }
                if (c != '$')
                {
                    text.Append(c);
                    continue;
                }
                int start = i + 1;
                int pos = ExpressionEngine.NameEnd(formula, start);
                string name = formula.Substring(start, pos - start);
                string column;
                object builtIn;
                if (name.Length == 0 || RowMatcher.Numbered(name, out column) > 0 || ExpressionEngine.TryGetVariable(name, out builtIn))
                    text.Append('$').Append(name);
                else if (name.Length > 2 && name[1] == '_' && char.ToUpperInvariant(name[0]) == 'A')
                    text.Append("$2_").Append(name.Substring(2));
                else
                    text.Append("$2_").Append(name);
                i = pos - 1;
            }
            return text.ToString();
        }

        // 0 (older steps) styles every connected sheet on its own; 1, 2, ... styles that sheet, reading the others.
        internal static bool JointHighlight(PipelineNode node)
        {
            var settings = node.Settings as HighlightSettings;
            return node.Kind == PipelineStepKind.Highlight && settings != null && settings.OutputInput > 0;
        }

        // Keep the existing table cache API. A batch gets a dedicated representative table;
        // the real members keep their own data, styles and PDF document metadata.
        static readonly ConditionalWeakTable<DataTable, IList<PipelineItem>> Items =
            new ConditionalWeakTable<DataTable, IList<PipelineItem>>();

        public static IList<PipelineItem> ResultItems(DataTable table)
        {
            IList<PipelineItem> items;
            return Items.TryGetValue(table, out items) ? items :
                Array.AsReadOnly(new[] { new PipelineItem(table, table.TableName) });
        }

        static DataTable Pack(List<PipelineItem> items)
        {
            var table = items[0].Table;
            IList<PipelineItem> existing;
            if (items.Count > 1 || Items.TryGetValue(table, out existing))
                table = table.Copy();
            Items.Add(table, items.AsReadOnly());
            return table;
        }

        internal static string VariablePort(PipelineStepKind kind, string role, int index)
        {
            if (CombinesInputs(kind))
                return AppendPort(index);
            return index == 1 ? role : role + index.ToString(CultureInfo.InvariantCulture);
        }

        static int InputNumber(PipelineStepKind kind, string port, string role)
        {
            if (CombinesInputs(kind))
                return AppendPortNumber(port);
            if (port == role)
                return 1;
            int number = NumberedPort(port, role);
            return number > 1 ? number : 0;
        }

        static List<PipelineLink> BatchLinks(PipelineDefinition def, PipelineNode node, string role)
        {
            var links = def.Links.FindAll(link => link.To == node.Id && InputNumber(node.Kind, link.Port, role) > 0);
            links.Sort((a, b) => InputNumber(node.Kind, a.Port, role).CompareTo(InputNumber(node.Kind, b.Port, role)));
            return links;
        }

        static void AddInputs(PipelineDefinition def, PipelineLink link, IDictionary<string, DataTable> cache,
            IDictionary<string, string[]> layout, List<PipelineItem> inputs, bool combine)
        {
            DataTable table;
            if (!cache.TryGetValue(link.From, out table))
                throw new InvalidOperationException("The step before this one has no result yet.");
            var items = LinkedItems(def, link, table, layout);
            if (combine && items.Count == 1 && (string.IsNullOrEmpty(link.FromPort) || link.FromPort == PortOut))
                inputs.Add(new PipelineItem(items[0].Table, Find(def, link.From).Title));
            else
                inputs.AddRange(items);
        }

        static List<PipelineItem> ReadPort(PipelineDefinition def, PipelineNode node, string port,
            IDictionary<string, DataTable> cache, IDictionary<string, string[]> layout)
        {
            var items = new List<PipelineItem>();
            foreach (var link in BatchLinks(def, node, port))
                AddInputs(def, link, cache, layout, items, CombinesInputs(node.Kind));
            if (items.Count == 0 && !IsOptionalInput(node.Kind, port))
                throw new InvalidOperationException("Connect " + PortLabel(node.Kind, port) + " first.");
            return items;
        }

        static DataTable RunStep(PipelineDefinition def, PipelineNode node, IDictionary<string, DataTable> cache,
            IDictionary<string, string[]> layout, bool applyActions = false)
        {
            if (node.Settings == null)
                throw new InvalidOperationException("Set up this step first: double-click it.");

            var first = new List<PipelineItem>();
            var second = new List<PipelineItem>();
            var ports = Ports(node.Kind);
            var list = node.Settings as ValueListSettings;
            if (ports.Length == 1 && !UsesStoredValues(node))
            {
                first = ReadPort(def, node, ports[0], cache, layout);
                if (list != null && first.Count == 0)
                    throw new InvalidOperationException("Connect a table to build the list from.");
            }
            else if (ports.Length == 2)
            {
                first = ReadPort(def, node, ports[0], cache, layout);
                second = ReadPort(def, node, ports[1], cache, layout);
                var selectedFill = node.Settings as FillColumnsSettings;
                if (selectedFill != null && selectedFill.FillEach && selectedFill.OutputInput == 1)
                {
                    var lookups = first.ConvertAll(item => item.Table);
                    var each = new List<PipelineItem>();
                    foreach (var target in second)
                    {
                        try
                        {
                            each.Add(OutputItem(node, FillColumnsWork.Fill(lookups, target.Table, null, selectedFill.Rules, 0, true, 1,
                                selectedFill.MatchFormula, selectedFill.LastMatch, false, selectedFill.FillUnmatched).Table, target.Name));
                        }
                        catch (Exception ex)
                        {
                            if (second.Count == 1)
                                throw;
                            throw new InvalidOperationException(target.Name + ": " + ex.Message, ex);
                        }
                    }
                    return Finish(node, first, second, each);
                }
                if (selectedFill != null && selectedFill.OutputInput > 0)
                {
                    var inputs = new List<PipelineItem>(second);
                    inputs.AddRange(first);
                    int selected = selectedFill.OutputInput - 1;
                    if (selected >= inputs.Count)
                        throw new InvalidOperationException("Select a connected sheet to fill.");
                    var target = inputs[selected];
                    inputs.RemoveAt(selected);
                    var result = FillColumnsWork.Fill(inputs.ConvertAll(item => item.Table), target.Table, null,
                        selectedFill.Rules, 0, true, selectedFill.OutputInput, selectedFill.MatchFormula, selectedFill.LastMatch, false, selectedFill.FillUnmatched);
                    return Finish(node, first, second, new List<PipelineItem> { OutputItem(node, result.Table, target.Name) });
                }
                if (JointFill(node))
                {
                    var settings = (FillColumnsSettings)node.Settings;
                    var sources = first.ConvertAll(item => item.Table);
                    var filled = new List<PipelineItem>();
                    foreach (var target in second)
                    {
                        var result = FillColumnsWork.Fill(sources, target.Table, settings.Keys, settings.Rules, 0, settings.MatchAll);
                        filled.Add(OutputItem(node, result.Table, target.Name));
                    }
                    return Finish(node, first, second, filled);
                }
                if (first.Count > 1 && second.Count > 1 && first.Count != second.Count)
                    throw new InvalidOperationException("Connect batches of the same size to A and B, or use a single result on one side.");
            }

            if (JointHighlight(node))
            {
                var settings = (HighlightSettings)node.Settings;
                if (settings.OutputInput == 1 && (settings.StyleEach || settings.SelfLookup) && first.Count > 0)
                {
                    int count1 = 1;
                    if (settings.StyleEach)
                    {
                        var link = BatchLinks(def, node, PortIn)[0];
                        count1 = LinkedItems(def, link, cache[link.From], layout).Count;
                    }
                    var lookups = first.GetRange(count1, first.Count - count1).ConvertAll(item => item.Table);
                    var each = new List<PipelineItem>();
                    foreach (var item in first.GetRange(0, count1))
                    {
                        var sheets = new List<DataTable> { item.Table };
                        sheets.AddRange(lookups);
                        if (settings.SelfLookup)
                            sheets.Add(item.Table);
                        try
                        {
                            each.Add(OutputItem(node, HighlightWork.Run(sheets, 1, HighlightToLetters(settings, item.Table, true)), item.Name));
                        }
                        catch (Exception ex)
                        {
                            if (count1 == 1)
                                throw;
                            throw new InvalidOperationException(item.Name + ": " + ex.Message, ex);
                        }
                    }
                    return Finish(node, first, second, each);
                }
                if (settings.OutputInput > first.Count)
                    throw new InvalidOperationException("Select a connected sheet to style.");
                var tables = first.ConvertAll(item => item.Table);
                var target = first[settings.OutputInput - 1];
                var table = HighlightWork.Run(tables, settings.OutputInput, HighlightToLetters(settings, target.Table, true));
                return Finish(node, first, second, new List<PipelineItem> { OutputItem(node, table, target.Name) });
            }

            if (node.Kind == PipelineStepKind.LoadFolder)
                return Finish(node, first, second, LoadFolderItems(node, first));

            if (CombinesInputs(node.Kind))
            {
                var tables = first.ConvertAll(item => item.Table);
                // One table is fine: a folder or file list may hold a single file today.
                if (node.Kind == PipelineStepKind.Append && tables.Count == 0)
                    throw new InvalidOperationException("Connect the tables to append. One connection can carry several tables.");
                var table = node.Kind == PipelineStepKind.Append
                    ? AppendWork.Run(tables, first.ConvertAll(item => item.Name), (AppendSettings)node.Settings)
                    : PdfWork.Merge(tables, (MergePdfSettings)node.Settings);
                return Finish(node, first, second, new List<PipelineItem> { OutputItem(node, table, node.Title) });
            }

            int count = Math.Max(1, Math.Max(first.Count, second.Count));
            var results = new List<PipelineItem>();
            var savedPaths = IsSaveKind(node.Kind) ? new HashSet<string>(StringComparer.OrdinalIgnoreCase) : null;
            var pdfPaths = node.Kind == PipelineStepKind.SavePdf ? new HashSet<string>(StringComparer.OrdinalIgnoreCase) : null;
            var action = node.Settings as FileActionSettings;
            var actionSources = action == null ? null : new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var actionTargets = action == null ? null : new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string basePath = node.Kind == PipelineStepKind.SavePdf
                ? PdfWork.OutputPath((SavePdfSettings)node.Settings)
                : savedPaths == null || IsUpdate(node) ? null : SaveTargetPath(node);

            for (int i = 0; i < count; i++)
            {
                var a = ItemAt(first, i);
                var b = ItemAt(second, i);
                var source = PreferSecond(node.Kind, first.Count, second.Count)
                    ? b : a;
                string name = source == null ? SourceName(node) : source.Name;
                try
                {
                    string path = count > 1 && basePath != null ? BatchPath(basePath, name, savedPaths) : basePath;
                    DataTable table;
                    if (action != null)
                        table = FileOpsWork.PlanActions(a.Table, action, actionSources, actionTargets);
                    else if (node.Kind == PipelineStepKind.MergeFolders && applyActions)
                        table = MergeDuplicatesWork.Apply((MergeFoldersSettings)node.Settings);
                    else if (node.Kind == PipelineStepKind.SaveText)
                    {
                        var settings = SaveTextToLetters((SaveTextSettings)node.Settings, a.Table, true);
                        settings.Path = path;
                        table = SaveTextWork.Run(a.Table, settings);
                    }
                    else if (node.Kind == PipelineStepKind.SavePdf)
                    {
                        while (true)
                        {
                            table = PdfWork.PlanSave(a.Table, new SavePdfSettings { Path = path });
                            var targets = new List<string>(PdfWork.Targets(table, false));
                            if (!pdfPaths.Overlaps(targets))
                            {
                                pdfPaths.UnionWith(targets);
                                break;
                            }
                            path = BatchPath(basePath, name, savedPaths);
                        }
                    }
                    else
                        table = RunSingle(node, a == null ? null : a.Table, b == null ? null : b.Table);
                    results.Add(OutputItem(node, table, name, path));
                }
                catch (Exception ex)
                {
                    if (count == 1)
                        throw;
                    throw new InvalidOperationException("Input " + (i + 1).ToString(CultureInfo.InvariantCulture) +
                        " (" + name + "): " + ex.Message, ex);
                }
            }
            if (action != null && applyActions)
                foreach (var item in results)
                    FileOpsWork.ApplyPlan(item.Table, action);
            return Finish(node, first, second, results);
        }

        // Columns a step rebuilt keep the sheet columns they stand for, so Save can update them in place.
        // Load sets them itself, and Save passes its input on or plans from it.
        static DataTable Finish(PipelineNode node, List<PipelineItem> first, List<PipelineItem> second, List<PipelineItem> results)
        {
            if (node.Kind != PipelineStepKind.Load && node.Kind != PipelineStepKind.LoadFolder && node.Kind != PipelineStepKind.Save)
            {
                var inputs = first.ConvertAll(item => item.Table);
                inputs.AddRange(second.ConvertAll(item => item.Table));
                foreach (var item in results)
                {
                    // Never change a table another step owns.
                    if (!inputs.Contains(item.Table))
                        SheetOrigin.InheritColumns(inputs, item.Table);
                }
            }
            return Pack(results);
        }

        // Every sheet the step reads, stacked into one table or one result each.
        static List<PipelineItem> LoadFolderItems(PipelineNode node, List<PipelineItem> inputs)
        {
            var settings = (LoadFolderSettings)node.Settings;
            var paths = new List<string>();
            if (inputs.Count == 0)
                paths = LoadFolderWork.Paths(null, settings);
            else
            {
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var input in inputs)
                {
                    foreach (var path in LoadFolderWork.Paths(input.Table, LoadFolderToLetters(settings, input.Table, true)))
                    {
                        if (seen.Add(path))
                            paths.Add(path);
                    }
                }
            }
            if (paths.Count == 0)
                throw new InvalidOperationException(inputs.Count == 0
                    ? "No files in " + settings.Folder + " match " + settings.Pattern + "."
                    : "The input lists no files to read.");
            var sheets = LoadFolderWork.Read(LoadFolderWork.Load(paths, settings, 0));
            if (sheets.Count == 0)
                throw new InvalidOperationException("None of the " + paths.Count.ToString(CultureInfo.InvariantCulture) + " files could be read.");

            var results = new List<PipelineItem>();
            if (settings.Output == LoadFolderOutput.PerFile)
            {
                LoadFolderWork.NameUniquely(sheets);
                foreach (var sheet in sheets)
                    results.Add(OutputItem(node, sheet.Table, sheet.Name));
                return results;
            }
            var table = AppendWork.Run(sheets.ConvertAll(sheet => sheet.Table), sheets.ConvertAll(sheet => sheet.Name),
                new AppendSettings { Match = AppendMatch.ByHeader, CommonOnly = settings.CommonOnly, SourceHeader = settings.SourceHeader ?? "" });
            table.TableName = node.Title;
            results.Add(OutputItem(node, table, node.Title));
            return results;
        }

        public const string FilePortPrefix = "File:";

        // "All" (PortOut), then one output per file the last run found, then any file output a link still
        // uses although that file is gone, so the link stays and the run says what is wrong.
        static string[] FolderOutputs(PipelineDefinition def, PipelineNode node)
        {
            var keys = new List<string> { PortOut };
            var settings = node.Settings as LoadFolderSettings;
            if (settings != null && settings.Output == LoadFolderOutput.PerFile && settings.Files != null)
            {
                foreach (var name in settings.Files)
                {
                    if (keys.Count > LoadFolderWork.MaxFileOutputs)
                        break;
                    if (!keys.Contains(FilePortPrefix + name))
                        keys.Add(FilePortPrefix + name);
                }
            }
            foreach (var link in def.Links)
            {
                if (link.From == node.Id && link.FromPort != null && link.FromPort.StartsWith(FilePortPrefix, StringComparison.Ordinal) &&
                    !keys.Contains(link.FromPort))
                    keys.Add(link.FromPort);
            }
            return keys.ToArray();
        }

        // The output's label on the canvas: "All" or the file's name.
        public static string FolderOutputLabel(string port)
        {
            return port != null && port.StartsWith(FilePortPrefix, StringComparison.Ordinal) ? port.Substring(FilePortPrefix.Length) : "All";
        }

        static PipelineItem FolderItem(PipelineNode source, string port, IList<PipelineItem> items)
        {
            var settings = source.Settings as LoadFolderSettings;
            string name = FolderOutputLabel(port);
            if (settings != null && settings.Output != LoadFolderOutput.PerFile)
                throw new InvalidOperationException("'" + source.Title + "' stacks its files into one table, so it has no output for " + name +
                    ". Choose One result per file, or link from All.");
            foreach (var item in items)
            {
                if (string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase))
                    return item;
            }
            throw new InvalidOperationException("'" + name + "' is not among the files '" + source.Title +
                "' read. Link from another file's output or from All, or delete the link.");
        }

        // After a run, each Load folder step that keeps one result per file lists those results as its outputs.
        // True when an output list changed (the canvas redraws the step).
        public static bool SyncFolderOutputs(PipelineDefinition def, IDictionary<string, DataTable> cache)
        {
            bool changed = false;
            foreach (var node in def.Nodes)
            {
                var settings = node.Settings as LoadFolderSettings;
                DataTable table;
                if (node.Kind != PipelineStepKind.LoadFolder || settings == null || settings.Output != LoadFolderOutput.PerFile ||
                    !cache.TryGetValue(node.Id, out table))
                    continue;
                var names = new List<string>();
                foreach (var item in ResultItems(table))
                    names.Add(item.Name);
                if (Same(settings.Files, names))
                    continue;
                settings.Files = names;
                changed = true;
            }
            return changed;
        }

        static bool Same(List<string> a, List<string> b)
        {
            if (a == null || a.Count != b.Count)
                return false;
            for (int i = 0; i < a.Count; i++)
            {
                if (a[i] != b[i])
                    return false;
            }
            return true;
        }

        static PipelineItem ItemAt(List<PipelineItem> items, int index)
        {
            return items.Count == 0 ? null : items[items.Count == 1 ? 0 : index];
        }

        static string SourceName(PipelineNode node)
        {
            var excel = node.Settings as LoadStepSettings;
            var pdf = node.Settings as LoadPdfSettings;
            string path = excel != null ? excel.Path : pdf == null ? null : pdf.Path;
            return string.IsNullOrWhiteSpace(path) ? node.Title : Path.GetFileNameWithoutExtension(path);
        }

        static string BatchPath(string path, string name, HashSet<string> used)
        {
            name = name ?? "";
            foreach (char invalid in Path.GetInvalidFileNameChars())
                name = name.Replace(invalid, '_');
            name = name.Trim().TrimEnd('.');
            if (name.Length == 0)
                name = "input";
            string stem = Path.Combine(Path.GetDirectoryName(path), Path.GetFileNameWithoutExtension(path) + "-" + name);
            string extension = Path.GetExtension(path);
            string candidate = stem + extension;
            for (int i = 2; !used.Add(candidate); i++)
                candidate = stem + "-" + i.ToString(CultureInfo.InvariantCulture) + extension;
            return candidate;
        }

        static PipelineItem OutputItem(PipelineNode node, DataTable table, string name, string path = null)
        {
            // Save file passes the original table through so it retains its sheet style.
            if (!IsStyleKind(node.Kind) && node.Kind != PipelineStepKind.Save)
            {
                ExcelFile.ClearStyle(table);
                ExcelFile.ClearCharts(table);
            }
            if (node.Kind != PipelineStepKind.Save && node.Kind != PipelineStepKind.LoadPdf &&
                node.Kind != PipelineStepKind.ArrangePdf && node.Kind != PipelineStepKind.MergePdf && node.Kind != PipelineStepKind.SplitPdf)
                PdfWork.ClearDocuments(table);
            return new PipelineItem(table, name, path);
        }
    }
}
