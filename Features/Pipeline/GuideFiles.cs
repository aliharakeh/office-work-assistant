using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.Append;
using OfficeWorkAssistant.Features.ArrangeColumns;
using OfficeWorkAssistant.Features.ExcelProcessing;
using OfficeWorkAssistant.Features.FileOps;
using OfficeWorkAssistant.Features.FillColumns;
using OfficeWorkAssistant.Features.FilterSort;
using OfficeWorkAssistant.Features.LoadFolder;
using OfficeWorkAssistant.Features.Templates;

namespace OfficeWorkAssistant.Features.Pipeline
{
    public enum GuideSourceKind
    {
        OneFile,
        Files,
        Folder
    }

    // What Guided mode starts from.
    public sealed class GuideSource
    {
        public GuideSourceKind Kind { get; set; }
        // OneFile.
        public LoadStepSettings File { get; set; }
        // Files, in the order they are read.
        public List<string> Paths { get; set; }
        // Files and Folder: how every file is read, and whether they are stacked or handled one by one.
        public LoadFolderSettings Many { get; set; }

        public GuideSource()
        {
            File = new LoadStepSettings();
            Paths = new List<string>();
            Many = new LoadFolderSettings();
        }

        public static GuideSource One(LoadStepSettings file)
        {
            return new GuideSource { File = file };
        }

        // Every file goes through the steps on its own and gives its own result.
        public bool PerFile
        {
            get { return Kind != GuideSourceKind.OneFile && Many.Output == LoadFolderOutput.PerFile; }
        }

        // What is still missing, or null.
        public string Check()
        {
            if (Kind == GuideSourceKind.OneFile)
                return string.IsNullOrWhiteSpace(File.Path) ? "Choose your Excel file first." : null;
            if (Kind == GuideSourceKind.Files && Paths.Count == 0)
                return "Choose your Excel files first.";
            if (Kind == GuideSourceKind.Folder && string.IsNullOrWhiteSpace(Many.Folder))
                return "Choose the folder first.";
            return null;
        }

        public string Describe()
        {
            if (Check() != null)
                return Check();
            if (Kind == GuideSourceKind.OneFile)
                return Path.GetFileName(File.Path) + (string.IsNullOrEmpty(File.Sheet) ? "" : " / " + File.Sheet);
            string what = Kind == GuideSourceKind.Files
                ? (Paths.Count == 1 ? Path.GetFileName(Paths[0]) : Paths.Count.ToString(CultureInfo.InvariantCulture) + " files")
                : "Every Excel file in " + Path.GetFileName(Many.Folder.TrimEnd('\\', '/')) + (Many.IncludeSubfolders ? " and its subfolders" : "");
            return what + (PerFile ? ", each on its own" : ", rows put together");
        }

        // A name to call the result and the pipeline by.
        public string Name()
        {
            if (Check() != null)
                return "";
            if (Kind == GuideSourceKind.OneFile)
                return Path.GetFileNameWithoutExtension(File.Path);
            if (Kind == GuideSourceKind.Folder)
                return Path.GetFileName(Many.Folder.TrimEnd('\\', '/'));
            return Path.GetFileNameWithoutExtension(Paths[0]) + (Paths.Count > 1 ? " and others" : "");
        }

        // Next to the files, but never inside a folder that is read: the next run would read the result too.
        public string SuggestedOutput()
        {
            if (Check() != null)
                return "";
            if (Kind == GuideSourceKind.Files)
                return Path.Combine(Path.GetDirectoryName(Paths[0]), PerFile ? "result.xlsx" : Name() + " - result.xlsx");
            string folder = Path.GetDirectoryName(Kind == GuideSourceKind.OneFile ? File.Path : Many.Folder.TrimEnd('\\', '/'));
            if (string.IsNullOrEmpty(folder))
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            return Path.Combine(folder, Name() + " - result.xlsx");
        }

        // Why this may not be written to, or null.
        public string CheckOutput(string path)
        {
            string full = Path.GetFullPath(path);
            if (Kind == GuideSourceKind.Folder)
            {
                string folder = Path.GetFullPath(Many.Folder).TrimEnd('\\') + "\\";
                string to = Path.GetDirectoryName(full).TrimEnd('\\') + "\\";
                if (Many.IncludeSubfolders ? to.StartsWith(folder, StringComparison.OrdinalIgnoreCase) : string.Equals(to, folder, StringComparison.OrdinalIgnoreCase))
                    return "That is inside the folder you are reading, so the next run would read the result as well. Choose another folder.";
                return null;
            }
            var read = Kind == GuideSourceKind.Files ? Paths : new List<string> { File.Path };
            foreach (var one in read)
                if (string.Equals(Path.GetFullPath(one), full, StringComparison.OrdinalIgnoreCase))
                    return "That is a file you are reading. Choose another name, so your original stays as it is.";
            return null;
        }

        public List<GuideStep> Plan()
        {
            var error = Check();
            if (error != null)
                throw new InvalidOperationException(error);
            var steps = new List<GuideStep>();
            if (Kind == GuideSourceKind.OneFile)
            {
                steps.Add(new GuideStep(PipelineStepKind.Load, File));
                return steps;
            }
            var many = PipelineWork.Clone(Many);
            if (Kind == GuideSourceKind.Folder)
            {
                steps.Add(new GuideStep(PipelineStepKind.LoadFolder, many));
                return steps;
            }
            // The picked files as a stored list that Load folder reads its paths from.
            steps.Add(new GuideStep(PipelineStepKind.ValueList, new ValueListSettings
            {
                Mode = ValueListMode.List,
                Source = ValueListSource.Stored,
                Items = Paths.ConvertAll(p => new ValueListItem { Key = p })
            }));
            many.Folder = "";
            many.PathColumn = "Key";
            steps.Add(new GuideStep(PipelineStepKind.LoadFolder, many, PipelineWork.PortIn, 0));
            return steps;
        }
    }

    // One pipeline step of an answer, and what it reads.
    public sealed class GuideStep
    {
        // Reads the result of the answer before this one.
        public const int Before = -1;

        public readonly PipelineStepKind Kind;
        public readonly object Settings;
        // Pairs of port and the step it comes from: Before, or an index in the same answer.
        public readonly List<KeyValuePair<string, int>> Inputs = new List<KeyValuePair<string, int>>();
        // Loads the second file of the answer.
        public bool IsOther;
        public bool ShowInRunMode;

        public GuideStep(PipelineStepKind kind, object settings)
        {
            Kind = kind;
            Settings = settings;
        }

        public GuideStep(PipelineStepKind kind, object settings, string port, int from) : this(kind, settings)
        {
            Read(port, from);
        }

        public GuideStep Read(string port, int from)
        {
            Inputs.Add(new KeyValuePair<string, int>(port, from));
            return this;
        }
    }

    public enum GuidePairOp
    {
        Same,
        // Without spaces, dashes and other symbols: AB-12 is AB 12.
        SameLoose,
        // As numbers: 007 is 7.
        SameNumber,
        // The cell here contains the other file's cell, or the other way round.
        Contains,
        Within,
        StartsWith,
        AtLeast,
        AtMost
    }

    // A column here and a column of the other file.
    public sealed class GuidePair
    {
        public string Left { get; set; }
        public string Right { get; set; }
        public GuidePairOp Op { get; set; }

        public GuidePair()
        {
            Left = "";
            Right = "";
        }
    }

    public enum GuideMatch
    {
        AllPairs,
        AnyPair,
        // First row with first row, and so on.
        Position,
        Formula
    }

    public enum GuideFillKind
    {
        Copy,
        Total,
        List,
        Count,
        Average,
        Smallest,
        Largest,
        // Anything a calculated column can do, with columns of both files.
        Calc
    }

    public enum GuideWhen
    {
        Always,
        Empty,
        If
    }

    public enum GuideNoMatch
    {
        Keep,
        Clear,
        Text,
        // NoMatchText is a formula.
        Formula
    }

    // One column here that gets a value worked out from the matching row or rows.
    public sealed class GuideFill
    {
        public bool IsNew { get; set; }
        public string Target { get; set; }
        public string NewHeader { get; set; }
        public GuideFillKind Kind { get; set; }
        // The other file's column, except for Count and Calc.
        public string Column { get; set; }
        public GuideCalc Calc { get; set; }
        public GuideWhen When { get; set; }
        public List<GuideTest> Tests { get; set; }
        public bool MatchAll { get; set; }
        public GuideNoMatch NoMatch { get; set; }
        public string NoMatchText { get; set; }

        public GuideFill()
        {
            IsNew = true;
            Target = "";
            NewHeader = "";
            Column = "";
            Calc = new GuideCalc();
            Tests = new List<GuideTest>();
            MatchAll = true;
            NoMatchText = "";
        }

        public string Name
        {
            get { return IsNew ? (NewHeader ?? "").Trim() : Target; }
        }
    }

    public enum GuideCompare
    {
        // One list: missing, new and changed rows, each marked.
        Report,
        Changed,
        OnlyHere,
        OnlyThere,
        // The rows here that the other file has too.
        InBoth,
        // One row per match, the columns of both files next to each other.
        SideBySide,
        // Rows both files have, with the same values.
        Unchanged,
        // Rows here that match more than one row there.
        Several
    }

    // Answers that combine two files -> steps. Pure logic, no WPF. A blank never matches.
    public static class GuideFiles
    {
        public const string ComparisonHeader = "Comparison";
        public const string ChangedHeader = "What changed";
        // Columns of Joint carry how a formula and a list name them.
        public const string RefKey = "OfficeWorkAssistant.GuideRef";
        public const string LabelKey = "OfficeWorkAssistant.GuideLabel";
        const string Prefix = "Other file: ";

        static readonly ConditionalWeakTable<DataTable, Tuple<DataTable, DataTable>> Joints = new ConditionalWeakTable<DataTable, Tuple<DataTable, DataTable>>();

        public static bool NeedsOther(GuideTaskKind kind)
        {
            return kind == GuideTaskKind.Lookup || kind == GuideTaskKind.Compare || kind == GuideTaskKind.AddRows;
        }

        // Highlight reads another file only when asked to.
        public static bool UsesOther(GuideTask task)
        {
            return NeedsOther(task.Kind) || (task.Kind == GuideTaskKind.Highlight && task.WithOther);
        }

        // Both files side by side, to pick columns of either and to try conditions and calculations on: the columns
        // here, then the other file's, named "Other file: Price". The rows do not belong together.
        public static DataTable Joint(DataTable table, DataTable other)
        {
            Tuple<DataTable, DataTable> known;
            if (Joints.TryGetValue(table, out known) && ReferenceEquals(known.Item1, other))
                return known.Item2;
            var joint = new DataTable { Locale = CultureInfo.InvariantCulture };
            for (var t = 0; t < 2; t++)
            {
                var from = t == 0 ? table : other;
                for (var i = 0; i < from.Columns.Count; i++)
                {
                    var column = ExcelFile.AddColumn(joint, (t == 0 ? "" : Prefix) + ExcelFile.Header(from.Columns[i]));
                    column.ExtendedProperties[RefKey] = Cell(t + 1, from, ExcelColumns.StableName(from, i));
                    column.ExtendedProperties[LabelKey] = (t == 0 ? "" : Prefix) + ExcelColumns.Label(from, i);
                }
            }
            for (var r = 0; r < Math.Max(table.Rows.Count, other.Rows.Count); r++)
            {
                var row = joint.NewRow();
                for (var c = 0; c < joint.Columns.Count; c++)
                {
                    var from = c < table.Columns.Count ? table : other;
                    if (r < from.Rows.Count)
                        row[c] = from.Rows[r][c < table.Columns.Count ? c : c - table.Columns.Count];
                }
                joint.Rows.Add(row);
            }
            Joints.Remove(table);
            Joints.Add(table, Tuple.Create(other, joint));
            return joint;
        }

        // How Joint names a column of the other file.
        public static string JointName(DataTable table, DataTable other, string name)
        {
            return ExcelColumns.StableName(Joint(table, other), table.Columns.Count + GuideWork.IndexOf(other, name));
        }

        // ---------- checking ----------

        // perFile: the steps run on several files one by one.
        public static string Check(GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            if (task.Other == null || string.IsNullOrWhiteSpace(task.Other.Path))
                return "Choose the other file.";
            if (other == null)
                return "The other file could not be read.";
            string error;
            if (task.Kind != GuideTaskKind.AddRows || task.NewRowsOnly)
            {
                error = CheckMatch(task, table, other);
                if (error != null)
                    return error;
            }
            bool otherRows = task.Kind == GuideTaskKind.AddRows || (task.Kind == GuideTaskKind.Lookup && task.AddMissing) ||
                (task.Kind == GuideTaskKind.Compare && task.Compare == GuideCompare.Report);
            if (task.Kind == GuideTaskKind.Highlight)
                return GuideStyles.Check(task, table, other);
            if (perFile && otherRows)
                return "This needs one table on each side. Put the rows of your files together first, under \"Your files\".";
            if (task.Kind == GuideTaskKind.Lookup)
                return CheckFills(task, table, other);
            if (task.Kind == GuideTaskKind.AddRows)
                return CheckMaps(task, table, other);

            if (task.Compare == GuideCompare.SideBySide && !Exact(task))
                return "Side by side needs columns that are the same in both files. Choose another view, or \"Fill columns from another file\".";
            if (task.Compare == GuideCompare.OnlyThere && perFile && !Exact(task))
                return "With one result per file, this view needs columns that are the same in both files.";
            if (task.Compare == GuideCompare.Several && task.Match == GuideMatch.Position)
                return "Row by row there is only one matching row. Match by columns instead.";
            if (!ComparesValues(task.Compare))
                return null;
            error = CheckCompared(task, table, other);
            if (error != null)
                return error;
            // A report without columns to compare still lists missing and new rows.
            return task.Compare != GuideCompare.Report && Compared(task, table, other).Count == 0
                ? (task.AllColumns ? "The files have no other column in common to compare." : "Choose the columns to compare.") : null;
        }

        public static bool ComparesValues(GuideCompare compare)
        {
            return compare == GuideCompare.Report || compare == GuideCompare.Changed || compare == GuideCompare.Unchanged;
        }

        internal static string CheckCompared(GuideTask task, DataTable table, DataTable other)
        {
            foreach (var pair in Compared(task, table, other))
            {
                var error = CheckPair(pair, table, other);
                if (error != null)
                    return error;
            }
            double tolerance;
            return !string.IsNullOrWhiteSpace(task.Tolerance) && (!GuideFormulas.IsNumber(task.Tolerance, out tolerance) || tolerance < 0)
                ? "Enter the difference to ignore as a number." : null;
        }

        static string CheckMatch(GuideTask task, DataTable table, DataTable other)
        {
            if (task.Match == GuideMatch.Position)
                return null;
            if (task.Match == GuideMatch.Formula)
            {
                var error = ExpressionEngine.Validate(task.MatchFormula);
                if (error != null)
                    return "Match formula: " + error;
                bool reads = false;
                foreach (var name in FormulaIndex.Names(task.MatchFormula))
                {
                    string column;
                    object builtIn;
                    int input = RowMatcher.Numbered(name, out column);
                    if (input == 0 && ExpressionEngine.TryGetVariable(name, out builtIn))
                        continue;
                    if (input != 1 && input != 2)
                        return "Match formula: write $1_ before a column here and $2_ before one of the other file, not $" + name + ".";
                    if (ExcelColumns.IndexOf(input == 1 ? table : other, column) < 0)
                        return "Match formula: " + (input == 1 ? "there is no column " : "the other file has no column ") + column + ".";
                    reads |= input == 2;
                }
                return reads ? null : "Match formula: it must read the other file, for example $2_Code.";
            }
            if (task.Pairs.Count == 0)
                return "Choose the columns that match.";
            foreach (var pair in task.Pairs)
            {
                var error = CheckPair(pair, table, other);
                if (error != null)
                    return error;
            }
            return null;
        }

        static string CheckPair(GuidePair pair, DataTable table, DataTable other)
        {
            if (string.IsNullOrWhiteSpace(pair.Left) || string.IsNullOrWhiteSpace(pair.Right))
                return "Choose one column from each file.";
            return GuideWork.MissingColumn(table, pair.Left) ?? MissingThere(other, pair.Right);
        }

        static string CheckFills(GuideTask task, DataTable table, DataTable other)
        {
            if (task.Fills.Count == 0 && !task.DropUnmatched && !task.AddMissing)
                return "Add a column to fill.";
            foreach (var fill in task.Fills)
            {
                if (string.IsNullOrWhiteSpace(fill.Name))
                    return fill.IsNew ? "Name the new column." : "Choose the column to fill.";
                if (!fill.IsNew && GuideWork.IndexOf(table, fill.Target) < 0)
                    return GuideWork.MissingColumn(table, fill.Target);
                if (fill.IsNew && GuideWork.HasHeader(table, fill.NewHeader))
                    return "There is already a column named \"" + fill.Name + "\". Choose it as the column to fill, or use another name.";
                string error = null;
                if (fill.Kind == GuideFillKind.Calc)
                    error = GuideFormulas.CheckCalc(Joint(table, other), fill.Calc);
                else if (fill.Kind != GuideFillKind.Count)
                    error = string.IsNullOrWhiteSpace(fill.Column) ? "Choose the other file's column." : MissingThere(other, fill.Column);
                if (error == null && task.Match == GuideMatch.Position && fill.Kind != GuideFillKind.Copy && fill.Kind != GuideFillKind.Calc)
                    error = "Row by row there is only one matching row, so there is nothing to add up or count.";
                if (error == null && fill.When == GuideWhen.If)
                {
                    if (fill.Tests.Count == 0)
                        return fill.Name + ": add a condition.";
                    foreach (var test in fill.Tests)
                        error = error ?? GuideFormulas.CheckTest(Joint(table, other), test);
                }
                if (error == null && fill.NoMatch == GuideNoMatch.Text && string.IsNullOrWhiteSpace(fill.NoMatchText))
                    error = "Enter the text for rows without a match.";
                if (error != null)
                    return fill.Name + ": " + error;
            }
            return null;
        }

        static string CheckMaps(GuideTask task, DataTable table, DataTable other)
        {
            var maps = Maps(task, table, other);
            if (maps.Count == 0 && !task.KeepExtra)
                return task.AllColumns ? "The files have no column name in common. Choose the columns yourself." : "Choose which columns go together.";
            var used = new HashSet<int>();
            foreach (var pair in maps)
            {
                var error = CheckPair(pair, table, other);
                if (error != null)
                    return error;
                if (!used.Add(GuideWork.IndexOf(table, pair.Left)))
                    return "\"" + pair.Left + "\" is filled twice. Choose each column here once.";
            }
            return null;
        }

        static string MissingThere(DataTable other, string name)
        {
            return GuideWork.IndexOf(other, name) < 0 ? "The other file has no column \"" + name + "\"." : null;
        }

        // Plain equal columns: the Compare step can do it.
        static bool Exact(GuideTask task)
        {
            return (task.Match == GuideMatch.AllPairs || task.Match == GuideMatch.AnyPair) && task.Pairs.TrueForAll(p => p.Op == GuidePairOp.Same);
        }

        // Columns both files have, without the ones rows are matched by.
        public static List<string> Shared(DataTable table, DataTable other, List<GuidePair> pairs)
        {
            var names = new List<string>();
            for (var i = 0; i < table.Columns.Count; i++)
            {
                if (ExcelFile.IsGeneratedHeader(table.Columns[i]))
                    continue;
                int at = i;
                string name = ExcelColumns.StableName(table, i);
                if (GuideWork.IndexOf(other, name) >= 0 && !pairs.Exists(p => GuideWork.IndexOf(table, p.Left) == at))
                    names.Add(name);
            }
            return names;
        }

        static List<GuidePair> Same(List<string> names)
        {
            return names.ConvertAll(n => new GuidePair { Left = n, Right = n });
        }

        static List<GuidePair> KeyPairs(GuideTask task)
        {
            return task.Match == GuideMatch.AllPairs || task.Match == GuideMatch.AnyPair ? task.Pairs : new List<GuidePair>();
        }

        internal static List<GuidePair> Compared(GuideTask task, DataTable table, DataTable other)
        {
            var pairs = Same(task.AllColumns ? Shared(table, other, KeyPairs(task)) : task.CompareColumns);
            pairs.AddRange(task.ComparePairs);
            return pairs;
        }

        static List<GuidePair> Maps(GuideTask task, DataTable table, DataTable other)
        {
            return task.AllColumns ? Same(Shared(table, other, new List<GuidePair>())) : task.Maps;
        }

        // The likeliest pair: a column both files have, best one that never repeats in the other file.
        public static GuidePair Suggest(DataTable table, DataTable other)
        {
            GuidePair first = null;
            foreach (var name in Shared(table, other, new List<GuidePair>()))
            {
                var pair = new GuidePair { Left = name, Right = name };
                if (other.Rows.Count > 0 && !Repeats(other, name))
                    return pair;
                first = first ?? pair;
            }
            return first ?? new GuidePair();
        }

        static bool Repeats(DataTable table, string name)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int index = GuideWork.IndexOf(table, name);
            foreach (DataRow row in table.Rows)
            {
                string key = ExpressionEngine.ToText(row[index]).Trim();
                if (key.Length == 0 || !seen.Add(key))
                    return true;
            }
            return false;
        }

        // How the match works out on this data, or null when it is not complete or would take long to count.
        public static string MatchInfo(GuideTask task, DataTable table, DataTable other)
        {
            if (CheckMatch(task, table, other) != null)
                return null;
            if (task.Match == GuideMatch.Position)
                return "This file has " + table.Rows.Count.ToString(CultureInfo.InvariantCulture) + " rows, the other one " +
                    other.Rows.Count.ToString(CultureInfo.InvariantCulture) + ".";
            bool fast = task.Match == GuideMatch.AllPairs && task.Pairs.Exists(p => p.Op <= GuidePairOp.SameNumber);
            if (!fast && (long)table.Rows.Count * other.Rows.Count > 1000000)
                return "This way of matching looks at every pair of rows, so it can take a while on files this size.";
            var result = FillColumnsWork.Fill(new[] { other }, table, null, new List<FillColumnsRule>(), 0, true, 1, MatchFormula(task, table, other), false, true, true);
            return result.Matched.ToString(CultureInfo.InvariantCulture) + " of " + table.Rows.Count.ToString(CultureInfo.InvariantCulture) + " rows here have a match" +
                (result.Ambiguous > 0 ? "; " + result.Ambiguous.ToString(CultureInfo.InvariantCulture) + " match more than one row" : "") + ".";
        }

        // ---------- matching ----------

        // $1_[Order No] is this file, $2_[Order No] the other one.
        internal static string Cell(int input, DataTable table, string name)
        {
            return "$" + input.ToString(CultureInfo.InvariantCulture) + "_" + GuideFormulas.Ref(table, name).Substring(1);
        }

        // Blank for row by row.
        internal static string MatchFormula(GuideTask task, DataTable table, DataTable other)
        {
            if (task.Match == GuideMatch.Position)
                return null;
            if (task.Match == GuideMatch.Formula)
                return task.MatchFormula.Trim();
            var parts = task.Pairs.ConvertAll(p => PairFormula(p, table, other));
            return task.Match == GuideMatch.AllPairs ? string.Join(" && ", parts.ToArray()) : "(" + string.Join(") || (", parts.ToArray()) + ")";
        }

        static string PairFormula(GuidePair pair, DataTable table, DataTable other)
        {
            string a = Cell(1, table, pair.Left);
            string b = Cell(2, other, pair.Right);
            switch (pair.Op)
            {
                case GuidePairOp.Same: return SameText("TRIM(" + a + ")", "TRIM(" + b + ")");
                case GuidePairOp.SameLoose:
                    return SameText("SUBSTITUTE(CLEARSYMBOLS(" + a + "), \" \", \"\")", "SUBSTITUTE(CLEARSYMBOLS(" + b + "), \" \", \"\")");
                case GuidePairOp.SameNumber: return "!ISBLANK(" + a + " * 1) && " + a + " * 1 == " + b + " * 1";
                case GuidePairOp.Contains: return "!ISBLANK(" + b + ") && CONTAINS(TRIM(" + a + "), TRIM(" + b + "))";
                case GuidePairOp.Within: return "!ISBLANK(" + a + ") && CONTAINS(TRIM(" + b + "), TRIM(" + a + "))";
                case GuidePairOp.StartsWith: return "!ISBLANK(" + b + ") && STARTSWITH(TRIM(" + a + "), TRIM(" + b + "))";
                default:
                {
                    var type = GuideWork.ColumnType(table, GuideWork.IndexOf(table, pair.Left));
                    if (type != GuideWork.ColumnType(other, GuideWork.IndexOf(other, pair.Right)))
                        type = GuideColumnType.Text;
                    return GuideFormulas.Filled(a, type) + " && " + GuideFormulas.Filled(b, type) + " && " + a +
                        (pair.Op == GuidePairOp.AtLeast ? " >= " : " <= ") + b;
                }
            }
        }

        // The # keeps it a comparison of texts: 007 is not 7.
        internal static string SameText(string a, string b)
        {
            return a + " != \"\" && \"#\" & " + a + " == \"#\" & " + b;
        }

        // The same formula seen from the other file.
        static string Swap(string formula)
        {
            if (formula == null)
                return null;
            var text = new StringBuilder();
            for (var i = 0; i < formula.Length; i++)
            {
                char c = formula[i];
                int end = i + 1;
                if (c == '"' || c == '\'')
                    end = Math.Max(formula.IndexOf(c, i + 1) + 1, end);
                else if (c == '$')
                    end = ExpressionEngine.NameEnd(formula, i + 1);
                string piece = formula.Substring(i, end - i);
                if (piece.StartsWith("$1_", StringComparison.Ordinal))
                    piece = "$2_" + piece.Substring(3);
                else if (piece.StartsWith("$2_", StringComparison.Ordinal))
                    piece = "$1_" + piece.Substring(3);
                text.Append(piece);
                i = end - 1;
            }
            return text.ToString();
        }

        // Fills the rows here, reading the other file (step 0).
        static GuideStep Fill(GuideTask task, DataTable table, DataTable other, bool perFile, List<FillColumnsRule> rules)
        {
            return new GuideStep(PipelineStepKind.FillColumns, new FillColumnsSettings
            {
                JointLookups = true,
                OutputInput = 1,
                FillEach = perFile,
                MatchFormula = MatchFormula(task, table, other),
                LastMatch = task.Kind == GuideTaskKind.Lookup && task.UseLast && task.Match != GuideMatch.Position,
                // The rules say themselves what a row without a match gets.
                FillUnmatched = true,
                Rules = rules
            }, PipelineWork.PortIn, GuideStep.Before).Read(PipelineWork.PortA, 0);
        }

        static FillColumnsRule Rule(string target, string when, string value)
        {
            return new FillColumnsRule { Target = target, When = when, Value = value };
        }

        // The name, or "name 2", ... when the table or an earlier rule has it.
        internal static string Free(DataTable table, string name)
        {
            return Free(table, name, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }

        static string Free(DataTable table, string name, HashSet<string> used)
        {
            string free = name;
            for (var n = 2; GuideWork.HasHeader(table, free) || used.Contains(free); n++)
                free = name + " " + n.ToString(CultureInfo.InvariantCulture);
            used.Add(free);
            return free;
        }

        static GuideStep Keep(string column, string op, string value, int from)
        {
            var filter = new FilterSortSettings();
            filter.Conditions.Add(new FilterCondition { Column = column, Operator = op, Value = value });
            return new GuideStep(PipelineStepKind.FilterSort, filter, PipelineWork.PortIn, from);
        }

        // After a Fill that marked matched rows in a helper column: keep one kind, then drop the helper.
        static void KeepMarked(List<GuideStep> steps, string mark, bool matched)
        {
            steps.Add(Keep(mark, matched ? "isNotEmpty" : "isEmpty", "", steps.Count - 1));
            var drop = new ArrangeColumnsSettings { KeepNew = true };
            drop.Columns.Add(new ArrangeColumn { Source = mark, Keep = false });
            steps.Add(new GuideStep(PipelineStepKind.ArrangeColumns, drop, PipelineWork.PortIn, steps.Count - 1));
        }

        // The other file's rows without a match here.
        static void OnlyThere(List<GuideStep> steps, GuideTask task, DataTable table, DataTable other)
        {
            if (Exact(task))
            {
                steps.Add(Compare(task, table, other, "BOnly"));
                return;
            }
            string mark = Free(other, "Has a match", new HashSet<string>(StringComparer.OrdinalIgnoreCase));
            steps.Add(new GuideStep(PipelineStepKind.FillColumns, new FillColumnsSettings
            {
                JointLookups = true,
                OutputInput = 1,
                MatchFormula = Swap(MatchFormula(task, table, other)),
                FillUnmatched = true,
                Rules = new List<FillColumnsRule> { Rule(mark, "$Matched", "\"yes\"") }
            }, PipelineWork.PortIn, 0).Read(PipelineWork.PortA, GuideStep.Before));
            KeepMarked(steps, mark, false);
        }

        static GuideStep Compare(GuideTask task, DataTable table, DataTable other, string operation)
        {
            var settings = new ExcelProcessingSettings { Operation = operation, MatchAll = task.Match != GuideMatch.AnyPair };
            foreach (var pair in task.Pairs)
                settings.Matches.Add(new ExcelProcessingMatch
                {
                    ExpressionA = "TRIM(" + GuideFormulas.Ref(table, pair.Left) + ")",
                    ExpressionB = "TRIM(" + GuideFormulas.Ref(other, pair.Right) + ")",
                    Operator = "=="
                });
            return new GuideStep(PipelineStepKind.Compare, settings, PipelineWork.PortA, GuideStep.Before).Read(PipelineWork.PortB, 0);
        }

        public static List<GuideStep> Plan(GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            var steps = new List<GuideStep> { new GuideStep(PipelineStepKind.Load, task.Other) { IsOther = true, ShowInRunMode = task.AskOtherInRunMode } };
            if (task.Kind == GuideTaskKind.Lookup)
                PlanFill(steps, task, table, other, perFile);
            else if (task.Kind == GuideTaskKind.AddRows)
            {
                if (task.NewRowsOnly)
                    OnlyThere(steps, task, table, other);
                AddRows(steps, table, other, Maps(task, table, other), task.KeepExtra, GuideStep.Before, steps.Count - 1);
            }
            else
                PlanCompare(steps, task, table, other, perFile);
            return steps;
        }

        // ---------- filling ----------

        static void PlanFill(List<GuideStep> steps, GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            var rules = new List<FillColumnsRule>();
            var without = new List<FillColumnsRule>();
            foreach (var fill in task.Fills)
            {
                string target = fill.IsNew ? fill.Name : ExcelColumns.StableName(table, GuideWork.IndexOf(table, fill.Target));
                string empty = fill.When == GuideWhen.Empty && !fill.IsNew ? " && ISBLANK(" + Cell(1, table, target) + ")" : "";
                string tests = fill.When == GuideWhen.If ? " && (" + GuideFormulas.Tests(Joint(table, other), fill.Tests, fill.MatchAll) + ")" : "";
                rules.Add(Rule(target, "$Matched" + empty + tests, FillValue(fill, table, other)));
                if (fill.NoMatch != GuideNoMatch.Keep)
                    without.Add(Rule(target, "!$Matched" + empty, fill.NoMatch == GuideNoMatch.Clear ? "\"\""
                        : fill.NoMatch == GuideNoMatch.Formula ? fill.NoMatchText : GuideFormulas.Literal(fill.NoMatchText.Trim())));
            }
            // The first rule that fires for a cell wins, so a second value for a column still gets its turn.
            rules.AddRange(without);
            string mark = null;
            if (task.DropUnmatched)
            {
                mark = Free(table, "Has a match", new HashSet<string>(task.Fills.ConvertAll(f => f.Name), StringComparer.OrdinalIgnoreCase));
                rules.Add(Rule(mark, "$Matched", "\"yes\""));
            }
            if (rules.Count > 0)
                steps.Add(Fill(task, table, other, perFile, rules));
            if (mark != null)
                KeepMarked(steps, mark, true);
            if (!task.AddMissing)
                return;

            int here = rules.Count > 0 ? steps.Count - 1 : GuideStep.Before;
            OnlyThere(steps, task, table, other);
            // Where the other file's values go: matched columns, copied columns, then equal names.
            var maps = new List<GuidePair>();
            foreach (var pair in KeyPairs(task))
                if (!maps.Exists(m => m.Left == pair.Left))
                    maps.Add(new GuidePair { Left = pair.Left, Right = pair.Right });
            foreach (var fill in task.Fills)
                if (fill.Kind == GuideFillKind.Copy && !maps.Exists(m => string.Equals(m.Left, fill.Name, StringComparison.OrdinalIgnoreCase)))
                    maps.Add(new GuidePair { Left = fill.Name, Right = fill.Column });
            foreach (var name in Shared(table, other, new List<GuidePair>()))
                if (!maps.Exists(m => string.Equals(m.Left, name, StringComparison.OrdinalIgnoreCase)))
                    maps.Add(new GuidePair { Left = name, Right = name });
            AddRows(steps, table, other, maps, false, here, steps.Count - 1);
        }

        static string FillValue(GuideFill fill, DataTable table, DataTable other)
        {
            if (fill.Kind == GuideFillKind.Calc)
                return GuideFormulas.Calc(Joint(table, other), fill.Calc);
            if (fill.Kind == GuideFillKind.Count)
                return "$MatchCount2";
            string cell = Cell(2, other, fill.Column);
            switch (fill.Kind)
            {
                case GuideFillKind.Total: return "$Sum" + cell.Substring(1);
                case GuideFillKind.List: return "$Join" + cell.Substring(1);
                case GuideFillKind.Average: return "$Avg" + cell.Substring(1);
                case GuideFillKind.Smallest: return "$Min" + cell.Substring(1);
                case GuideFillKind.Largest: return "$Max" + cell.Substring(1);
                default: return cell;
            }
        }

        // A fill for every column of the other file that this one does not have.
        public static void AddMissingColumns(GuideTask task, DataTable table, DataTable other)
        {
            task.Fills.RemoveAll(f => f.Name.Length == 0 && f.Column.Length == 0 && f.Kind == GuideFillKind.Copy);
            for (var i = 0; i < other.Columns.Count; i++)
            {
                string name = ExcelColumns.StableName(other, i);
                string header = ExcelFile.Header(other.Columns[i]).Trim();
                if (ExcelFile.IsGeneratedHeader(other.Columns[i]) || GuideWork.HasHeader(table, header) ||
                    task.Pairs.Exists(p => GuideWork.IndexOf(other, p.Right) == GuideWork.IndexOf(other, name)) ||
                    task.Fills.Exists(f => f.Column == name || string.Equals(f.Name, header, StringComparison.OrdinalIgnoreCase)))
                    continue;
                task.Fills.Add(new GuideFill { NewHeader = header, Column = name });
            }
        }

        // ---------- adding rows ----------

        // The rows of step `added` under those of step `here`, its columns renamed to the ones here.
        static void AddRows(List<GuideStep> steps, DataTable table, DataTable other, List<GuidePair> maps, bool keepExtra, int here, int added)
        {
            var arrange = new ArrangeColumnsSettings { KeepNew = keepExtra };
            var taken = new HashSet<int>();
            foreach (var pair in maps)
            {
                int index = GuideWork.IndexOf(table, pair.Left);
                taken.Add(GuideWork.IndexOf(other, pair.Right));
                arrange.Columns.Add(new ArrangeColumn { Source = pair.Right, Header = index < 0 ? pair.Left : ExcelFile.Header(table.Columns[index]) });
            }
            if (keepExtra)
                // An extra column named like one here would land in it although nobody asked for that.
                for (var i = 0; i < other.Columns.Count; i++)
                    if (!taken.Contains(i) && GuideWork.HasHeader(table, ExcelFile.Header(other.Columns[i])))
                        arrange.Columns.Add(new ArrangeColumn { Source = ExcelColumns.StableName(other, i), Keep = false });
            steps.Add(new GuideStep(PipelineStepKind.ArrangeColumns, arrange, PipelineWork.PortIn, added));
            steps.Add(new GuideStep(PipelineStepKind.Append, new AppendSettings(), "In1", here).Read("In2", steps.Count - 1));
        }

        // ---------- comparing ----------

        static void PlanCompare(List<GuideStep> steps, GuideTask task, DataTable table, DataTable other, bool perFile)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            switch (task.Compare)
            {
                case GuideCompare.OnlyThere:
                    OnlyThere(steps, task, table, other);
                    break;
                case GuideCompare.SideBySide:
                    steps.Add(Compare(task, table, other, "Common"));
                    break;
                case GuideCompare.OnlyHere:
                case GuideCompare.InBoth:
                case GuideCompare.Several:
                case GuideCompare.Unchanged:
                {
                    string mark = Free(table, "Has a match", used);
                    string when = task.Compare == GuideCompare.Several ? "$MatchCount2 > 1" : "$Matched";
                    if (task.Compare == GuideCompare.Unchanged)
                        when += " && !(" + string.Join(" || ", Compared(task, table, other).ConvertAll(p => Differs(task, p, table, other)).ToArray()) + ")";
                    steps.Add(Fill(task, table, other, perFile, new List<FillColumnsRule> { Rule(mark, when, "\"yes\"") }));
                    KeepMarked(steps, mark, task.Compare != GuideCompare.OnlyHere);
                    break;
                }
                case GuideCompare.Changed:
                {
                    string what = Free(table, ChangedHeader, used);
                    steps.Add(Fill(task, table, other, perFile, ComparedRules(task, table, other, what, used)));
                    steps.Add(Keep(what, "isNotEmpty", "", 1));
                    break;
                }
                default:
                    PlanReport(steps, task, table, other, used);
                    break;
            }
        }

        static bool Numbers(GuidePair pair, DataTable table, DataTable other)
        {
            return GuideWork.ColumnType(table, GuideWork.IndexOf(table, pair.Left)) == GuideColumnType.Number &&
                GuideWork.ColumnType(other, GuideWork.IndexOf(other, pair.Right)) == GuideColumnType.Number;
        }

        // TRIM makes both sides text the same way, so 5 equals "5 " and a tiny calculation error is no change.
        internal static string Differs(GuideTask task, GuidePair pair, DataTable table, DataTable other)
        {
            string a = Cell(1, table, pair.Left);
            string b = Cell(2, other, pair.Right);
            string differs = "TRIM(" + a + ") != TRIM(" + b + ")";
            double tolerance;
            if (!GuideFormulas.IsNumber(task.Tolerance, out tolerance) || tolerance <= 0 || !Numbers(pair, table, other))
                return differs;
            string by = "ROUND(" + a + " - " + b + ", 10)";
            string limit = GuideFormulas.Literal(task.Tolerance);
            // Blank when one of them is no number: then it did change.
            return "(" + differs + " && (ISBLANK(" + by + ") || " + by + " > " + limit + " || " + by + " < -" + limit + "))";
        }

        // What changed, by column name, then the other file's values and the differences.
        static List<FillColumnsRule> ComparedRules(GuideTask task, DataTable table, DataTable other, string what, HashSet<string> used)
        {
            var parts = new List<string>();
            var rules = new List<FillColumnsRule>();
            foreach (var pair in Compared(task, table, other))
            {
                parts.Add("IF(" + Differs(task, pair, table, other) + ", " + GuideFormulas.Quote("[" + pair.Left + "] ") + ", \"\")");
                rules.Add(Rule(Free(table, pair.Right + " (other file)", used), "$Matched", Cell(2, other, pair.Right)));
                if (task.ShowDifference && Numbers(pair, table, other))
                    rules.Add(Rule(Free(table, pair.Left + " difference", used), "$Matched",
                        "ROUND(" + Cell(2, other, pair.Right) + " - " + Cell(1, table, pair.Left) + ", 10)"));
            }
            if (parts.Count > 0)
                rules.Insert(0, Rule(what, "$Matched", "TRIM(" + string.Join(" & ", parts.ToArray()) + ")"));
            return rules;
        }

        static void PlanReport(List<GuideStep> steps, GuideTask task, DataTable table, DataTable other, HashSet<string> used)
        {
            string status = Free(table, ComparisonHeader, used);
            string what = Free(table, ChangedHeader, used);
            var differs = Compared(task, table, other).ConvertAll(pair => Differs(task, pair, table, other));
            var rules = ComparedRules(task, table, other, what, used);
            rules.Insert(0, Rule(status, "", "IF($Matched, " + (differs.Count == 0 ? "\"Same\""
                : "IF(" + string.Join(" || ", differs.ToArray()) + ", \"Changed\", \"Same\")") + ", \"Only in the first file\")"));
            steps.Add(Fill(task, table, other, false, rules));
            int here = 1;
            if (!task.ShowSame)
            {
                steps.Add(Keep(status, "!=", "Same", here));
                here = steps.Count - 1;
            }

            // The other file's own rows, with matched and compared columns named as here so they land in the same ones.
            OnlyThere(steps, task, table, other);
            var renamed = new ArrangeColumnsSettings();
            var done = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pairs = new List<GuidePair>(KeyPairs(task));
            pairs.AddRange(task.ComparePairs);
            foreach (var pair in pairs)
            {
                string left = ExcelFile.Header(table.Columns[GuideWork.IndexOf(table, pair.Left)]).Trim();
                string right = ExcelFile.Header(other.Columns[GuideWork.IndexOf(other, pair.Right)]).Trim();
                if (!string.Equals(left, right, StringComparison.OrdinalIgnoreCase) && !GuideWork.HasHeader(other, left) && done.Add(left) && done.Add(right))
                    renamed.Columns.Add(new ArrangeColumn { Source = pair.Right, Header = left });
            }
            if (renamed.Columns.Count > 0)
                steps.Add(new GuideStep(PipelineStepKind.ArrangeColumns, renamed, PipelineWork.PortIn, steps.Count - 1));
            steps.Add(new GuideStep(PipelineStepKind.Templates, new TemplateDefinition
            {
                Columns = new List<TemplateColumn> { new TemplateColumn { Name = status, Kind = TemplateColumnKind.Fixed, FixedValue = "Only in the other file" } }
            }, PipelineWork.PortIn, steps.Count - 1));
            steps.Add(new GuideStep(PipelineStepKind.Append, new AppendSettings(), "In1", here).Read("In2", steps.Count - 1));
        }

        // ---------- plain words ----------

        public static string PairLabel(GuidePairOp op)
        {
            switch (op)
            {
                case GuidePairOp.Same: return "is the same as";
                case GuidePairOp.SameLoose: return "is the same, ignoring dashes and symbols";
                case GuidePairOp.SameNumber: return "is the same number as";
                case GuidePairOp.Contains: return "contains";
                case GuidePairOp.Within: return "is part of";
                case GuidePairOp.StartsWith: return "starts with";
                case GuidePairOp.AtLeast: return "is at least";
                default: return "is at most";
            }
        }

        public static string FillLabel(GuideFillKind kind)
        {
            switch (kind)
            {
                case GuideFillKind.Copy: return "the value of";
                case GuideFillKind.Total: return "the total of";
                case GuideFillKind.List: return "a list of every";
                case GuideFillKind.Count: return "how many rows match";
                case GuideFillKind.Average: return "the average of";
                case GuideFillKind.Smallest: return "the smallest";
                case GuideFillKind.Largest: return "the largest";
                default: return "a calculation with both files";
            }
        }

        public static string CompareLabel(GuideCompare compare)
        {
            switch (compare)
            {
                case GuideCompare.Report: return "All differences in one list";
                case GuideCompare.Changed: return "Rows whose values changed";
                case GuideCompare.OnlyHere: return "Rows missing from the other file";
                case GuideCompare.Unchanged: return "Rows that are the same in both";
                case GuideCompare.Several: return "Rows here that the other file has several times";
                case GuideCompare.OnlyThere: return "Rows only the other file has";
                case GuideCompare.InBoth: return "Rows here that the other file has too";
                default: return "Matching rows of both, side by side";
            }
        }

        public static string Describe(GuideTask task)
        {
            string file = task.Other == null || string.IsNullOrWhiteSpace(task.Other.Path) ? "another file" : Path.GetFileName(task.Other.Path);
            string by = task.Match == GuideMatch.Position ? " (row by row)" : task.Match == GuideMatch.Formula ? " (by my own formula)"
                : " (by " + string.Join(task.Match == GuideMatch.AnyPair ? " or " : " + ", task.Pairs.ConvertAll(p =>
                    p.Left == p.Right && p.Op == GuidePairOp.Same ? p.Left : p.Left + (p.Op == GuidePairOp.Same ? " = " : " " + PairLabel(p.Op) + " ") + p.Right).ToArray()) + ")";
            if (task.Kind == GuideTaskKind.AddRows)
                return "Add the " + (task.NewRowsOnly ? "new " : "") + "rows of " + file + (task.NewRowsOnly ? by : "");
            if (task.Kind == GuideTaskKind.Compare)
                return "Compare with " + file + by + ": " + CompareLabel(task.Compare).ToLowerInvariant();
            var parts = new List<string>();
            if (task.Fills.Count > 0)
                parts.Add("fill " + string.Join(", ", task.Fills.ConvertAll(DescribeFill).ToArray()));
            if (task.DropUnmatched)
                parts.Add("remove rows without a match");
            if (task.AddMissing)
                parts.Add("add the rows only it has");
            return "From " + file + by + ": " + string.Join("; ", parts.ToArray());
        }

        static string DescribeFill(GuideFill fill)
        {
            string value = fill.Kind == GuideFillKind.Calc ? GuideWork.DescribeCalc(fill.Calc)
                : FillLabel(fill.Kind) + (fill.Kind == GuideFillKind.Count ? "" : " " + fill.Column);
            if (fill.Kind == GuideFillKind.Copy)
                value = fill.Column;
            return fill.Name + (string.Equals(fill.Name, value, StringComparison.OrdinalIgnoreCase) ? "" : " with " + value) +
                (fill.When == GuideWhen.Empty ? " where empty" : fill.When == GuideWhen.If ? " on a condition" : "");
        }
    }
}
