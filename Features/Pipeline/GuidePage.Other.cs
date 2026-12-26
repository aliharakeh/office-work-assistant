using System;
using System.Collections.Generic;
using System.Data;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The questions that need a second file: fill columns, add rows, compare. See GuideFiles.cs for what they become.
    public partial class GuidePage
    {
        // ---------- the other file ----------

        // Null until the file can be read.
        DataTable RenderOther()
        {
            var file = _draft.Other;
            var pick = Row("The other file (B)");
            pick.Children.Add(PickButton(file == null ? "Choose a file..." : "Choose another file...", file == null, () =>
            {
                var path = BrowseExcel();
                if (path != null)
                    OpenOther(path, null);
            }));
            var source = _session.Source;
            if (source.Kind == GuideSourceKind.OneFile && SheetsOf(source.File.Path).Length > 1)
                pick.Children.Add(PickButton("Another sheet of the same file", false, () =>
                    OpenOther(source.File.Path, Array.Find(SheetsOf(source.File.Path), s => s != source.File.Sheet))));
            if (file != null && source.Kind == GuideSourceKind.OneFile && _index == 0 && GuideFiles.NeedsOther(_draft.Kind))
            {
                var swap = PickButton("Swap the two files", false, SwapFiles);
                swap.ToolTip = "Work on the other file instead, and read this one.";
                pick.Children.Add(swap);
            }
            Question.Children.Add(pick);
            if (file == null)
                return null;
            Question.Children.Add(Text(file.Path, HintBrush));
            var sheets = SheetsOf(file.Path);
            if (sheets.Length > 1)
            {
                Ask("Which sheet?");
                Question.Children.Add(Cards(sheets, s => s, file.Sheet, s => { file.Sheet = s; OtherChanged(); }));
            }
            // A ready-made option asks as little as possible.
            if (GuideCatalog.Find(_draft.Recipe) == null || file.HeaderRow != 1 || _askOtherHeader)
                AskHeaderRow(file.HeaderRow, n => { file.HeaderRow = n; _askOtherHeader = true; OtherChanged(); });
            else
            {
                var header = Row(null);
                header.Children.Add(SmallButton("Its column names are not in the first row...", () => { _askOtherHeader = true; ReshowTask(); }));
                Question.Children.Add(header);
            }
            DataTable other = null;
            try
            {
                Busy(() => other = _session.Other(file));
            }
            catch (Exception ex)
            {
                Question.Children.Add(Text(ex.Message, ErrorBrush));
            }
            return other;
        }

        void OpenOther(string path, string sheet)
        {
            var file = FirstSheet(path);
            if (file == null)
                return;
            if (sheet != null)
                file.Sheet = sheet;
            _draft.Other = file;
            _askOtherHeader = false;
            OtherChanged();
        }

        // The file and matching columns used last, so trying another option does not ask for them again.
        void Remember()
        {
            if (_draft == null || _draft.Other == null || !GuideFiles.UsesOther(_draft))
                return;
            _lastOther = PipelineWork.Clone(_draft.Other);
            // Options such as "Find the band" match in a way that suits no other one.
            var recipe = GuideCatalog.Find(_draft.Recipe);
            if (recipe != null && recipe.New(null).Pairs.Count > 0)
                return;
            if (_draft.Match == GuideMatch.AllPairs && _draft.Pairs.Count > 0 && _draft.Pairs.TrueForAll(p => p.Left.Length > 0 && p.Right.Length > 0))
                _lastPairs = PipelineWork.Clone(_draft.Pairs);
        }

        void Recall(DataTable input)
        {
            if (_lastOther == null || !GuideFiles.UsesOther(_draft))
                return;
            DataTable other;
            try
            {
                other = _session.Other(_lastOther);
            }
            catch (Exception)
            {
                // Moved or open somewhere else: ask for a file again.
                return;
            }
            _draft.Other = PipelineWork.Clone(_lastOther);
            if (_draft.Pairs.Count == 0 && _lastPairs.Count > 0 && _lastPairs.TrueForAll(p => GuideWork.IndexOf(input, p.Left) >= 0 && GuideWork.IndexOf(other, p.Right) >= 0))
                _draft.Pairs = PipelineWork.Clone(_lastPairs);
            if (_draft.Kind == GuideTaskKind.Lookup && _draft.Recipe.Length == 0 && _draft.Fills.Count == 0)
                _draft.Fills.Add(new GuideFill());
        }

        // Another table: answers about columns it does not have are asked again.
        void OtherChanged()
        {
            DataTable other = null;
            try
            {
                Busy(() => other = _session.Other(_draft.Other));
            }
            catch (Exception)
            {
                // Shown by the question.
            }
            _draft.Pairs.RemoveAll(p => GuideWork.IndexOf(other, p.Right) < 0);
            _draft.Maps.RemoveAll(p => GuideWork.IndexOf(other, p.Right) < 0);
            _draft.ComparePairs.RemoveAll(p => GuideWork.IndexOf(other, p.Right) < 0);
            _draft.CompareColumns.RemoveAll(n => GuideWork.IndexOf(other, n) < 0);
            if (GuideCatalog.Find(_draft.Recipe) != null)
            {
                // Its questions need their fill, so the column is asked again.
                if (_draft.Fills.Count > 1)
                    _draft.Fills.RemoveAll(f => GuideWork.IndexOf(other, f.Column) < 0);
                foreach (var fill in _draft.Fills)
                    if (GuideWork.IndexOf(other, fill.Column) < 0)
                        fill.Column = "";
            }
            else
                _draft.Fills.RemoveAll(f => f.Column.Length > 0 && GuideWork.IndexOf(other, f.Column) < 0);
            if (_draft.Recipe.Length == 0 && _draft.Kind == GuideTaskKind.Lookup && _draft.Fills.Count == 0)
                _draft.Fills.Add(new GuideFill());
            Remember();
            ChangedShape();
        }

        // The file worked on becomes the one that is read, and the other way round.
        void SwapFiles()
        {
            if (_session.Tasks.Count > (_isNew ? 0 : 1) &&
                MessageBox.Show(Window.GetWindow(this), "The other steps were made for the file you work on now, so they may need fixing. Swap the files?",
                    "Swap the two files", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            var file = _session.Source.File;
            _session.Source.File = _draft.Other;
            _draft.Other = file;
            _draft.Pairs = SwapPairs(_draft.Pairs);
            _draft.ComparePairs = SwapPairs(_draft.ComparePairs);
            _draft.Maps = SwapPairs(_draft.Maps);
            // These name columns of one side only.
            _draft.MatchFormula = "";
            _draft.CompareColumns.Clear();
            _draft.Fills.Clear();
            var recipe = GuideCatalog.Find(_draft.Recipe);
            if (recipe != null)
                _draft.Fills = recipe.New(null).Fills;
            if (!_pathChosen)
                _session.Save.Path = _session.Source.SuggestedOutput();
            if (!_nameTyped)
                _name = _session.Source.Name();
            TasksChanged(0);
            OtherChanged();
        }

        static List<GuidePair> SwapPairs(List<GuidePair> pairs)
        {
            return pairs.ConvertAll(p => new GuidePair
            {
                Left = p.Right,
                Right = p.Left,
                Op = p.Op == GuidePairOp.Contains ? GuidePairOp.Within : p.Op == GuidePairOp.Within ? GuidePairOp.Contains
                    : p.Op == GuidePairOp.AtLeast ? GuidePairOp.AtMost : p.Op == GuidePairOp.AtMost ? GuidePairOp.AtLeast
                    // Nothing says "is the start of".
                    : p.Op == GuidePairOp.StartsWith ? GuidePairOp.Within : p.Op
            });
        }

        // ---------- which rows belong together ----------

        // brief: only the columns, for a ready-made option.
        void RenderMatch(DataTable input, DataTable other, bool brief = false)
        {
            Ask(brief ? "Rows belong together when these columns match" : "Which rows of the two files belong together?");
            var shown = _draft.Match == GuideMatch.AnyPair ? GuideMatch.AllPairs : _draft.Match;
            if (!brief)
                Question.Children.Add(Cards(new[] { GuideMatch.AllPairs, GuideMatch.Position, GuideMatch.Formula }, m => m == GuideMatch.AllPairs
                ? "Rows with matching columns" : m == GuideMatch.Position ? "Row by row, in the same order" : "My own formula", shown,
                m => { _draft.Match = m; ChangedShape(); }));
            if (shown == GuideMatch.AllPairs)
            {
                if (_draft.Pairs.Count == 0)
                    _draft.Pairs.Add(GuideFiles.Suggest(input, other));
                foreach (var one in _draft.Pairs)
                {
                    var pair = one;
                    var row = Row("A");
                    row.Children.Add(ColumnBox(input, pair.Left, name => { pair.Left = name; ChangedShape(); }));
                    row.Children.Add(Pick((GuidePairOp[])Enum.GetValues(typeof(GuidePairOp)), GuideFiles.PairLabel, pair.Op, 200, op => { pair.Op = op; ChangedShape(); }));
                    row.Children.Add(Label("B"));
                    row.Children.Add(ColumnBox(other, pair.Right, name => { pair.Right = name; ChangedShape(); }));
                    if (_draft.Pairs.Count > 1)
                        row.Children.Add(SmallButton("Remove", () => { _draft.Pairs.Remove(pair); ChangedShape(); }));
                    Question.Children.Add(row);
                }
                var add = Row(null);
                add.Children.Add(SmallButton("+ Another pair of columns", () => { _draft.Pairs.Add(new GuidePair()); ChangedShape(); }));
                Question.Children.Add(add);
                if (_draft.Pairs.Count > 1)
                    Question.Children.Add(Cards(new[] { GuideMatch.AllPairs, GuideMatch.AnyPair }, m => m == GuideMatch.AllPairs ? "All pairs must match" : "One matching pair is enough",
                        _draft.Match, m => { _draft.Match = m; ChangedShape(); }));
            }
            else if (shown == GuideMatch.Formula)
                RenderFormulaBox(GuideFiles.Joint(input, other), _draft.MatchFormula, t => _draft.MatchFormula = t,
                    "True when a row here ($1_) and a row of the other file ($2_) belong together, for example LEFT($1_Code, 3) == $2_Group. Click a column to put it in.");
            string info = null;
            try
            {
                Busy(() => info = GuideFiles.MatchInfo(_draft, input, other));
            }
            catch (Exception ex)
            {
                Question.Children.Add(Text(ex.Message, ErrorBrush));
            }
            if (info != null)
                Question.Children.Add(Text(info, HintBrush));
        }

        // ---------- fill columns ----------

        void RenderLookup(DataTable input)
        {
            var other = RenderOther();
            if (other == null)
                return;
            RenderMatch(input, other);
            var joint = GuideFiles.Joint(input, other);
            for (var i = 0; i < _draft.Fills.Count; i++)
                RenderFill(input, other, joint, _draft.Fills[i], i);
            var add = Row(null);
            add.Children.Add(SmallButton(_draft.Fills.Count == 0 ? "+ Fill a column" : "+ Fill another column", () => { _draft.Fills.Add(new GuideFill()); ChangedShape(); }));
            add.Children.Add(SmallButton("+ Every column this file does not have", () => { GuideFiles.AddMissingColumns(_draft, input, other); ChangedShape(); }));
            Question.Children.Add(add);

            if (_draft.Match != GuideMatch.Position && _draft.Fills.Exists(f => f.Kind == GuideFillKind.Copy || f.Kind == GuideFillKind.Calc))
            {
                Ask("When several rows of the other file match");
                Question.Children.Add(Cards(new[] { false, true }, x => x ? "Use the last one" : "Use the first one", _draft.UseLast, x => { _draft.UseLast = x; Changed(); }));
            }
            Ask("What about rows only one file has?");
            Question.Children.Add(Tick("Remove rows here that have no match", _draft.DropUnmatched, on => { _draft.DropUnmatched = on; Changed(); }));
            if (!_session.Source.PerFile)
                Question.Children.Add(Tick("Add the rows that only the other file has", _draft.AddMissing, on => { _draft.AddMissing = on; Changed(); }));
        }

        void RenderFill(DataTable input, DataTable other, DataTable joint, GuideFill fill, int index)
        {
            Ask("Column " + (index + 1).ToString() + (fill.Name.Length == 0 ? "" : ": " + fill.Name));
            var to = Row("Fill");
            var targets = new ComboBox { Width = 250, Margin = new Thickness(0, 0, 8, 6) };
            targets.Items.Add("+ A new column");
            for (var i = 0; i < input.Columns.Count; i++)
                targets.Items.Add(ColumnLabel(input, i));
            targets.SelectedIndex = fill.IsNew ? 0 : GuideWork.IndexOf(input, fill.Target) + 1;
            targets.SelectionChanged += (s, e) =>
            {
                fill.IsNew = targets.SelectedIndex == 0;
                fill.Target = targets.SelectedIndex > 0 ? ExcelColumns.StableName(input, targets.SelectedIndex - 1) : "";
                ChangedShape();
            };
            to.Children.Add(targets);
            if (fill.IsNew)
            {
                to.Children.Add(Label("named"));
                to.Children.Add(TextField(fill.NewHeader, 160, t => { fill.NewHeader = t; Changed(); }));
            }
            to.Children.Add(SmallButton("Remove", () => { _draft.Fills.Remove(fill); ChangedShape(); }));
            Question.Children.Add(to);

            var with = Row("with");
            with.Children.Add(Pick((GuideFillKind[])Enum.GetValues(typeof(GuideFillKind)), GuideFiles.FillLabel, fill.Kind, 200, k => { fill.Kind = k; ChangedShape(); }));
            if (fill.Kind != GuideFillKind.Calc && fill.Kind != GuideFillKind.Count)
                with.Children.Add(ColumnBox(other, fill.Column, name =>
                {
                    fill.Column = name;
                    // The likely target, until one is picked or typed.
                    if (fill.IsNew && fill.NewHeader.Trim().Length == 0)
                    {
                        string header = ExcelFile.Header(other.Columns[GuideWork.IndexOf(other, name)]).Trim();
                        fill.IsNew = !GuideWork.HasHeader(input, header);
                        if (fill.IsNew)
                            fill.NewHeader = header;
                        else
                            fill.Target = header;
                    }
                    ChangedShape();
                }));
            Question.Children.Add(with);
            if (fill.Kind == GuideFillKind.Calc)
                RenderCalcBody(joint, fill.Calc);

            var when = Row("when");
            var choices = new List<GuideWhen> { GuideWhen.Always, GuideWhen.If };
            if (!fill.IsNew)
                choices.Insert(1, GuideWhen.Empty);
            else if (fill.When == GuideWhen.Empty)
                fill.When = GuideWhen.Always;
            when.Children.Add(Pick(choices, w => w == GuideWhen.Always ? "the row has a match" : w == GuideWhen.Empty ? "it matches and the cell is empty" : "it matches and a condition is true",
                fill.When, 230, w => { fill.When = w; ChangedShape(); }));
            when.Children.Add(Label("without a match"));
            var without = new List<GuideNoMatch> { GuideNoMatch.Keep, GuideNoMatch.Clear, GuideNoMatch.Text };
            if (fill.NoMatch == GuideNoMatch.Formula)
                without.Add(GuideNoMatch.Formula);
            when.Children.Add(Pick(without, n => n == GuideNoMatch.Keep
                ? (fill.IsNew ? "leave it empty" : "keep what is there") : n == GuideNoMatch.Clear ? "empty the cell" : n == GuideNoMatch.Formula ? "use a formula" : "show a text", fill.NoMatch, 140,
                n => { if (n != fill.NoMatch) fill.NoMatchText = ""; fill.NoMatch = n; ChangedShape(); }));
            if (fill.NoMatch == GuideNoMatch.Text || fill.NoMatch == GuideNoMatch.Formula)
                when.Children.Add(TextField(fill.NoMatchText, 120, t => { fill.NoMatchText = t; Changed(); }));
            Question.Children.Add(when);
            if (fill.When == GuideWhen.If)
                RenderTests(joint, fill.Tests, fill.MatchAll, all => fill.MatchAll = all);
        }

        // ---------- add rows ----------

        void RenderAddRows(DataTable input)
        {
            var other = RenderOther();
            if (other == null)
                return;
            Ask("Which of its rows?");
            Question.Children.Add(Cards(new[] { false, true }, x => x ? "Only rows that are not here yet" : "All of them", _draft.NewRowsOnly,
                x => { _draft.NewRowsOnly = x; ChangedShape(); }));
            if (_draft.NewRowsOnly)
                RenderMatch(input, other);
            Ask("Which columns go together?");
            Question.Children.Add(Cards(new[] { true, false }, x => x ? "The ones with the same name" : "I will choose", _draft.AllColumns, x =>
            {
                _draft.AllColumns = x;
                if (!x && _draft.Maps.Count == 0)
                    foreach (var name in GuideFiles.Shared(input, other, new List<GuidePair>()))
                        _draft.Maps.Add(new GuidePair { Left = name, Right = name });
                ChangedShape();
            }));
            if (!_draft.AllColumns)
                RenderPairs(input, other, _draft.Maps, "Into", "comes", "+ Another column");
            Question.Children.Add(Tick("Also keep the other file's columns that this file does not have", _draft.KeepExtra, on => { _draft.KeepExtra = on; Changed(); }));
        }

        void RenderPairs(DataTable input, DataTable other, List<GuidePair> pairs, string before, string between, string more)
        {
            foreach (var one in pairs)
            {
                var pair = one;
                var row = Row(before);
                row.Children.Add(ColumnBox(input, pair.Left, name => { pair.Left = name; Changed(); }));
                row.Children.Add(Label(between));
                row.Children.Add(ColumnBox(other, pair.Right, name => { pair.Right = name; Changed(); }));
                row.Children.Add(SmallButton("Remove", () => { pairs.Remove(pair); ChangedShape(); }));
                Question.Children.Add(row);
            }
            var add = Row(null);
            add.Children.Add(SmallButton(more, () => { pairs.Add(new GuidePair()); ChangedShape(); }));
            Question.Children.Add(add);
        }

        // ---------- compare ----------

        void RenderCompare(DataTable input)
        {
            var other = RenderOther();
            if (other == null)
                return;
            RenderMatch(input, other);
            Ask("What do you want to see?");
            var choices = new List<GuideCompare>((GuideCompare[])Enum.GetValues(typeof(GuideCompare)));
            if (_session.Source.PerFile)
            {
                choices.Remove(GuideCompare.Report);
                if (_draft.Compare == GuideCompare.Report)
                    _draft.Compare = GuideCompare.Changed;
            }
            Question.Children.Add(Cards(choices, GuideFiles.CompareLabel, _draft.Compare, x => { _draft.Compare = x; ChangedShape(); }));
            if (!GuideFiles.ComparesValues(_draft.Compare))
                return;
            Ask("Which values should be compared?");
            Question.Children.Add(Cards(new[] { true, false }, x => x ? "Every column both files have" : "Only some of them", _draft.AllColumns,
                x => { _draft.AllColumns = x; ChangedShape(); }));
            if (!_draft.AllColumns)
            {
                var shared = GuideFiles.Shared(input, other, _draft.Match == GuideMatch.AllPairs || _draft.Match == GuideMatch.AnyPair ? _draft.Pairs : new List<GuidePair>());
                _draft.CompareColumns.RemoveAll(n => !shared.Contains(n));
                Question.Children.Add(TickList(shared, n => ColumnLabel(input, GuideWork.IndexOf(input, n)), n => _draft.CompareColumns.Contains(n), (n, on) =>
                {
                    _draft.CompareColumns.Remove(n);
                    if (on)
                        _draft.CompareColumns.Add(n);
                    Changed();
                }));
            }
            RenderPairs(input, other, _draft.ComparePairs, "Also", "with", "+ Columns with different names");
            var ignore = Row("Ignore number differences up to");
            ignore.Children.Add(TextField(_draft.Tolerance, 70, t => { _draft.Tolerance = t; Changed(); }));
            ignore.Children.Add(Label("(blank = none)"));
            Question.Children.Add(ignore);
            if (_draft.Compare == GuideCompare.Unchanged)
                return;
            Question.Children.Add(Tick("Show how much numbers differ", _draft.ShowDifference, on => { _draft.ShowDifference = on; Changed(); }));
            if (_draft.Compare == GuideCompare.Report)
                Question.Children.Add(Tick("Also list the rows that are the same", _draft.ShowSame, on => { _draft.ShowSame = on; Changed(); }));
        }
    }
}
