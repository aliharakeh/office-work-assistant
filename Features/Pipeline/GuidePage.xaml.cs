using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;
using OfficeWorkAssistant.Features.LoadFolder;
using Forms = System.Windows.Forms;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // Guided mode: asks what to do and builds the pipeline from the answers (GuideWork.cs). This file holds the
    // flow: the step list, file, menu, save and review. GuidePage.Questions.cs holds the question for each task.
    public partial class GuidePage : Page
    {
        enum View
        {
            File,
            Menu,
            Task,
            Save,
            Review
        }

        static readonly Brush CardBorder = Frozen(0xDD, 0xE3, 0xE8);
        static readonly Brush OpenBorder = Frozen(0x1E, 0x88, 0xE5);
        static readonly Brush OpenFill = Frozen(0xE3, 0xF2, 0xFD);
        static readonly Brush ErrorBrush = Frozen(0xC6, 0x28, 0x28);
        static readonly Brush TitleBrush = Frozen(0x37, 0x47, 0x4F);
        static readonly Brush HintBrush = Frozen(0x75, 0x75, 0x75);

        // Opens the pipeline on the Builder canvas; the path is its saved file, or null. False when the user kept
        // what is there.
        public Func<PipelineDefinition, string, bool> OpenInBuilder;

        readonly DispatcherTimer _timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(350) };
        GuideSession _session = new GuideSession();
        View _view = View.File;
        // The task being answered: a copy, so leaving it changes nothing.
        GuideTask _draft;
        int _index;
        bool _isNew;
        bool _draftChanged;

        // Sheet names by file.
        readonly Dictionary<string, string[]> _sheets = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        string _firstInFolder;
        // The start was two files: what to do with both is offered first.
        bool _twoFiles;
        // The other file and matching columns used last.
        LoadStepSettings _lastOther;
        List<GuidePair> _lastPairs = new List<GuidePair>();
        bool _askOtherHeader;
        // The user picked the output file, so a new input file no longer changes it.
        bool _pathChosen;
        string _name = "";
        bool _nameTyped;
        bool _dirty;
        string _savedPath;
        DateTime _savedTime;

        public GuidePage()
        {
            InitializeComponent();
            ExcelGrid.Hook(Preview);
            // Dates read the same here as in the answers.
            Preview.AutoGeneratingColumn += (s, e) =>
            {
                var column = e.Column as DataGridTextColumn;
                var binding = column == null ? null : column.Binding as Binding;
                if (binding != null)
                    binding.Converter = new CellText();
            };
            _timer.Tick += (s, e) => ShowDraft();
            Loaded += (s, e) =>
            {
                var window = Window.GetWindow(this);
                if (window != null)
                    window.Title = "Office Work Assistant";
            };
            ShowFile();
        }

        sealed class CellText : IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
            {
                return ExpressionEngine.ToText(value);
            }

            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            {
                throw new NotSupportedException();
            }
        }

        public bool CanClose()
        {
            return !_dirty || _session.Tasks.Count == 0 ||
                MessageBox.Show(Window.GetWindow(this), "The steps you built in Guided mode are not saved. Close without saving them?",
                    "Guided mode", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;
        }

        void StartOver_Click(object sender, RoutedEventArgs e)
        {
            if ((_session.Tasks.Count > 0 || _draft != null) &&
                MessageBox.Show(Window.GetWindow(this), "Forget these answers and begin again?", "Start over",
                    MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            _session = new GuideSession();
            _sheets.Clear();
            _pathChosen = _twoFiles = _nameTyped = _dirty = false;
            _name = "";
            _savedPath = null;
            CloseDraft();
            _lastOther = null;
            _lastPairs.Clear();
            ForgetSearch();
            ShowFile();
            SetStatus("Choose what you want to work with.");
        }

        // ---------- the step list ----------

        void RefreshSteps()
        {
            StepList.Children.Clear();
            var source = _session.Source;
            StepList.Children.Add(StepCard(source.Kind == GuideSourceKind.OneFile ? "Your file" : "Your files", source.Describe(),
                source.Check() == null ? _session.Problem(0) : null, _view == View.File, () => Leave(ShowFile), null,
                GuidePictures.Icon(source.Kind == GuideSourceKind.Folder ? "folder" : source.Kind == GuideSourceKind.Files ? "files" : _twoFiles ? "two" : "file")));
            if (_session.Table(0) == null)
                return;
            for (var i = 0; i < _session.Tasks.Count; i++)
            {
                int index = i;
                var tools = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 0) };
                var up = SmallButton("Up", () => Leave(() => Move(index, -1)));
                up.IsEnabled = _session.CanMove(i, -1);
                var down = SmallButton("Down", () => Leave(() => Move(index, 1)));
                down.IsEnabled = _session.CanMove(i, 1);
                tools.Children.Add(up);
                tools.Children.Add(down);
                tools.Children.Add(SmallButton("Remove", () => Remove(index)));
                StepList.Children.Add(StepCard((i + 1).ToString(CultureInfo.InvariantCulture) + ". " + TaskTitle(_session.Tasks[i]),
                    GuideWork.Describe(_session.Tasks[i]), _session.Problem(i + 1), _view == View.Task && !_isNew && _index == i,
                    () => Leave(() => EditTask(index)), tools, GuidePictures.Icon(_session.Tasks[i]), Picture(_session.Tasks[i], 36)));
            }
            if (_view == View.Task && _isNew)
                StepList.Children.Add(StepCard("New step", TaskTitle(_draft), null, true, null, null, GuidePictures.Icon(_draft)));
            StepList.Children.Add(StepCard("Add a step", "Do something with the rows or columns.", null, _view == View.Menu, () => Leave(ShowMenu), null, GuidePictures.Icon("add")));
            StepList.Children.Add(StepCard("Where the result goes", DescribeSave(), null, _view == View.Save, () => Leave(ShowSave), null, GuidePictures.Icon("save")));
            StepList.Children.Add(StepCard("Review and run", "Save it, run it, or open it in Builder.", null, _view == View.Review, () => Leave(ShowReview), null, GuidePictures.Icon("run")));
        }

        string DescribeSave()
        {
            var save = _session.Save;
            if (save.Mode == SaveStepMode.UpdateSheet)
                return _session.Source.Kind == GuideSourceKind.OneFile ? "Back into the original sheet" : "Back into the original files";
            if (string.IsNullOrWhiteSpace(save.Path))
                return "Not chosen yet";
            if (_session.Source.PerFile)
                return "A new file for each one, named like " + Path.GetFileNameWithoutExtension(save.Path) + "-<file name>.xlsx";
            return (save.Mode == SaveStepMode.NewSheet ? "New sheet \"" + save.SheetName + "\" in " : "New file ") + Path.GetFileName(save.Path);
        }

        // The picture of a ready-made option. None once every question is shown: the answers may do something else.
        static Image Picture(GuideTask task, double height)
        {
            return task.Advanced != null || GuideCatalog.Find(task.Recipe) == null ? null : GuidePictures.Create(task.Recipe, height);
        }

        static Border StepCard(string title, string text, string problem, bool open, Action click, UIElement tools, Geometry icon, Image picture = null)
        {
            var panel = new StackPanel();
            panel.Children.Add(new TextBlock { Text = title, FontWeight = FontWeights.SemiBold, Foreground = TitleBrush, TextWrapping = TextWrapping.Wrap });
            panel.Children.Add(new TextBlock { Text = text, FontSize = 11, Foreground = HintBrush, TextWrapping = TextWrapping.Wrap });
            if (picture != null)
            {
                picture.Margin = new Thickness(0, 4, 0, 2);
                panel.Children.Add(picture);
            }
            if (problem != null)
                panel.Children.Add(new TextBlock { Text = "Needs fixing: " + problem, FontSize = 11, Foreground = ErrorBrush, TextWrapping = TextWrapping.Wrap });
            if (tools != null)
                panel.Children.Add(tools);
            var row = new DockPanel();
            var glyph = GuidePictures.Glyph(icon, 20);
            glyph.Margin = new Thickness(0, 0, 8, 0);
            glyph.VerticalAlignment = VerticalAlignment.Top;
            row.Children.Add(glyph);
            row.Children.Add(panel);
            var card = new Border
            {
                Child = row,
                Margin = new Thickness(0, 0, 0, 6),
                Padding = new Thickness(8, 6, 8, 6),
                BorderThickness = new Thickness(2),
                CornerRadius = new CornerRadius(4),
                Background = open ? OpenFill : Brushes.White,
                BorderBrush = problem != null ? ErrorBrush : open ? OpenBorder : CardBorder
            };
            if (click != null)
            {
                card.Cursor = Cursors.Hand;
                card.MouseLeftButtonUp += (s, e) => click();
            }
            return card;
        }

        void Move(int index, int by)
        {
            var task = _session.Tasks[index];
            _session.Tasks.RemoveAt(index);
            _session.Tasks.Insert(index + by, task);
            TasksChanged(Math.Min(index, index + by) + 1);
            ShowMenu();
        }

        void Remove(int index)
        {
            if (MessageBox.Show(Window.GetWindow(this), "Remove this step?\n\n" + GuideWork.Describe(_session.Tasks[index]), "Remove step",
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            CloseDraft();
            _session.Tasks.RemoveAt(index);
            TasksChanged(index + 1);
            ShowMenu();
        }

        void TasksChanged(int from)
        {
            _dirty = true;
            Busy(() => _session.Refresh(from));
            // Say so rather than quietly picking another place to save.
            if (_session.Save.Mode == SaveStepMode.UpdateSheet && _session.Result != null && _session.CheckSave() != null)
                SetStatus(_session.CheckSave());
        }

        // Before showing something else: keep a finished answer, and ask before dropping an unfinished one.
        void Leave(Action next)
        {
            if (_draft != null && _draftChanged)
            {
                string problem;
                if (TryDraft(out problem) != null)
                    CommitDraft();
                else if (MessageBox.Show(Window.GetWindow(this), "This step is not finished: " + problem + "\n\nLeave without keeping the change?",
                    "Unfinished step", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                    return;
            }
            CloseDraft();
            next();
        }

        void CloseDraft()
        {
            _timer.Stop();
            Remember();
            _draft = null;
            _draftChanged = false;
        }

        // ---------- your files ----------

        enum Start
        {
            One,
            Files,
            Folder,
            Two
        }

        void ShowFile()
        {
            Begin(View.File, "What do you want to work with?", null);
            var source = _session.Source;
            var start = source.Kind == GuideSourceKind.Files ? Start.Files : source.Kind == GuideSourceKind.Folder ? Start.Folder : _twoFiles ? Start.Two : Start.One;
            Question.Children.Add(Cards(new[] { Start.One, Start.Files, Start.Folder, Start.Two }, x => x == Start.One ? "One Excel file"
                : x == Start.Files ? "Several Excel files" : x == Start.Folder ? "All Excel files in a folder" : "Two Excel files", start, x =>
                {
                    _twoFiles = x == Start.Two;
                    source.Kind = x == Start.Files ? GuideSourceKind.Files : x == Start.Folder ? GuideSourceKind.Folder : GuideSourceKind.OneFile;
                    SourceChanged();
                }, x => x == Start.One ? "file" : x == Start.Files ? "files" : x == Start.Folder ? "folder" : "two"));
            if (source.Kind == GuideSourceKind.OneFile)
                RenderOneFile(source.File);
            else
                RenderManyFiles(source);
            if (_session.Table(0) != null)
            {
                    AddButton(_session.Tasks.Count == 0 ? "Next: what to do" : "Done", true, ShowMenu);
            }
            // Nothing chosen yet is not a mistake.
            if (source.Check() != null)
                ShowTable(null, source.Check());
            else
                ShowPosition(0, "Your data");
        }

        void RenderOneFile(LoadStepSettings file)
        {
            bool chosen = !string.IsNullOrWhiteSpace(file.Path);
            var pick = Row(_twoFiles ? "File A, the one you work on" : null);
            pick.Children.Add(PickButton(chosen ? "Choose another file..." : "Choose a file...", !chosen, () =>
            {
                var path = BrowseExcel();
                if (path != null)
                    OpenFile(path);
            }));
            if (chosen)
                pick.Children.Add(Label(file.Path));
            Question.Children.Add(pick);
            if (!chosen)
                return;
            var sheets = SheetsOf(file.Path);
            if (sheets.Length > 1)
            {
                Ask("Which sheet?");
                Question.Children.Add(Cards(sheets, x => x, file.Sheet, x => { file.Sheet = x; SourceChanged(); }));
            }
            AskHeaderRow(file.HeaderRow, n => { file.HeaderRow = n; SourceChanged(); });
            if (!_twoFiles)
                return;
            var second = Row("File B, the other one");
            second.Children.Add(PickButton(_lastOther == null ? "Choose a file..." : "Choose another file...", _lastOther == null, () =>
            {
                var path = BrowseExcel();
                if (path != null)
                    OpenSecond(path);
            }));
            if (_lastOther != null)
                second.Children.Add(Label(_lastOther.Path));
            second.Margin = new Thickness(0, 10, 0, 2);
            Question.Children.Add(second);
            if (_lastOther == null)
                return;
            var others = SheetsOf(_lastOther.Path);
            if (others.Length > 1)
            {
                Ask("Which sheet of B?");
                Question.Children.Add(Cards(others, x => x, _lastOther.Sheet, x => _lastOther.Sheet = x));
            }
        }

        void OpenSecond(string path)
        {
            var file = FirstSheet(path);
            if (file == null)
                return;
            _lastOther = file;
            _lastPairs.Clear();
            ShowFile();
        }

        void RenderManyFiles(GuideSource source)
        {
            var many = source.Many;
            if (source.Kind == GuideSourceKind.Files)
            {
                foreach (var one in source.Paths)
                {
                    var path = one;
                    var row = new DockPanel { Margin = new Thickness(0, 0, 0, 2) };
                    var remove = SmallButton("Remove", () => { source.Paths.Remove(path); SourceChanged(); });
                    DockPanel.SetDock(remove, Dock.Right);
                    row.Children.Add(remove);
                    row.Children.Add(new TextBlock { Text = path, ToolTip = path, TextTrimming = TextTrimming.CharacterEllipsis, VerticalAlignment = VerticalAlignment.Center });
                    Question.Children.Add(row);
                }
                var add = Row(null);
                add.Children.Add(PickButton(source.Paths.Count == 0 ? "Choose files..." : "Add more files...", source.Paths.Count == 0, () =>
                {
                    var dialog = new OpenFileDialog { Filter = ExcelFilter, Title = "Choose the Excel files (hold Ctrl to pick several)", Multiselect = true };
                    if (dialog.ShowDialog(Window.GetWindow(this)) == true)
                        AddFiles(dialog.FileNames);
                }));
                Question.Children.Add(add);
            }
            else
            {
                bool chosen = !string.IsNullOrWhiteSpace(many.Folder);
                var pick = Row(null);
                pick.Children.Add(PickButton(chosen ? "Choose another folder..." : "Choose a folder...", !chosen, () =>
                {
                    using (var dialog = new Forms.FolderBrowserDialog { Description = "The folder with the Excel files", SelectedPath = many.Folder ?? "", ShowNewFolderButton = false })
                        if (dialog.ShowDialog() == Forms.DialogResult.OK)
                            OpenFolder(dialog.SelectedPath);
                }));
                if (chosen)
                    pick.Children.Add(Label(many.Folder));
                Question.Children.Add(pick);
                Question.Children.Add(Tick("Also look in its subfolders", many.IncludeSubfolders, on => { many.IncludeSubfolders = on; SourceChanged(); }));
            }
            if (source.Check() != null)
                return;

            Ask("What should happen with them?");
            Question.Children.Add(Cards(new[] { LoadFolderOutput.PerFile, LoadFolderOutput.Stacked }, x => x == LoadFolderOutput.PerFile
                ? "Do the same work on each file" : "Put all their rows into one table", many.Output, x => { many.Output = x; SourceChanged(); },
                x => x == LoadFolderOutput.PerFile ? "each" : "together"));
            Question.Children.Add(Text(many.Output == LoadFolderOutput.PerFile ? "Every file gets its own result."
                : "Columns are matched by their names. You get one result.", HintBrush));
            if (many.Output == LoadFolderOutput.Stacked)
                Question.Children.Add(Tick("Add a column that says which file each row came from", !string.IsNullOrEmpty(many.SourceHeader),
                    on => { many.SourceHeader = on ? "File" : ""; SourceChanged(); }));

            Ask("Which sheet of each file?");
            // Names from the first file; the others are expected to look alike.
            var choices = new List<string> { "", "*" };
            string first = source.Kind == GuideSourceKind.Files ? source.Paths[0] : _firstInFolder;
            var sheets = first == null ? new string[0] : SheetsOf(first);
            if (sheets.Length > 1)
                choices.InsertRange(1, sheets);
            string current = many.Sheets == LoadFolderSheets.All ? "*" : many.Sheets == LoadFolderSheets.Named ? many.Sheet : "";
            if (!choices.Contains(current))
                choices.Insert(1, current);
            Question.Children.Add(Cards(choices, x => x == "" ? "The first one" : x == "*" ? "Every sheet" : "\"" + x + "\"", current, x =>
            {
                many.Sheets = x == "" ? LoadFolderSheets.First : x == "*" ? LoadFolderSheets.All : LoadFolderSheets.Named;
                many.Sheet = x == "*" ? "" : x;
                SourceChanged();
            }));
            AskHeaderRow(many.HeaderRow, n => { many.HeaderRow = n; SourceChanged(); });
            Question.Children.Add(Tick("Skip files that cannot be read", many.SkipFailed, on => { many.SkipFailed = on; SourceChanged(); }));
        }

        void AskHeaderRow(int current, Action<int> set)
        {
            Ask("Where are the column names?");
            Question.Children.Add(Cards(new[] { 1, 2, 0 }, n => n == 1 ? "In the first row" : n == 0 ? "There are none" : "In another row",
                current > 1 ? 2 : current, set, n => n == 1 ? "header" : n == 0 ? "noheader" : "headerlower"));
            if (current > 1)
                Question.Children.Add(HeaderRowBox(current, set));
        }

        // Used on a click, not while typing: 12 starts with 1.
        FrameworkElement HeaderRowBox(int current, Action<int> set)
        {
            int number = current;
            var row = Row("Row number");
            row.Children.Add(NumberBox(number, 1, 1048576, n => number = n));
            row.Children.Add(SmallButton("Use this row", () => set(number)));
            return row;
        }

        const string ExcelFilter = "Excel files (*.xlsx;*.xlsm)|*.xlsx;*.xlsm";

        string BrowseExcel()
        {
            var dialog = new OpenFileDialog { Filter = ExcelFilter, Title = "Choose the Excel file" };
            return dialog.ShowDialog(Window.GetWindow(this)) == true ? dialog.FileName : null;
        }

        Button PickButton(string text, bool primary, Action click)
        {
            var button = new Button { Content = text, Style = (Style)FindResource(primary ? "PrimaryButton" : "BarButton"), Margin = new Thickness(0, 0, 10, 6) };
            button.Click += (s, e) => click();
            return button;
        }

        // Read once per file: opening a workbook is slow. Empty when it cannot be read.
        string[] SheetsOf(string path)
        {
            string[] sheets;
            if (_sheets.TryGetValue(path, out sheets))
                return sheets;
            try
            {
                Busy(() => sheets = ExcelFile.Load(path, null, 1).Sheets);
            }
            catch (Exception)
            {
                // Loading the file says why.
                return new string[0];
            }
            _sheets[path] = sheets;
            return sheets;
        }

        // The file's first sheet, or null after telling why it cannot be opened.
        LoadStepSettings FirstSheet(string path)
        {
            try
            {
                ExcelLoadResult found = null;
                Busy(() => found = ExcelFile.Load(path, null, 1));
                _sheets[path] = found.Sheets;
                return new LoadStepSettings { Path = path, Sheet = found.Sheet };
            }
            catch (Exception ex)
            {
                MessageBox.Show(Window.GetWindow(this), ex.Message, "Could not open file", MessageBoxButton.OK, MessageBoxImage.Error);
                return null;
            }
        }

        void OpenFile(string path)
        {
            var file = FirstSheet(path);
            if (file == null)
                return;
            _session.Source.File = file;
            SourceChanged();
        }

        void AddFiles(string[] paths)
        {
            if (_session.Source.Paths.Count == 0 && _session.Tasks.Count == 0)
                _session.Source.Many.Output = LoadFolderOutput.PerFile;
            foreach (var path in paths)
                if (!_session.Source.Paths.Exists(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase)))
                    _session.Source.Paths.Add(path);
            SourceChanged();
        }

        void OpenFolder(string path)
        {
            if (string.IsNullOrWhiteSpace(_session.Source.Many.Folder) && _session.Tasks.Count == 0)
                _session.Source.Many.Output = LoadFolderOutput.PerFile;
            _session.Source.Many.Folder = path;
            SourceChanged();
        }

        void SourceChanged()
        {
            var source = _session.Source;
            if (!_pathChosen)
                _session.Save.Path = source.SuggestedOutput();
            if (!_nameTyped)
                _name = source.Name();
            if (_session.Save.Mode == SaveStepMode.NewSheet && source.PerFile)
                _session.Save.Mode = SaveStepMode.NewFile;
            _firstInFolder = null;
            if (source.Kind == GuideSourceKind.Folder && source.Check() == null)
            {
                try
                {
                    var paths = LoadFolderWork.Paths(null, source.Many);
                    _firstInFolder = paths.Count == 0 ? null : paths[0];
                }
                catch (Exception)
                {
                    // Loading the folder says why.
                }
            }
            TasksChanged(0);
            Later(ShowFile);
        }

        // ---------- one task (the menu is in GuidePage.Menu.cs) ----------

        void EditTask(int index)
        {
            _draft = _session.Tasks[index].Copy();
            _index = index;
            _isNew = false;
            _openLooks.Clear();
            ShowTask();
        }

        void ShowTask()
        {
            var input = GuideSession.View(_session.Table(_index));
            var recipe = _draft.Advanced == null ? GuideCatalog.Find(_draft.Recipe) : null;
            Begin(View.Task, recipe != null ? GuideCatalog.Label(recipe.Group) + ": " + recipe.Title : TaskQuestion(_draft.Kind), recipe == null ? null : recipe.Hint);
            if (input == null)
            {
                Question.Children.Add(Text("Fix the step before this one first: " + _session.Problem(_index), ErrorBrush));
                ShowTable(null, "No result yet");
                return;
            }
            var picture = Picture(_draft, 48);
            if (picture != null)
            {
                picture.Margin = new Thickness(0, 0, 0, 10);
                Question.Children.Add(picture);
            }
            RenderTask(input);
            // These answers can take several steps.
            if (_draft.Advanced == null && GuideCatalog.Find(_draft.Recipe) != null)
                AddButton("All options...", false, () => { _draft.Recipe = ""; ChangedShape(); });
            else if (!GuideFiles.NeedsOther(_draft.Kind) && _draft.Kind != GuideTaskKind.Highlight)
                AddButton("Full editor...", false, OpenFullEditor);
            AddButton("Cancel", false, () => { CloseDraft(); ShowMenu(); });
            AddButton(_isNew ? "Add this step" : "Keep the change", true, () =>
            {
                string problem;
                if (TryDraft(out problem) == null)
                {
                    Problem.Text = problem;
                    return;
                }
                CommitDraft();
                CloseDraft();
                ForgetSearch();
                ShowMenu();
            });
            ShowDraft();
        }

        DataTable TryDraft(out string problem)
        {
            string found = null;
            DataTable table = null;
            Busy(() => table = _session.Try(_index, _draft, out found));
            problem = found;
            return table;
        }

        void CommitDraft()
        {
            if (_isNew)
                _session.Tasks.Insert(_index, _draft);
            else
                _session.Tasks[_index] = _draft;
            TasksChanged(_index + 1);
            SetStatus(GuideWork.Describe(_draft) + ".");
        }

        // An answer changed: show what it does a moment after the last change.
        void Changed()
        {
            _draftChanged = true;
            _timer.Stop();
            _timer.Start();
        }

        // An answer changed which questions are asked. Later, because the control that asked is still busy.
        void ChangedShape()
        {
            Changed();
            ReshowTask();
        }

        void ReshowTask()
        {
            var draft = _draft;
            Later(() =>
            {
                if (_draft == null || _draft != draft)
                    return;
                var offset = QuestionScroll.VerticalOffset;
                ShowTask();
                QuestionScroll.ScrollToVerticalOffset(offset);
            });
        }

        void ShowDraft()
        {
            _timer.Stop();
            if (_draft == null)
                return;
            string problem;
            var before = GuideSession.View(_session.Table(_index));
            var result = TryDraft(out problem);
            var table = GuideSession.View(result);
            if (table == null)
            {
                Problem.Text = _draftChanged ? problem : "";
                ShowTable(_session.Table(_index), "Before this step");
                return;
            }
            Problem.Text = "";
            ShowTable(result, "With this step" + (table.Rows.Count == before.Rows.Count ? "" :
                " (" + Count(before.Rows.Count, "row") + " before)"));
            // A new column is at the far right.
            if ((_draft.Kind == GuideTaskKind.Calculate || _draft.Kind == GuideTaskKind.Lookup) && table.Rows.Count > 0 && Preview.Columns.Count > 0)
                Later(() =>
                {
                    if (Preview.Columns.Count > 0 && Preview.Items.Count > 0)
                        Preview.ScrollIntoView(Preview.Items[0], Preview.Columns[Preview.Columns.Count - 1]);
                });
        }

        void OpenFullEditor()
        {
            try
            {
                PipelineNode node;
                var def = _session.Draft(_index, _draft, out node);
                var window = new Window
                {
                    Title = TaskTitle(_draft),
                    Owner = Window.GetWindow(this),
                    Width = 760,
                    Height = 660,
                    WindowStartupLocation = WindowStartupLocation.CenterOwner
                };
                var editor = PipelineStepEditor.Prepare(def, node, settings =>
                {
                    _draft.Advanced = settings;
                    window.DialogResult = true;
                });
                window.Content = new ScrollViewer
                {
                    Content = editor,
                    VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                    HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                    Padding = new Thickness(12)
                };
                if (window.ShowDialog() == true)
                {
                    _draftChanged = true;
                    ShowTask();
                }
            }
            catch (Exception ex)
            {
                Problem.Text = "Could not open the full editor: " + ex.Message;
            }
        }

        // ---------- where the result goes ----------

        void ShowSave()
        {
            Begin(View.Save, "Where should the result go?", null);
            var save = _session.Save;
            bool perFile = _session.Source.PerFile;
            var modes = new List<SaveStepMode> { SaveStepMode.NewFile };
            if (!perFile)
                modes.Add(SaveStepMode.NewSheet);
            if ((_session.CanUpdate && !_session.HasStyles) || save.Mode == SaveStepMode.UpdateSheet)
                modes.Add(SaveStepMode.UpdateSheet);
            Question.Children.Add(Cards(modes, m => m == SaveStepMode.NewFile ? (perFile ? "A new file for each one" : "A new Excel file")
                : m == SaveStepMode.NewSheet ? "A new sheet in an existing file" : _session.Source.Kind == GuideSourceKind.OneFile ? "Back into the original sheet" : "Back into the original files", save.Mode, m =>
                {
                    save.Mode = m;
                    // The suggested file is a new one; a new sheet needs a file that is there.
                    if (m == SaveStepMode.NewSheet && !_pathChosen)
                        save.Path = _session.Source.Kind == GuideSourceKind.OneFile ? Path.ChangeExtension(_session.Source.File.Path, ".xlsx") : "";
                    else if (m == SaveStepMode.NewFile && !_pathChosen)
                        save.Path = _session.Source.SuggestedOutput();
                    _dirty = true;
                    Later(ShowSave);
                }, m => m == SaveStepMode.NewFile ? "newfile" : m == SaveStepMode.NewSheet ? "newsheet" : "update"));
            if (save.Mode == SaveStepMode.UpdateSheet)
                Question.Children.Add(Text("Only changed values and new columns are written. Rows you removed or sorted stay where they are in the original; " +
                    "to get a shorter or reordered list, save to a new file or sheet.", HintBrush));
            else
            {
                Ask(save.Mode == SaveStepMode.NewSheet ? "Which existing file?" : perFile ? "Where, and what should their names start with?" : "Which file?");
                var row = new DockPanel { Margin = new Thickness(0, 0, 0, 10) };
                var browse = SmallButton("Change...", BrowseSave);
                DockPanel.SetDock(browse, Dock.Right);
                browse.Margin = new Thickness(8, 0, 0, 0);
                row.Children.Add(browse);
                row.Children.Add(new TextBox { Text = save.Path, IsReadOnly = true, TextWrapping = TextWrapping.Wrap });
                Question.Children.Add(row);
                if (perFile)
                    Question.Children.Add(Text("The name of each file is added: " + DescribeOutputs(), HintBrush));
                Ask("Name of the sheet");
                Question.Children.Add(TextField(save.SheetName, 220, t => { save.SheetName = t; _dirty = true; Problem.Text = _session.CheckSave() ?? ""; }));
            }
            Problem.Text = _session.FirstProblem() == null ? _session.CheckSave() ?? "" : "";
            AddButton("Next: review", true, () =>
            {
                Problem.Text = _session.FirstProblem() ?? _session.CheckSave() ?? "";
                if (Problem.Text.Length == 0)
                    ShowReview();
            });
            ShowPosition(_session.Tasks.Count, "Result");
        }

        // The first few files a run would write.
        string DescribeOutputs()
        {
            if (_session.Result == null || string.IsNullOrWhiteSpace(_session.Save.Path))
                return "";
            var items = PipelineWork.ResultItems(_session.Result);
            // A single file keeps the name as it is.
            if (items.Count == 1)
                return Path.GetFileName(_session.Save.Path) + " (one file only, so nothing is added)";
            var names = new List<string>();
            for (var i = 0; i < items.Count && i < 3; i++)
                names.Add(Path.GetFileNameWithoutExtension(_session.Save.Path) + "-" + items[i].Name + ".xlsx");
            return string.Join(", ", names.ToArray()) + (items.Count > 3 ? ", ..." : "");
        }

        void BrowseSave()
        {
            var save = _session.Save;
            FileDialog dialog;
            if (save.Mode == SaveStepMode.NewSheet)
                dialog = new OpenFileDialog { Title = "Which file gets the new sheet?" };
            else
                // Replacing is asked about when it runs.
                dialog = new SaveFileDialog { Title = "Where should the result go?", OverwritePrompt = false, FileName = Path.GetFileName(save.Path ?? "") };
            dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx";
            if (dialog.ShowDialog(Window.GetWindow(this)) != true)
                return;
            save.Path = dialog.FileName;
            _pathChosen = _dirty = true;
            ShowSave();
        }

        // ---------- review ----------

        void ShowReview()
        {
            Begin(View.Review, "Ready? Here is what will happen.", null);
            ShowPosition(_session.Tasks.Count, "Result");
            var problem = _session.FirstProblem() ?? _session.CheckSave();
            if (problem != null)
            {
                Question.Children.Add(Text("Something is still missing: " + problem, ErrorBrush));
                return;
            }
            var lines = new List<string> { "Read " + LowerFirst(_session.Source.Describe()) };
            foreach (var task in _session.Tasks)
                lines.Add(GuideWork.Describe(task));
            lines.Add("Save: " + DescribeSave());
            for (var i = 0; i < lines.Count; i++)
                Question.Children.Add(Text((i + 1).ToString(CultureInfo.InvariantCulture) + ". " + lines[i], TitleBrush));

            Ask("Name it, to run it again later");
            Question.Children.Add(TextField(_name, 320, t => { _name = t; _nameTyped = _dirty = true; }));

            Ask("In Run mode, what may be changed each time?");
            var kind = _session.Source.Kind;
            Question.Children.Add(Tick(kind == GuideSourceKind.OneFile ? "The Excel file to read" : kind == GuideSourceKind.Folder ? "The folder to read" : "The list of files to read",
                _session.AskFileInRunMode, on => { _session.AskFileInRunMode = on; _dirty = true; }));
            if (kind == GuideSourceKind.Files)
                Question.Children.Add(Text("In Run mode this list is typed, not browsed. If the files change every time, start from a folder instead: then you only pick the folder.", HintBrush));
            foreach (var one in _session.Tasks)
            {
                var task = one;
                if (GuideFiles.UsesOther(task))
                {
                    Question.Children.Add(Tick("The other file: " + Path.GetFileName(task.Other.Path), task.AskOtherInRunMode, on => { task.AskOtherInRunMode = on; _dirty = true; }));
                    continue;
                }
                Question.Children.Add(Tick(GuideWork.Describe(task), task.ShowInRunMode, on => { task.ShowInRunMode = on; _dirty = true; }));
            }
            if (_session.Save.Mode != SaveStepMode.UpdateSheet)
                Question.Children.Add(Tick("Where the result goes", _session.AskSaveInRunMode, on => { _session.AskSaveInRunMode = on; _dirty = true; }));

            AddButton("Open in Builder", false, ToBuilder);
            AddButton("Save", false, () => SavePipeline());
            AddButton("Run now", true, RunNow);
        }

        bool SavePipeline()
        {
            var error = PipelineStore.CheckName(_name);
            if (error != null)
            {
                Problem.Text = error;
                return false;
            }
            try
            {
                var path = PipelineStore.PathFor(_name);
                // Also asks when Builder mode saved over it since.
                bool ours = _savedPath != null && string.Equals(path, _savedPath, StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(path) && File.GetLastWriteTimeUtc(path) == _savedTime;
                if (File.Exists(path) && !ours && MessageBox.Show(Window.GetWindow(this), _savedPath != null && string.Equals(path, _savedPath, StringComparison.OrdinalIgnoreCase)
                        ? "\"" + _name.Trim() + "\" was changed outside Guided mode since you saved it. Replace it with these steps?"
                        : "A pipeline named \"" + _name.Trim() + "\" already exists. Replace it?", "Save",
                    MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                    return false;
                _savedPath = PipelineStore.Save(_session.Build(), _name, null);
                _savedTime = File.GetLastWriteTimeUtc(_savedPath);
                _dirty = false;
                Problem.Text = "";
                SetStatus("Saved. You can run \"" + _name.Trim() + "\" any time from Run mode.");
                return true;
            }
            catch (Exception ex)
            {
                Problem.Text = "Could not save: " + ex.Message;
                return false;
            }
        }

        void ToBuilder()
        {
            try
            {
                var def = _session.Build();
                def.Name = (_name ?? "").Trim();
                // Only hand over the saved file when it holds exactly these steps.
                bool saved = !_dirty && _savedPath != null && File.Exists(_savedPath) && File.GetLastWriteTimeUtc(_savedPath) == _savedTime;
                if (OpenInBuilder != null && OpenInBuilder(def, saved ? _savedPath : null))
                    SetStatus("Opened in Builder mode. Changes made there do not come back here.");
            }
            catch (Exception ex)
            {
                Problem.Text = ex.Message;
            }
        }

        void RunNow()
        {
            PipelineDefinition def;
            // Its own results, so the run reads the file as it is now.
            var cache = new Dictionary<string, DataTable>();
            PipelineRunResult result = null;
            try
            {
                def = _session.Build();
            }
            catch (Exception ex)
            {
                Problem.Text = ex.Message;
                return;
            }
            Busy(() => result = PipelineWork.Run(def, cache, null, false));
            if (result.Error != null)
            {
                ShowOutcome("Could not run", result.Error + "\n\nNothing was written.", true);
                return;
            }
            var replaced = RunnerWork.ReplacedFiles(def, cache);
            var updates = RunnerWork.UpdateLines(def, cache);
            var warnings = new List<string>();
            if (replaced.Count > 0)
                warnings.Add("These files will be replaced:\n" + string.Join("\n", replaced.ToArray()));
            if (updates.Count > 0)
                warnings.Add("These sheets will be updated in place:\n" + string.Join("\n", updates.ToArray()));
            if (warnings.Count > 0 && MessageBox.Show(Window.GetWindow(this), string.Join("\n\n", warnings.ToArray()) + "\n\nContinue?", "Run now",
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            Busy(() => result = PipelineWork.Run(def, cache, null, true, replaced));
            if (result.Error != null)
                ShowOutcome("Stopped", result.Error + (result.Written.Count == 0 ? "\n\nNothing was written."
                    : "\n\nAlready saved:\n" + string.Join("\n", result.Written.ToArray())), true);
            else
                ShowOutcome(result.Written.Count == 0 ? "Finished. Nothing needed to change." : "Finished.", string.Join("\n", RunnerWork.DoneLines(result).ToArray()) +
                    (_dirty ? "\n\nPress Save to keep these steps for next time." : ""), false);
        }

        void ShowOutcome(string title, string text, bool error)
        {
            // Keep one result, above the summary.
            if (Question.Children.Count > 1 && (Question.Children[1] as FrameworkElement).Tag as string == "outcome")
                Question.Children.RemoveAt(1);
            var panel = new StackPanel();
            panel.Children.Add(new TextBlock { Text = title, FontWeight = FontWeights.SemiBold, Foreground = error ? ErrorBrush : TitleBrush, TextWrapping = TextWrapping.Wrap });
            panel.Children.Add(new TextBox { Text = text, IsReadOnly = true, BorderThickness = new Thickness(0), Background = Brushes.Transparent, TextWrapping = TextWrapping.Wrap });
            Question.Children.Insert(1, new Border
            {
                Child = panel,
                Tag = "outcome",
                Background = Frozen(0xF7, 0xF9, 0xFA),
                BorderBrush = error ? ErrorBrush : CardBorder,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(10),
                Margin = new Thickness(0, 0, 0, 10)
            });
            QuestionScroll.ScrollToTop();
            SetStatus(title);
        }

        // ---------- shared pieces ----------

        void Begin(View view, string title, string hint)
        {
            _view = view;
            ShareHeight(view == View.Menu);
            Finder.Children.Clear();
            Finder.Visibility = Visibility.Collapsed;
            Question.Children.Clear();
            Buttons.Children.Clear();
            Problem.Text = "";
            Question.Children.Add(new TextBlock { Text = title, FontSize = 17, FontWeight = FontWeights.SemiBold, Foreground = TitleBrush, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8) });
            if (hint != null)
                Question.Children.Add(Text(hint, HintBrush));
            QuestionScroll.ScrollToTop();
            RefreshSteps();
        }

        void AddButton(string text, bool primary, Action click)
        {
            var button = new Button { Content = text, Style = (Style)FindResource(primary ? "PrimaryButton" : "BarButton") };
            button.Click += (s, e) => click();
            Buttons.Children.Add(button);
        }

        void ShowPosition(int position, string title)
        {
            var problem = _session.Problem(position);
            ShowTable(_session.Table(position), problem == null ? title : "No result: " + problem);
        }

        void ShowTable(DataTable table, string title)
        {
            Preview.ItemsSource = null;
            PreviewTitle.Text = title;
            if (table == null)
                return;
            int files = PipelineWork.ResultItems(table).Count;
            var view = GuideSession.View(table);
            // A styled batch shows one file, with its colours.
            bool one = files > 1 && ExcelFile.GetStyle(PipelineWork.ResultItems(table)[0].Table) != null;
            PreviewTitle.Text = title + (one ? " (showing " + PipelineWork.ResultItems(table)[0].Name + ")" : "") + " - " + (files > 1 ? Count(files, _session.Source.Many.Sheets == LoadFolderSheets.All ? "sheet" : "file") + ", together " : "") +
                Count(view.Rows.Count, "row") + ", " + Count(view.Columns.Count, "column");
            Preview.ItemsSource = GuideSession.Preview(table).DefaultView;
        }

        static string Count(int n, string noun)
        {
            return n.ToString("N0", CultureInfo.CurrentCulture) + " " + noun + (n == 1 ? "" : "s");
        }

        static string LowerFirst(string text)
        {
            return text.StartsWith("Every ", StringComparison.Ordinal) ? "e" + text.Substring(1) : text;
        }

        static void Busy(Action work)
        {
            Mouse.OverrideCursor = Cursors.Wait;
            try
            {
                work();
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }

        void Later(Action action)
        {
            Dispatcher.BeginInvoke(DispatcherPriority.Background, action);
        }

        void SetStatus(string text)
        {
            Status.Text = text;
        }

        static Brush Frozen(byte r, byte g, byte b)
        {
            var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
            brush.Freeze();
            return brush;
        }
    }
}
