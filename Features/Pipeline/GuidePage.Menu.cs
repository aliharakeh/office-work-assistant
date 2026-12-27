using System;
using System.Collections.Generic;
using System.Data;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Excel;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The menu of ready-made options (GuideCatalog.cs) with its search and topics, and the few questions of one option.
    public partial class GuidePage
    {
        string _search = "";
        GuideGroup? _topic;
        StackPanel _found;
        // Heights of the question and the preview: for the menu, and for everything else.
        readonly GridLength[] _heights = { new GridLength(3, GridUnitType.Star), new GridLength(2, GridUnitType.Star), new GridLength(5, GridUnitType.Star), new GridLength(1, GridUnitType.Star) };
        bool _menuHeights;

        static string TaskTitle(GuideTask task)
        {
            var recipe = GuideCatalog.Find(task.Recipe);
            return recipe == null ? GuideWork.TaskLabel(task.Kind) : GuideCatalog.Label(recipe.Group) + ": " + recipe.Title;
        }

        // The menu needs more room than a question. A height the user dragged is kept for each.
        void ShareHeight(bool menu)
        {
            if (menu == _menuHeights)
                return;
            int from = _menuHeights ? 2 : 0;
            _heights[from] = QuestionRow.Height;
            _heights[from + 1] = PreviewRow.Height;
            _menuHeights = menu;
            QuestionRow.Height = _heights[menu ? 2 : 0];
            PreviewRow.Height = _heights[menu ? 3 : 1];
        }

        void ForgetSearch()
        {
            _search = "";
            _topic = null;
        }

        // ---------- the menu ----------

        void ShowMenu()
        {
            Begin(View.Menu, _session.Tasks.Count == 0 ? "What do you want to do?" : "Anything else?", null);
            ShowPosition(_session.Tasks.Count, "Result so far");
            if (_session.FirstProblem() != null)
            {
                Question.Children.Add(Text("A step on the left needs fixing first: " + _session.FirstProblem(), ErrorBrush));
                return;
            }
            // The title goes above the search box, which stays when the options scroll.
            var title = Question.Children[0];
            Question.Children.Clear();
            Finder.Children.Add(title);
            Finder.Visibility = Visibility.Visible;

            var row = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            var label = Label("Search");
            label.Margin = new Thickness(0, 0, 8, 0);
            row.Children.Add(label);
            var box = new TextBox { Text = _search, Padding = new Thickness(4, 3, 4, 3), ToolTip = "For example: duplicates, overdue, vlookup, total month, missing" };
            var clear = SmallButton("Clear", () => { box.Text = ""; box.Focus(); });
            clear.Margin = new Thickness(6, 0, 0, 0);
            DockPanel.SetDock(clear, Dock.Right);
            row.Children.Add(clear);
            System.Windows.Automation.AutomationProperties.SetName(box, "Search the options");
            box.TextChanged += (s, e) => { _search = box.Text; ShowFound(); };
            row.Children.Add(box);
            Finder.Children.Add(row);

            var topics = new WrapPanel();
            string set = Guid.NewGuid().ToString("N");
            topics.Children.Add(Topic(null, "All", set));
            foreach (var group in GuideCatalog.Groups(TwoFirst()))
                if (GuideCatalog.Search("", group, _session.Source.PerFile).Count > 0)
                    topics.Children.Add(Topic(group, GuideCatalog.Label(group), set));
            Finder.Children.Add(topics);
            // What the colours in the pictures mean.
            var legend = GuidePictures.Create("legend", 20);
            legend.Margin = new Thickness(0, 3, 0, 0);
            Finder.Children.Add(legend);

            _found = new StackPanel();
            Question.Children.Add(_found);
            ShowFound();
            if (_session.Tasks.Count > 0)
                AddButton("That is all: choose where it goes", true, ShowSave);
            Later(() => { if (_view == View.Menu) box.Focus(); });
        }

        bool TwoFirst()
        {
            return _twoFiles && _session.Source.Kind == GuideSourceKind.OneFile;
        }

        RadioButton Topic(GuideGroup? group, string label, string set)
        {
            var chip = new RadioButton { Content = label, Tag = group == null ? GuidePictures.Icon("All") : GuidePictures.Icon(group.Value), GroupName = set, Style = (Style)FindResource("TopicChip"), IsChecked = _topic == group };
            chip.Checked += (s, e) => { _topic = group; ShowFound(); };
            return chip;
        }

        void ShowFound()
        {
            _found.Children.Clear();
            QuestionScroll.ScrollToTop();
            var recipes = GuideCatalog.Search(_search, _topic, _session.Source.PerFile);
            foreach (var one in GuideCatalog.Groups(TwoFirst()))
            {
                var group = one;
                var here = recipes.FindAll(r => r.Group == group);
                if (here.Count == 0)
                    continue;
                var heading = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 4) };
                var icon = GuidePictures.Glyph(GuidePictures.Icon(group), 20);
                icon.Margin = new Thickness(0, 0, 8, 0);
                heading.Children.Add(icon);
                heading.Children.Add(new TextBlock { Text = GuideCatalog.Label(group), FontSize = 13, FontWeight = FontWeights.SemiBold, Foreground = TitleBrush, VerticalAlignment = VerticalAlignment.Center });
                _found.Children.Add(heading);
                if (GuideCatalog.Hint(group) != null)
                    _found.Children.Add(new TextBlock { Text = GuideCatalog.Hint(group), FontSize = 11, Foreground = HintBrush, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 6) });
                var cards = new WrapPanel { Margin = new Thickness(0, 0, 0, 8) };
                foreach (var recipe in here)
                    cards.Children.Add(Option(recipe));
                _found.Children.Add(cards);
            }
            if (recipes.Count > 0)
                return;
            _found.Children.Add(Text("Nothing found for \"" + _search.Trim() + "\"" + (_topic == null ? ". Try another word." : " in this topic."), HintBrush));
            if (_topic != null && GuideCatalog.Search(_search, null, _session.Source.PerFile).Count > 0)
            {
                var row = Row(null);
                row.Children.Add(SmallButton("Search in all topics", () => { _topic = null; ShowMenu(); }));
                _found.Children.Add(row);
            }
        }

        Button Option(GuideRecipe recipe)
        {
            var panel = new StackPanel();
            // The same height for all, so the titles of a row line up.
            panel.Children.Add(new Border { Child = GuidePictures.Create(recipe.Id, 48), Height = 48, Margin = new Thickness(0, 0, 0, 6) });
            panel.Children.Add(new TextBlock { Text = recipe.Title, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap });
            panel.Children.Add(new TextBlock { Text = recipe.Hint, FontSize = 11, Foreground = HintBrush, TextWrapping = TextWrapping.Wrap });
            var card = new Button { Content = panel, Tag = recipe.Id, Style = (Style)FindResource("TaskCard") };
            System.Windows.Automation.AutomationProperties.SetName(card, recipe.Title);
            card.Click += (s, e) => NewTask(recipe);
            return card;
        }

        void NewTask(GuideRecipe recipe)
        {
            int index = _session.PlaceFor(recipe.Kind);
            Open(recipe.New(GuideSession.View(_session.Table(index))), index);
        }

        void Open(GuideTask task, int index)
        {
            _draft = task;
            _index = index;
            _isNew = true;
            _askOtherHeader = false;
            _openLooks.Clear();
            var input = GuideSession.View(_session.Table(index));
            if (input != null)
                Busy(() => Recall(input));
            ShowTask();
        }

        // ---------- the questions of a ready-made option ----------

        void RenderRecipe(GuideRecipe recipe, DataTable input)
        {
            DataTable other = null;
            if (GuideFiles.UsesOther(_draft))
            {
                other = RenderOther();
                if (other == null)
                    return;
            }
            recipe.Prepare(_draft, input, other);
            foreach (var ask in recipe.Asks)
                RenderAsk(recipe, ask, input, other);
            if (recipe.Asks.Count == 0)
                Question.Children.Add(Text("Nothing to choose. See the result below, and add the step.", TitleBrush));
        }

        void RenderAsk(GuideRecipe recipe, GuideAsk ask, DataTable input, DataTable other)
        {
            // What follows from the answer, such as a formula, is worked out right away.
            Action settle = () =>
            {
                if (recipe.Settle != null)
                    recipe.Settle(_draft, null, input, other);
            };
            Action<string> set = text =>
            {
                ask.Set(_draft, text, input, other);
                settle();
                Changed();
            };
            var table = ask.There ? other : input;
            switch (ask.Kind)
            {
                case GuideAskKind.Match:
                    RenderMatch(input, other, true);
                    return;
                case GuideAskKind.Maps:
                    Ask(ask.Label);
                    RenderPairs(input, other, _draft.Maps, "Into", "comes", "+ Another column");
                    return;
                case GuideAskKind.Columns:
                {
                    Ask(ask.Label);
                    var names = ask.List(_draft);
                    Predicate<int> fits = null;
                    if (ask.Type != null)
                        for (var i = 0; i < table.Columns.Count && fits == null; i++)
                            if (GuideWork.ColumnType(table, i) == ask.Type)
                                fits = n => GuideWork.ColumnType(table, n) == ask.Type;
                    Question.Children.Add(ColumnTicks(table, names, () =>
                    {
                        ask.SetList(_draft, new List<string>(names), input, other);
                        settle();
                        Changed();
                    }, fits));
                    return;
                }
                case GuideAskKind.Ticks:
                {
                    var test = ask.Test(_draft);
                    int index = GuideWork.IndexOf(input, test.Column);
                    // Comes with the column.
                    if (index < 0)
                        return;
                    Ask(ask.Label);
                    Question.Children.Add(ValueTicks(input, index, test));
                    return;
                }
            }

            var row = new DockPanel { Margin = new Thickness(0, 0, 0, 2) };
            row.Children.Add(new TextBlock { Text = ask.Label, Width = 190, Foreground = TitleBrush, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 6) });
            FrameworkElement control;
            switch (ask.Kind)
            {
                case GuideAskKind.Column:
                {
                    Action<string> pick = name =>
                    {
                        ask.Set(_draft, name, input, other);
                        ChangedShape();
                    };
                    control = ask.Joint ? ColumnBox(GuideFiles.Joint(input, other), ask.Get(_draft), pick, input.Columns.Count) : ColumnBox(table, ask.Get(_draft), pick);
                    break;
                }
                case GuideAskKind.Color:
                {
                    var style = ask.Mark(_draft).Style;
                    control = Swatches(NamedColors.FillNames, style.Fill, c => { style.Fill = c; ChangedShape(); });
                    break;
                }
                case GuideAskKind.Days:
                case GuideAskKind.Value:
                {
                    var test = ask.Test(_draft);
                    while (test.Values.Count <= ask.At)
                        test.Values.Add("");
                    if (ask.Kind == GuideAskKind.Value && ask.Type == GuideColumnType.Number)
                        control = TextField(test.Values[ask.At], 100, t => { test.Values[ask.At] = t; Changed(); });
                    else
                    {
                        int index = GuideWork.IndexOf(input, test.Column);
                        control = ask.Type == GuideColumnType.Text && index < 0 ? TextField(test.Values[ask.At], 180, t => { test.Values[ask.At] = t; Changed(); })
                            : ValueBox(input, index, ask.Type ?? GuideColumnType.Text, test, ask.At);
                    }
                    break;
                }
                default:
                    control = TextField(ask.Get(_draft), ask.Kind == GuideAskKind.Number ? 100 : 220, set);
                    break;
            }
            control.HorizontalAlignment = HorizontalAlignment.Left;
            row.Children.Add(control);
            Question.Children.Add(row);
        }
    }
}
