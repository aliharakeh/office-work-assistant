using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Chart
{
    public partial class ChartPage : UserControl
    {
        static readonly ChartType[] Types = { ChartType.Column, ChartType.Bar, ChartType.Line, ChartType.Pie };

        readonly DataTable _input;
        readonly Action<ChartSettings> _use;
        readonly List<Pick> _picks = new List<Pick>();

        public ChartPage(DataTable input, string label, ChartSettings settings, Action<ChartSettings> use)
        {
            InitializeComponent();
            _input = input;
            _use = use;
            InputInfo.Text = label + " - " + input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows";
            var s = settings ?? Guess(input);

            var types = new List<string>();
            foreach (var t in Types)
                types.Add(ChartWork.TypeLabel(t));
            TypeBox.ItemsSource = types;
            var categories = new List<string> { "(none - 1, 2, 3...)" };
            categories.AddRange(ExcelColumns.Labels(input));
            CategoryBox.ItemsSource = categories;
            CategoryBox.SelectedIndex = ExcelColumns.IndexOf(input, s.Category) + 1;
            var values = new HashSet<int>(ExcelColumns.Indexes(input, Existing(input, s.Values)));
            for (int i = 0; i < input.Columns.Count; i++)
                _picks.Add(new Pick { Letter = ExcelColumns.Letter(i), Label = ExcelColumns.Label(input, i), Include = values.Contains(i) });
            ValueList.ItemsSource = _picks;

            TitleBox.Text = s.Title ?? "";
            SkipLastBox.IsChecked = s.SkipLastRow;
            LegendBox.IsChecked = s.Legend;
            LabelsBox.IsChecked = s.DataLabels;
            StackedBox.IsChecked = s.Stacked;
            CategoryTitleBox.Text = s.CategoryTitle ?? "";
            ValueTitleBox.Text = s.ValueTitle ?? "";
            SizeBox.SelectedIndex = (int)s.Size;
            BesideBox.IsChecked = s.Placement == ChartPlacement.BesideData;
            OwnSheetBox.IsChecked = s.Placement == ChartPlacement.OwnSheet;
            SheetBox.Text = s.SheetName ?? "";
            TypeBox.SelectedIndex = Math.Max(0, Array.IndexOf(Types, s.Type));
            Placement_Changed(null, null);
        }

        // Stored columns the input still has; the rest are dropped so the editor opens.
        static List<string> Existing(DataTable input, List<string> columns)
        {
            var list = new List<string>();
            foreach (var c in columns ?? new List<string>())
            {
                if (ExcelColumns.IndexOf(input, c) >= 0)
                    list.Add(c);
            }
            return list;
        }

        // A first chart: the first text column along the axis and the first number column as values.
        static ChartSettings Guess(DataTable input)
        {
            var s = new ChartSettings();
            for (int c = 0; c < input.Columns.Count; c++)
            {
                bool numbers = IsNumbers(input, c);
                if (!numbers && s.Category.Length == 0 && s.Values.Count == 0)
                    s.Category = ExcelColumns.Letter(c);
                else if (numbers && s.Values.Count == 0)
                    s.Values.Add(ExcelColumns.Letter(c));
            }
            return s;
        }

        static bool IsNumbers(DataTable input, int column)
        {
            int numbers = 0, filled = 0;
            foreach (DataRow row in input.Rows)
            {
                object v = row[column];
                if (Aggregate.IsBlank(v))
                    continue;
                filled++;
                double d;
                if (!(v is DateTime) && ExpressionEngine.TryToNumber(v, out d))
                    numbers++;
            }
            return filled > 0 && numbers * 2 >= filled;
        }

        void Type_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (AxisPanel == null || TypeBox.SelectedIndex < 0)
                return;
            bool pie = Types[TypeBox.SelectedIndex] == ChartType.Pie;
            AxisPanel.Visibility = pie ? Visibility.Collapsed : Visibility.Visible;
            StackedBox.IsEnabled = !pie;
            CategoryLabel.Text = pie ? "Slice labels" : "Labels along the axis";
            ValuesLabel.Text = pie ? "Numbers to chart (a pie uses the first ticked column)" : "Numbers to chart (one series each)";
        }

        void Placement_Changed(object sender, RoutedEventArgs e)
        {
            if (SheetPanel != null)
                SheetPanel.IsEnabled = OwnSheetBox.IsChecked == true;
        }

        void Apply_Click(object sender, RoutedEventArgs e)
        {
            var s = new ChartSettings
            {
                Type = Types[Math.Max(0, TypeBox.SelectedIndex)],
                Title = TitleBox.Text.Trim(),
                Category = CategoryBox.SelectedIndex > 0 ? ExcelColumns.Letter(CategoryBox.SelectedIndex - 1) : "",
                Legend = LegendBox.IsChecked == true,
                DataLabels = LabelsBox.IsChecked == true,
                Stacked = StackedBox.IsChecked == true,
                Placement = OwnSheetBox.IsChecked == true ? ChartPlacement.OwnSheet : ChartPlacement.BesideData,
                SheetName = SheetBox.Text.Trim(),
                Size = (ChartSize)Math.Max(0, SizeBox.SelectedIndex),
                CategoryTitle = CategoryTitleBox.Text.Trim(),
                ValueTitle = ValueTitleBox.Text.Trim(),
                SkipLastRow = SkipLastBox.IsChecked == true
            };
            foreach (var p in _picks)
            {
                if (p.Include)
                    s.Values.Add(p.Letter);
            }
            SheetChart chart;
            try
            {
                chart = ChartWork.Build(_input, s);
            }
            catch (Exception ex)
            {
                Notices.Show(this, ex.Message, "Chart", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            Status.Text = ChartWork.Describe(chart, _input);
            _use(s);
        }

        public sealed class Pick
        {
            public string Letter { get; set; }
            public string Label { get; set; }
            public bool Include { get; set; }
        }
    }
}
