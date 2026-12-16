using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Win32;

namespace OfficeWorkAssistant.Features.Scan
{
    // Scan mode: scan pages (one at a time, from the feeder, or on a timer), arrange them, and save them as one PDF.
    // The pages wait as image files in a temporary folder until Clear all or closing the app.
    public partial class ScanPage : Page
    {
        public sealed class PageItem : INotifyPropertyChanged
        {
            int _number;
            int _rotation;

            public ScannedPage Page { get; set; }
            public BitmapSource Thumb { get; set; }

            public int Number
            {
                get { return _number; }
                set { _number = value; Changed("Caption"); }
            }

            public int Rotation
            {
                get { return _rotation; }
                set { _rotation = value; Page.Rotation = value; Changed("Rotation"); }
            }

            public string Caption
            {
                get { return "Page " + _number; }
            }

            public bool IsSlot
            {
                get { return false; }
            }

            public event PropertyChangedEventHandler PropertyChanged;

            void Changed(string name)
            {
                var handler = PropertyChanged;
                if (handler != null)
                    handler(this, new PropertyChangedEventArgs(name));
            }
        }

        readonly ObservableCollection<PageItem> _pages = new ObservableCollection<PageItem>();
        // Holds the next-page tile (ScanSlot) while automatic scanning runs or a scan is under way; shown after the pages.
        readonly ObservableCollection<ScanSlot> _slots = new ObservableCollection<ScanSlot>();
        readonly ScanSlot _slot = new ScanSlot();
        readonly ScanSettings _settings;
        readonly string _sessionFolder;
        readonly DispatcherTimer _timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1) };
        bool _loading = true;
        bool _scanning;
        // True while a PDF is being split into pages.
        bool _importing;
        bool _auto;
        bool _unsaved;
        int _countdown;
        string _lastPdf;

        public ScanPage()
        {
            InitializeComponent();
            _sessionFolder = Path.Combine(Path.GetTempPath(), "OfficeWorkAssistant-Scans", Guid.NewGuid().ToString("N"));
            _settings = ScanWork.LoadSettings();
            var items = new CompositeCollection();
            items.Add(new CollectionContainer { Collection = _pages });
            items.Add(new CollectionContainer { Collection = _slots });
            PagesList.ItemTemplateSelector = new PageTemplateSelector(
                (DataTemplate)PagesList.Resources["PageTemplate"], (DataTemplate)PagesList.Resources["SlotTemplate"]);
            PagesList.ItemsSource = items;
            _timer.Tick += Timer_Tick;
            ShowSettings();
            _loading = false;
            UpdateButtons();
            Loaded += Page_Loaded;
        }

        bool _found;

        void Page_Loaded(object sender, RoutedEventArgs e)
        {
            if (!_found)
            {
                _found = true;
                FindScanners();
            }
        }

        void ShowSettings()
        {
            SourceBox.SelectedIndex = _settings.Source == ScanSource.Feeder ? 1 : 0;
            ColorBox.SelectedIndex = (int)_settings.Color;
            PaperBox.SelectedIndex = (int)_settings.Paper;
            DpiBox.SelectedIndex = 2;
            for (int i = 0; i < DpiBox.Items.Count; i++)
                if (((ComboBoxItem)DpiBox.Items[i]).Tag.ToString() == _settings.Dpi.ToString(CultureInfo.InvariantCulture))
                    DpiBox.SelectedIndex = i;
            BrightnessSlider.Value = _settings.Brightness;
            ContrastSlider.Value = _settings.Contrast;
            SecondsBox.Text = Math.Max(3, _settings.AutoSeconds).ToString(CultureInfo.InvariantCulture);
        }

        void ReadSettings()
        {
            var scanner = Scanners.SelectedItem as ScannerInfo;
            if (scanner != null)
                _settings.ScannerId = scanner.Id;
            _settings.Source = SourceBox.SelectedIndex == 1 ? ScanSource.Feeder : ScanSource.Flatbed;
            _settings.Color = (ScanColor)Math.Max(0, ColorBox.SelectedIndex);
            _settings.Paper = (ScanPaper)Math.Max(0, PaperBox.SelectedIndex);
            var dpi = DpiBox.SelectedItem as ComboBoxItem;
            _settings.Dpi = dpi == null ? 200 : int.Parse(dpi.Tag.ToString(), CultureInfo.InvariantCulture);
            _settings.Brightness = (int)BrightnessSlider.Value;
            _settings.Contrast = (int)ContrastSlider.Value;
            _settings.AutoSeconds = ReadSeconds();
        }

        int ReadSeconds()
        {
            int seconds;
            if (!int.TryParse(SecondsBox.Text.Trim(), NumberStyles.Integer, CultureInfo.CurrentCulture, out seconds))
                seconds = _settings.AutoSeconds;
            return Math.Max(3, Math.Min(3600, seconds));
        }

        void Option_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_loading)
                return;
            ReadSettings();
            ScanWork.SaveSettings(_settings);
        }

        void Slider_Changed(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (BrightnessValue == null || ContrastValue == null)
                return;
            BrightnessValue.Text = ((int)BrightnessSlider.Value).ToString(CultureInfo.CurrentCulture);
            ContrastValue.Text = ((int)ContrastSlider.Value).ToString(CultureInfo.CurrentCulture);
            if (_loading)
                return;
            ReadSettings();
            ScanWork.SaveSettings(_settings);
        }

        void Seconds_LostFocus(object sender, RoutedEventArgs e)
        {
            SecondsBox.Text = ReadSeconds().ToString(CultureInfo.CurrentCulture);
            ReadSettings();
            ScanWork.SaveSettings(_settings);
        }

        void Refresh_Click(object sender, RoutedEventArgs e)
        {
            FindScanners();
        }

        async void FindScanners()
        {
            Status.Text = "Looking for scanners...";
            List<ScannerInfo> found;
            try
            {
                found = await ScanWork.FindScannersAsync();
            }
            catch (Exception ex)
            {
                Status.Text = ex.Message;
                return;
            }
            _loading = true;
            Scanners.ItemsSource = found;
            ScannerInfo chosen = found.Count > 0 ? found[0] : null;
            foreach (var scanner in found)
                if (scanner.Id == _settings.ScannerId)
                    chosen = scanner;
            Scanners.SelectedItem = chosen;
            _loading = false;
            if (found.Count == 0)
                Status.Text = "No scanner was found. Switch the scanner on, check its cable or network and its driver, then press Refresh.";
            else
                Status.Text = found.Count == 1 ? "Scanner ready." : found.Count + " scanners found. Choose one, then press Scan.";
            UpdateButtons();
        }

        void Scan_Click(object sender, RoutedEventArgs e)
        {
            RunScan();
        }

        async void RunScan()
        {
            if (_scanning || _importing)
                return;
            if (Scanners.SelectedItem == null)
            {
                Status.Text = "No scanner is chosen. Switch the scanner on and press Refresh.";
                StopAuto(null);
                return;
            }
            ReadSettings();
            ScanWork.SaveSettings(_settings);
            _scanning = true;
            _timer.Stop();
            UpdateButtons();
            Status.Text = _settings.Source == ScanSource.Feeder ? "Scanning the pages in the feeder..." : "Scanning...";
            UpdateSlot();
            var warnings = new List<string>();
            int before = _pages.Count;
            string error = null;
            try
            {
                var dispatcher = Dispatcher;
                await ScanWork.ScanAsync(_settings, _sessionFolder, page =>
                {
                    // Thumbnails are made on the scan thread, then frozen and handed to the window.
                    var thumb = Thumbnail(page.FilePath);
                    dispatcher.BeginInvoke(new Action(() => AddPage(page, thumb)));
                }, warnings);
            }
            catch (Exception ex)
            {
                error = ex.Message;
            }
            // Let the queued AddPage calls run before reporting.
            await Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);
            _scanning = false;
            int added = _pages.Count - before;
            if (error != null)
            {
                Status.Text = (added > 0 ? "Added " + Pages(added) + ", then: " : "") + error;
                if (_auto)
                    StopAuto("Automatic scanning stopped: " + error);
            }
            else
            {
                string text = "Added " + Pages(added) + ". " + Pages(_pages.Count) + " in total.";
                if (warnings.Count > 0)
                    text += " " + string.Join(" ", new HashSet<string>(warnings));
                Status.Text = text;
                if (_auto)
                {
                    _countdown = _settings.AutoSeconds;
                    ShowCountdown();
                    _timer.Start();
                }
            }
            UpdateButtons();
            UpdateSlot();
        }

        static string Pages(int count)
        {
            return count == 1 ? "1 page" : count + " pages";
        }

        static BitmapSource Thumbnail(string path)
        {
            try
            {
                var image = new BitmapImage();
                image.BeginInit();
                image.CacheOption = BitmapCacheOption.OnLoad;
                image.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
                image.DecodePixelWidth = 300;
                image.UriSource = new Uri(path);
                image.EndInit();
                image.Freeze();
                return image;
            }
            catch (Exception)
            {
                return null;
            }
        }

        void AddPage(ScannedPage page, BitmapSource thumb)
        {
            var item = new PageItem { Page = page, Thumb = thumb, Number = _pages.Count + 1 };
            _pages.Add(item);
            _unsaved = true;
            UpdateButtons();
            UpdateSlot();
            PagesList.ScrollIntoView(_slots.Count > 0 ? (object)_slot : item);
        }

        void Auto_Click(object sender, RoutedEventArgs e)
        {
            if (_auto)
            {
                StopAuto("Automatic scanning stopped.");
                return;
            }
            if (Scanners.SelectedItem == null)
            {
                Status.Text = "No scanner is chosen. Switch the scanner on and press Refresh.";
                return;
            }
            SecondsBox.Text = ReadSeconds().ToString(CultureInfo.CurrentCulture);
            ReadSettings();
            ScanWork.SaveSettings(_settings);
            _auto = true;
            UpdateButtons();
            RunScan();
        }

        void StopAuto(string message)
        {
            _timer.Stop();
            if (!_auto)
                return;
            _auto = false;
            AutoStatus.Text = message ?? "";
            UpdateButtons();
            UpdateSlot();
        }

        void Timer_Tick(object sender, EventArgs e)
        {
            if (_importing)
                return; // Hold the countdown until the PDF is in.
            _countdown--;
            if (_countdown > 0)
            {
                ShowCountdown();
                return;
            }
            _timer.Stop();
            AutoStatus.Text = "Scanning now...";
            RunScan();
        }

        void ShowCountdown()
        {
            AutoStatus.Text = "Next scan in " + _countdown + (_countdown == 1 ? " second." : " seconds.") +
                " Put the next page on the scanner.";
            UpdateSlot();
        }

        // Shows, hides or refreshes the next-page tile at the end of the pages.
        void UpdateSlot()
        {
            bool show = _scanning || _auto;
            if (show)
            {
                bool feeder = _settings.Source == ScanSource.Feeder;
                if (_scanning)
                    _slot.ShowScanning(_pages.Count + 1, feeder);
                else
                    _slot.ShowCountdown(_pages.Count + 1, _countdown, _settings.AutoSeconds);
                if (_slots.Count == 0)
                {
                    _slots.Add(_slot);
                    PagesList.ScrollIntoView(_slot);
                }
            }
            else if (_slots.Count > 0)
            {
                _slots.Clear();
            }
            EmptyHint.Visibility = _pages.Count > 0 || show ? Visibility.Collapsed : Visibility.Visible;
        }

        void Clear_Click(object sender, RoutedEventArgs e)
        {
            if (_pages.Count == 0)
                return;
            if (_unsaved && MessageBox.Show(Window.GetWindow(this),
                    "Remove all " + Pages(_pages.Count) + "? They have not been saved to a PDF.",
                    "Clear all pages", MessageBoxButton.OKCancel, MessageBoxImage.Warning) != MessageBoxResult.OK)
                return;
            var removed = new List<PageItem>(_pages);
            _pages.Clear();
            foreach (var item in removed)
                DeleteFile(item.Page.FilePath);
            ForgetRemoved();
            _unsaved = false;
            Status.Text = "All pages removed. Press Scan to start again.";
            UpdateButtons();
        }

        // ---- Removing pages (with one level of undo) ----

        sealed class Removed
        {
            public PageItem Item;
            public int Index;
        }

        List<Removed> _removed = new List<Removed>();

        void Remove_Click(object sender, RoutedEventArgs e)
        {
            Remove(Selected());
        }

        void DeleteItem_Click(object sender, RoutedEventArgs e)
        {
            var item = ItemOf(sender);
            if (item != null)
                Remove(new List<PageItem> { item });
        }

        void Remove(List<PageItem> items)
        {
            if (items.Count == 0)
                return;
            ForgetRemoved();
            int first = int.MaxValue;
            foreach (var item in items)
            {
                int index = _pages.IndexOf(item);
                if (index < 0)
                    continue;
                first = Math.Min(first, index);
                _removed.Add(new Removed { Item = item, Index = index });
            }
            foreach (var removed in _removed)
                _pages.Remove(removed.Item);
            Renumber();
            _unsaved = _pages.Count > 0;
            if (_pages.Count > 0)
                PagesList.SelectedItem = _pages[Math.Min(first, _pages.Count - 1)];
            Status.Text = "Deleted " + Pages(_removed.Count) + ". " + Pages(_pages.Count) + " left.";
            UndoButton.Visibility = Visibility.Visible;
            UpdateButtons();
        }

        void Undo_Click(object sender, RoutedEventArgs e)
        {
            if (_removed.Count == 0)
                return;
            _removed.Sort((a, b) => a.Index.CompareTo(b.Index));
            PagesList.SelectedItems.Clear();
            foreach (var removed in _removed)
            {
                _pages.Insert(Math.Min(removed.Index, _pages.Count), removed.Item);
                PagesList.SelectedItems.Add(removed.Item);
            }
            Status.Text = "Put back " + Pages(_removed.Count) + ". " + Pages(_pages.Count) + " in total.";
            _removed.Clear();
            UndoButton.Visibility = Visibility.Collapsed;
            Renumber();
            _unsaved = true;
            UpdateButtons();
        }

        // Deleted pages can no longer come back: their image files go.
        void ForgetRemoved()
        {
            foreach (var removed in _removed)
                DeleteFile(removed.Item.Page.FilePath);
            _removed.Clear();
            UndoButton.Visibility = Visibility.Collapsed;
        }

        // ---- Turning and moving pages ----

        void Rotate_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in Selected())
                Turn(item, 90);
        }

        void RotateLeft_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in Selected())
                Turn(item, 270);
        }

        void RotateItem_Click(object sender, RoutedEventArgs e)
        {
            var item = ItemOf(sender);
            if (item != null)
                Turn(item, 90);
        }

        void Turn(PageItem item, int degrees)
        {
            item.Rotation = (item.Rotation + degrees) % 360;
            _unsaved = true;
        }

        void MoveEarlier_Click(object sender, RoutedEventArgs e)
        {
            Move(-1);
        }

        void MoveLater_Click(object sender, RoutedEventArgs e)
        {
            Move(1);
        }

        void MoveFirst_Click(object sender, RoutedEventArgs e)
        {
            MoveTo(Selected(), 0);
        }

        void MoveLast_Click(object sender, RoutedEventArgs e)
        {
            MoveTo(Selected(), _pages.Count);
        }

        // Moves the selected pages one place, as a block.
        void Move(int step)
        {
            var selected = Selected();
            if (selected.Count == 0)
                return;
            int first = _pages.IndexOf(selected[0]);
            int last = _pages.IndexOf(selected[selected.Count - 1]);
            if (step < 0 && first > 0)
                MoveTo(selected, first - 1);
            else if (step > 0 && last < _pages.Count - 1)
                MoveTo(selected, last + 2);
        }

        // Puts the pages, in their current order, before the page now at position insertAt (or at the end).
        void MoveTo(List<PageItem> items, int insertAt)
        {
            if (items.Count == 0)
                return;
            var ordered = new List<PageItem>();
            foreach (var item in _pages)
                if (items.Contains(item))
                    ordered.Add(item);
            var order = ScanWork.Reorder(new List<PageItem>(_pages), ordered, insertAt);
            bool changed = false;
            for (int i = 0; i < order.Count; i++)
            {
                int from = _pages.IndexOf(order[i]);
                if (from == i)
                    continue;
                // Move keeps each page's container, so the selection survives.
                _pages.Move(from, i);
                changed = true;
            }
            if (!changed)
                return;
            Renumber();
            _unsaved = true;
            PagesList.SelectedItems.Clear();
            foreach (var item in ordered)
                PagesList.SelectedItems.Add(item);
            PagesList.ScrollIntoView(ordered[0]);
            Status.Text = (ordered.Count == 1 ? "Page moved to position " : "Pages moved to positions starting at ") + ordered[0].Number + ".";
            UpdateButtons();
        }

        // The selected pages in page order.
        List<PageItem> Selected()
        {
            var selected = new List<PageItem>();
            foreach (var item in _pages)
                if (PagesList.SelectedItems.Contains(item))
                    selected.Add(item);
            return selected;
        }

        static PageItem ItemOf(object sender)
        {
            var element = sender as FrameworkElement;
            return element == null ? null : element.DataContext as PageItem;
        }

        void Renumber()
        {
            for (int i = 0; i < _pages.Count; i++)
                _pages[i].Number = i + 1;
        }

        void Pages_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (PagesList.SelectedItems.Contains(_slot))
            {
                PagesList.SelectedItems.Remove(_slot);
                return;
            }
            UpdateButtons();
        }

        void Pages_KeyDown(object sender, KeyEventArgs e)
        {
            bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
            if (e.Key == Key.Delete)
                Remove(Selected());
            else if (e.Key == Key.Enter)
                ViewFull(PagesList.SelectedItem as PageItem);
            else if (ctrl && (e.Key == Key.Left || e.Key == Key.Up))
                Move(-1);
            else if (ctrl && (e.Key == Key.Right || e.Key == Key.Down))
                Move(1);
            else if (ctrl && e.Key == Key.Home)
                MoveTo(Selected(), 0);
            else if (ctrl && e.Key == Key.End)
                MoveTo(Selected(), _pages.Count);
            else
                return;
            e.Handled = true;
        }

        void PagesMenu_Opened(object sender, RoutedEventArgs e)
        {
            var selected = Selected();
            bool any = selected.Count > 0;
            bool atStart = any && _pages.IndexOf(selected[0]) == 0;
            bool atEnd = any && _pages.IndexOf(selected[selected.Count - 1]) == _pages.Count - 1;
            MenuView.IsEnabled = any;
            MenuRotateRight.IsEnabled = MenuRotateLeft.IsEnabled = any;
            MenuFirst.IsEnabled = MenuEarlier.IsEnabled = any && !atStart;
            MenuLater.IsEnabled = MenuLast.IsEnabled = any && !atEnd;
            MenuDelete.IsEnabled = any;
            MenuDelete.Header = selected.Count > 1 ? "Delete " + selected.Count + " pages" : "Delete";
            MenuSelectAll.IsEnabled = _pages.Count > 0;
        }

        void SelectAll_Click(object sender, RoutedEventArgs e)
        {
            PagesList.SelectAll();
        }

        // ---- Full-size view ----

        void ViewFull_Click(object sender, RoutedEventArgs e)
        {
            ViewFull(PagesList.SelectedItem as PageItem);
        }

        void ViewItem_Click(object sender, RoutedEventArgs e)
        {
            ViewFull(ItemOf(sender));
        }

        void PageItem_DoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left || IsInButton(e.OriginalSource as DependencyObject))
                return;
            ViewFull(ItemOf(sender) ?? ((ListBoxItem)sender).Content as PageItem);
            e.Handled = true;
        }

        void ViewFull(PageItem item)
        {
            if (item == null || !_pages.Contains(item))
                return;
            var viewer = new ScanViewerWindow(_pages, item,
                (page, degrees) => Turn(page, degrees),
                page => { Remove(new List<PageItem> { page }); return true; },
                page =>
                {
                    PagesList.SelectedItems.Clear();
                    PagesList.SelectedItem = page;
                    PagesList.ScrollIntoView(page);
                });
            viewer.Owner = Window.GetWindow(this);
            viewer.ShowDialog();
            PagesList.Focus();
        }

        // ---- Drag and drop: reorder pages, or drop image files from Explorer ----

        const string DragFormat = "OfficeWorkAssistant.ScanPages";
        Point _dragStart;
        PageItem _pressed;
        bool _deferSelect;
        InsertionAdorner _adorner;
        UIElement _adorned;
        bool _adornAfter;

        static bool IsInButton(DependencyObject element)
        {
            while (element != null)
            {
                if (element is ButtonBase)
                    return true;
                if (element is ListBoxItem)
                    return false;
                element = element is Visual || element is System.Windows.Media.Media3D.Visual3D
                    ? VisualTreeHelper.GetParent(element)
                    : LogicalTreeHelper.GetParent(element);
            }
            return false;
        }

        void Pages_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _pressed = null;
            _deferSelect = false;
            var source = e.OriginalSource as DependencyObject;
            if (source == null || IsInButton(source))
                return;
            var container = ItemsControl.ContainerFromElement(PagesList, source) as ListBoxItem;
            if (container == null)
                return;
            if (container.Content is ScanSlot)
            {
                e.Handled = true;
                if (_auto && !_scanning && !_importing)
                {
                    _timer.Stop();
                    AutoStatus.Text = "Scanning now...";
                    RunScan();
                }
                return;
            }
            _pressed = container.Content as PageItem;
            _dragStart = e.GetPosition(PagesList);
            // Pressing a page that is already part of a multi-page selection keeps the selection,
            // so all of them can be dragged; a click without a drag selects just that page (on mouse up).
            if (container.IsSelected && PagesList.SelectedItems.Count > 1 && Keyboard.Modifiers == ModifierKeys.None && e.ClickCount == 1)
            {
                _deferSelect = true;
                PagesList.Focus();
                e.Handled = true;
            }
        }

        void Pages_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_deferSelect && _pressed != null)
            {
                PagesList.SelectedItems.Clear();
                PagesList.SelectedItem = _pressed;
                var container = PagesList.ItemContainerGenerator.ContainerFromItem(_pressed) as ListBoxItem;
                if (container != null)
                    container.Focus();
            }
            _pressed = null;
            _deferSelect = false;
        }

        void Pages_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            if (_pressed == null || e.LeftButton != MouseButtonState.Pressed || _scanning || _importing)
                return;
            var position = e.GetPosition(PagesList);
            if (Math.Abs(position.X - _dragStart.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(position.Y - _dragStart.Y) < SystemParameters.MinimumVerticalDragDistance)
                return;
            var dragged = Selected();
            if (!dragged.Contains(_pressed))
                dragged = new List<PageItem> { _pressed };
            _pressed = null;
            _deferSelect = false;
            try
            {
                DragDrop.DoDragDrop(PagesList, new DataObject(DragFormat, dragged), DragDropEffects.Move);
            }
            finally
            {
                HideInsertion();
            }
        }

        void Pages_DragOver(object sender, DragEventArgs e)
        {
            bool pages = e.Data.GetDataPresent(DragFormat);
            bool files = !pages && DroppedFiles(e.Data) != null && !_scanning && !_importing;
            if (!pages && !files)
            {
                e.Effects = DragDropEffects.None;
                HideInsertion();
                e.Handled = true;
                return;
            }
            e.Effects = pages ? DragDropEffects.Move : DragDropEffects.Copy;
            DropTarget(e);
            AutoScroll(e.GetPosition(PagesList));
            e.Handled = true;
        }

        void Pages_DragLeave(object sender, DragEventArgs e)
        {
            // DragLeave also fires when moving between pages; hide only when really outside the list.
            var position = e.GetPosition(PagesList);
            if (position.X < 0 || position.Y < 0 || position.X >= PagesList.ActualWidth || position.Y >= PagesList.ActualHeight)
                HideInsertion();
        }

        void Pages_Drop(object sender, DragEventArgs e)
        {
            int insertAt = DropTarget(e);
            HideInsertion();
            HideDropHint();
            e.Handled = true;
            if (e.Data.GetDataPresent(DragFormat))
            {
                var dragged = e.Data.GetData(DragFormat) as List<PageItem>;
                if (dragged != null)
                    MoveTo(dragged, insertAt);
            }
            else if (!_scanning && !_importing)
            {
                var files = DroppedFiles(e.Data);
                if (files != null)
                    AddDropped(files, insertAt);
            }
            _dropData = null;
            _dropFiles = null;
        }

        // ---- Dropping files anywhere on the page (the pages list itself places them at the mouse) ----

        static readonly string[] PictureExtensions =
            { ".jpg", ".jpeg", ".jpe", ".jfif", ".png", ".tif", ".tiff", ".bmp", ".gif", ".ico", ".wdp", ".jxr" };

        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
        static extern int StrCmpLogicalW(string first, string second);

        IDataObject _dropData;
        string[] _dropFiles;
        int _dragOvers;

        static bool IsPicture(string path)
        {
            return Array.IndexOf(PictureExtensions, Path.GetExtension(path).ToLowerInvariant()) >= 0;
        }

        // The dragged pictures and PDFs, with each folder replaced by the pictures and PDFs directly in it,
        // in Explorer's name order; null when there are none. Kept for the drag, so folders are read once.
        string[] DroppedFiles(IDataObject data)
        {
            if (ReferenceEquals(data, _dropData))
                return _dropFiles;
            _dropData = data;
            _dropFiles = null;
            if (!data.GetDataPresent(DataFormats.FileDrop))
                return null;
            var paths = data.GetData(DataFormats.FileDrop) as string[];
            if (paths == null)
                return null;
            var files = new List<string>();
            foreach (string path in paths)
            {
                if (Directory.Exists(path))
                {
                    string[] inside;
                    try
                    {
                        inside = Directory.GetFiles(path);
                    }
                    catch (Exception)
                    {
                        continue;
                    }
                    Array.Sort(inside, (a, b) => StrCmpLogicalW(a, b));
                    foreach (string file in inside)
                        if (IsPicture(file) || IsPdf(file))
                            files.Add(file);
                }
                else if (IsPicture(path) || IsPdf(path))
                    files.Add(path);
            }
            _dropFiles = files.Count > 0 ? files.ToArray() : null;
            return _dropFiles;
        }

        bool OverPages(DragEventArgs e)
        {
            var position = e.GetPosition(PagesList);
            return position.X >= 0 && position.Y >= 0 && position.X < PagesList.ActualWidth && position.Y < PagesList.ActualHeight;
        }

        void Page_PreviewDragOver(object sender, DragEventArgs e)
        {
            _dragOvers++;
            if (e.Data.GetDataPresent(DragFormat))
                return;
            var files = DroppedFiles(e.Data);
            if (files == null)
            {
                HideDropHint();
                return;
            }
            bool busy = _scanning || _importing;
            DropHintText.Text = busy
                ? "Wait until the scan or the PDF being read is finished, then drop again."
                : "Drop to add " + (files.Length == 1 ? "1 file" : files.Length + " files") + " as pages";
            DropHint.Visibility = Visibility.Visible;
            if (!busy && OverPages(e))
                return; // The pages list shows where they will go.
            HideInsertion();
            e.Effects = busy ? DragDropEffects.None : DragDropEffects.Copy;
            e.Handled = true;
        }

        void Page_PreviewDragLeave(object sender, DragEventArgs e)
        {
            // Also fires when moving between elements of the page, followed at once by a DragOver;
            // hide only when none comes (the mouse left the page, or the drag was cancelled with Esc).
            int seen = _dragOvers;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                if (_dragOvers != seen)
                    return;
                HideDropHint();
                HideInsertion();
                _dropData = null;
                _dropFiles = null;
            }), DispatcherPriority.Background);
        }

        void Page_PreviewDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DragFormat))
                return;
            var files = DroppedFiles(e.Data);
            HideDropHint();
            if (files == null)
                return;
            bool busy = _scanning || _importing;
            if (!busy && OverPages(e))
                return; // Pages_Drop adds them where the insertion line was.
            e.Handled = true;
            _dropData = null;
            _dropFiles = null;
            if (busy)
                return;
            AddDropped(files, _pages.Count);
        }

        // Adds the files once the drop has returned, so Explorer is not held while they load.
        void AddDropped(string[] files, int insertAt)
        {
            Dispatcher.BeginInvoke(new Action(() => AddFiles(files, insertAt)), DispatcherPriority.Background);
        }

        void HideDropHint()
        {
            DropHint.Visibility = Visibility.Collapsed;
        }

        // Where a drop at the mouse would insert, with the insertion line shown there.
        int DropTarget(DragEventArgs e)
        {
            if (_pages.Count == 0)
            {
                HideInsertion();
                return 0;
            }
            ListBoxItem container = null;
            var hit = PagesList.InputHitTest(e.GetPosition(PagesList)) as DependencyObject;
            if (hit != null)
                container = ItemsControl.ContainerFromElement(PagesList, hit) as ListBoxItem;
            int insertAt;
            bool after;
            if (container == null)
            {
                // Empty space: after the last page.
                container = PagesList.ItemContainerGenerator.ContainerFromIndex(_pages.Count - 1) as ListBoxItem;
                insertAt = _pages.Count;
                after = true;
            }
            else
            {
                int index = PagesList.ItemContainerGenerator.IndexFromContainer(container);
                after = e.GetPosition(container).X > container.ActualWidth / 2;
                insertAt = index + (after ? 1 : 0);
            }
            ShowInsertion(container, after);
            return insertAt;
        }

        void ShowInsertion(UIElement element, bool after)
        {
            if (ReferenceEquals(element, _adorned) && after == _adornAfter && _adorner != null)
                return;
            HideInsertion();
            if (element == null)
                return;
            var layer = AdornerLayer.GetAdornerLayer(element);
            if (layer == null)
                return;
            _adorner = new InsertionAdorner(element, after);
            _adorned = element;
            _adornAfter = after;
            layer.Add(_adorner);
        }

        void HideInsertion()
        {
            if (_adorner != null)
            {
                var layer = AdornerLayer.GetAdornerLayer(_adorned);
                if (layer != null)
                    layer.Remove(_adorner);
            }
            _adorner = null;
            _adorned = null;
        }

        ScrollViewer _pagesScroll;

        void AutoScroll(Point position)
        {
            if (_pagesScroll == null)
                _pagesScroll = FindScrollViewer(PagesList);
            if (_pagesScroll == null)
                return;
            const double edge = 40;
            if (position.Y < edge)
                _pagesScroll.ScrollToVerticalOffset(_pagesScroll.VerticalOffset - 12);
            else if (position.Y > PagesList.ActualHeight - edge)
                _pagesScroll.ScrollToVerticalOffset(_pagesScroll.VerticalOffset + 12);
        }

        static ScrollViewer FindScrollViewer(DependencyObject parent)
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                var found = child as ScrollViewer ?? FindScrollViewer(child);
                if (found != null)
                    return found;
            }
            return null;
        }

        void AddImage_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "Add image files as pages",
                Filter = "Images|*.jpg;*.jpeg;*.png;*.tif;*.tiff;*.bmp;*.gif|All files|*.*",
                Multiselect = true
            };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true)
                return;
            AddFiles(dialog.FileNames, _pages.Count);
        }

        void AddPdf_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "Add the pages of PDF files",
                Filter = "PDF files|*.pdf|All files|*.*",
                Multiselect = true
            };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true)
                return;
            AddFiles(dialog.FileNames, _pages.Count);
        }

        static bool IsPdf(string path)
        {
            return string.Equals(Path.GetExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase);
        }

        // Adds pictures and PDFs as pages at position insertAt. A multi-page TIFF gives one page per frame,
        // and a PDF one page per PDF page.
        async void AddFiles(string[] files, int insertAt)
        {
            if (_importing)
                return;
            var added = new List<PageItem>();
            var failed = new List<string>();
            var pdfErrors = new List<string>();
            bool anyPdf = false;
            foreach (string file in files)
                anyPdf |= IsPdf(file);
            if (anyPdf)
            {
                _importing = true;
                UpdateButtons();
            }
            foreach (string file in files)
            {
                if (Directory.Exists(file))
                {
                    failed.Add(Path.GetFileName(file));
                    continue;
                }
                if (IsPdf(file))
                {
                    string name = Path.GetFileName(file);
                    ShowLoading(name, 0, 0);
                    var dispatcher = Dispatcher;
                    try
                    {
                        // Each page appears as soon as it is drawn; its thumbnail is made on the loading thread.
                        await ScanWork.LoadPdfAsync(file, _sessionFolder, (done, total, page) =>
                        {
                            var thumb = page == null ? null : Thumbnail(page.FilePath);
                            dispatcher.BeginInvoke(new Action(() =>
                            {
                                ShowLoading(name, done, total);
                                if (page == null)
                                    return;
                                var item = new PageItem { Page = page, Thumb = thumb, Rotation = page.Rotation };
                                _pages.Insert(NextIndex(insertAt, added), item);
                                added.Add(item);
                                Renumber();
                                if (added.Count == 1)
                                    PagesList.ScrollIntoView(item);
                                UpdateButtons();
                            }));
                        });
                    }
                    catch (Exception ex)
                    {
                        pdfErrors.Add(ex.Message);
                    }
                    // Let the queued pages arrive before the next file.
                    await Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);
                    continue;
                }
                try
                {
                    BitmapDecoder decoder;
                    using (var stream = File.OpenRead(file))
                        decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
                    foreach (var frame in decoder.Frames)
                    {
                        double dpi = frame.DpiX > 1 ? frame.DpiX : 96;
                        var page = ScanWork.SaveBitmap(frame, _sessionFolder, ScanColor.Color, dpi);
                        var item = new PageItem { Page = page, Thumb = Thumbnail(page.FilePath) };
                        _pages.Insert(NextIndex(insertAt, added), item);
                        added.Add(item);
                    }
                }
                catch (Exception)
                {
                    failed.Add(Path.GetFileName(file));
                }
            }
            if (added.Count > 0)
            {
                Renumber();
                _unsaved = true;
                PagesList.SelectedItems.Clear();
                foreach (var item in added)
                    if (_pages.Contains(item))
                        PagesList.SelectedItems.Add(item);
                PagesList.ScrollIntoView(added[0]);
            }
            _importing = false;
            LoadingPanel.Visibility = Visibility.Collapsed;
            Status.Text = "Added " + Pages(added.Count) + ". " + Pages(_pages.Count) + " in total." +
                (failed.Count > 0 ? " Could not read as a picture: " + string.Join(", ", failed) + "." : "") +
                (pdfErrors.Count > 0 ? " " + string.Join(" ", pdfErrors) : "");
            UpdateButtons();
        }

        // Where the next added page goes: after the last one added (even if pages were moved or deleted meanwhile),
        // or at insertAt for the first.
        int NextIndex(int insertAt, List<PageItem> added)
        {
            for (int i = added.Count - 1; i >= 0; i--)
            {
                int index = _pages.IndexOf(added[i]);
                if (index >= 0)
                    return index + 1;
            }
            return Math.Min(insertAt, _pages.Count);
        }

        // The bar above the pages while a PDF is read: "Opening" until its page count is known, then page by page.
        void ShowLoading(string name, int done, int total)
        {
            LoadingPanel.Visibility = Visibility.Visible;
            if (total <= 0)
            {
                LoadingText.Text = "Opening " + name + "...";
                LoadingCount.Text = "";
                LoadingBar.IsIndeterminate = true;
            }
            else
            {
                LoadingText.Text = "Reading the pages of " + name + "...";
                LoadingCount.Text = "Page " + Math.Min(done + 1, total) + " of " + total;
                LoadingBar.IsIndeterminate = false;
                LoadingBar.Maximum = total;
                LoadingBar.Value = done;
            }
            Status.Text = LoadingText.Text;
        }

        void SavePdf_Click(object sender, RoutedEventArgs e)
        {
            if (_pages.Count == 0)
            {
                Status.Text = "There are no pages to save yet. Press Scan first.";
                return;
            }
            string folder = !string.IsNullOrEmpty(_settings.LastFolder) && Directory.Exists(_settings.LastFolder)
                ? _settings.LastFolder
                : ScanWork.DefaultFolder;
            try
            {
                Directory.CreateDirectory(folder);
            }
            catch (Exception)
            {
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }
            var dialog = new SaveFileDialog
            {
                Title = "Save the scanned pages as one PDF",
                Filter = "PDF file|*.pdf",
                DefaultExt = ".pdf",
                AddExtension = true,
                OverwritePrompt = true,
                InitialDirectory = folder,
                FileName = "Scan " + DateTime.Now.ToString("yyyy-MM-dd HH-mm") + ".pdf"
            };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true)
                return;
            SavePdf(dialog.FileName);
        }

        async void SavePdf(string path)
        {
            var pages = new List<ScannedPage>();
            foreach (var item in _pages)
                pages.Add(item.Page);
            Status.Text = "Saving " + Pages(pages.Count) + " to " + path + "...";
            SavePdfButton.IsEnabled = false;
            try
            {
                await Task.Run(() => ScanWork.SavePdf(pages, path));
                _unsaved = false;
                _lastPdf = path;
                _settings.LastFolder = Path.GetDirectoryName(path);
                ScanWork.SaveSettings(_settings);
                Status.Text = "Saved " + Pages(pages.Count) + " to " + path + ". Press Clear all to start a new document.";
                OpenPdfButton.Visibility = Visibility.Visible;
            }
            catch (Exception ex)
            {
                Status.Text = "Could not save the PDF: " + ex.Message;
            }
            UpdateButtons();
        }

        void OpenPdf_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_lastPdf) || !File.Exists(_lastPdf))
                return;
            try
            {
                Process.Start(new ProcessStartInfo(_lastPdf) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Status.Text = "Could not open the PDF: " + ex.Message;
            }
        }

        void UpdateButtons()
        {
            bool any = _pages.Count > 0;
            bool selected = PagesList.SelectedItems.Count > 0;
            bool scanner = Scanners.SelectedItem != null;
            bool busy = _scanning || _importing;
            ScanButton.IsEnabled = !busy && !_auto && scanner;
            ScanButton.Content = _scanning ? "Scanning..." : "Scan";
            ClearButton.IsEnabled = any && !busy;
            SavePdfButton.IsEnabled = any && !busy;
            AddImageButton.IsEnabled = AddPdfButton.IsEnabled = !busy;
            LeftButton.IsEnabled = RightButton.IsEnabled = RotateButton.IsEnabled = RemoveButton.IsEnabled = selected && !busy;
            Scanners.IsEnabled = SourceBox.IsEnabled = ColorBox.IsEnabled = DpiBox.IsEnabled = PaperBox.IsEnabled =
                BrightnessSlider.IsEnabled = ContrastSlider.IsEnabled = SecondsBox.IsEnabled = !_scanning && !_auto;
            AutoButton.Content = _auto ? "Stop automatic scanning" : "Start automatic scanning";
            AutoButton.IsEnabled = _auto || (scanner && !busy);
            EmptyHint.Visibility = any || _slots.Count > 0 || _importing ? Visibility.Collapsed : Visibility.Visible;
            if (_slots.Count > 0)
                _slot.Number = _pages.Count + 1;
            PagesHeader.Text = any ? "SCANNED PAGES (" + _pages.Count + ")" : "SCANNED PAGES";
        }

        // Asked by the window before it closes.
        public bool CanClose()
        {
            if (_unsaved && _pages.Count > 0)
            {
                var answer = MessageBox.Show(Window.GetWindow(this),
                    Pages(_pages.Count) + " scanned in Scan mode have not been saved to a PDF. Close anyway and lose them?",
                    "Unsaved scans", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (answer != MessageBoxResult.Yes)
                    return false;
            }
            StopAuto(null);
            try
            {
                if (Directory.Exists(_sessionFolder))
                    Directory.Delete(_sessionFolder, true);
            }
            catch (Exception)
            {
            }
            return true;
        }

        static void DeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
            catch (Exception)
            {
            }
        }
    }

    // The tile after the last page while automatic scanning runs: a ring counting down to the next scan,
    // then "Scanning..." while the scanner works.
    public sealed class ScanSlot : INotifyPropertyChanged
    {
        const double Diameter = 84, Stroke = 7;
        int _number;

        public bool IsSlot
        {
            get { return true; }
        }

        public int Number
        {
            get { return _number; }
            set
            {
                if (_number == value)
                    return;
                _number = value;
                Changed("Caption");
            }
        }

        public string Caption
        {
            get { return "Page " + _number + " next"; }
        }

        public string Heading { get; private set; }
        public string Seconds { get; private set; }
        public string Hint { get; private set; }
        public Geometry Ring { get; private set; }
        public Visibility CountdownVisibility { get; private set; }
        public Visibility ScanningVisibility { get; private set; }

        public void ShowCountdown(int number, int seconds, int total)
        {
            Number = number;
            Heading = "NEXT SCAN IN";
            Seconds = Math.Max(0, seconds).ToString(CultureInfo.CurrentCulture);
            Hint = "Put the next page on the scanner";
            Ring = Arc(total > 0 ? Math.Max(0, Math.Min(1, seconds / (double)total)) : 0);
            CountdownVisibility = Visibility.Visible;
            ScanningVisibility = Visibility.Collapsed;
            ChangedAll();
        }

        public void ShowScanning(int number, bool feeder)
        {
            Number = number;
            Heading = "SCANNING";
            Seconds = "";
            Hint = feeder ? "Taking the pages from the feeder" : "Do not move the page";
            Ring = null;
            CountdownVisibility = Visibility.Collapsed;
            ScanningVisibility = Visibility.Visible;
            ChangedAll();
        }

        // The part of the ring still to count down, clockwise from the top.
        public static Geometry Arc(double fraction)
        {
            double radius = (Diameter - Stroke) / 2;
            var center = new Point(Diameter / 2, Diameter / 2);
            if (fraction <= 0)
                return Geometry.Empty;
            if (fraction >= 0.9999)
            {
                var circle = new EllipseGeometry(center, radius, radius);
                circle.Freeze();
                return circle;
            }
            double angle = fraction * 2 * Math.PI;
            var start = new Point(center.X, center.Y - radius);
            var end = new Point(center.X + radius * Math.Sin(angle), center.Y - radius * Math.Cos(angle));
            var geometry = new StreamGeometry();
            using (var context = geometry.Open())
            {
                context.BeginFigure(start, false, false);
                context.ArcTo(end, new Size(radius, radius), 0, fraction > 0.5, SweepDirection.Clockwise, true, false);
            }
            geometry.Freeze();
            return geometry;
        }

        public event PropertyChangedEventHandler PropertyChanged;

        void ChangedAll()
        {
            Changed("Heading");
            Changed("Seconds");
            Changed("Hint");
            Changed("Ring");
            Changed("CountdownVisibility");
            Changed("ScanningVisibility");
        }

        void Changed(string name)
        {
            var handler = PropertyChanged;
            if (handler != null)
                handler(this, new PropertyChangedEventArgs(name));
        }
    }

    sealed class PageTemplateSelector : DataTemplateSelector
    {
        readonly DataTemplate _page;
        readonly DataTemplate _slot;

        public PageTemplateSelector(DataTemplate page, DataTemplate slot)
        {
            _page = page;
            _slot = slot;
        }

        public override DataTemplate SelectTemplate(object item, DependencyObject container)
        {
            return item is ScanSlot ? _slot : _page;
        }
    }
}
