using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace OfficeWorkAssistant.Features.Scan
{
    // One scanned page at full size: zoom (Fit, 100 %, Ctrl+wheel), go to the previous or next page, turn it or delete it.
    // The page list stays in ScanPage; the window works on it through the callbacks it is given.
    public sealed class ScanViewerWindow : Window
    {
        // Large scans are shown at most this wide, which is still sharper than any screen.
        const int MaxPixels = 4000;
        static readonly double[] Steps = { 0.1, 0.15, 0.25, 0.33, 0.5, 0.67, 0.75, 1, 1.25, 1.5, 2, 3, 4 };

        readonly IList<ScanPage.PageItem> _pages;
        readonly Action<ScanPage.PageItem, int> _rotate;
        readonly Func<ScanPage.PageItem, bool> _delete;
        readonly Action<ScanPage.PageItem> _shown;
        readonly ScrollViewer _scroll = new ScrollViewer();
        readonly Image _image = new Image();
        readonly RotateTransform _turn = new RotateTransform();
        readonly TextBlock _position = new TextBlock();
        readonly TextBlock _zoomText = new TextBlock();
        readonly Button _previous;
        readonly Button _next;
        ScanPage.PageItem _item;
        BitmapSource _bitmap;
        double _zoom; // 0 means fit to the window.

        public ScanViewerWindow(IList<ScanPage.PageItem> pages, ScanPage.PageItem start,
            Action<ScanPage.PageItem, int> rotate, Func<ScanPage.PageItem, bool> delete, Action<ScanPage.PageItem> shown)
        {
            _pages = pages;
            _rotate = rotate;
            _delete = delete;
            _shown = shown;
            Title = "Scanned page";
            Width = 900;
            Height = 1000;
            MinWidth = 520;
            MinHeight = 400;
            // Placed by FitToScreen, so a tall page window never starts above or below the screen.
            WindowStartupLocation = WindowStartupLocation.Manual;
            SourceInitialized += (s, e) => FitToScreen();
            ShowInTaskbar = false;
            Background = new SolidColorBrush(Color.FromRgb(0x45, 0x5A, 0x64));

            var bar = new WrapPanel { Margin = new Thickness(8, 6, 8, 6) };
            _previous = Tool(bar, "◀ Previous", "Previous page (Left arrow, Page Up)", (s, e) => Go(-1));
            _next = Tool(bar, "Next ▶", "Next page (Right arrow, Page Down)", (s, e) => Go(1));
            _position.VerticalAlignment = VerticalAlignment.Center;
            _position.Margin = new Thickness(8, 0, 16, 0);
            _position.FontWeight = FontWeights.SemiBold;
            bar.Children.Add(_position);
            Tool(bar, "Fit", "Fit the whole page in the window (0)", (s, e) => SetZoom(0));
            Tool(bar, "100 %", "Actual scan pixels (1)", (s, e) => SetZoom(1));
            Tool(bar, "−", "Zoom out (-, Ctrl+wheel)", (s, e) => StepZoom(-1));
            Tool(bar, "+", "Zoom in (+, Ctrl+wheel)", (s, e) => StepZoom(1));
            _zoomText.VerticalAlignment = VerticalAlignment.Center;
            _zoomText.Margin = new Thickness(6, 0, 16, 0);
            _zoomText.MinWidth = 44;
            bar.Children.Add(_zoomText);
            Tool(bar, "↺ Turn left", "Turn the page a quarter turn counter-clockwise (L)", (s, e) => Turn(270));
            Tool(bar, "↻ Turn right", "Turn the page a quarter turn clockwise (R)", (s, e) => Turn(90));
            var deleteButton = Tool(bar, "✕ Delete page", "Delete this page (Delete)", (s, e) => DeleteCurrent());
            deleteButton.Foreground = Brushes.White;
            deleteButton.Background = new SolidColorBrush(Color.FromRgb(0xE5, 0x39, 0x35));
            deleteButton.Margin = new Thickness(16, 0, 0, 0);

            var top = new Border
            {
                Background = Brushes.White,
                BorderBrush = new SolidColorBrush(Color.FromRgb(0xDD, 0xE3, 0xE8)),
                BorderThickness = new Thickness(0, 0, 0, 1),
                Child = bar
            };
            DockPanel.SetDock(top, Dock.Top);

            _image.LayoutTransform = _turn;
            RenderOptions.SetBitmapScalingMode(_image, BitmapScalingMode.HighQuality);
            _image.HorizontalAlignment = HorizontalAlignment.Center;
            _image.VerticalAlignment = VerticalAlignment.Center;
            _image.Margin = new Thickness(12);
            var shadow = new Border { Child = _image, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
            _scroll.Content = shadow;
            _scroll.Focusable = false;
            _scroll.SizeChanged += (s, e) => Layout();
            _scroll.PreviewMouseWheel += Scroll_PreviewMouseWheel;

            var root = new DockPanel();
            root.Children.Add(top);
            root.Children.Add(_scroll);
            Content = root;
            KeyDown += Window_KeyDown;
            Show(start);
        }

        // ---- Keeping the window on the screen ----

        const int MonitorDefaultToNearest = 2;

        [StructLayout(LayoutKind.Sequential)]
        struct NativeRect
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct MonitorInfo
        {
            public int Size;
            public NativeRect Monitor;
            public NativeRect Work;
            public int Flags;
        }

        [DllImport("user32.dll")]
        static extern IntPtr MonitorFromWindow(IntPtr window, int flags);

        [DllImport("user32.dll")]
        static extern bool GetMonitorInfo(IntPtr monitor, ref MonitorInfo info);

        [DllImport("user32.dll")]
        static extern bool GetWindowRect(IntPtr window, out NativeRect rect);

        // Shrinks the window to the work area (the screen without the taskbar) of the monitor the main window is on,
        // and centers it over the main window without letting any edge, above all the title bar, leave that area.
        void FitToScreen()
        {
            IntPtr anchor = Owner != null ? new WindowInteropHelper(Owner).Handle : IntPtr.Zero;
            if (anchor == IntPtr.Zero)
                anchor = new WindowInteropHelper(this).Handle;
            var source = PresentationSource.FromVisual(this);
            Matrix toDips = source != null && source.CompositionTarget != null
                ? source.CompositionTarget.TransformFromDevice
                : Matrix.Identity;

            Rect work = SystemParameters.WorkArea;
            var info = new MonitorInfo { Size = Marshal.SizeOf(typeof(MonitorInfo)) };
            IntPtr monitor = MonitorFromWindow(anchor, MonitorDefaultToNearest);
            if (monitor != IntPtr.Zero && GetMonitorInfo(monitor, ref info))
                work = ToDips(info.Work, toDips);

            Rect around = work;
            NativeRect ownerRect;
            if (Owner != null && GetWindowRect(anchor, out ownerRect))
                around = ToDips(ownerRect, toDips);

            const double Gap = 8;
            double maxWidth = Math.Max(200, work.Width - 2 * Gap);
            double maxHeight = Math.Max(200, work.Height - 2 * Gap);
            MinWidth = Math.Min(MinWidth, maxWidth);
            MinHeight = Math.Min(MinHeight, maxHeight);
            Width = Math.Min(Width, maxWidth);
            Height = Math.Min(Height, maxHeight);

            double left = around.Left + (around.Width - Width) / 2;
            double top = around.Top + (around.Height - Height) / 2;
            Left = Math.Max(work.Left + Gap, Math.Min(left, work.Right - Gap - Width));
            Top = Math.Max(work.Top + Gap, Math.Min(top, work.Bottom - Gap - Height));
        }

        static Rect ToDips(NativeRect rect, Matrix toDips)
        {
            var topLeft = toDips.Transform(new Point(rect.Left, rect.Top));
            var bottomRight = toDips.Transform(new Point(rect.Right, rect.Bottom));
            return new Rect(topLeft, bottomRight);
        }

        static Button Tool(Panel bar, string text, string tip, RoutedEventHandler click)
        {
            var button = new Button { Content = text, ToolTip = tip, Padding = new Thickness(10, 3, 10, 3), Margin = new Thickness(0, 0, 4, 0), Focusable = false };
            button.Click += click;
            bar.Children.Add(button);
            return button;
        }

        void Show(ScanPage.PageItem item)
        {
            _item = item;
            _bitmap = item == null ? null : Load(item.Page.FilePath);
            _image.Source = _bitmap;
            _zoom = 0;
            Refresh();
            if (item != null && _shown != null)
                _shown(item);
        }

        static BitmapSource Load(string path)
        {
            try
            {
                var probe = BitmapFrame.Create(new Uri(path), BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
                var image = new BitmapImage();
                image.BeginInit();
                image.CacheOption = BitmapCacheOption.OnLoad;
                image.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
                if (probe.PixelWidth > MaxPixels)
                    image.DecodePixelWidth = MaxPixels;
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

        void Refresh()
        {
            int index = _item == null ? -1 : _pages.IndexOf(_item);
            _position.Text = index < 0 ? "No page" : "Page " + (index + 1) + " of " + _pages.Count;
            Title = index < 0 ? "Scanned page" : "Scanned page " + (index + 1) + " of " + _pages.Count;
            _previous.IsEnabled = index > 0;
            _next.IsEnabled = index >= 0 && index < _pages.Count - 1;
            _turn.Angle = _item == null ? 0 : _item.Rotation;
            Layout();
        }

        // Pixels of the scan, as wide and high as they show after turning.
        void ImageSize(out double width, out double height)
        {
            width = _bitmap == null ? 1 : _bitmap.PixelWidth;
            height = _bitmap == null ? 1 : _bitmap.PixelHeight;
            if (_item != null && _item.Rotation % 180 != 0)
            {
                double swap = width;
                width = height;
                height = swap;
            }
        }

        double FitZoom()
        {
            double width, height;
            ImageSize(out width, out height);
            double room = Math.Max(50, _scroll.ViewportWidth > 0 ? _scroll.ViewportWidth : _scroll.ActualWidth) - 24;
            double roomHeight = Math.Max(50, _scroll.ViewportHeight > 0 ? _scroll.ViewportHeight : _scroll.ActualHeight) - 24;
            return Math.Max(0.02, Math.Min(room / width, roomHeight / height));
        }

        void Layout()
        {
            if (_bitmap == null)
            {
                _zoomText.Text = "";
                return;
            }
            bool fit = _zoom <= 0;
            double zoom = fit ? FitZoom() : _zoom;
            _scroll.HorizontalScrollBarVisibility = fit ? ScrollBarVisibility.Disabled : ScrollBarVisibility.Auto;
            _scroll.VerticalScrollBarVisibility = fit ? ScrollBarVisibility.Disabled : ScrollBarVisibility.Auto;
            // Size before turning; the LayoutTransform swaps it when the page is turned.
            _image.Stretch = Stretch.Fill;
            _image.Width = _bitmap.PixelWidth * zoom;
            _image.Height = _bitmap.PixelHeight * zoom;
            _zoomText.Text = Math.Round(zoom * 100) + " %";
        }

        void SetZoom(double zoom)
        {
            _zoom = zoom;
            Layout();
        }

        void StepZoom(int direction)
        {
            double current = _zoom <= 0 ? FitZoom() : _zoom;
            double next = current;
            if (direction > 0)
            {
                next = Steps[Steps.Length - 1];
                foreach (double step in Steps)
                    if (step > current + 0.001) { next = step; break; }
            }
            else
            {
                next = Steps[0];
                for (int i = Steps.Length - 1; i >= 0; i--)
                    if (Steps[i] < current - 0.001) { next = Steps[i]; break; }
            }
            SetZoom(next);
        }

        void Scroll_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) != 0)
            {
                StepZoom(e.Delta > 0 ? 1 : -1);
                e.Handled = true;
            }
            else if (_zoom <= 0)
            {
                // A fitted page has nothing to scroll, so the wheel turns pages.
                Go(e.Delta > 0 ? -1 : 1);
                e.Handled = true;
            }
        }

        void Go(int step)
        {
            int index = _pages.IndexOf(_item) + step;
            if (index >= 0 && index < _pages.Count)
                Show(_pages[index]);
        }

        void Turn(int degrees)
        {
            if (_item == null)
                return;
            _rotate(_item, degrees);
            Refresh();
        }

        void DeleteCurrent()
        {
            if (_item == null)
                return;
            int index = _pages.IndexOf(_item);
            if (!_delete(_item))
                return;
            if (_pages.Count == 0)
            {
                Close();
                return;
            }
            Show(_pages[Math.Min(index, _pages.Count - 1)]);
        }

        void Window_KeyDown(object sender, KeyEventArgs e)
        {
            switch (e.Key)
            {
                case Key.Escape: Close(); break;
                case Key.Left: case Key.PageUp: Go(-1); break;
                case Key.Right: case Key.PageDown: Go(1); break;
                case Key.Home: if (_pages.Count > 0) Show(_pages[0]); break;
                case Key.End: if (_pages.Count > 0) Show(_pages[_pages.Count - 1]); break;
                case Key.Add: case Key.OemPlus: StepZoom(1); break;
                case Key.Subtract: case Key.OemMinus: StepZoom(-1); break;
                case Key.D0: case Key.NumPad0: SetZoom(0); break;
                case Key.D1: case Key.NumPad1: SetZoom(1); break;
                case Key.R: Turn(90); break;
                case Key.L: Turn(270); break;
                case Key.Delete: DeleteCurrent(); break;
                default: return;
            }
            e.Handled = true;
        }
    }

    // The line that shows where dragged pages will land: before or after the page under the mouse.
    sealed class InsertionAdorner : Adorner
    {
        readonly bool _after;
        static readonly Pen Line = MakePen();

        static Pen MakePen()
        {
            var pen = new Pen(new SolidColorBrush(Color.FromRgb(0x1E, 0x88, 0xE5)), 4);
            pen.Freeze();
            return pen;
        }

        public InsertionAdorner(UIElement element, bool after)
            : base(element)
        {
            _after = after;
            IsHitTestVisible = false;
        }

        protected override void OnRender(DrawingContext context)
        {
            var size = AdornedElement.RenderSize;
            double x = _after ? size.Width - 1 : 1;
            context.DrawLine(Line, new Point(x, 4), new Point(x, size.Height - 4));
        }
    }
}
