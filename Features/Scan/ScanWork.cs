using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml.Serialization;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace OfficeWorkAssistant.Features.Scan
{
    public enum ScanSource
    {
        Flatbed,
        Feeder
    }

    public enum ScanColor
    {
        Color,
        Grayscale,
        BlackAndWhite
    }

    public enum ScanPaper
    {
        FullArea,
        A4,
        Letter,
        Legal,
        A5
    }

    // The scan choices, remembered between runs of the app (ScanWork.LoadSettings / SaveSettings).
    public sealed class ScanSettings
    {
        public string ScannerId { get; set; }
        public ScanSource Source { get; set; }
        public ScanColor Color { get; set; }
        public int Dpi { get; set; }
        public ScanPaper Paper { get; set; }
        // -100..100, 0 leaves the scanner's own setting.
        public int Brightness { get; set; }
        public int Contrast { get; set; }
        public int AutoSeconds { get; set; }
        public string LastFolder { get; set; }

        public ScanSettings()
        {
            ScannerId = "";
            Source = ScanSource.Flatbed;
            Color = ScanColor.Color;
            Dpi = 200;
            Paper = ScanPaper.A4;
            AutoSeconds = 10;
            LastFolder = "";
        }
    }

    public sealed class ScannerInfo
    {
        public string Id { get; set; }
        public string Name { get; set; }

        public override string ToString()
        {
            return Name;
        }
    }

    // One scanned page kept on disk in the session folder. Rotation is applied only when the PDF is written,
    // so turning a page never re-compresses the image.
    // A page taken from a loaded PDF also names that PDF (a copy in the session folder) and its page number:
    // Save PDF copies that page as it is, and FilePath is only its preview picture.
    public sealed class ScannedPage
    {
        public string FilePath { get; set; }
        public int PixelWidth { get; set; }
        public int PixelHeight { get; set; }
        public double Dpi { get; set; }
        public int Rotation { get; set; }
        public string PdfPath { get; set; }
        public int PdfPage { get; set; }
        // False when the PDF page could not be drawn, so FilePath shows a stand-in instead of the page.
        public bool HasPreview { get; set; }
    }

    // Scanning through Windows Image Acquisition (WIA 2.0 Automation, part of Windows Vista and later,
    // so Windows 7 SP1 has it without installing anything). WIA objects are late-bound COM objects
    // used on a private STA thread, so the window stays responsive while the scanner works.
    public static class ScanWork
    {
        const int ScannerDeviceType = 1;

        // Device properties.
        const int DocumentHandlingSelect = 3088;
        const int DocumentHandlingStatus = 3087;
        const int Pages = 3096;
        const int Feeder = 1;
        const int Flatbed = 2;
        const int FeedReady = 1;

        // Item properties.
        const int CurrentIntent = 6146;
        const int HorizontalResolution = 6147;
        const int VerticalResolution = 6148;
        const int HorizontalStart = 6149;
        const int VerticalStart = 6150;
        const int HorizontalExtent = 6151;
        const int VerticalExtent = 6152;
        const int BrightnessProperty = 6154;
        const int ContrastProperty = 6155;
        const int DataType = 4103;
        const int Depth = 4104;

        const string BmpFormat = "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}";
        const int MaxFeederPages = 500;

        public const int PaperEmpty = unchecked((int)0x80210003);

        static readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Office Work Assistant", "scan-settings.xml");

        public static string DefaultFolder
        {
            get
            {
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Office Work Assistant", "Scans");
            }
        }

        public static ScanSettings LoadSettings()
        {
            try
            {
                if (File.Exists(SettingsPath))
                    using (var stream = File.OpenRead(SettingsPath))
                    {
                        var settings = (ScanSettings)new XmlSerializer(typeof(ScanSettings)).Deserialize(stream);
                        if (settings != null)
                            return settings;
                    }
            }
            catch (Exception)
            {
                // A damaged settings file just means starting from the defaults.
            }
            return new ScanSettings();
        }

        public static void SaveSettings(ScanSettings settings)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath));
                using (var stream = File.Create(SettingsPath))
                    new XmlSerializer(typeof(ScanSettings)).Serialize(stream, settings);
            }
            catch (Exception)
            {
                // Remembering the choices is a convenience; never fail a scan over it.
            }
        }

        // Runs work on a new STA thread, as WIA's COM objects need.
        static Task<T> OnStaThread<T>(Func<T> work)
        {
            var done = new TaskCompletionSource<T>();
            var thread = new Thread(() =>
            {
                try
                {
                    done.SetResult(work());
                }
                catch (Exception ex)
                {
                    done.SetException(ex);
                }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            return done.Task;
        }

        static dynamic CreateManager()
        {
            var type = Type.GetTypeFromProgID("WIA.DeviceManager");
            if (type == null)
                throw new InvalidOperationException(
                    "Windows Image Acquisition (WIA) is not available on this computer, so scanners cannot be used.");
            return Activator.CreateInstance(type);
        }

        public static Task<List<ScannerInfo>> FindScannersAsync()
        {
            return OnStaThread(() =>
            {
                var list = new List<ScannerInfo>();
                dynamic manager = CreateManager();
                try
                {
                    dynamic infos = manager.DeviceInfos;
                    int count = infos.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic info = infos[i];
                        if ((int)info.Type != ScannerDeviceType)
                            continue;
                        list.Add(new ScannerInfo { Id = (string)info.DeviceID, Name = Text(info.Properties, "Name") });
                    }
                }
                finally
                {
                    Release(manager);
                }
                return list;
            });
        }

        static string Text(dynamic properties, string name)
        {
            try
            {
                object value = properties[name].Value;
                return value == null ? "" : value.ToString();
            }
            catch (Exception)
            {
                return "";
            }
        }

        // Scans one flatbed page, or every page in the feeder. Each page is saved into folder and handed to
        // onPage as soon as it arrives (on the scan thread). Warnings lists the settings the scanner refused.
        public static Task<int> ScanAsync(ScanSettings settings, string folder, Action<ScannedPage> onPage, List<string> warnings)
        {
            var copy = Copy(settings);
            return OnStaThread(() => Scan(copy, folder, onPage, warnings));
        }

        static ScanSettings Copy(ScanSettings settings)
        {
            return new ScanSettings
            {
                ScannerId = settings.ScannerId,
                Source = settings.Source,
                Color = settings.Color,
                Dpi = settings.Dpi,
                Paper = settings.Paper,
                Brightness = settings.Brightness,
                Contrast = settings.Contrast,
                AutoSeconds = settings.AutoSeconds,
                LastFolder = settings.LastFolder
            };
        }

        static int Scan(ScanSettings settings, string folder, Action<ScannedPage> onPage, List<string> warnings)
        {
            Directory.CreateDirectory(folder);
            dynamic manager = CreateManager();
            dynamic device = null;
            try
            {
                device = Connect(manager, settings.ScannerId);
                bool feeder = settings.Source == ScanSource.Feeder;
                if (feeder)
                {
                    if (!SetProperty(device.Properties, DocumentHandlingSelect, Feeder))
                        throw new InvalidOperationException("This scanner has no document feeder, or it cannot be selected. Choose Flatbed.");
                    SetProperty(device.Properties, Pages, 1);
                }
                else
                {
                    // Not every flatbed scanner has this property; that is fine.
                    SetProperty(device.Properties, DocumentHandlingSelect, Flatbed);
                }

                dynamic item = device.Items[1];
                double dpi = Configure(item, settings, warnings);

                int scanned = 0;
                while (true)
                {
                    if (feeder && scanned > 0 && !FeederReady(device))
                        break;
                    object image;
                    try
                    {
                        image = Transfer(item);
                    }
                    catch (COMException ex)
                    {
                        if (feeder && ex.ErrorCode == PaperEmpty)
                        {
                            if (scanned == 0)
                                throw new InvalidOperationException("The document feeder is empty. Put the pages in the feeder and scan again.");
                            break;
                        }
                        throw;
                    }
                    var page = SaveImage(image, folder, settings.Color, dpi);
                    Release(image);
                    scanned++;
                    onPage(page);
                    if (!feeder || scanned >= MaxFeederPages)
                        break;
                }
                return scanned;
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(Describe(ex), ex);
            }
            finally
            {
                Release(device);
                Release(manager);
            }
        }

        static dynamic Connect(dynamic manager, string id)
        {
            dynamic infos = manager.DeviceInfos;
            int count = infos.Count;
            dynamic first = null;
            for (int i = 1; i <= count; i++)
            {
                dynamic info = infos[i];
                if ((int)info.Type != ScannerDeviceType)
                    continue;
                if (first == null)
                    first = info;
                if (!string.IsNullOrEmpty(id) && (string)info.DeviceID == id)
                    return info.Connect();
            }
            if (first == null)
                throw new InvalidOperationException("No scanner was found. Check that the scanner is switched on, connected, and its driver is installed, then press Refresh.");
            if (!string.IsNullOrEmpty(id))
                throw new InvalidOperationException("The chosen scanner is not available now. Check that it is switched on and connected, then press Refresh.");
            return first.Connect();
        }

        static bool FeederReady(dynamic device)
        {
            object status = GetProperty(device.Properties, DocumentHandlingStatus);
            if (status == null)
                return true; // Unknown: try the next page and stop on "paper empty".
            try
            {
                return (Convert.ToInt32(status) & FeedReady) != 0;
            }
            catch (Exception)
            {
                return true;
            }
        }

        // Sets color, resolution, area, brightness and contrast. Returns the resolution actually used.
        static double Configure(dynamic item, ScanSettings settings, List<string> warnings)
        {
            dynamic properties = item.Properties;
            int intent, dataType, depth;
            switch (settings.Color)
            {
                case ScanColor.Grayscale:
                    intent = 2; dataType = 2; depth = 8;
                    break;
                case ScanColor.BlackAndWhite:
                    intent = 4; dataType = 0; depth = 1;
                    break;
                default:
                    intent = 1; dataType = 3; depth = 24;
                    break;
            }
            // The intent comes first: some drivers reset the other properties when it changes.
            bool colorSet = SetProperty(properties, CurrentIntent, intent);
            colorSet |= SetProperty(properties, DataType, dataType);
            SetProperty(properties, Depth, depth);
            if (!colorSet)
                warnings.Add("The scanner did not accept the color mode; it used its own.");

            int dpi = settings.Dpi > 0 ? settings.Dpi : 200;
            bool dpiSet = SetProperty(properties, HorizontalResolution, dpi);
            dpiSet &= SetProperty(properties, VerticalResolution, dpi);
            object actual = GetProperty(properties, HorizontalResolution);
            double used = dpi;
            if (actual != null)
            {
                try
                {
                    used = Convert.ToDouble(actual);
                }
                catch (Exception)
                {
                }
            }
            if (!dpiSet || Math.Abs(used - dpi) > 0.5)
                warnings.Add("The scanner does not support " + dpi + " DPI; it used " + used + " DPI.");

            if (settings.Paper != ScanPaper.FullArea)
            {
                double width, height;
                PaperInches(settings.Paper, out width, out height);
                SetProperty(properties, HorizontalStart, 0);
                SetProperty(properties, VerticalStart, 0);
                bool w = SetProperty(properties, HorizontalExtent, Clamp(properties, HorizontalExtent, (int)Math.Round(width * used)));
                bool h = SetProperty(properties, VerticalExtent, Clamp(properties, VerticalExtent, (int)Math.Round(height * used)));
                if (!w || !h)
                    warnings.Add("The scanner did not accept the page size; it scanned its whole area.");
            }

            if (settings.Brightness != 0 && !SetPercent(properties, BrightnessProperty, settings.Brightness))
                warnings.Add("The scanner does not let the brightness be changed.");
            if (settings.Contrast != 0 && !SetPercent(properties, ContrastProperty, settings.Contrast))
                warnings.Add("The scanner does not let the contrast be changed.");
            return used > 0 ? used : dpi;
        }

        public static void PaperInches(ScanPaper paper, out double width, out double height)
        {
            switch (paper)
            {
                case ScanPaper.Letter:
                    width = 8.5; height = 11;
                    break;
                case ScanPaper.Legal:
                    width = 8.5; height = 14;
                    break;
                case ScanPaper.A5:
                    width = 148 / 25.4; height = 210 / 25.4;
                    break;
                default:
                    width = 210 / 25.4; height = 297 / 25.4;
                    break;
            }
        }

        static dynamic Find(dynamic properties, int id)
        {
            int count = properties.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic property = properties[i];
                if ((int)property.PropertyID == id)
                    return property;
            }
            return null;
        }

        static object GetProperty(dynamic properties, int id)
        {
            try
            {
                dynamic property = Find(properties, id);
                return property == null ? null : (object)property.Value;
            }
            catch (Exception)
            {
                return null;
            }
        }

        static bool SetProperty(dynamic properties, int id, int value)
        {
            try
            {
                dynamic property = Find(properties, id);
                if (property == null || (bool)property.IsReadOnly)
                    return false;
                property.Value = value;
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        // The value clipped to the property's allowed range, so a page larger than the glass scans the whole glass.
        static int Clamp(dynamic properties, int id, int value)
        {
            try
            {
                dynamic property = Find(properties, id);
                if (property != null && (int)property.SubType == 1)
                {
                    int max = Convert.ToInt32(property.SubTypeMax);
                    if (value > max)
                        return max;
                }
            }
            catch (Exception)
            {
            }
            return value;
        }

        // Maps -100..100 onto the property's own range (often -1000..1000 or 0..255).
        static bool SetPercent(dynamic properties, int id, int percent)
        {
            try
            {
                dynamic property = Find(properties, id);
                if (property == null || (bool)property.IsReadOnly)
                    return false;
                int min = -100, max = 100;
                if ((int)property.SubType == 1)
                {
                    min = Convert.ToInt32(property.SubTypeMin);
                    max = Convert.ToInt32(property.SubTypeMax);
                }
                double middle = (min + max) / 2.0;
                double half = (max - min) / 2.0;
                int value = (int)Math.Round(middle + half * Math.Max(-100, Math.Min(100, percent)) / 100.0);
                property.Value = value;
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        static object Transfer(dynamic item)
        {
            // BMP is the one format every WIA driver must give; it is re-encoded below.
            try
            {
                return item.Transfer(BmpFormat);
            }
            catch (COMException ex)
            {
                if (ex.ErrorCode == PaperEmpty)
                    throw;
                return item.Transfer();
            }
        }

        static ScannedPage SaveImage(dynamic image, string folder, ScanColor color, double dpi)
        {
            byte[] data = (byte[])image.FileData.BinaryData;
            BitmapSource bitmap;
            using (var stream = new MemoryStream(data))
            {
                var decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
                bitmap = decoder.Frames[0];
            }
            return SaveBitmap(bitmap, folder, color, dpi);
        }

        // Black and white pages are kept as PNG (small and sharp), others as JPEG.
        public static ScannedPage SaveBitmap(BitmapSource bitmap, string folder, ScanColor color, double dpi)
        {
            Directory.CreateDirectory(folder);
            bool png = color == ScanColor.BlackAndWhite;
            BitmapEncoder encoder = png ? (BitmapEncoder)new PngBitmapEncoder() : new JpegBitmapEncoder { QualityLevel = 88 };
            encoder.Frames.Add(BitmapFrame.Create(bitmap));
            string path = Path.Combine(folder, "page-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" +
                Guid.NewGuid().ToString("N").Substring(0, 6) + (png ? ".png" : ".jpg"));
            using (var file = File.Create(path))
                encoder.Save(file);
            return new ScannedPage
            {
                FilePath = path,
                PixelWidth = bitmap.PixelWidth,
                PixelHeight = bitmap.PixelHeight,
                Dpi = dpi > 0 ? dpi : 200
            };
        }

        // The new page order after moving the given items (kept in their current order) so they land
        // before the item now at position insertAt; insertAt equal to the count means the end.
        public static List<T> Reorder<T>(IList<T> items, IList<T> moved, int insertAt)
        {
            var rest = new List<T>();
            int target = 0;
            for (int i = 0; i < items.Count; i++)
            {
                if (moved.Contains(items[i]))
                    continue;
                if (i < insertAt)
                    target++;
                rest.Add(items[i]);
            }
            var block = new List<T>();
            foreach (var item in items)
                if (moved.Contains(item))
                    block.Add(item);
            rest.InsertRange(Math.Min(target, rest.Count), block);
            return rest;
        }

        // Writes every page, in order, into one PDF. Each scanned page has the paper size of its scan;
        // a page from a loaded PDF is copied as it is, with its turn applied.
        public static void SavePdf(IList<ScannedPage> pages, string path)
        {
            if (pages == null || pages.Count == 0)
                throw new InvalidOperationException("There are no scanned pages to save.");
            string folder = Path.GetDirectoryName(Path.GetFullPath(path));
            Directory.CreateDirectory(folder);
            string temp = Path.Combine(folder, "~" + Guid.NewGuid().ToString("N") + ".tmp");
            // Loaded PDFs whose pages are copied, opened once each.
            var sources = new Dictionary<string, PdfDocument>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using (var document = new PdfDocument())
                {
                    document.Info.Title = Path.GetFileNameWithoutExtension(path);
                    document.Info.Creator = "Office Work Assistant";
                    foreach (var scanned in pages)
                    {
                        int rotation = ((scanned.Rotation % 360) + 360) % 360;
                        if (!string.IsNullOrEmpty(scanned.PdfPath))
                        {
                            PdfDocument source;
                            if (!sources.TryGetValue(scanned.PdfPath, out source))
                            {
                                source = PdfReader.Open(scanned.PdfPath, PdfDocumentOpenMode.Import);
                                sources.Add(scanned.PdfPath, source);
                            }
                            var copied = document.AddPage(source.Pages[scanned.PdfPage]);
                            copied.Rotate = rotation;
                            continue;
                        }
                        using (var stream = new MemoryStream(File.ReadAllBytes(scanned.FilePath)))
                        using (var image = XImage.FromStream(stream))
                        {
                            double dpi = scanned.Dpi > 0 ? scanned.Dpi : 200;
                            double width = image.PixelWidth * 72.0 / dpi;
                            double height = image.PixelHeight * 72.0 / dpi;
                            var page = document.AddPage();
                            page.Width = XUnit.FromPoint(width);
                            page.Height = XUnit.FromPoint(height);
                            using (var graphics = XGraphics.FromPdfPage(page))
                                graphics.DrawImage(image, 0, 0, width, height);
                            if (rotation != 0)
                                page.Rotate = rotation;
                        }
                    }
                    document.Save(temp);
                }
                if (File.Exists(path))
                    File.Delete(path);
                File.Move(temp, path);
            }
            finally
            {
                foreach (var source in sources.Values)
                    source.Dispose();
                if (File.Exists(temp))
                    File.Delete(temp);
            }
        }

        // ---- Loading a PDF: one page item per PDF page ----

        // Previews are drawn at this resolution, with the long side at most PreviewMaxPixels.
        const double PreviewDpi = 150;
        const int PreviewMaxPixels = 2500;

        // Splits a PDF into pages: the PDF is copied into folder and each of its pages becomes a ScannedPage
        // that Save PDF copies unchanged. Each page's preview is drawn by PDFium; when PDFium is missing or
        // fails on a page, that page shows a stand-in with its page number.
        // progress (on the loading thread) gets (0, total, null) once the PDF is open, then (done, total, page)
        // as each page is ready, so pages can be shown while the rest are still drawn.
        public static Task<List<ScannedPage>> LoadPdfAsync(string path, string folder, Action<int, int, ScannedPage> progress = null)
        {
            // WPF drawing (the stand-in pictures) needs an STA thread.
            return OnStaThread(() => LoadPdf(path, folder, progress));
        }

        public static List<ScannedPage> LoadPdf(string path, string folder, Action<int, int, ScannedPage> progress = null)
        {
            Directory.CreateDirectory(folder);
            string copy = Path.Combine(folder, "source-" + Guid.NewGuid().ToString("N") + ".pdf");
            File.Copy(path, copy);
            var sizes = new List<Size>();
            var turns = new List<int>();
            try
            {
                PdfDocument document;
                try
                {
                    document = PdfReader.Open(copy, PdfDocumentOpenMode.Import);
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException("Could not open the PDF " + Path.GetFileName(path) + ". " + ex.Message, ex);
                }
                using (document)
                {
                    if (document.SecuritySettings.IsEncrypted)
                        throw new InvalidOperationException("The PDF " + Path.GetFileName(path) + " is protected, so its pages cannot be taken out.");
                    if (document.PageCount == 0)
                        throw new InvalidOperationException("The PDF " + Path.GetFileName(path) + " has no pages.");
                    foreach (PdfPage page in document.Pages)
                    {
                        double width = page.MediaBox.Width, height = page.MediaBox.Height;
                        sizes.Add(width > 0 && height > 0 ? new Size(width, height) : new Size(595, 842));
                        turns.Add(((page.Rotate % 360) + 360) % 360);
                    }
                }
            }
            catch (Exception)
            {
                TryDelete(copy);
                throw;
            }

            int total = sizes.Count;
            if (progress != null)
                progress(0, total, null);
            var pages = new List<ScannedPage>();
            Pdfium.Document drawer = null;
            try
            {
                try
                {
                    drawer = Pdfium.Open(copy);
                }
                catch (Exception)
                {
                    // No previews then; the pages themselves are still fine.
                }
                for (int i = 0; i < total; i++)
                {
                    BitmapSource picture = null;
                    double dpi = 0;
                    if (drawer != null)
                    {
                        try
                        {
                            picture = drawer.Render(i, turns[i], PreviewDpi, PreviewMaxPixels, out dpi);
                        }
                        catch (Exception)
                        {
                            picture = null;
                        }
                    }
                    bool preview = picture != null;
                    if (!preview)
                    {
                        picture = StandIn(i + 1, sizes[i].Width, sizes[i].Height);
                        dpi = picture.PixelWidth * 72.0 / sizes[i].Width;
                    }
                    var scanned = SaveBitmap(Savable(picture), folder, preview ? ScanColor.Color : ScanColor.BlackAndWhite, dpi);
                    scanned.PdfPath = copy;
                    scanned.PdfPage = i;
                    scanned.HasPreview = preview;
                    scanned.Rotation = turns[i];
                    pages.Add(scanned);
                    if (progress != null)
                        progress(i + 1, total, scanned);
                }
            }
            finally
            {
                if (drawer != null)
                    drawer.Dispose();
                if (pages.Count == 0)
                    TryDelete(copy);
            }
            return pages;
        }

        static void TryDelete(string path)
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

        // JPEG and PNG encoders take only some pixel formats; others go to 24-bit color first.
        static BitmapSource Savable(BitmapSource bitmap)
        {
            var format = bitmap.Format;
            if (format == PixelFormats.Bgr24 || format == PixelFormats.Gray8 || format == PixelFormats.BlackWhite ||
                format == PixelFormats.Indexed1 || format == PixelFormats.Bgr32)
                return bitmap;
            var converted = new FormatConvertedBitmap(bitmap, PixelFormats.Bgr24, null, 0);
            converted.Freeze();
            return converted;
        }

        // A white page of the PDF page's shape saying which page it is, for pages that are not one picture.
        static BitmapSource StandIn(int number, double width, double height)
        {
            const double Long = 900;
            double scale = Long / Math.Max(width, height);
            int w = Math.Max(1, (int)Math.Round(width * scale)), h = Math.Max(1, (int)Math.Round(height * scale));
            var visual = new DrawingVisual();
            using (var context = visual.RenderOpen())
            {
                context.DrawRectangle(Brushes.White, new Pen(Brushes.Gray, 4), new Rect(2, 2, w - 4, h - 4));
                var typeface = new Typeface("Segoe UI");
                var title = new FormattedText("PDF page " + number, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                    typeface, w / 9.0, Brushes.DimGray, 1.0);
                var note = new FormattedText("No preview. The page is kept\nas it is in the PDF.", CultureInfo.CurrentCulture,
                    FlowDirection.LeftToRight, typeface, w / 22.0, Brushes.Gray, 1.0);
                note.TextAlignment = TextAlignment.Center;
                title.TextAlignment = TextAlignment.Center;
                context.DrawText(title, new Point(w / 2.0, h / 2.0 - title.Height));
                context.DrawText(note, new Point(w / 2.0, h / 2.0 + 10));
            }
            var bitmap = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual);
            bitmap.Freeze();
            return bitmap;
        }

        public static string Describe(COMException ex)
        {
            switch ((uint)ex.ErrorCode)
            {
                case 0x80210002: return "Paper is jammed in the scanner's feeder.";
                case 0x80210003: return "The document feeder is empty.";
                case 0x80210004: return "There is a problem with the paper in the scanner's feeder.";
                case 0x80210005: return "The scanner is offline. Check that it is switched on and connected.";
                case 0x80210006: return "The scanner is busy. Wait a moment and try again.";
                case 0x80210007: return "The scanner is warming up. Wait a moment and try again.";
                case 0x80210008: return "The scanner needs attention. Check its panel or screen.";
                case 0x8021000A: return "The computer cannot communicate with the scanner. Check the cable or network.";
                case 0x80210015: return "No scanner is available. Check that it is switched on and connected.";
                case 0x80210016: return "The scanner's cover is open.";
                case 0x80210017: return "The scanner's lamp is off.";
                case 0x80040154: return "Windows Image Acquisition (WIA) is not available on this computer.";
                default: return "The scanner reported an error: " + ex.Message;
            }
        }

        static void Release(object com)
        {
            try
            {
                if (com != null && Marshal.IsComObject(com))
                    Marshal.ReleaseComObject(com);
            }
            catch (Exception)
            {
            }
        }
    }
}
