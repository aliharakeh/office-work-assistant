using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using OfficeWorkAssistant.Features.Scan;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

internal static class ScanSmokeTests
{
    static int _checks;

    static void Check(bool condition, string message)
    {
        if (!condition)
            throw new Exception(message);
        _checks++;
    }

    static BitmapSource Bitmap(int width, int height, PixelFormat format)
    {
        int stride = (width * format.BitsPerPixel + 7) / 8;
        var pixels = new byte[stride * height];
        for (int i = 0; i < pixels.Length; i += 3)
            pixels[i] = 0x80;
        BitmapPalette palette = format == PixelFormats.Indexed1 ? BitmapPalettes.BlackAndWhite : null;
        var bitmap = BitmapSource.Create(width, height, 96, 96, format, palette, pixels, stride);
        bitmap.Freeze();
        return bitmap;
    }

    [STAThread]
    static int Main()
    {
        string folder = Path.Combine(Path.GetTempPath(), "ScanSmokeTests-" + Guid.NewGuid().ToString("N"));
        try
        {
            // An A4 page at 200 DPI in color, a grayscale one at 100 DPI turned a quarter turn, and a black and white one.
            var pages = new List<ScannedPage>();
            pages.Add(ScanWork.SaveBitmap(Bitmap(1654, 2339, PixelFormats.Bgr24), folder, ScanColor.Color, 200));
            var gray = ScanWork.SaveBitmap(Bitmap(850, 1100, PixelFormats.Gray8), folder, ScanColor.Grayscale, 100);
            gray.Rotation = 90;
            pages.Add(gray);
            pages.Add(ScanWork.SaveBitmap(Bitmap(1700, 2200, PixelFormats.Indexed1), folder, ScanColor.BlackAndWhite, 200));
            Check(pages[0].FilePath.EndsWith(".jpg"), "Color pages are JPEG.");
            Check(pages[2].FilePath.EndsWith(".png"), "Black and white pages are PNG.");
            Check(pages[0].PixelWidth == 1654 && pages[0].Dpi == 200, "Page size and DPI are kept.");

            string pdf = Path.Combine(folder, "out.pdf");
            ScanWork.SavePdf(pages, pdf);
            using (var document = PdfReader.Open(pdf, PdfDocumentOpenMode.Import))
            {
                Check(document.PageCount == 3, "Every page is in the PDF.");
                Check(Math.Abs(document.Pages[0].Width.Point - 595.4) < 1 && Math.Abs(document.Pages[0].Height.Point - 842) < 1,
                    "An A4 scan gives an A4 page: " + document.Pages[0].Width.Point + " x " + document.Pages[0].Height.Point);
                Check(Math.Abs(document.Pages[1].Width.Point - 612) < 1, "Page size follows each page's DPI.");
                Check(document.Pages[1].Rotate == 90, "Turned pages are rotated in the PDF.");
                Check(document.Pages[2].Rotate == 0, "Other pages are not rotated.");
            }

            // Saving again replaces the file, and no temporary files are left.
            ScanWork.SavePdf(pages.GetRange(0, 1), pdf);
            using (var document = PdfReader.Open(pdf, PdfDocumentOpenMode.Import))
                Check(document.PageCount == 1, "Saving again replaces the PDF.");
            Check(Directory.GetFiles(folder, "*.tmp").Length == 0, "No temporary files are left.");

            bool refused = false;
            try { ScanWork.SavePdf(new List<ScannedPage>(), pdf); } catch (InvalidOperationException) { refused = true; }
            Check(refused, "An empty page list is refused.");

            // Reordering: pages keep their relative order and land before the page at the drop position.
            var letters = new List<string> { "A", "B", "C", "D", "E" };
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "B", "D" }, 5)) == "ACEBD", "Move to end.");
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "D", "B" }, 0)) == "BDACE", "Move to start keeps page order.");
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "A" }, 3)) == "BCADE", "Drag forward lands before the target.");
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "E" }, 1)) == "AEBCD", "Drag backward lands before the target.");
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "C" }, 2)) == "ABCDE", "Dropping on itself changes nothing.");
            Check(string.Concat(ScanWork.Reorder(letters, new List<string> { "B", "C" }, 4)) == "ADBCE", "A block moves together.");

            // Loading a PDF: one page item per PDF page, each drawn by PDFium as its preview, with progress.
            string source = Path.Combine(folder, "source.pdf");
            using (var document = new PdfDocument())
            {
                using (var stream = new MemoryStream(File.ReadAllBytes(pages[0].FilePath)))
                using (var image = PdfSharp.Drawing.XImage.FromStream(stream))
                {
                    var first = document.AddPage();
                    first.Width = PdfSharp.Drawing.XUnit.FromPoint(595);
                    first.Height = PdfSharp.Drawing.XUnit.FromPoint(842);
                    using (var graphics = PdfSharp.Drawing.XGraphics.FromPdfPage(first))
                        graphics.DrawImage(image, 0, 0, 595, 842);
                }
                // A landscape page stored turned a quarter: its preview is the page before the turn.
                var second = document.AddPage();
                second.Width = PdfSharp.Drawing.XUnit.FromPoint(842);
                second.Height = PdfSharp.Drawing.XUnit.FromPoint(595);
                using (var graphics = PdfSharp.Drawing.XGraphics.FromPdfPage(second))
                    graphics.DrawRectangle(PdfSharp.Drawing.XBrushes.Red, 0, 0, 100, 100);
                second.Rotate = 90;
                var third = document.AddPage();
                using (var graphics = PdfSharp.Drawing.XGraphics.FromPdfPage(third))
                    graphics.DrawString("Hello", new PdfSharp.Drawing.XFont("Arial", 40), PdfSharp.Drawing.XBrushes.Black, 50, 80);
                document.Save(source);
            }
            string session = Path.Combine(folder, "session");
            var reports = new List<string>();
            var loaded = ScanWork.LoadPdfAsync(source, session,
                (done, total, page) => reports.Add(done + "/" + total + (page == null ? "" : "+"))).Result;
            Check(string.Join(" ", reports) == "0/3 1/3+ 2/3+ 3/3+", "Progress reports each page: " + string.Join(" ", reports));
            Check(loaded.Count == 3, "A PDF gives one item per page: " + loaded.Count);
            Check(Pdfium.Available, "PDFium loads (" + (Environment.Is64BitProcess ? "x64" : "x86") + ").");
            foreach (var page in loaded)
                Check(page.HasPreview && File.Exists(page.FilePath), "Every PDF page is drawn as its preview.");
            Check(loaded[0].PixelWidth == 1240 && Math.Abs(loaded[0].Dpi - 150) < 1,
                "Previews are drawn at 150 DPI: " + loaded[0].PixelWidth + " at " + loaded[0].Dpi);
            Check(loaded[1].Rotation == 90 && loaded[0].Rotation == 0, "The PDF's page turn is kept.");
            Check(loaded[1].PixelWidth > loaded[1].PixelHeight, "A turned page is drawn before its turn: " +
                loaded[1].PixelWidth + " x " + loaded[1].PixelHeight);
            var red = new FormatConvertedBitmap(new BitmapImage(new Uri(loaded[1].FilePath)), PixelFormats.Bgr32, null, 0);
            var corner = new byte[4];
            red.CopyPixels(new System.Windows.Int32Rect(20, 20, 1, 1), corner, 4, 0);
            Check(corner[2] > 200 && corner[1] < 80, "The drawing is in the preview, top left as on the unturned page.");
            var hello = new FormatConvertedBitmap(new BitmapImage(new Uri(loaded[2].FilePath)), PixelFormats.Gray8, null, 0);
            var row = new byte[hello.PixelWidth * hello.PixelHeight];
            hello.CopyPixels(row, hello.PixelWidth, 0);
            int dark = 0;
            foreach (byte value in row)
                if (value < 100)
                    dark++;
            Check(dark > 500, "Text pages are drawn too: " + dark + " dark pixels.");
            Check(loaded[0].PdfPath != source && loaded[0].PdfPath.StartsWith(session), "The PDF is copied into the session folder.");

            // Mixed save: a scanned page, then the PDF pages reordered, one turned again.
            loaded[2].Rotation = 270;
            var mixed = new List<ScannedPage> { pages[2], loaded[2], loaded[0], loaded[1] };
            string combined = Path.Combine(folder, "combined.pdf");
            ScanWork.SavePdf(mixed, combined);
            using (var document = PdfReader.Open(combined, PdfDocumentOpenMode.Import))
            {
                Check(document.PageCount == 4, "Scans and PDF pages save together.");
                Check(document.Pages[1].Rotate == 270, "A turned PDF page is saved turned.");
                Check(Math.Abs(document.Pages[3].Width.Point - 842) < 1 && document.Pages[3].Rotate == 90,
                    "A PDF page keeps its size and turn: " + document.Pages[3].Width.Point);
            }

            bool badPdf = false;
            string notPdf = Path.Combine(folder, "bad.pdf");
            File.WriteAllText(notPdf, "not a pdf");
            try { ScanWork.LoadPdf(notPdf, session); } catch (InvalidOperationException) { badPdf = true; }
            Check(badPdf, "A file that is not a PDF is refused.");
            Check(Directory.GetFiles(session, "*.pdf").Length == 1, "A refused PDF leaves no copy behind.");

            // WIA is part of Windows; listing scanners must work even with none attached.
            var scanners = ScanWork.FindScannersAsync().Result;
            Console.WriteLine("WIA scanners found: " + scanners.Count);
            foreach (var scanner in scanners)
                Console.WriteLine("  " + scanner.Name + " (" + scanner.Id + ")");
            _checks++;

            Console.WriteLine("Scan smoke tests passed: " + _checks + " checks.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine("FAILED: " + ex);
            return 1;
        }
        finally
        {
            try { Directory.Delete(folder, true); } catch (Exception) { }
        }
    }
}
