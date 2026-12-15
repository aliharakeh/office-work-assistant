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
