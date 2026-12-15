using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace OfficeWorkAssistant.Features.Scan
{
    // Draws PDF pages as pictures with PDFium (the PDF engine of Chrome), for the page previews of a loaded PDF.
    // The 2018 PdfiumViewer builds of pdfium.dll are used: they need only Windows XP or later and no C runtime.
    // The app ships x86\pdfium.dll and x64\pdfium.dll; the one matching the process is loaded first, so the
    // DllImports below bind to it. PDFium is not thread-safe, so every call holds Gate.
    public static class Pdfium
    {
        static readonly object Gate = new object();
        static bool _tried;
        static bool _available;

        const int RenderAnnotations = 0x01;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr LoadLibrary(string path);

        [DllImport("pdfium.dll")]
        static extern void FPDF_InitLibrary();

        [DllImport("pdfium.dll")]
        static extern IntPtr FPDF_LoadMemDocument(IntPtr data, int size, string password);

        [DllImport("pdfium.dll")]
        static extern void FPDF_CloseDocument(IntPtr document);

        [DllImport("pdfium.dll")]
        static extern int FPDF_GetPageCount(IntPtr document);

        [DllImport("pdfium.dll")]
        static extern IntPtr FPDF_LoadPage(IntPtr document, int index);

        [DllImport("pdfium.dll")]
        static extern void FPDF_ClosePage(IntPtr page);

        [DllImport("pdfium.dll")]
        static extern double FPDF_GetPageWidth(IntPtr page);

        [DllImport("pdfium.dll")]
        static extern double FPDF_GetPageHeight(IntPtr page);

        [DllImport("pdfium.dll")]
        static extern IntPtr FPDFBitmap_Create(int width, int height, int alpha);

        [DllImport("pdfium.dll")]
        static extern void FPDFBitmap_FillRect(IntPtr bitmap, int left, int top, int width, int height, uint color);

        [DllImport("pdfium.dll")]
        static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page, int x, int y, int width, int height, int rotate, int flags);

        [DllImport("pdfium.dll")]
        static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bitmap);

        [DllImport("pdfium.dll")]
        static extern int FPDFBitmap_GetStride(IntPtr bitmap);

        [DllImport("pdfium.dll")]
        static extern void FPDFBitmap_Destroy(IntPtr bitmap);

        // True when pdfium.dll could be loaded; otherwise loaded PDF pages get stand-in previews.
        public static bool Available
        {
            get
            {
                lock (Gate)
                {
                    if (_tried)
                        return _available;
                    _tried = true;
                    try
                    {
                        string folder = Path.GetDirectoryName(typeof(Pdfium).Assembly.Location);
                        string path = Path.Combine(folder, Environment.Is64BitProcess ? "x64" : "x86", "pdfium.dll");
                        if (File.Exists(path) && LoadLibrary(path) != IntPtr.Zero)
                        {
                            FPDF_InitLibrary();
                            _available = true;
                        }
                    }
                    catch (Exception)
                    {
                        _available = false;
                    }
                    return _available;
                }
            }
        }

        // Opens a PDF for drawing its pages, or returns null when PDFium is missing or cannot read the file.
        public static Document Open(string path)
        {
            if (!Available)
                return null;
            byte[] bytes = File.ReadAllBytes(path);
            lock (Gate)
            {
                IntPtr data = Marshal.AllocHGlobal(bytes.Length);
                Marshal.Copy(bytes, 0, data, bytes.Length);
                IntPtr document = FPDF_LoadMemDocument(data, bytes.Length, null);
                if (document == IntPtr.Zero)
                {
                    Marshal.FreeHGlobal(data);
                    return null;
                }
                return new Document(document, data);
            }
        }

        public sealed class Document : IDisposable
        {
            IntPtr _document;
            IntPtr _data; // PDFium reads from this memory until the document is closed.

            internal Document(IntPtr document, IntPtr data)
            {
                _document = document;
                _data = data;
            }

            public int PageCount
            {
                get
                {
                    lock (Gate)
                        return _document == IntPtr.Zero ? 0 : FPDF_GetPageCount(_document);
                }
            }

            // Draws page index (0-based) at about dpi, with its long side at most maxPixels, on white.
            // The picture is the page before its own /Rotate turn (rotation, in degrees), because the app
            // shows and saves that turn separately. dpiUsed is the resolution actually used.
            public BitmapSource Render(int index, int rotation, double dpi, int maxPixels, out double dpiUsed)
            {
                lock (Gate)
                {
                    if (_document == IntPtr.Zero)
                        throw new ObjectDisposedException("Document");
                    IntPtr page = FPDF_LoadPage(_document, index);
                    if (page == IntPtr.Zero)
                        throw new InvalidOperationException("PDFium could not read page " + (index + 1) + ".");
                    try
                    {
                        // The page size PDFium gives is the turned page; undo the turn while drawing.
                        int quarters = ((rotation % 360) + 360) % 360 / 90;
                        double width = FPDF_GetPageWidth(page), height = FPDF_GetPageHeight(page);
                        if (quarters % 2 == 1)
                        {
                            double swap = width;
                            width = height;
                            height = swap;
                        }
                        if (width <= 0 || height <= 0)
                            throw new InvalidOperationException("Page " + (index + 1) + " has no size.");
                        double scale = dpi / 72.0;
                        double longest = Math.Max(width, height) * scale;
                        if (longest > maxPixels)
                            scale *= maxPixels / longest;
                        int pixelWidth = Math.Max(1, (int)Math.Round(width * scale));
                        int pixelHeight = Math.Max(1, (int)Math.Round(height * scale));
                        dpiUsed = scale * 72.0;

                        IntPtr bitmap = FPDFBitmap_Create(pixelWidth, pixelHeight, 0);
                        if (bitmap == IntPtr.Zero)
                            throw new OutOfMemoryException("Not enough memory to draw page " + (index + 1) + ".");
                        try
                        {
                            FPDFBitmap_FillRect(bitmap, 0, 0, pixelWidth, pixelHeight, 0xFFFFFFFF);
                            FPDF_RenderPageBitmap(bitmap, page, 0, 0, pixelWidth, pixelHeight, (4 - quarters) % 4, RenderAnnotations);
                            int stride = FPDFBitmap_GetStride(bitmap);
                            var result = BitmapSource.Create(pixelWidth, pixelHeight, dpiUsed, dpiUsed, PixelFormats.Bgr32, null,
                                FPDFBitmap_GetBuffer(bitmap), stride * pixelHeight, stride);
                            result.Freeze();
                            return result;
                        }
                        finally
                        {
                            FPDFBitmap_Destroy(bitmap);
                        }
                    }
                    finally
                    {
                        FPDF_ClosePage(page);
                    }
                }
            }

            public void Dispose()
            {
                lock (Gate)
                {
                    if (_document != IntPtr.Zero)
                        FPDF_CloseDocument(_document);
                    _document = IntPtr.Zero;
                    if (_data != IntPtr.Zero)
                        Marshal.FreeHGlobal(_data);
                    _data = IntPtr.Zero;
                }
            }
        }
    }
}
