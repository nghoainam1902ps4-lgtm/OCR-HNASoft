using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OcrTiengViet
{
    /// <summary>Đọc PDF bằng PDFium (pdfium.dll đặt cạnh chương trình). PDFium không an toàn đa luồng: mọi lệnh gọi
    /// đều qua một khoá chung.</summary>
    public sealed class PdfDocument : IDisposable
    {
        const string Dll = "pdfium.dll";
        [DllImport(Dll)] static extern void FPDF_InitLibrary();
        [DllImport(Dll)] static extern IntPtr FPDF_LoadMemDocument64(IntPtr data, UIntPtr size, string password);
        [DllImport(Dll)] static extern int FPDF_GetPageCount(IntPtr doc);
        [DllImport(Dll)] static extern IntPtr FPDF_LoadPage(IntPtr doc, int index);
        [DllImport(Dll)] static extern float FPDF_GetPageWidthF(IntPtr page);
        [DllImport(Dll)] static extern float FPDF_GetPageHeightF(IntPtr page);
        [DllImport(Dll)] static extern void FPDF_ClosePage(IntPtr page);
        [DllImport(Dll)] static extern void FPDF_CloseDocument(IntPtr doc);
        [DllImport(Dll)] static extern uint FPDF_GetLastError();
        [DllImport(Dll)] static extern IntPtr FPDFBitmap_Create(int width, int height, int alpha);
        [DllImport(Dll)] static extern void FPDFBitmap_FillRect(IntPtr bmp, int left, int top, int width, int height, uint color);
        [DllImport(Dll)] static extern void FPDF_RenderPageBitmap(IntPtr bmp, IntPtr page, int x, int y, int w, int h, int rotate, int flags);
        [DllImport(Dll)] static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bmp);
        [DllImport(Dll)] static extern int FPDFBitmap_GetStride(IntPtr bmp);
        [DllImport(Dll)] static extern void FPDFBitmap_Destroy(IntPtr bmp);
        [DllImport(Dll)] static extern int FPDFPage_CountObjects(IntPtr page);
        [DllImport(Dll)] static extern IntPtr FPDFPage_GetObject(IntPtr page, int index);
        [DllImport(Dll)] static extern int FPDFPageObj_GetType(IntPtr obj);
        [DllImport(Dll)] static extern int FPDFPageObj_GetBounds(IntPtr obj, out float left, out float bottom, out float right, out float top);
        [DllImport(Dll)] static extern int FPDFImageObj_GetImagePixelSize(IntPtr obj, out uint width, out uint height);

        const int FPDF_PAGEOBJ_IMAGE = 3;
        const int FPDF_ANNOT = 0x01;
        const int FPDF_RENDER_NO_SMOOTHIMAGE = 0x2000;   // ảnh quét: không làm mượt khi co giãn (kẻ mảnh giữ nét, như PyMuPDF)
        const uint FPDF_ERR_PASSWORD = 4;

        static readonly object Lock = new object();

        static PdfDocument() { NativeLibs.Ensure(); }      // pdfium.dll trong Thu_vien

        static bool initialized;

        IntPtr doc, mem;
        public readonly int PageCount;

        public PdfDocument(string path) : this(File.ReadAllBytes(path)) { }   // đọc bytes: đường dẫn có dấu vẫn được

        public PdfDocument(byte[] data)
        {
            lock (Lock)
            {
                if (!initialized) { FPDF_InitLibrary(); initialized = true; }
                mem = Marshal.AllocHGlobal(data.Length);
                Marshal.Copy(data, 0, mem, data.Length);
                doc = FPDF_LoadMemDocument64(mem, new UIntPtr((ulong)data.Length), null);
                if (doc == IntPtr.Zero)
                {
                    uint err = FPDF_GetLastError();
                    Marshal.FreeHGlobal(mem);
                    mem = IntPtr.Zero;
                    throw new InvalidDataException(err == FPDF_ERR_PASSWORD ? "PDF có mật khẩu, không đọc được." : "Không đọc được file PDF (mã lỗi PDFium " + err + ").");
                }
                PageCount = FPDF_GetPageCount(doc);
            }
        }

        /// <summary>Độ phân giải gốc của ảnh scan phủ >= 80% trang (0 nếu trang không phải ảnh scan) – như
        /// app._tesseract_pdf_dpi bản Python.</summary>
        public int ScanDpi(int index)
        {
            lock (Lock)
            {
                IntPtr page = FPDF_LoadPage(doc, index);
                if (page == IntPtr.Zero) return 0;
                try
                {
                    double area = Math.Abs((double)FPDF_GetPageWidthF(page) * FPDF_GetPageHeightF(page));
                    if (area <= 0) area = 1;
                    int n = FPDFPage_CountObjects(page);
                    for (int i = 0; i < n; i++)
                    {
                        IntPtr obj = FPDFPage_GetObject(page, i);
                        if (FPDFPageObj_GetType(obj) != FPDF_PAGEOBJ_IMAGE) continue;
                        float l, b, r, t;
                        uint pw, ph;
                        if (FPDFPageObj_GetBounds(obj, out l, out b, out r, out t) == 0) continue;
                        if (FPDFImageObj_GetImagePixelSize(obj, out pw, out ph) == 0) continue;
                        double wpt = r - l, hpt = t - b;
                        if (wpt <= 0 || wpt * hpt / area < 0.8) continue;
                        return (int)Math.Round(pw / (wpt / 72.0));
                    }
                    return 0;
                }
                finally { FPDF_ClosePage(page); }
            }
        }

        /// <summary>Vẽ trang ở độ phân giải dpi (nền trắng, có chú thích) – kích thước như PyMuPDF get_pixmap(dpi).</summary>
        public RgbImage Render(int index, int dpi)
        {
            lock (Lock)
            {
                IntPtr page = FPDF_LoadPage(doc, index);
                if (page == IntPtr.Zero) throw new InvalidDataException("Không mở được trang " + (index + 1));
                try
                {
                    double s = dpi / 72.0;
                    int w = (int)Math.Ceiling(FPDF_GetPageWidthF(page) * s - 0.001);
                    int h = (int)Math.Ceiling(FPDF_GetPageHeightF(page) * s - 0.001);
                    IntPtr bmp = FPDFBitmap_Create(w, h, 0);
                    if (bmp == IntPtr.Zero) throw new OutOfMemoryException("Không đủ bộ nhớ để vẽ trang PDF.");
                    try
                    {
                        FPDFBitmap_FillRect(bmp, 0, 0, w, h, 0xFFFFFFFF);
                        FPDF_RenderPageBitmap(bmp, page, 0, 0, w, h, 0, FPDF_ANNOT | FPDF_RENDER_NO_SMOOTHIMAGE);
                        int stride = FPDFBitmap_GetStride(bmp);
                        IntPtr buf = FPDFBitmap_GetBuffer(bmp);
                        var img = new RgbImage(w, h);
                        var row = new byte[stride];
                        for (int y = 0; y < h; y++)
                        {
                            Marshal.Copy(new IntPtr(buf.ToInt64() + (long)y * stride), row, 0, stride);
                            for (int x = 0; x < w; x++)
                            {
                                int d = (y * w + x) * 3, sx = x * 4;       // PDFium: B G R x
                                img.Data[d] = row[sx + 2]; img.Data[d + 1] = row[sx + 1]; img.Data[d + 2] = row[sx];
                            }
                        }
                        return img;
                    }
                    finally { FPDFBitmap_Destroy(bmp); }
                }
                finally { FPDF_ClosePage(page); }
            }
        }

        public void Dispose()
        {
            lock (Lock)
            {
                if (doc != IntPtr.Zero) { FPDF_CloseDocument(doc); doc = IntPtr.Zero; }
                if (mem != IntPtr.Zero) { Marshal.FreeHGlobal(mem); mem = IntPtr.Zero; }
            }
        }
    }
}
