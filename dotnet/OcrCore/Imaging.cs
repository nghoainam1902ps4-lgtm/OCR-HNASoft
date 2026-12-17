using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace OcrTiengViet
{
    /// <summary>Ảnh màu RGB 8 bit, mỗi điểm 3 byte liền nhau, không đệm cuối dòng.</summary>
    public class RgbImage
    {
        public readonly int Width, Height;
        public readonly byte[] Data;
        public int Dpi;          // độ phân giải ghi trong file ảnh (0 = không có)

        public RgbImage(int w, int h) { Width = w; Height = h; Data = new byte[w * h * 3]; }
        public RgbImage(int w, int h, byte[] data) { Width = w; Height = h; Data = data; }
    }

    /// <summary>Ảnh xám 8 bit.</summary>
    public class GrayImage
    {
        public readonly int Width, Height;
        public readonly byte[] Data;

        public GrayImage(int w, int h) { Width = w; Height = h; Data = new byte[w * h]; }
        public GrayImage(int w, int h, byte[] data) { Width = w; Height = h; Data = data; }
        public GrayImage Clone() { return new GrayImage(Width, Height, (byte[])Data.Clone()); }
    }

    /// <summary>Xử lý ảnh giống bản Python (Pillow): đổi xám, làm sạch bản quét, xoá kẻ dọc, làm mờ, phóng to.</summary>
    public static class Imaging
    {
        public const int ScanWhiteLevel = 185;

        /// <summary>Như Pillow convert("L"): L = (R*19595 + G*38470 + B*7471 + 0x8000) >> 16.</summary>
        public static GrayImage ToGray(RgbImage img)
        {
            var g = new GrayImage(img.Width, img.Height);
            byte[] s = img.Data, d = g.Data;
            for (int i = 0, j = 0; i < d.Length; i++, j += 3)
                d[i] = (byte)((s[j] * 19595 + s[j + 1] * 38470 + s[j + 2] * 7471 + 0x8000) >> 16);
            return g;
        }

        public static RgbImage ToRgb(GrayImage g)
        {
            var img = new RgbImage(g.Width, g.Height);
            for (int i = 0, j = 0; i < g.Data.Length; i++, j += 3)
                img.Data[j] = img.Data[j + 1] = img.Data[j + 2] = g.Data[i];
            return img;
        }

        /// <summary>Làm sạch trang scan đủ nét (>= 200 dpi): xám trung bình kéo giãn (xám >= 185 thành trắng: dấu chìm,
        /// chữ thấm mặt sau), điểm ĐỎ rõ (con dấu) thành trắng; mực xanh/đen giữ nguyên. Như tesseract_engine.clean_scan.</summary>
        public static GrayImage CleanScan(RgbImage img, int whiteLevel = ScanWhiteLevel)
        {
            var g = new GrayImage(img.Width, img.Height);
            byte[] s = img.Data, d = g.Data;
            float k = 255f / (3 * whiteLevel);
            for (int i = 0, j = 0; i < d.Length; i++, j += 3)
            {
                float r = s[j], gg = s[j + 1], b = s[j + 2];
                float v = (r + gg + b) * k;
                if (r - Math.Max(gg, b) > 60) v = Math.Max(v, 255f);
                v = Math.Min(v, 255f);
                d[i] = v <= 0 ? (byte)0 : v >= 255 ? (byte)255 : (byte)v;
            }
            return g;
        }

        /// <summary>Xoá kẻ dọc của bảng, vệt dọc của máy quét: đoạn đen (&lt; 128) liền nhau dài từ max(dpi/2, 30) điểm.</summary>
        public static GrayImage RemoveVerticalLines(GrayImage img, int dpi)
        {
            var o = img.Clone();
            int w = img.Width, h = img.Height, run = Math.Max(dpi / 2, 30);
            byte[] d = o.Data;
            for (int x = 0; x < w; x++)
            {
                int y = 0;
                while (y < h)
                {
                    if (d[y * w + x] >= 128) { y++; continue; }
                    int start = y;
                    while (y < h && d[y * w + x] < 128) y++;
                    if (y - start >= run)
                        for (int k = start; k < y; k++) d[k * w + x] = 255;
                }
            }
            return o;
        }

        /// <summary>Làm mờ Gauss kiểu Pillow (ImageFilter.GaussianBlur): 3 lượt làm mờ hộp có bán kính lẻ.</summary>
        public static GrayImage GaussianBlur(GrayImage img, float radius, int passes = 3)
        {
            float sigma2 = radius * radius / passes;
            float L = (float)Math.Sqrt(12.0 * sigma2 + 1.0);
            float l = (float)Math.Floor((L - 1.0) / 2.0);
            float a = (2 * l + 1) * (l * (l + 1) - 3 * sigma2);
            a /= 6 * (sigma2 - (l + 1) * (l + 1));
            float box = l + a;
            var cur = img;
            for (int p = 0; p < passes; p++) cur = BoxBlurH(cur, box);
            cur = Transpose(cur);
            for (int p = 0; p < passes; p++) cur = BoxBlurH(cur, box);
            return Transpose(cur);
        }

        static GrayImage BoxBlurH(GrayImage img, float fr)
        {
            int w = img.Width, h = img.Height, r = (int)fr;
            float frac = fr - r, div = fr * 2 + 1;
            var o = new GrayImage(w, h);
            for (int y = 0; y < h; y++)
            {
                int row = y * w;
                for (int x = 0; x < w; x++)
                {
                    float acc = 0;
                    for (int k = -r; k <= r; k++) acc += img.Data[row + Clamp(x + k, 0, w - 1)];
                    acc += frac * (img.Data[row + Clamp(x - r - 1, 0, w - 1)] + img.Data[row + Clamp(x + r + 1, 0, w - 1)]);
                    int v = (int)(acc / div + 0.5f);
                    o.Data[row + x] = (byte)(v < 0 ? 0 : v > 255 ? 255 : v);
                }
            }
            return o;
        }

        static GrayImage Transpose(GrayImage img)
        {
            var o = new GrayImage(img.Height, img.Width);
            for (int y = 0; y < img.Height; y++)
                for (int x = 0; x < img.Width; x++)
                    o.Data[x * img.Height + y] = img.Data[y * img.Width + x];
            return o;
        }

        static int Clamp(int v, int lo, int hi) { return v < lo ? lo : v > hi ? hi : v; }

        /// <summary>Đổi cỡ bằng bộ lọc bicubic (a = -0.5) như Pillow Image.resize(..., BICUBIC): ngang trước, dọc sau.</summary>
        public static GrayImage ResizeBicubic(GrayImage img, int nw, int nh)
        {
            return ResampleV(ResampleH(img, nw), nh);
        }

        static double Bicubic(double x)
        {
            const double a = -0.5;
            if (x < 0) x = -x;
            if (x < 1) return ((a + 2) * x - (a + 3)) * x * x + 1;
            if (x < 2) return (((x - 5) * x + 8) * x - 4) * a;
            return 0;
        }

        static void Coeffs(int inSize, int outSize, out int[] bounds, out double[][] weights)
        {
            double scale = (double)inSize / outSize, filterscale = Math.Max(scale, 1.0), support = 2.0 * filterscale;
            bounds = new int[outSize * 2];
            weights = new double[outSize][];
            for (int xx = 0; xx < outSize; xx++)
            {
                double center = (xx + 0.5) * scale, ss = 1.0 / filterscale;
                int xmin = Math.Max((int)(center - support + 0.5), 0);
                int xmax = Math.Min((int)(center + support + 0.5), inSize) - xmin;
                var k = new double[xmax];
                double ww = 0;
                for (int x = 0; x < xmax; x++) { k[x] = Bicubic((x + xmin - center + 0.5) * ss); ww += k[x]; }
                if (ww != 0) for (int x = 0; x < xmax; x++) k[x] /= ww;
                bounds[xx * 2] = xmin; bounds[xx * 2 + 1] = xmax;
                weights[xx] = k;
            }
        }

        static byte Clip8(double v) { int i = (int)Math.Floor(v + 0.5); return (byte)(i < 0 ? 0 : i > 255 ? 255 : i); }

        static GrayImage ResampleH(GrayImage img, int nw)
        {
            int[] b; double[][] wts;
            Coeffs(img.Width, nw, out b, out wts);
            var o = new GrayImage(nw, img.Height);
            for (int y = 0; y < img.Height; y++)
            {
                int row = y * img.Width;
                for (int x = 0; x < nw; x++)
                {
                    double s = 0; var k = wts[x]; int xmin = b[x * 2];
                    for (int t = 0; t < k.Length; t++) s += img.Data[row + xmin + t] * k[t];
                    o.Data[y * nw + x] = Clip8(s);
                }
            }
            return o;
        }

        static GrayImage ResampleV(GrayImage img, int nh)
        {
            int[] b; double[][] wts;
            Coeffs(img.Height, nh, out b, out wts);
            int w = img.Width;
            var o = new GrayImage(w, nh);
            for (int y = 0; y < nh; y++)
            {
                var k = wts[y]; int ymin = b[y * 2];
                for (int x = 0; x < w; x++)
                {
                    double s = 0;
                    for (int t = 0; t < k.Length; t++) s += img.Data[(ymin + t) * w + x] * k[t];
                    o.Data[y * w + x] = Clip8(s);
                }
            }
            return o;
        }

        /// <summary>Ảnh xám dạng PGM (P5) – gửi thẳng vào stdin của tesseract.exe (Leptonica đọc được, không phải nén).</summary>
        public static byte[] ToPgm(GrayImage g)
        {
            byte[] head = System.Text.Encoding.ASCII.GetBytes("P5\n" + g.Width + " " + g.Height + "\n255\n");
            var all = new byte[head.Length + g.Data.Length];
            Buffer.BlockCopy(head, 0, all, 0, head.Length);
            Buffer.BlockCopy(g.Data, 0, all, head.Length, g.Data.Length);
            return all;
        }

        // ------------------------------------------------------------------------------------------------
        // Đọc / ghi file ảnh bằng GDI+
        // ------------------------------------------------------------------------------------------------
        public static RgbImage FromBitmap(Bitmap bmp)
        {
            int w = bmp.Width, h = bmp.Height;
            using (var b24 = new Bitmap(w, h, PixelFormat.Format24bppRgb))
            {
                using (var gfx = Graphics.FromImage(b24))
                {
                    gfx.Clear(Color.White);                    // ảnh có kênh trong suốt: dán lên nền trắng
                    gfx.DrawImage(bmp, new Rectangle(0, 0, w, h));
                }
                var img = new RgbImage(w, h);
                var bd = b24.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
                try
                {
                    var row = new byte[bd.Stride];
                    for (int y = 0; y < h; y++)
                    {
                        Marshal.Copy(new IntPtr(bd.Scan0.ToInt64() + (long)y * bd.Stride), row, 0, bd.Stride);
                        for (int x = 0; x < w; x++)
                        {
                            int s = x * 3, d = (y * w + x) * 3;
                            img.Data[d] = row[s + 2]; img.Data[d + 1] = row[s + 1]; img.Data[d + 2] = row[s];
                        }
                    }
                }
                finally { b24.UnlockBits(bd); }
                return img;
            }
        }

        public static Bitmap ToBitmap(RgbImage img)
        {
            var bmp = new Bitmap(img.Width, img.Height, PixelFormat.Format24bppRgb);
            var bd = bmp.LockBits(new Rectangle(0, 0, img.Width, img.Height), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            try
            {
                var row = new byte[bd.Stride];
                for (int y = 0; y < img.Height; y++)
                {
                    for (int x = 0; x < img.Width; x++)
                    {
                        int s = (y * img.Width + x) * 3, d = x * 3;
                        row[d] = img.Data[s + 2]; row[d + 1] = img.Data[s + 1]; row[d + 2] = img.Data[s];
                    }
                    Marshal.Copy(row, 0, new IntPtr(bd.Scan0.ToInt64() + (long)y * bd.Stride), bd.Stride);
                }
            }
            finally { bmp.UnlockBits(bd); }
            return bmp;
        }

        /// <summary>Số trang (khung) của file ảnh – TIFF có thể nhiều trang.</summary>
        public static int FrameCount(string path)
        {
            using (var img = Image.FromStream(new MemoryStream(File.ReadAllBytes(path))))
            {
                try { return Math.Max(1, img.GetFrameCount(FrameDimension.Page)); } catch { return 1; }
            }
        }

        /// <summary>Đọc một trang của file ảnh, xoay theo EXIF, nền trắng cho ảnh trong suốt. Dpi = 0 nếu file không ghi.</summary>
        public static RgbImage LoadImage(string path, int frame = 0)
        {
            byte[] bytes = File.ReadAllBytes(path);
            using (var img = Image.FromStream(new MemoryStream(bytes)))
            {
                try { if (frame > 0) img.SelectActiveFrame(FrameDimension.Page, frame); } catch { }
                var ids = img.PropertyIdList ?? new int[0];
                int dpi = FileDpi(bytes);
                // TIFF: thẻ XResolution (GDI+ tự gán 96 dpi cho PNG/JPEG không ghi độ phân giải nên không dùng cho chúng)
                if (dpi == 0 && bytes.Length > 4 && (bytes[0] == 'I' || bytes[0] == 'M') && ids.Contains(0x011A) && img.HorizontalResolution >= 50)
                    dpi = (int)Math.Round(img.HorizontalResolution);
                if (ids.Contains(0x0112))
                {
                    int o = img.GetPropertyItem(0x0112).Value[0];
                    var rf = o == 2 ? RotateFlipType.RotateNoneFlipX : o == 3 ? RotateFlipType.Rotate180FlipNone
                        : o == 4 ? RotateFlipType.Rotate180FlipX : o == 5 ? RotateFlipType.Rotate90FlipX
                        : o == 6 ? RotateFlipType.Rotate90FlipNone : o == 7 ? RotateFlipType.Rotate270FlipX
                        : o == 8 ? RotateFlipType.Rotate270FlipNone : RotateFlipType.RotateNoneFlipNone;
                    if (rf != RotateFlipType.RotateNoneFlipNone) img.RotateFlip(rf);
                }
                using (var bmp = new Bitmap(img))
                {
                    var r = FromBitmap(bmp);
                    r.Dpi = dpi;
                    return r;
                }
            }
        }

        /// <summary>Độ phân giải ghi trong file như Pillow đọc: PNG (khối pHYs, đơn vị mét), JPEG (JFIF, đơn vị inch/cm);
        /// 0 nếu không có.</summary>
        static int FileDpi(byte[] b)
        {
            try
            {
                if (b.Length > 8 && b[0] == 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G')
                {
                    int pos = 8;
                    while (pos + 8 <= b.Length)
                    {
                        int len = (b[pos] << 24) | (b[pos + 1] << 16) | (b[pos + 2] << 8) | b[pos + 3];
                        string type = System.Text.Encoding.ASCII.GetString(b, pos + 4, 4);
                        if (type == "pHYs" && len >= 9)
                        {
                            long ppm = ((long)b[pos + 8] << 24) | ((long)b[pos + 9] << 16) | ((long)b[pos + 10] << 8) | b[pos + 11];
                            return b[pos + 16] == 1 ? (int)Math.Round(ppm * 0.0254) : 0;
                        }
                        if (type == "IDAT" || type == "IEND" || len < 0) break;
                        pos += 12 + len;
                    }
                }
                else if (b.Length > 20 && b[0] == 0xFF && b[1] == 0xD8)
                {
                    int pos = 2;
                    while (pos + 4 < b.Length && b[pos] == 0xFF)
                    {
                        int marker = b[pos + 1], len = (b[pos + 2] << 8) | b[pos + 3];
                        if (marker == 0xE0 && len >= 14 && b[pos + 4] == 'J' && b[pos + 5] == 'F' && b[pos + 6] == 'I' && b[pos + 7] == 'F')
                        {
                            int unit = b[pos + 11], x = (b[pos + 12] << 8) | b[pos + 13];
                            return unit == 1 ? x : unit == 2 ? (int)Math.Round(x * 2.54) : 0;
                        }
                        if (marker == 0xDA) break;
                        pos += 2 + len;
                    }
                }
            }
            catch { }
            return 0;
        }

        /// <summary>Ảnh xem trước (JPEG, cạnh dài tối đa maxSide).</summary>
        public static void SavePreview(RgbImage img, string path, int maxSide = 1400, long quality = 85)
        {
            double s = Math.Min(1.0, (double)maxSide / Math.Max(img.Width, img.Height));
            int w = Math.Max(1, (int)(img.Width * s)), h = Math.Max(1, (int)(img.Height * s));
            using (var src = ToBitmap(img))
            using (var dst = new Bitmap(w, h, PixelFormat.Format24bppRgb))
            {
                using (var g = Graphics.FromImage(dst))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.DrawImage(src, 0, 0, w, h);
                }
                var codec = ImageCodecInfo.GetImageEncoders().First(c => c.MimeType == "image/jpeg");
                var ps = new EncoderParameters(1);
                ps.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                dst.Save(path, codec, ps);
            }
        }
    }
}
