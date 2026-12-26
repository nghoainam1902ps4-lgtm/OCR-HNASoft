using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using HnaVB.Core.Common;
using OcrTiengViet;

namespace HnaVB.Core.Merge
{
    /// <summary>Lỗi có lời giải thích cho người dùng.</summary>
    public sealed class LoiTron : Exception { public LoiTron(string s, Exception inner = null) : base(s, inner) { } }

    /// <summary>Mã định dạng số của Excel, phần cần để ghi giá trị ra chữ như người dùng thấy (kiểu Việt Nam).</summary>
    sealed class DinhDang
    {
        public sealed class Phan { public string Truoc, Sau; public bool Nghin, PhanTram; public int LeMin, LeMax, NguyenMin; }

        public bool Ngay, Gio, Chung = true;
        public string MauNgay = "dd/MM/yyyy";
        public readonly List<Phan> Phans = new List<Phan>();
        public static readonly DinhDang General = new DinhDang("");

        public DinhDang(string code)
        {
            string plain = Regex.Replace(code, "\"[^\"]*\"|\\\\.|_.|\\*.|\\[[^\\]]*\\]", ""), low = plain.ToLowerInvariant(), tl = low.Trim();
            if (code == "" || (tl == "general" || tl == "@" || tl == "") && !code.Contains("\"")) return;
            if (Regex.IsMatch(low, "[dyhs]") || Regex.IsMatch(low, @"^\s*m+\s*$"))
            {
                Gio = Regex.IsMatch(low, "[hs]");
                Ngay = low.Contains("d") || low.Contains("y") || !Gio;
                bool d = low.Contains("d"), m = low.Contains("m"), y = low.Contains("y");
                MauNgay = d ? "dd/MM/yyyy" : m && y && !Gio ? "MM/yyyy" : y && !m ? "yyyy" : "dd/MM/yyyy";
                return;
            }
            if (Regex.IsMatch(plain, "[eE][+-]|/|general")) return;
            Chung = false;
            foreach (string s in Sections(code)) Phans.Add(Section(s));
        }

        static List<string> Sections(string code)
        {
            var res = new List<string>();
            var cur = new StringBuilder();
            bool quoted = false;
            for (int i = 0; i < code.Length; i++)
            {
                char c = code[i];
                if (c == '"') quoted = !quoted;
                else if (c == '\\' && !quoted && i + 1 < code.Length) { cur.Append(c); c = code[++i]; }
                else if (c == ';' && !quoted) { res.Add(cur.ToString()); cur.Clear(); continue; }
                cur.Append(c);
            }
            res.Add(cur.ToString());
            return res;
        }

        static Phan Section(string sec)
        {
            string truoc = "", sau = "", so = "";
            bool percent = false;
            for (int i = 0; i < sec.Length; i++)
            {
                char c = sec[i];
                string lit = "";
                if (c == '"') { int j = sec.IndexOf('"', i + 1); if (j < 0) j = sec.Length; lit = sec.Substring(i + 1, j - i - 1); i = j; }
                else if (c == '\\') { if (i + 1 < sec.Length) lit = sec.Substring(i + 1, 1); i++; }
                else if (c == '_' || c == '*') i++;
                else if (c == '[') { int j = sec.IndexOf(']', i); i = j < 0 ? sec.Length : j; }
                else if ("0#?.,".IndexOf(c) >= 0) so += c;
                else { percent |= c == '%'; lit = c.ToString(); }
                if (so.Length > 0) sau += lit; else truoc += lit;
            }
            int cham = so.IndexOf('.');
            string nguyen = cham < 0 ? so : so.Substring(0, cham), le = cham < 0 ? "" : so.Substring(cham + 1);
            return new Phan { Truoc = truoc.TrimStart(), Sau = sau.TrimEnd(), Nghin = Regex.IsMatch(nguyen, "[0#?],[0#?]"), LeMin = le.Count(x => x == '0'), LeMax = Regex.Replace(le, "[^0#?]", "").Length, NguyenMin = nguyen.Count(x => x == '0'), PhanTram = percent };
        }

        static readonly Dictionary<int, string> San = new Dictionary<int, string>
        {
            { 1, "0" }, { 2, "0.00" }, { 3, "#,##0" }, { 4, "#,##0.00" }, { 9, "0%" }, { 10, "0.00%" }, { 14, "d/m/yyyy" }, { 15, "d-mmm-yy" }, { 16, "d-mmm" }, { 17, "mmm-yy" }, { 18, "h:mm" }, { 19, "h:mm:ss" }, { 20, "h:mm" }, { 21, "h:mm:ss" },
            { 22, "d/m/yyyy h:mm" }, { 37, "#,##0;(#,##0)" }, { 38, "#,##0;(#,##0)" }, { 39, "#,##0.00;(#,##0.00)" }, { 40, "#,##0.00;(#,##0.00)" }, { 41, "#,##0" }, { 42, "#,##0" }, { 43, "#,##0.00" }, { 44, "#,##0.00" }, { 45, "mm:ss" },
            { 46, "h:mm:ss" }, { 47, "mm:ss" },
        };
        public static Dictionary<int, string> MaSan() { return new Dictionary<int, string>(San); }
    }

    /// <summary>Một ô: chữ hiện ra trong văn bản, số (nếu là số), ngày (nếu là ngày).</summary>
    sealed class O
    {
        public string Chu = "";
        public decimal? So;
        public DateTime? Ngay;
        public DinhDang Dang = DinhDang.General;
        public static readonly O Trong = new O();
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        public static O TuSo(decimal so, DinhDang dang, DateTime moc)
        {
            if ((dang.Ngay || dang.Gio) && so >= 0 && so < 2950000)
            {
                var t = moc.AddSeconds((double)Math.Round(so * 86400, 0, MidpointRounding.AwayFromZero));
                string s = dang.Ngay ? GhiNgay(t, dang.MauNgay) : "";
                if (dang.Gio && (!dang.Ngay || t.Hour > 0 || t.Minute > 0)) s = (s.Length > 0 ? s + " " : "") + t.Hour.ToString("00") + ":" + t.Minute.ToString("00");
                return new O { Chu = s, So = so, Ngay = dang.Ngay ? t : (DateTime?)null, Dang = dang };
            }
            bool am = so < 0;
            string chu;
            if (dang.Chung || dang.Phans.Count == 0) chu = GhiSo(Math.Abs(so), false);
            else
            {
                bool hai = am && dang.Phans.Count > 1;
                var p = dang.Phans[hai ? 1 : 0];
                chu = p.Truoc + GhiSo(p.PhanTram ? Math.Abs(so) * 100 : Math.Abs(so), p.Nghin, p.LeMin, p.LeMax, Math.Max(p.NguyenMin, 1)) + p.Sau;
                am = am && !hai;
            }
            return new O { Chu = (am && Regex.IsMatch(chu, "[1-9]") ? "-" : "") + chu, So = so, Dang = dang };
        }

        /// <summary>Số dương hoặc 0 -> chữ kiểu Việt Nam: chấm ngăn nghìn, phẩy ngăn phần lẻ.</summary>
        public static string GhiSo(decimal d, bool nghin, int leMin = 0, int leMax = 15, int nguyenMin = 1)
        {
            var ab = Math.Round(d, Math.Min(leMax, 28), MidpointRounding.AwayFromZero).ToString("0.############################", Inv).Split('.');
            string b = (ab.Length > 1 ? ab[1].TrimEnd('0') : "").PadRight(leMin, '0'), a = ab[0].TrimStart('0').PadLeft(nguyenMin, '0');
            if (nghin) a = Regex.Replace(a, "(?<=[0-9])(?=([0-9]{3})+$)", ".");
            return a + (b.Length > 0 ? "," + b : "");
        }

        public static string GhiNgay(DateTime t, string mau) { return mau.Replace("dd", t.Day.ToString("00")).Replace("MM", t.Month.ToString("00")).Replace("yyyy", t.Year.ToString("0000")); }

        /// <summary>Số gõ dạng chữ trong Excel: 1.234.567 / 1.234,5 / 10,5 / -12.</summary>
        public static decimal? SoTuChu(string s)
        {
            s = Regex.Replace(s.Replace('\u00a0', ' ').Trim(), @"\s*(vnđ|vnd|đồng|đ|₫)\s*$", "", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            decimal d;
            if (Regex.IsMatch(s, @"^(-?[0-9]{1,3}(\.[0-9]{3})+(,[0-9]+)?|-?[0-9]+(,[0-9]+)?)\z") && decimal.TryParse(s.Replace(".", "").Replace(",", "."), NumberStyles.Float, Inv, out d)) return d;
            return null;
        }

        /// <summary>Số tiền bằng chữ (VndAmountReader của add-in, cách đọc mặc định).</summary>
        static string BangChu(decimal so)
        {
            decimal n = Math.Round(Math.Abs(so), 0, MidpointRounding.AwayFromZero);
            return n >= 1000000000000000000m ? GhiSo(Math.Abs(so), true) : VndAmountReader.ToWords(n.ToString("0", Inv), so < 0);
        }

        public string GhiTheo(string cach)
        {
            if (cach == "" || Chu.Trim().Length == 0) return Chu;
            if (cach == "hoa") return Chu.ToUpperInvariant();
            if (cach == "so" || cach == "chu")
            {
                var so = So ?? SoTuChu(Chu);
                if (so == null) return Chu;
                return cach == "chu" ? BangChu(so.Value) : (so < 0 ? "-" : "") + GhiSo(Math.Abs(so.Value), true);
            }
            int d, m, y;
            if (Ngay != null) { d = Ngay.Value.Day; m = Ngay.Value.Month; y = Ngay.Value.Year; }
            else
            {
                var r = Regex.Match(Chu, @"^\s*([0-9]{1,2})[/.-]([0-9]{1,2})[/.-]([0-9]{4})\s*\z");
                if (!r.Success) return Chu;
                d = int.Parse(r.Groups[1].Value); m = int.Parse(r.Groups[2].Value); y = int.Parse(r.Groups[3].Value);
            }
            // thể thức văn bản: ngày dưới 10 và tháng 1, 2 thêm số 0 ở trước
            return cach == "ngay" ? d.ToString("00") : cach == "thang" ? (m < 3 ? m.ToString("00") : m.ToString()) : y.ToString();
        }
    }

    /// <summary>Đọc .xlsx, .xlsm, .csv: tên trang tính, từng hàng có dữ liệu. Không cần Excel; tệp đang mở trong Excel vẫn đọc được.</summary>
    sealed class ExcelDoc
    {
        static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        readonly List<List<string>> csv;
        readonly Dictionary<string, byte[]> z;
        readonly List<string> chuoi = new List<string>();
        readonly List<DinhDang> dang = new List<DinhDang> { DinhDang.General };
        readonly DateTime moc = new DateTime(1899, 12, 30);
        public readonly List<KeyValuePair<string, string>> Trang = new List<KeyValuePair<string, string>>();

        public ExcelDoc(byte[] data, string ten)
        {
            ten = (ten ?? "").ToLowerInvariant();
            if (ten.EndsWith(".csv") || ten.EndsWith(".txt")) { csv = DocCsv(data); Trang.Add(new KeyValuePair<string, string>("CSV", "")); return; }
            if (ten.EndsWith(".xls") || data.Length > 3 && data[0] == 0xD0 && data[1] == 0xCF && data[2] == 0x11 && data[3] == 0xE0)
                throw new LoiTron("Tệp Excel kiểu cũ (.xls) hoặc có mật khẩu: hãy mở bằng Excel rồi lưu thành .xlsx.");
            XElement wb;
            Dictionary<string, string> rels;
            try
            {
                z = Goi.Doc(data);
                wb = Goi.Parse(z["xl/workbook.xml"]);
                rels = Goi.Parse(z["xl/_rels/workbook.xml.rels"]).Elements().ToDictionary(r => (string)r.Attribute("Id") ?? "", r => (string)r.Attribute("Target") ?? "");
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is KeyNotFoundException || ex is XmlException) { throw new LoiTron("Không đọc được tệp Excel. Hãy dùng tệp .xlsx, .xlsm hoặc .csv.", ex); }
            foreach (var s in wb.Descendants(S + "sheet"))
            {
                string t;
                rels.TryGetValue((string)s.Attribute(R + "id") ?? "", out t);
                string p = Goi.Noi("xl", t ?? "");
                if (p.StartsWith("xl/worksheets/")) Trang.Add(new KeyValuePair<string, string>((string)s.Attribute("name"), p));
            }
            var pr = wb.Element(S + "workbookPr");
            string d1904 = pr == null ? null : (string)pr.Attribute("date1904");
            if (d1904 == "1" || d1904 == "true") moc = new DateTime(1904, 1, 1);
            if (z.ContainsKey("xl/sharedStrings.xml")) chuoi.AddRange(Goi.Parse(z["xl/sharedStrings.xml"]).Elements(S + "si").Select(Chu));
            if (z.ContainsKey("xl/styles.xml"))
            {
                var st = Goi.Parse(z["xl/styles.xml"]);
                var ma = DinhDang.MaSan();
                foreach (var f in st.Elements(S + "numFmts").Elements(S + "numFmt")) ma[(int)f.Attribute("numFmtId")] = (string)f.Attribute("formatCode") ?? "";
                var nho = new Dictionary<int, DinhDang>();
                dang.Clear();
                foreach (var x in st.Elements(S + "cellXfs").Elements())
                {
                    int id = (int?)x.Attribute("numFmtId") ?? 0;
                    DinhDang dd;
                    if (!nho.TryGetValue(id, out dd)) { string code; nho[id] = dd = new DinhDang(ma.TryGetValue(id, out code) ? code : ""); }
                    dang.Add(dd);
                }
                if (dang.Count == 0) dang.Add(DinhDang.General);
            }
        }

        /// <summary>Chữ của ô, bỏ phiên âm (rPh).</summary>
        static string Chu(XElement el) { return Sach(string.Concat(el.Descendants(S + "t").Where(t => t.Parent.Name != S + "rPh").Select(t => t.Value))); }

        /// <summary>Bỏ mã _x000D_ và ký tự điều khiển (không ghi được vào XML).</summary>
        static string Sach(string s)
        {
            if (s.IndexOf("_x", StringComparison.Ordinal) >= 0)
                s = Regex.Replace(s, "_x([0-9A-Fa-f]{4})_", m => { int c = Convert.ToInt32(m.Groups[1].Value, 16); return c >= 0xD800 && c <= 0xDFFF ? "" : ((char)c).ToString(); });
            s = s.Replace("\r\n", "\n").Replace('\r', '\n');
            return s.All(Duoc) ? s : new string(s.Where(Duoc).ToArray());
        }
        static bool Duoc(char c) { return c == '\n' || c == '\t' || c >= ' ' && c != '\ufffe' && c != '\uffff'; }

        static List<List<string>> DocCsv(byte[] data)
        {
            string text;
            try { text = new UTF8Encoding(false, true).GetString(data); }
            catch (DecoderFallbackException)
            {
                bool le = data.Length > 1 && data[0] == 0xFF && data[1] == 0xFE, be = data.Length > 1 && data[0] == 0xFE && data[1] == 0xFF;
                text = (le ? Encoding.Unicode : be ? Encoding.BigEndianUnicode : Encoding.GetEncoding(1258)).GetString(data).Normalize(NormalizationForm.FormC);
            }
            text = text.TrimStart('\ufeff').Replace("\r\n", "\n").Replace('\r', '\n');
            int nl = text.IndexOf('\n');
            string dau = nl < 0 ? text : text.Substring(0, nl);
            char ngan = ",;\t".OrderByDescending(c => dau.Count(x => x == c)).First();              // OrderBy giữ thứ tự khi bằng nhau
            var res = new List<List<string>>();
            var row = new List<string>();
            var o = new StringBuilder();
            bool trongNgoac = false, coNgoac = false;
            for (int i = 0; i <= text.Length; i++)
            {
                char c = i < text.Length ? text[i] : '\n';
                if (i == text.Length && row.Count == 0 && o.Length == 0 && !coNgoac) break;
                if (trongNgoac && i < text.Length)
                {
                    if (c != '"') o.Append(c);
                    else if (i + 1 < text.Length && text[i + 1] == '"') { o.Append('"'); i++; }
                    else trongNgoac = false;
                }
                else if (c == '"' && o.Length == 0 && !coNgoac) trongNgoac = coNgoac = true;
                else if (c == ngan || c == '\n')
                {
                    if (c != '\n' || row.Count > 0 || o.Length > 0 || coNgoac) row.Add(Sach(o.ToString()));
                    o.Clear();
                    coNgoac = false;
                    if (c == '\n') { res.Add(row); row = new List<string>(); }
                }
                else o.Append(c);
            }
            return res;
        }

        static int CotSo(string r) { int n = 0; foreach (char c in r) { if (c < 'A' || c > 'Z') break; n = n * 26 + c - 64; } return n - 1; }

        /// <summary>(số hàng trong Excel, {cột: ô}) của các hàng có dữ liệu.</summary>
        public IEnumerable<KeyValuePair<int, Dictionary<int, O>>> Hang(string ten, int toiDa = 0)
        {
            if (csv != null)
            {
                for (int i = 0; i < csv.Count; i++)
                {
                    var o = new Dictionary<int, O>();
                    for (int k = 0; k < csv[i].Count; k++) if (csv[i][k].Trim().Length > 0) o[k] = new O { Chu = csv[i][k] };
                    if (o.Count > 0) yield return new KeyValuePair<int, Dictionary<int, O>>(i + 1, o);
                }
                yield break;
            }
            string path = Trang.Where(t => t.Key == ten).Select(t => t.Value).FirstOrDefault();
            if (path == null || !z.ContainsKey(path)) throw new LoiTron("Không có trang tính «" + ten + "» trong tệp Excel.");
            int soHang = 0, dem = 0;
            using (var rd = XmlReader.Create(new MemoryStream(z[path]), Goi.Doc_))
            {
                rd.MoveToContent();
                while (!rd.EOF)
                {
                    if (rd.NodeType != XmlNodeType.Element || rd.LocalName != "row") { rd.Read(); continue; }
                    var row = (XElement)XNode.ReadFrom(rd);
                    soHang = (int?)row.Attribute("r") ?? soHang + 1;
                    var o = new Dictionary<int, O>();
                    int k = -1;
                    foreach (var c in row.Elements(S + "c"))
                    {
                        string r = (string)c.Attribute("r");
                        k = string.IsNullOrEmpty(r) ? k + 1 : CotSo(r);
                        var x = DocO(c);
                        if (x != null && x.Chu.Trim().Length > 0) o[k] = x;
                    }
                    if (o.Count == 0) continue;
                    yield return new KeyValuePair<int, Dictionary<int, O>>(soHang, o);
                    if (++dem == toiDa) yield break;
                }
            }
        }

        O DocO(XElement c)
        {
            string t = (string)c.Attribute("t") ?? "n";
            if (t == "inlineStr") { var el = c.Element(S + "is"); return el == null ? null : new O { Chu = Chu(el) }; }
            var ve = c.Element(S + "v");
            if (ve == null || ve.Value.Length == 0) return null;
            string v = ve.Value;
            if (t == "s") { int i = int.Parse(v); return new O { Chu = i < chuoi.Count ? chuoi[i] : "" }; }
            if (t == "b") return new O { Chu = v == "1" ? "TRUE" : "FALSE" };
            double d;
            if (t == "str" || t == "e" || t == "d" || !double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) || !(Math.Abs(d) < 1e24)) return new O { Chu = Sach(v) };
            int s = (int?)c.Attribute("s") ?? 0;
            // 15 chữ số có nghĩa như Excel, bỏ đuôi 0,1 + 0,2
            return O.TuSo(decimal.Parse(d.ToString("E14", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture), s < dang.Count ? dang[s] : DinhDang.General, moc);
        }
    }

    /// <summary>Gói Office (zip các phần XML).</summary>
    static class Goi
    {
        public static readonly XmlReaderSettings Doc_ = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };

        public static Dictionary<string, byte[]> Doc(byte[] data)
        {
            var res = new Dictionary<string, byte[]>();
            using (var z = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read))
                foreach (var e in z.Entries)
                {
                    if (e.FullName.EndsWith("/")) continue;
                    using (var s = e.Open())
                    using (var m = new MemoryStream()) { s.CopyTo(m); res[e.FullName] = m.ToArray(); }
                }
            return res;
        }

        public static XElement Parse(byte[] data) { using (var rd = XmlReader.Create(new MemoryStream(data), Doc_)) return XDocument.Load(rd, LoadOptions.PreserveWhitespace).Root; }

        static XmlWriterSettings Ghi_ { get { return new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize }; } }
        public static XmlWriter Writer(Stream s) { return XmlWriter.Create(s, Ghi_); }

        public static byte[] Ghi(XElement root)
        {
            using (var m = new MemoryStream())
            {
                using (var w = Writer(m)) { w.WriteStartDocument(true); root.WriteTo(w); }
                return m.ToArray();
            }
        }

        public static byte[] Nen(Dictionary<string, byte[]> tep)
        {
            using (var m = new MemoryStream())
            {
                using (var z = new ZipArchive(m, ZipArchiveMode.Create, true))
                    foreach (string n in tep.Keys.OrderBy(n => n == "[Content_Types].xml" ? 0 : n == "_rels/.rels" ? 1 : 2).ThenBy(n => n, StringComparer.Ordinal)) Them(z, n, tep[n]);
                return m.ToArray();
            }
        }
        public static void Them(ZipArchive z, string ten, byte[] data) { using (var s = z.CreateEntry(ten, CompressionLevel.Fastest).Open()) s.Write(data, 0, data.Length); }

        /// <summary>Đường dẫn của một liên kết trong gói: tương đối so với thư mục, hoặc tuyệt đối (bắt đầu bằng /).</summary>
        public static string Noi(string thuMuc, string dich)
        {
            var res = new List<string>();
            foreach (string p in (dich.StartsWith("/") ? dich : thuMuc + "/" + dich).Split('/'))
            {
                if (p == "" || p == ".") continue;
                if (p == "..") { if (res.Count > 0) res.RemoveAt(res.Count - 1); }
                else res.Add(p);
            }
            return string.Join("/", res);
        }
        public static string ThuMuc(string p) { int i = p.LastIndexOf('/'); return i < 0 ? "" : p.Substring(0, i); }
        public static string Ten(string p) { return p.Substring(p.LastIndexOf('/') + 1); }
    }

    /// <summary>Danh sách Excel đọc riêng, cho hộp chọn điều kiện của bảng. trang, tieuDe như trong cửa sổ trộn.</summary>
    public sealed class DanhSach
    {
        readonly ExcelDoc excel;
        readonly Dictionary<string, TronVanBan.Bang> bangs = new Dictionary<string, TronVanBan.Bang>();
        public DanhSach(byte[] duLieu, string ten) { excel = new ExcelDoc(duLieu, ten); }

        TronVanBan.Bang Doc(string trang, int tieuDe)
        {
            TronVanBan.Bang b;
            if (string.IsNullOrEmpty(trang)) trang = excel.Trang[0].Key;
            return bangs.TryGetValue(tieuDe + ":" + trang, out b) ? b : bangs[tieuDe + ":" + trang] = new TronVanBan.Bang(excel, trang, tieuDe);
        }

        /// <summary>Các giá trị khác nhau của cột, theo thứ tự gặp.</summary>
        public List<string> GiaTri(string trang, int tieuDe, string cot)
        {
            var b = Doc(trang, tieuDe);
            int i = b.Tim(cot);
            return i < 0 ? new List<string>() : b.Dongs.Select(d => Regex.Replace(b.O(d, i).Chu, @"\s+", " ").Trim()).Where(s => s != "").Distinct().ToList();
        }

        /// <summary>Số dòng thoả điều kiện; tong: số dòng của danh sách.</summary>
        public int Dem(string trang, int tieuDe, string dieuKien, out int tong)
        {
            var b = Doc(trang, tieuDe);
            tong = b.Dongs.Count;
            return TronVanBan.LocDong(b, b.Dongs, dieuKien).Count;
        }
    }

    /// <summary>Trộn văn bản: mẫu Word (.docx) + danh sách Excel -> văn bản cho từng bộ hồ sơ, mỗi dòng dữ liệu của bộ thành một hàng trong bảng.
    /// Không cần Word, Excel. Bản C# của tron_van_ban.py (cú pháp trong mẫu và các tuỳ chọn: xem ở đó); sửa một bản thì sửa cả hai, kiem_tra_dong_bo.py
    /// so kết quả của chúng. Cửa sổ: HnaVB.UI.Merge/TronWindow.cs.</summary>
    public sealed class TronVanBan
    {
        static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", W14 = "http://schemas.microsoft.com/office/word/2010/wordml", PR = "http://schemas.openxmlformats.org/package/2006/relationships";
        static readonly XName P = W + "p", T = W + "t", Tr = W + "tr", Tc = W + "tc", Tbl = W + "tbl", Hop = W + "txbxContent", Sect = W + "sectPr", PPr = W + "pPr", RPr = W + "rPr", Val = W + "val", MaHang = "hna-hang";
        static readonly HashSet<XName> BoQua = new HashSet<XName> { PPr, Sect, W + "tblPr", W + "trPr", W + "tcPr" };
        const string DocxMain = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        static readonly Regex Truong = new Regex(@"\[([^\[\]«»]{1,100})\]|«([^«»]{1,100})»|<<([^<>]{1,100})>>");
        static readonly string[] CachGhi = { "so", "chu", "hoa", "ngay", "thang", "nam" };
        const int CanhBaoToiDa = 5;

        // ----------------------------------------------------------------------------------------- dữ liệu
        internal sealed class Dong { public int So; public Dictionary<int, O> Os; }

        internal sealed class Bang
        {
            public readonly List<string> Cot = new List<string>();
            public readonly List<Dong> Dongs = new List<Dong>();
            public readonly int HangTieuDe;
            readonly List<int> viTri = new List<int>();
            readonly Dictionary<string, int> chuan = new Dictionary<string, int>();

            public Bang(ExcelDoc excel, string trang, int tieuDe)
            {
                Dictionary<int, string> head = null;
                foreach (var h in excel.Hang(trang))
                {
                    if (h.Key < tieuDe) continue;
                    if (head == null) { head = h.Value.ToDictionary(x => x.Key, x => Regex.Replace(x.Value.Chu, @"\s+", " ").Trim()); HangTieuDe = h.Key; continue; }
                    Dongs.Add(new Dong { So = h.Key, Os = h.Value });
                }
                if (head == null) throw new LoiTron("Trang tính «" + trang + "» không có dữ liệu" + (tieuDe > 0 ? " từ hàng " + tieuDe + "." : "."));
                var co = new HashSet<int>(Dongs.SelectMany(d => d.Os.Keys));
                int n = Math.Max(head.Keys.Max(), co.Count > 0 ? co.Max() : 0) + 1;
                var dem = new Dictionary<string, int>();
                for (int k = 0; k < n; k++)
                {
                    string ten;
                    if (!head.TryGetValue(k, out ten) || ten == "") { if (!co.Contains(k)) continue; ten = CotChu(k); }
                    int d;
                    dem.TryGetValue(ten, out d);
                    dem[ten] = ++d;
                    Cot.Add(d == 1 ? ten : ten + " (" + d + ")");
                    viTri.Add(k);
                }
                for (int i = 0; i < Cot.Count; i++) { string c = Chuan(Cot[i]); if (c != "" && !chuan.ContainsKey(c)) chuan[c] = i; }
            }

            static string CotChu(int i) { string s = ""; for (i++; i > 0; i = (i - 1) / 26) s = (char)(65 + (i - 1) % 26) + s; return s; }

            public int Tim(string ten)
            {
                int i = Cot.IndexOf(ten.Trim()), j;
                return i >= 0 ? i : chuan.TryGetValue(Chuan(ten), out j) ? j : -1;
            }

            public O O(Dong d, int i) { O x; return d.Os.TryGetValue(viTri[i], out x) ? x : Merge.O.Trong; }
        }

        /// <summary>«Số giải ngân», «SoGiaiNgan», «so_giai_ngan» -> «sogiaingan».</summary>
        public static string Chuan(string s)
        {
            return new string(s.Replace('đ', 'd').Replace('Đ', 'd').Normalize(NormalizationForm.FormD).ToLowerInvariant().Where(c => c >= 'a' && c <= 'z' || c >= '0' && c <= '9').ToArray());
        }

        // ----------------------------------------------------------------------------------------- mẫu Word
        sealed class Cho { public string Chu, Hang; public string[] Lap; public string Pv { get { return string.Join("\u0001", Lap) + "\u0002" + Lap.Length; } } }
        struct Nghia { public string Loai, Cach; public int Cot; }

        static string Trong(Match m) { return (m.Groups[1].Success ? m.Groups[1] : m.Groups[2].Success ? m.Groups[2] : m.Groups[3]).Value; }

        /// <summary>Các w:t của chính đoạn này (không lấy của hộp chữ nằm trong nó).</summary>
        static List<XElement> ChuRieng(XElement p)
        {
            if (!p.Descendants(Hop).Any()) return p.Descendants(T).ToList();
            var res = new List<XElement>();
            Action<XElement> di = null;
            di = el => { foreach (var c in el.Elements()) if (c.Name == T) res.Add(c); else if (c.Name != P && c.Name != Hop && c.Name != PPr && c.Name != RPr) di(c); };
            di(p);
            return res;
        }

        static List<XElement> HopChu(XElement p)
        {
            var res = new List<XElement>();
            if (!p.Descendants(Hop).Any()) return res;
            Action<XElement> di = null;
            di = el => { foreach (var c in el.Elements()) if (c.Name == Hop) res.Add(c); else if (c.Name != T && c.Name != PPr && c.Name != RPr) di(c); };
            di(p);
            return res;
        }

        /// <summary>Đoạn chỉ có [LẶP: cột] -> cột; [HẾT LẶP] -> null; đoạn khác: false.</summary>
        static bool DauKhoi(XElement p, out string cot)
        {
            cot = null;
            if (p.Name != P) return false;
            string s = string.Concat(ChuRieng(p).Select(t => t.Value)).Trim();
            string loai = LoaiKhoi(s, out s);
            if (loai == "lap" || loai == "loc") cot = (loai == "loc" ? DauLoc : "") + s;
            return loai != null;
        }

        // điều kiện liệt kê nhiều giá trị thì dài, nên nới hơn 100 chữ của một trường
        static readonly Regex MotKhoi = new Regex(@"^(?:\[([^\[\]«»]{1,1000})\]|«([^«»]{1,1000})»|<<([^<>]{1,1000})>>)\z");

        /// <summary>Chữ của một đoạn -> "lap", "loc" (trong: cột hay điều kiện), "het", hoặc null nếu không phải dấu khối.</summary>
        public static string LoaiKhoi(string doan, out string trong)
        {
            trong = "";
            var m = MotKhoi.Match(doan.Trim());
            if (!m.Success) return null;
            string s = Trong(m);
            if (Chuan(s) == "hetlap" || Chuan(s) == "hetloc") return "het";
            int i = s.IndexOf(':');
            string dau = Chuan(i < 0 ? s : s.Substring(0, i));
            if (dau != "lap" && (dau != "loc" || i < 0)) return null;
            trong = i < 0 ? "" : s.Substring(i + 1).Trim();
            return dau;
        }

        /// <summary>Tách «Kỳ hạn = Ngắn hạn» thành cột (đúng tên trong cots), phép so, giá trị; false nếu không có cột nào khớp.</summary>
        public static bool TachDieuKien(string dk, IList<string> cots, out string cot, out string phep, out string giaTri)
        {
            foreach (Match m in PhepSo.Matches(dk))
            {
                string ten = dk.Substring(0, m.Index).Trim();
                cot = ten == "" ? null : cots.FirstOrDefault(c => c == ten) ?? cots.FirstOrDefault(c => Chuan(c) == Chuan(ten));
                if (cot == null) continue;
                phep = m.Value.ToLowerInvariant();
                phep = phep == "!=" || phep == "khác" ? "<>" : phep == "≥" ? ">=" : phep == "≤" ? "<=" : phep;
                giaTri = dk.Substring(m.Index + m.Length).Trim();
                return true;
            }
            cot = phep = giaTri = null;
            return false;
        }

        // ----------------------------------------------------------------------------------------- [LỌC: cột = giá trị]
        const string DauLoc = "\u0003";                                    // đứng trước điều kiện trong danh sách khối bao ngoài, để phân biệt với cột của [LẶP]
        static bool LaLoc(string khoi) { return khoi.StartsWith(DauLoc, StringComparison.Ordinal); }
        static string TenKhoi(string khoi) { return LaLoc(khoi) ? "[LỌC: " + khoi.Substring(1) + "]" : "[LẶP: " + khoi + "]"; }
        static readonly Regex PhepSo = new Regex(@"<>|!=|>=|<=|≥|≤|=|>|<|(?<=\s)(?:chứa|khác)(?=\s)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        static string GonChu(string s) { return Regex.Replace(s.Normalize(NormalizationForm.FormC), @"\s+", " ").Trim().ToLowerInvariant(); }

        static DateTime? NgayTuChu(string s)
        {
            var r = Regex.Match(s, @"^\s*([0-9]{1,2})[/.-]([0-9]{1,2})[/.-]([0-9]{4})\s*\z");
            DateTime t;
            return r.Success && DateTime.TryParseExact(r.Groups[1].Value + "/" + r.Groups[2].Value + "/" + r.Groups[3].Value, "d/M/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out t) ? t : (DateTime?)null;
        }

        /// <summary>So ô Excel với giá trị trong điều kiện: theo ngày, theo số (giá trị có % thì chia 100); null = không so được.</summary>
        static int? SoSanh(O x, string v)
        {
            var nv = NgayTuChu(v);
            if (nv != null)
            {
                var nx = x.Ngay ?? NgayTuChu(x.Chu);
                return nx == null ? (int?)null : nx.Value.Date.CompareTo(nv.Value);
            }
            bool phanTram = v.EndsWith("%", StringComparison.Ordinal);
            var sv = O.SoTuChu(phanTram ? v.Substring(0, v.Length - 1) : v);
            var sx = x.Ngay != null ? null : x.So ?? O.SoTuChu(x.Chu);
            return sv == null || sx == null ? (int?)null : sx.Value.CompareTo(phanTram ? sv.Value / 100 : sv.Value);
        }

        /// <summary>Các dòng thoả điều kiện «cột = giá trị». Phép so: = &lt;&gt; &gt; &lt; &gt;= &lt;= chứa; nhiều giá trị cách nhau bằng dấu chấm phẩy; bỏ trống giá trị = ô trống.</summary>
        internal static List<Dong> LocDong(Bang bang, List<Dong> ds, string dk)
        {
            foreach (Match m in PhepSo.Matches(dk))
            {
                int cot = bang.Tim(dk.Substring(0, m.Index));
                if (cot < 0 || dk.Substring(0, m.Index).Trim() == "") continue;
                string phep = m.Value.ToLowerInvariant();
                var gt = dk.Substring(m.Index + m.Length).Split(';').Select(v => v.Trim()).ToList();
                if (gt.Count > 1) { gt.RemoveAll(v => v == ""); gt.Add(dk.Substring(m.Index + m.Length).Trim()); }      // cả chuỗi: giá trị trong Excel có sẵn dấu ;
                Func<O, string, bool> bangNhau = (x, v) => GonChu(x.Chu) == GonChu(v) || SoSanh(x, v) == 0;
                Func<O, bool> hop;
                if (phep == "=") hop = x => gt.Any(v => bangNhau(x, v));
                else if (phep == "<>" || phep == "!=" || phep == "khác") hop = x => !gt.Any(v => bangNhau(x, v));
                else if (phep == "chứa") hop = x => gt.Any(v => GonChu(x.Chu).Contains(GonChu(v)));
                else
                    hop = x =>
                    {
                        var s = SoSanh(x, gt.Count > 0 ? gt[0] : "");
                        return s != null && (phep == ">" ? s > 0 : phep == "<" ? s < 0 : phep == ">=" || phep == "≥" ? s >= 0 : s <= 0);
                    };
                return ds.Where(d => hop(bang.O(d, cot))).ToList();
            }
            throw new LoiTron("Điều kiện [LỌC: " + dk + "] không dùng được: phải là tên cột có trong danh sách Excel, dấu so sánh rồi giá trị, vd [LỌC: Kỳ hạn = Ngắn hạn].");
        }

        /// <summary>Nội dung trong ngoặc -> nghĩa; null = không phải trường của dữ liệu này.</summary>
        static Nghia? Tach(string s, Bang bang)
        {
            s = s.Trim();
            if (Chuan(s) == "stt") return new Nghia { Loai = "stt", Cot = -1, Cach = "" };
            int i = s.IndexOf(':');
            if (i >= 0 && Chuan(s.Substring(0, i)) == "tong")
            {
                var t = Tach(s.Substring(i + 1), bang);
                return t != null && t.Value.Loai == "cot" ? new Nghia { Loai = "tong", Cot = t.Value.Cot, Cach = t.Value.Cach } : (Nghia?)null;
            }
            int c = bang.Tim(s);
            if (c >= 0) return new Nghia { Loai = "cot", Cot = c, Cach = "" };
            i = s.LastIndexOf(':');
            string cach = i < 0 ? "" : Chuan(s.Substring(i + 1));
            if (i >= 0 && CachGhi.Contains(cach))
            {
                var t = Tach(s.Substring(0, i), bang);
                return t != null && t.Value.Cach == "" && (t.Value.Loai == "cot" || t.Value.Loai == "homnay") ? new Nghia { Loai = t.Value.Loai, Cot = t.Value.Cot, Cach = cach } : (Nghia?)null;
            }
            s = Chuan(s);
            return s == "homnay" || s == "sodong" ? new Nghia { Loai = s, Cot = -1, Cach = "" } : (Nghia?)null;
        }

        static string TenMergeField(string s)
        {
            var m = Regex.Match(s ?? "", "^\\s*MERGEFIELD\\s+(?:\"([^\"]+)\"|(\\S+))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return !m.Success ? null : m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
        }

        /// <summary>Trường MERGEFIELD của trộn thư Word -> chữ [Tên].</summary>
        static void BoMergeField(XElement root)
        {
            foreach (var f in root.Descendants(W + "fldSimple").ToList())
            {
                string ten = TenMergeField((string)f.Attribute(W + "instr"));
                if (ten == null) continue;
                var ts = f.Descendants(T).ToList();
                if (ts.Count == 0) { ts.Add(new XElement(T)); f.Add(new XElement(W + "r", ts[0])); ts = f.Descendants(T).ToList(); }
                for (int i = 0; i < ts.Count; i++) ts[i].Value = i == 0 ? "[" + ten + "]" : "";
                var con = f.Elements().ToList();
                con.ForEach(x => x.Remove());
                f.ReplaceWith(con);
            }
            foreach (var p in root.Descendants(P).ToList())
            {
                List<XElement> dang = null;                       // các w:r của trường đang mở
                string lenh = "";
                bool long_ = false;
                int sau = 0;
                foreach (var r in p.Descendants(W + "r").Where(x => x.Ancestors(P).First() == p).ToList())
                {
                    var fc = r.Element(W + "fldChar");
                    string loai = fc == null ? null : (string)fc.Attribute(W + "fldCharType");
                    if (loai == "begin" && ++sau == 1) { dang = new List<XElement>(); lenh = ""; long_ = false; }
                    if (dang != null)
                    {
                        dang.Add(r);
                        lenh += string.Concat(r.Descendants(W + "instrText").Select(x => x.Value));
                        long_ |= sau > 1;                         // trường lồng nhau: để nguyên
                    }
                    if (loai != "end" || sau == 0 || --sau > 0) continue;
                    string ten = long_ ? null : TenMergeField(lenh);
                    if (ten != null)
                    {
                        var giu = dang.FirstOrDefault(x => x.Element(T) != null) ?? dang[0];
                        giu.Elements().Where(x => x.Name != RPr).ToList().ForEach(x => x.Remove());
                        giu.Add(new XElement(T, "[" + ten + "]"));
                        foreach (var x in dang) if (x != giu) x.Remove();
                    }
                    dang = null;
                }
            }
        }

        /// <summary>Bản sao thứ hai trở đi: bỏ đánh dấu trang, nhận xét, mã đoạn – các thứ phải là duy nhất trong tài liệu.</summary>
        static XElement NhanBan(XElement el)
        {
            var b = new XElement(el);
            b.Descendants().Where(x => x.Name == W + "bookmarkStart" || x.Name == W + "bookmarkEnd" || x.Name == W + "commentRangeStart" || x.Name == W + "commentRangeEnd" || x.Name == W + "commentReference").ToList().ForEach(x => x.Remove());
            foreach (var x in b.DescendantsAndSelf().Where(x => x.Name == P || x.Name == Tr))
            {
                x.SetAttributeValue(W14 + "paraId", null);
                x.SetAttributeValue(W14 + "textId", null);
            }
            return b;
        }

        static readonly List<string> ThuTuSect = new List<string>
        {
            "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
            "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
        };

        /// <summary>Phần tử con của sectPr, thêm đúng thứ tự quy định nếu chưa có.</summary>
        static XElement ConSect(XElement sect, string ten)
        {
            var el = sect.Element(W + ten);
            if (el != null) return el;
            el = new XElement(W + ten);
            var truoc = sect.Elements().LastOrDefault(c => ThuTuSect.IndexOf(c.Name.LocalName) < ThuTuSect.IndexOf(ten));
            if (truoc != null) truoc.AddAfterSelf(el); else sect.AddFirst(el);
            return el;
        }

        readonly Dictionary<string, byte[]> tep;
        readonly string chinh, tepRel;
        readonly XElement rels;
        readonly Dictionary<string, XElement> phan = new Dictionary<string, XElement>();
        readonly Dictionary<string, string> relDauTrang = new Dictionary<string, string>();          // rId -> phần đầu trang, chân trang
        readonly List<Cho> truong = new List<Cho>();
        readonly Dictionary<string, int> bangWord = new Dictionary<string, int>();                     // số bảng trong mã hàng -> thứ tự trong Document.Tables của Word (bỏ bảng lồng, hộp chữ, đầu trang)
        readonly Dictionary<string, string> khoaBang = new Dictionary<string, string>();               // mã bảng -> chữ hàng đầu và lần gặp: nhận ra bảng khi mẫu được sửa, số bảng đổi
        readonly HashSet<string> bangKe = new HashSet<string>();                                      // bảng kẻ, không phải khung tiêu đề hay khối chữ ký
        readonly Dictionary<string, int> soO = new Dictionary<string, int>();                         // mã hàng -> số ô có trường
        readonly ExcelDoc excel;
        readonly Dictionary<string, Bang> bangs;

        public TronVanBan(byte[] mau, byte[] duLieu, string tenDuLieu) : this(mau)
        {
            excel = new ExcelDoc(duLieu, tenDuLieu);
            bangs = new Dictionary<string, Bang>();
        }

        /// <summary>Mẫu mới với danh sách đã đọc ở lần trước: mẫu đang soạn đổi luôn, đọc lại cả tệp Excel thì chậm.</summary>
        public TronVanBan(byte[] mau, TronVanBan danhSachCua) : this(mau)
        {
            excel = danhSachCua.excel;
            bangs = danhSachCua.bangs;
        }

        /// <summary>Bảng để kê dữ liệu: từ ba cột, hoặc có đường kẻ bên trong. Khung tiêu đề, khối chữ ký thường hai cột không kẻ.</summary>
        static bool LaKe(XElement tbl, XElement hang1)
        {
            if (hang1 != null && hang1.Elements(Tc).Count() >= 3) return true;
            var pr = tbl.Element(W + "tblPr");
            var vien = pr == null ? null : pr.Element(W + "tblBorders");
            if (vien != null) return new[] { "insideH", "insideV" }.Any(k => { var e = vien.Element(W + k); string v = e == null ? "nil" : (string)e.Attribute(Val) ?? "nil"; return v != "nil" && v != "none"; });
            var kieu = pr == null ? null : pr.Element(W + "tblStyle");
            return kieu != null && Regex.IsMatch((string)kieu.Attribute(Val) ?? "", "grid|liBang", RegexOptions.IgnoreCase);
        }

        /// <summary>Mẫu .docm, .dotm: kết quả là .docx, còn mang phần macro (vbaProject, vbaData) thì Word không mở.</summary>
        void BoMacro(string thuMuc)
        {
            var bo = new List<string>();
            foreach (var r in rels.Elements().Where(r => ((string)r.Attribute("Type") ?? "").EndsWith("/vbaProject")).ToList())
            {
                string p = Goi.Noi(thuMuc, (string)r.Attribute("Target") ?? ""), rel = Goi.ThuMuc(p) + "/_rels/" + Goi.Ten(p) + ".rels";
                byte[] con;
                if (tep.TryGetValue(rel, out con)) bo.AddRange(Goi.Parse(con).Elements().Select(x => Goi.Noi(Goi.ThuMuc(p), (string)x.Attribute("Target") ?? "")));
                bo.Add(p);
                bo.Add(rel);
                r.Remove();
            }
            if (bo.Count == 0) return;
            foreach (string p in bo) tep.Remove(p);
            tep[tepRel] = Goi.Ghi(rels);
            var ct = Goi.Parse(tep["[Content_Types].xml"]);
            ct.Elements().Where(x => bo.Contains(((string)x.Attribute("PartName") ?? "").TrimStart('/'))).Remove();
            tep["[Content_Types].xml"] = Goi.Ghi(ct);
        }

        TronVanBan(byte[] mau)
        {
            try
            {
                tep = Goi.Doc(mau);
                var rel = Goi.Parse(tep["_rels/.rels"]).Elements().First(r => ((string)r.Attribute("Type") ?? "").EndsWith("/officeDocument"));
                chinh = ((string)rel.Attribute("Target")).TrimStart('/');
                phan[chinh] = Goi.Parse(tep[chinh]);
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is KeyNotFoundException || ex is InvalidOperationException || ex is XmlException)
            {
                throw new LoiTron("Không đọc được mẫu Word. Hãy dùng tệp .docx (tệp .doc: mở bằng Word rồi lưu thành .docx).", ex);
            }
            if (phan[chinh].Name != W + "document") throw new LoiTron("Mẫu Word lưu ở dạng «Strict Open XML»: hãy lưu lại thành «Word Document (.docx)».");
            string thuMuc = Goi.ThuMuc(chinh);
            tepRel = thuMuc + "/_rels/" + Goi.Ten(chinh) + ".rels";
            rels = tep.ContainsKey(tepRel) ? Goi.Parse(tep[tepRel]) : new XElement(PR + "Relationships");
            BoMacro(thuMuc);
            foreach (var r in rels.Elements())
            {
                string loai = Goi.Ten((string)r.Attribute("Type") ?? ""), p = Goi.Noi(thuMuc, (string)r.Attribute("Target") ?? "");
                if (loai != "header" && loai != "footer" && loai != "footnotes" && loai != "endnotes" || !tep.ContainsKey(p)) continue;
                phan[p] = Goi.Parse(tep[p]);
                if (loai == "header" || loai == "footer") relDauTrang[(string)r.Attribute("Id")] = p;
            }
            var lanGap = new Dictionary<string, int>();
            foreach (var kv in phan)
            {
                BoMergeField(kv.Value);
                int b = 0, ngoai = 0;
                foreach (var tbl in kv.Value.Descendants(Tbl))
                {
                    int h = 0;
                    b++;
                    string mb = (kv.Key == chinh ? "" : kv.Key + ":") + b;
                    var hang1 = tbl.Elements(Tr).FirstOrDefault();
                    string dau = hang1 == null ? "" : string.Join("|", hang1.Elements(Tc).Select(o => Regex.Replace(string.Concat(o.Descendants(T).Select(t => t.Value)), @"\s+", " ").Trim()));
                    if (dau.Length > 200) dau = dau.Substring(0, 200);
                    int lan;
                    lanGap.TryGetValue(dau, out lan);
                    lanGap[dau] = ++lan;
                    khoaBang[mb] = dau + "#" + lan;
                    if (LaKe(tbl, hang1)) bangKe.Add(mb);
                    if (kv.Key == chinh && !tbl.Ancestors().Any(x => x.Name == Tbl || x.Name == Hop)) bangWord[b.ToString()] = ++ngoai;
                    foreach (var tr in tbl.Descendants(Tr).Where(x => x.Ancestors(Tbl).First() == tbl)) tr.SetAttributeValue(MaHang, (kv.Key == chinh ? "" : kv.Key + ":") + b + "." + ++h);
                }
            }
            tep["[Content_Types].xml"] = Encoding.UTF8.GetBytes(Regex.Replace(Encoding.UTF8.GetString(tep["[Content_Types].xml"]),
                @"application/vnd\.(openxmlformats-officedocument\.wordprocessingml\.template|ms-word\.(document|template)\.macroEnabled(Template)?)\.main\+xml", DocxMain));
            string set = (thuMuc == "" ? "" : thuMuc + "/") + "settings.xml";
            if (tep.ContainsKey(set))
            {
                var st = Goi.Parse(tep[set]);
                st.Elements(W + "mailMerge").Remove();             // mẫu trộn thư cũ: mở ra Word không hỏi lại nguồn dữ liệu
                tep[set] = Goi.Ghi(st);
            }
            foreach (var root in phan.Values) LietKe(root, new string[0], "");
        }

        /// <summary>Tệp đang mở trong Word, Excel vẫn đọc được.</summary>
        public static byte[] DocTep(string path)
        {
            using (var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var m = new MemoryStream()) { f.CopyTo(m); return m.ToArray(); }
        }

        /// <summary>Document.WordOpenXML của Word (một tệp XML phẳng) -> .docx.</summary>
        public static byte[] TuFlatOpc(string xml)
        {
            XNamespace K = "http://schemas.microsoft.com/office/2006/xmlPackage", CT = "http://schemas.openxmlformats.org/package/2006/content-types";
            XElement root;
            using (var rd = XmlReader.Create(new StringReader(xml), Goi.Doc_)) root = XDocument.Load(rd, LoadOptions.PreserveWhitespace).Root;
            var res = new Dictionary<string, byte[]>();
            var ct = new XElement(CT + "Types", new XElement(CT + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")));
            foreach (var p in root.Elements(K + "part"))
            {
                string ten = (string)p.Attribute(K + "name"), loai = (string)p.Attribute(K + "contentType");
                if (loai == "application/vnd.ms-office.vbaProject") continue;
                var x = p.Element(K + "xmlData");
                res[ten.TrimStart('/')] = x != null ? Goi.Ghi(x.Elements().First()) : Convert.FromBase64String((string)p.Element(K + "binaryData") ?? "");
                if (!ten.EndsWith(".rels")) ct.Add(new XElement(CT + "Override", new XAttribute("PartName", ten), new XAttribute("ContentType", loai)));
            }
            res["[Content_Types].xml"] = Goi.Ghi(ct);
            return Goi.Nen(res);
        }

        void LietKe(XElement el, string[] lap, string hang)
        {
            var sau = lap.ToList();
            foreach (var c in el.Elements())
            {
                if (c.Name == P)
                {
                    string cot;
                    if (DauKhoi(c, out cot))
                    {
                        if (cot != null) { sau.Add(cot); continue; }
                        if (sau.Count == lap.Length) throw new LoiTron("Mẫu có [HẾT LẶP] hoặc [HẾT LỌC] mà không có [LẶP: …], [LỌC: …] ở trước (hai dấu phải cùng nằm ngoài bảng hoặc cùng trong một ô).");
                        sau.RemoveAt(sau.Count - 1);
                        continue;
                    }
                    foreach (Match m in Truong.Matches(string.Concat(ChuRieng(c).Select(t => t.Value)))) truong.Add(new Cho { Chu = Trong(m).Trim(), Lap = sau.ToArray(), Hang = hang });
                    foreach (var h in HopChu(c)) LietKe(h, sau.ToArray(), hang);
                }
                else if (!BoQua.Contains(c.Name))
                {
                    int truoc = truong.Count;
                    LietKe(c, sau.ToArray(), c.Name == Tr ? (string)c.Attribute(MaHang) : hang);
                    if (c.Name == Tc && truong.Skip(truoc).Any(x => x.Hang == hang)) { int n; soO.TryGetValue(hang, out n); soO[hang] = n + 1; }
                }
            }
            if (sau.Count > lap.Length) throw new LoiTron("Mẫu có " + TenKhoi(sau[sau.Count - 1]) + " mà thiếu [HẾT " + (LaLoc(sau[sau.Count - 1]) ? "LỌC" : "LẶP") + "] (mỗi dấu một đoạn riêng, cùng nằm ngoài bảng hoặc cùng trong một ô).");
        }

        // ----------------------------------------------------------------------------------------- phân tích
        /// <summary>gom_theo = CaDanhSach: không tách, mọi dòng vào một văn bản.</summary>
        public const string CaDanhSach = "*";

        // ----------------------------------------------------------------------------------------- mỗi bảng gom theo một cột
        /// <summary>Các dòng của một bảng có cột gom riêng. Dau: dòng đầu của văn bản, cho chỗ chỉ ghi một giá trị; Gop: cả nhóm ghi thành một hàng.</summary>
        sealed class NhomDong : List<Dong> { public Dong Dau; public bool Gop; public NhomDong(IEnumerable<Dong> ds) : base(ds) { } }

        /// <summary>Gop: các dòng của văn bản có cùng giá trị ở Cot ghi thành một hàng. Không thì liệt kê mọi dòng của danh sách có cùng giá trị ở Cot với văn bản.</summary>
        sealed class BangGom { public int Cot; public bool Gop; public Dictionary<string, List<Dong>> Theo; }

        /// <summary>«đường dẫn phần:số bảng.số hàng» -> phần trước số hàng.</summary>
        static string MaBang(string maHang) { return maHang.Substring(0, maHang.LastIndexOf('.') + 1).TrimEnd('.'); }

        static List<Dong> MoRong(ChuanBi c, BangGom g, List<Dong> ds)
        {
            var gt = ds.Select(d => c.Bang.O(d, g.Cot).Chu.Trim()).Where(s => s != "").Distinct().ToList();
            var res = new NhomDong(gt.Where(g.Theo.ContainsKey).SelectMany(s => g.Theo[s]).OrderBy(d => d.So)) { Dau = ds[0] };
            return res.Count > 0 ? res : ds;
        }

        static readonly Regex TenCong = new Regex("duno|tien|goc|hanmuc|giatri|doanhso|thunhap|no$|(le|chi|lai)?phi$|^amt|amt$|amount|bal|tong"), TenKhongCong = new Regex("laisuat|lai(cu|moi)|^ls|tyle|phantram|^ma|^so(hd|gn|giaingan|cif|tk|the|gcn)|ngay|dienthoai|sdt|^stt");

        /// <summary>Cột số tiền, cộng được khi nhiều dòng ghi chung một hàng: toàn số, không phải tỷ lệ, ngày hay mã số; theo tên cột hoặc cách định dạng có dấu ngăn hàng nghìn.</summary>
        static bool CongDuoc(ChuanBi c, int cot)
        {
            bool co;
            if (c.Cong.TryGetValue(cot, out co)) return co;
            var os = c.Bang.Dongs.Select(d => c.Bang.O(d, cot)).Where(x => x.Chu.Trim() != "").ToList();
            string ten = Chuan(c.Bang.Cot[cot]);
            return c.Cong[cot] = os.Count > 0 && !TenKhongCong.IsMatch(ten) && os.All(x => x.Ngay == null && (x.So ?? O.SoTuChu(x.Chu)) != null && !x.Dang.Phans.Any(p => p.PhanTram)) && (TenCong.IsMatch(ten) || os.Any(x => x.Dang.Phans.Any(p => p.Nghin)));
        }

        sealed class HangBang { public string Ma; public readonly List<string> Truong = new List<string>(); public bool Lap; }

        sealed class Bo { public string Khoa; public int Stt; public List<Dong> Ds; }

        sealed class ChuanBi
        {
            public string Trang, Gom, TenTep;
            public Bang Bang;
            public List<Bo> Bos = new List<Bo>();
            public int BoQua;
            public readonly Dictionary<string, Nghia?> Tach = new Dictionary<string, Nghia?>();
            public readonly Dictionary<string, SortedDictionary<int, List<string>>> Khac = new Dictionary<string, SortedDictionary<int, List<string>>>();
            public readonly List<HangBang> Hangs = new List<HangBang>();
            public readonly Dictionary<string, BangGom> Gom_ = new Dictionary<string, BangGom>();         // mã bảng -> cột gom riêng
            public readonly Dictionary<int, bool> Cong = new Dictionary<int, bool>();
            public HashSet<string> Lap;
            public O HomNay;
        }

        Bang DocBang(string trang, int tieuDe)
        {
            Bang b;
            string k = tieuDe + ":" + trang;
            return bangs.TryGetValue(k, out b) ? b : bangs[k] = new Bang(excel, trang, tieuDe);
        }

        /// <summary>Trang tính và hàng tiêu đề khớp nhiều trường của mẫu nhất, tìm trong 10 hàng đầu: trên tiêu đề hay có tên danh sách.</summary>
        KeyValuePair<string, int> DoanTrang(string trang)
        {
            var ten = new HashSet<string>(truong.SelectMany(t => new[] { t.Chu }.Concat(t.Chu.Split(':'))).Select(Chuan));
            var chon = new KeyValuePair<string, int>();
            int diem = -1;
            foreach (var t in excel.Trang.Where(t => string.IsNullOrEmpty(trang) || t.Key == trang))
                foreach (var h in excel.Hang(t.Key, 10).Take(10))
                {
                    int d = h.Value.Values.Select(x => Chuan(x.Chu)).Distinct().Count(x => x != "" && ten.Contains(x));
                    if (d > diem) { diem = d; chon = new KeyValuePair<string, int>(t.Key, h.Key); }
                }
            if (chon.Key == null) throw new LoiTron(string.IsNullOrEmpty(trang) ? "Tệp Excel không có dữ liệu." : "Trang tính «" + trang + "» không có dữ liệu.");
            return chon;
        }

        static string Str(Dictionary<string, object> o, string k) { object v; return o != null && o.TryGetValue(k, out v) ? v as string : null; }

        /// <summary>Hàng cộng ([TỔNG: …], [SỐ DÒNG]) không tự nhân lên, dù có kèm trường của một cột.</summary>
        bool HangCong(ChuanBi c, string hang) { return truong.Any(t => t.Hang == hang && c.Tach[t.Chu] != null && (c.Tach[t.Chu].Value.Loai == "tong" || c.Tach[t.Chu].Value.Loai == "sodong")); }

        /// <summary>Hàng của bảng kê có trường ở từ hai ô, không phải hàng cộng ([TỔNG: …], [SỐ DÒNG]).</summary>
        bool GiongHangMau(ChuanBi c, string hang)
        {
            int n;
            var loai = truong.Where(t => t.Hang == hang).Select(t => c.Tach[t.Chu]).Where(x => x != null).Select(x => x.Value.Loai).ToList();
            return bangKe.Contains(MaBang(hang)) && soO.TryGetValue(hang, out n) && n > 1 && loai.Count(l => l == "cot") > 1 && !HangCong(c, hang);
        }

        ChuanBi Chuanbi(Dictionary<string, object> o)
        {
            object v;
            var c = new ChuanBi { Trang = Str(o, "trang") };
            int tieuDe = o != null && o.TryGetValue("dong_tieu_de", out v) && v != null && !Equals(v, "") ? Convert.ToInt32(v, CultureInfo.InvariantCulture) : 0;
            if (string.IsNullOrEmpty(c.Trang) || tieuDe == 0)
            {
                var doan = DoanTrang(c.Trang);
                c.Trang = doan.Key;
                if (tieuDe == 0) tieuDe = doan.Value;
            }
            var bang = c.Bang = DocBang(c.Trang, tieuDe);
            string gom = Str(o, "gom_theo") ?? bang.Cot.FirstOrDefault(x => Regex.IsMatch(Chuan(x), "hdtd|sohd|hopdong|apprseq") && !Chuan(x).StartsWith("ngay")) ?? "";
            bool ca = gom == CaDanhSach;
            int ig = gom == "" || ca ? -1 : bang.Tim(gom);
            if (gom != "" && !ca && ig < 0) throw new LoiTron("Không có cột «" + gom + "» trong trang tính «" + c.Trang + "».");
            var theo = new Dictionary<string, Bo>();
            foreach (var d in bang.Dongs)
            {
                string khoa = ig >= 0 ? bang.O(d, ig).Chu.Trim() : ca ? "Cả danh sách" : "Dòng " + d.So;
                if (khoa == "") { c.BoQua++; continue; }
                Bo b;
                if (!theo.TryGetValue(khoa, out b)) { theo[khoa] = b = new Bo { Khoa = khoa, Stt = c.Bos.Count + 1, Ds = new List<Dong>() }; c.Bos.Add(b); }
                b.Ds.Add(d);
            }
            foreach (var t in truong) c.Tach[t.Chu] = Tach(t.Chu, bang);

            // cột có giá trị khác nhau trong cùng một phạm vi (bộ hồ sơ, hay khối [LẶP] bên trong): phạm vi -> cột -> các khoá
            foreach (var pv in truong.GroupBy(t => t.Pv))
            {
                var khoi = c.Bos.Select(b => new KeyValuePair<string, List<List<Dong>>>(b.Khoa, Chia(bang, b.Ds, pv.First().Lap))).ToList();
                var khac = c.Khac[pv.Key] = new SortedDictionary<int, List<string>>();
                foreach (int cot in pv.Select(t => c.Tach[t.Chu]).Where(t => t != null && t.Value.Loai == "cot").Select(t => t.Value.Cot).Distinct())
                {
                    var ks = khoi.Where(k => k.Value.Any(n => n.Any(d => bang.O(d, cot).Chu != bang.O(n[0], cot).Chu))).Select(k => k.Key).ToList();
                    if (ks.Count > 0) khac[cot] = ks;
                }
            }
            var gb = o != null && o.TryGetValue("gom_bang", out v) ? v as Dictionary<string, object> : null;
            if (gb != null)
                foreach (var kv in khoaBang)
                {
                    var tc = gb.TryGetValue(kv.Value, out v) ? v as Dictionary<string, object> : null;
                    string cot = tc == null ? null : Str(tc, "gom");
                    int i = string.IsNullOrEmpty(cot) ? -1 : bang.Tim(cot);
                    var dau = truong.FirstOrDefault(t => t.Hang != "" && MaBang(t.Hang) == kv.Key);
                    if (i < 0 || dau == null) continue;
                    var g = c.Gom_[kv.Key] = new BangGom { Cot = i, Gop = Str(tc, "kieu") == "gop" };
                    if (g.Gop) continue;
                    var ds = bang.Dongs;
                    foreach (string l in dau.Lap.Where(LaLoc)) ds = LocDong(bang, ds, l.Substring(1));                   // bảng nằm trong [LỌC]: dòng lấy thêm cũng phải thoả điều kiện
                    g.Theo = ds.GroupBy(d => bang.O(d, i).Chu.Trim()).ToDictionary(x => x.Key, x => x.ToList());
                }
            foreach (var t in truong)
            {
                var ng = c.Tach[t.Chu];
                if (t.Hang == "" || ng == null || ng.Value.Loai != "stt" && ng.Value.Loai != "cot") continue;         // hàng chỉ có [TỔNG: …], [HÔM NAY]: không có gì để lặp
                var x = c.Hangs.FirstOrDefault(h => h.Ma == t.Hang);
                if (x == null) c.Hangs.Add(x = new HangBang { Ma = t.Hang });
                x.Truong.Add(t.Chu);
                int n;
                // cả danh sách trong một văn bản thì cột nào cũng có nhiều giá trị: chỉ tự nhận hàng của bảng kê, không nhân hàng của khung tiêu đề, bảng thông tin
                x.Lap |= ng.Value.Loai == "stt" || ng.Value.Loai == "cot" && (c.Khac[t.Pv].ContainsKey(ng.Value.Cot) && !HangCong(c, t.Hang) && soO.TryGetValue(t.Hang, out n) && n > 1 && (!ca || GiongHangMau(c, t.Hang)) || c.Gom_.ContainsKey(MaBang(t.Hang)) && GiongHangMau(c, t.Hang));
            }
            var lap = o != null && o.TryGetValue("lap", out v) ? v as Dictionary<string, object> : null;
            if (lap != null) foreach (var x in c.Hangs) if (lap.TryGetValue(x.Ma, out v)) x.Lap = Equals(v, true);
            // theo bảng và số hàng trong bảng: mẫu vừa được sửa thì mã hàng có thể đã đổi
            var lapKhoa = o != null && o.TryGetValue("lap_khoa", out v) ? v as Dictionary<string, object> : null;
            if (lapKhoa != null) foreach (var x in c.Hangs) if (lapKhoa.TryGetValue(khoaBang[MaBang(x.Ma)] + "." + x.Ma.Substring(x.Ma.LastIndexOf('.') + 1), out v)) x.Lap = Equals(v, true);
            c.Lap = new HashSet<string>(c.Hangs.Where(x => x.Lap).Select(x => x.Ma));
            string hn = Str(o, "hom_nay");
            var ngay = string.IsNullOrEmpty(hn) ? DateTime.Today : DateTime.ParseExact(hn, "yyyy-MM-dd", CultureInfo.InvariantCulture);
            c.HomNay = new O { Chu = O.GhiNgay(ngay, "dd/MM/yyyy"), Ngay = ngay };
            c.Gom = ig >= 0 ? bang.Cot[ig] : gom;
            c.TenTep = Str(o, "ten_tep");
            if (string.IsNullOrEmpty(c.TenTep)) c.TenTep = ig >= 0 ? "[" + c.Gom + "]" : ca ? "Ca danh sach" : "[STT]";
            return c;
        }

        static List<List<Dong>> Chia(Bang bang, List<Dong> ds, string[] lap)
        {
            var nhom = new List<List<Dong>> { ds };
            foreach (string cot in lap) nhom = nhom.SelectMany(n => Khoi(bang, n, cot)).ToList();
            return nhom;
        }

        static List<List<Dong>> Khoi(Bang bang, List<Dong> ds, string cot)
        {
            if (LaLoc(cot))                                             // không còn dòng nào: bỏ cả khối
            {
                var con = LocDong(bang, ds, cot.Substring(1));
                return con.Count > 0 ? new List<List<Dong>> { con } : new List<List<Dong>>();
            }
            if (cot == "") return ds.Select(d => new List<Dong> { d }).ToList();
            int i = bang.Tim(cot);
            if (i < 0) throw new LoiTron("Không có cột «" + cot + "» dùng trong [LẶP: " + cot + "] của mẫu.");
            return ds.GroupBy(d => bang.O(d, i).Chu.Trim()).Select(g => g.ToList()).ToList();
        }

        List<string> Thieu(ChuanBi c) { return truong.Where(t => c.Tach[t.Chu] == null && Chuan(t.Chu) != "" && !Chuan(t.Chu).All(char.IsDigit)).Select(t => t.Chu).Distinct().ToList(); }

        /// <summary>Trường có cột trong Excel nhưng ô trống, văn bản sẽ hụt chữ ở đó: cột -> khoá các bộ bị. Hàng lặp xét từng dòng dữ liệu; chỗ chỉ ghi
        /// một giá trị xét dòng đầu; [TỔNG: …] chỉ tính khi mọi dòng đều trống.</summary>
        SortedDictionary<int, List<string>> OTrong(ChuanBi c)
        {
            BangGom bg;
            var cho = truong.Select(t => new { t, x = c.Tach[t.Chu] }).Where(a => a.x != null && a.x.Value.Cot >= 0)
                .GroupBy(a => new { a.x.Value.Cot, Tong = a.x.Value.Loai == "tong", Lap = c.Lap.Contains(a.t.Hang), a.t.Pv, Bang = a.t.Hang != "" && c.Gom_.TryGetValue(MaBang(a.t.Hang), out bg) && !bg.Gop ? MaBang(a.t.Hang) : "" }).ToList();
            var res = new SortedDictionary<int, List<string>>();
            foreach (var b in c.Bos)
                foreach (int cot in cho.Where(g =>
                {
                    IEnumerable<List<Dong>> khoi = Chia(c.Bang, b.Ds, g.First().t.Lap);
                    if (g.Key.Bang != "" && (g.Key.Lap || g.Key.Tong)) khoi = khoi.Select(k => MoRong(c, c.Gom_[g.Key.Bang], k));
                    if (g.Key.Lap) khoi = khoi.SelectMany(k => k).Select(d => new List<Dong> { d });
                    Func<Dong, bool> trong = d => c.Bang.O(d, g.Key.Cot).Chu.Trim() == "";
                    return khoi.Any(k => g.Key.Tong ? k.All(trong) : trong(k[0]));
                }).Select(g => g.Key.Cot).Distinct())
                {
                    List<string> ks;
                    if (!res.TryGetValue(cot, out ks)) res[cot] = ks = new List<string>();
                    ks.Add(b.Khoa);
                }
            return res;
        }

        static string Ke(List<string> ks, string don = "bộ") { return string.Join(", ", ks.Take(CanhBaoToiDa)) + (ks.Count > CanhBaoToiDa ? " … (" + ks.Count + " " + don + ")" : ""); }

        List<string> CanhBao(ChuanBi c)
        {
            var res = new List<string>();
            var thieu = Thieu(c);
            bool coLap = c.Lap.Count > 0 || truong.Any(t => t.Lap.Length > 0);
            if (thieu.Count > 0) res.Add("Trường không có trong dữ liệu, giữ nguyên trong văn bản: " + string.Join(", ", thieu.Select(t => "[" + t + "]")));
            if (truong.Count == 0) res.Add("Mẫu chưa có trường nào. Gõ tên cột trong ngoặc vuông vào chỗ cần điền, vd [TenKH].");
            int nhieu = c.Bos.Count(b => b.Ds.Count > 1);
            if (nhieu > 0 && !coLap && truong.Count > 0)
                res.Add(nhieu + " bộ có nhiều dòng dữ liệu nhưng mẫu chưa có hàng lặp nên chỉ dòng đầu được ghi. Thêm vào bảng một hàng mẫu, vd [STT] | [tên cột] | …");
            // chỗ chỉ ghi một giá trị mà dữ liệu trong bộ có nhiều giá trị
            var lech = new SortedDictionary<int, List<string>>();
            foreach (var t in truong)
            {
                var x = c.Tach[t.Chu];
                List<string> ks;
                if (x != null && x.Value.Loai == "cot" && !c.Lap.Contains(t.Hang) && c.Khac[t.Pv].TryGetValue(x.Value.Cot, out ks)) lech[x.Value.Cot] = ks;
            }
            if (coLap) res.AddRange(lech.Select(l => "Cột «" + c.Bang.Cot[l.Key] + "» có giá trị khác nhau trong cùng một bộ, văn bản ghi giá trị của dòng đầu: " + Ke(l.Value)));
            var dung = c.Tach.Values.Where(x => x != null && x.Value.Cot >= 0).Select(x => x.Value.Cot).Distinct().ToList();
            var loi = c.Bang.Dongs.Where(d => dung.Any(i => Regex.IsMatch(c.Bang.O(d, i).Chu, @"^#(N/A|REF!|VALUE!|NAME\?|DIV/0!|NUM!|NULL!)\z"))).Select(d => d.So.ToString()).ToList();
            if (loi.Count > 0) res.Add("Ô Excel đang báo lỗi (#N/A, #REF! …) ở hàng " + Ke(loi, "hàng"));
            // [LỌC]: khối không có dòng nào thì cả bảng biến mất; dòng không vào bảng nào thì mất khỏi văn bản
            var pvs = truong.GroupBy(t => t.Pv).Select(g => g.ToList()).Where(g => g[0].Lap.Any(LaLoc)).ToList();
            var daXet = new HashSet<string>();
            foreach (var lap in pvs.Select(g => g[0].Lap))
                for (int k = 1; k <= lap.Length; k++)
                {
                    if (!LaLoc(lap[k - 1]) || !daXet.Add(string.Join("\u0001", lap.Take(k)))) continue;
                    var ks = c.Bos.Where(b => Chia(c.Bang, b.Ds, lap.Take(k - 1).ToArray()).Any() && !Chia(c.Bang, b.Ds, lap.Take(k).ToArray()).Any()).Select(b => b.Khoa).ToList();
                    if (ks.Count > 0) res.Add("Phần " + TenKhoi(lap[k - 1]) + " không có dòng nào nên không ghi ra ở: " + Ke(ks));
                }
            if (pvs.Count > 0)
            {
                var ghi = truong.Where(t => c.Lap.Contains(t.Hang) || t.Lap.Any(l => !LaLoc(l))).GroupBy(t => t.Pv).Select(g => g.First().Lap).ToList();
                var sot = c.Bos.SelectMany(b => b.Ds.Except(ghi.SelectMany(l => Chia(c.Bang, b.Ds, l)).SelectMany(k => k))).Select(d => d.So.ToString()).ToList();
                if (ghi.Count > 0 && sot.Count > 0) res.Add("Dòng không khớp điều kiện của bảng nào nên không có trong văn bản: hàng Excel " + Ke(sot, "hàng"));
            }
            if (c.BoQua > 0) res.Add("Bỏ qua " + c.BoQua + " dòng để trống cột «" + c.Gom + "».");
            return res;
        }

        /// <summary>Thông tin cho màn hình trước khi trộn. Tuỳ chọn: xem lớp Tron trong tron_van_ban.py.</summary>
        public Dictionary<string, object> Xem(Dictionary<string, object> o)
        {
            int bw;
            BangGom g;
            var c = Chuanbi(o);
            Func<string, int> trongWord = mb => bangWord.TryGetValue(mb, out bw) ? bw : 0;
            Func<HangBang, List<string>> cong = h => h.Truong.Select(t => c.Tach[t].Value).Where(t => t.Loai == "cot" && CongDuoc(c, t.Cot)).Select(t => c.Bang.Cot[t.Cot]).Distinct().ToList();
            var coHang = new HashSet<string>(c.Hangs.Where(h => h.Lap || GiongHangMau(c, h.Ma)).Select(h => MaBang(h.Ma)));
            var ten = DatTen(c);
            return new Dictionary<string, object>
            {
                { "trang", excel.Trang.Select(t => (object)t.Key).ToList() }, { "trang_chon", c.Trang }, { "dong_tieu_de", c.Bang.HangTieuDe }, { "cot", c.Bang.Cot.Cast<object>().ToList() }, { "gom_theo", c.Gom }, { "ten_tep", c.TenTep },
                { "hang", c.Hangs.Select(h => (object)new Dictionary<string, object> { { "ma", h.Ma }, { "truong", h.Truong.Cast<object>().ToList() }, { "lap", h.Lap }, { "bang", trongWord(MaBang(h.Ma)) }, { "mau", GiongHangMau(c, h.Ma) }, { "khoa", khoaBang[MaBang(h.Ma)] },
                    { "gom", c.Gom_.TryGetValue(MaBang(h.Ma), out g) ? c.Bang.Cot[g.Cot] : "" }, { "kieu", g != null && g.Gop ? "gop" : "" }, { "cong", cong(h).Cast<object>().ToList() }, { "loc", truong.First(t => t.Hang == h.Ma).Lap.Where(LaLoc).Select(l => (object)l.Substring(1)).ToList() } }).ToList() },
                { "bang_chua", bangWord.Where(b => bangKe.Contains(b.Key) && !coHang.Contains(b.Key)).Select(b => (object)new Dictionary<string, object> { { "ma", b.Key }, { "bang", b.Value }, { "khoa", khoaBang[b.Key] } }).ToList() },
                { "thieu", Thieu(c).Cast<object>().ToList() }, { "canh_bao", CanhBao(c).Cast<object>().ToList() },
                { "trong", OTrong(c).Select(t => (object)new Dictionary<string, object> { { "cot", c.Bang.Cot[t.Key] }, { "bo", t.Value.Cast<object>().ToList() } }).ToList() },
                { "bo", c.Bos.Select(b => (object)new Dictionary<string, object> { { "khoa", b.Khoa }, { "so_dong", b.Ds.Count }, { "ten", ten[b.Khoa] } }).ToList() },
            };
        }

        // ----------------------------------------------------------------------------------------- điền
        static string GiaTri(ChuanBi c, string s, List<Dong> ds, int so)
        {
            Nghia? n;
            if (!c.Tach.TryGetValue(s, out n)) c.Tach[s] = n = Tach(s, c.Bang);
            if (n == null) return null;
            var t = n.Value;
            if (t.Loai == "stt") return so.ToString();
            if (t.Loai == "sodong") return ds.Count.ToString();
            if (t.Loai == "homnay") return c.HomNay.GhiTheo(t.Cach);
            var nhom = ds as NhomDong;
            if (t.Loai == "cot" && nhom != null && nhom.Gop && ds.Count > 1)
            {
                // nhiều dòng ghi chung một hàng: số tiền thì cộng, còn lại ghi các giá trị khác nhau
                if (!CongDuoc(c, t.Cot)) return string.Join("; ", ds.Select(d => c.Bang.O(d, t.Cot).GhiTheo(t.Cach)).Where(x => x.Trim() != "").Distinct());
            }
            else if (t.Loai == "cot") return c.Bang.O(nhom != null && nhom.Dau != null ? nhom.Dau : ds[0], t.Cot).GhiTheo(t.Cach);
            decimal tong = 0;
            DinhDang dang = null;
            foreach (var d in ds)
            {
                var x = c.Bang.O(d, t.Cot);
                var v = x.So ?? O.SoTuChu(x.Chu);
                if (v == null) continue;
                tong += v.Value;
                if (dang == null && x.So != null && !x.Dang.Chung) dang = x.Dang;
            }
            return (dang != null ? O.TuSo(tong, dang, new DateTime(1899, 12, 30)) : new O { Chu = (tong < 0 ? "-" : "") + O.GhiSo(Math.Abs(tong), true), So = tong }).GhiTheo(t.Cach);
        }

        static Dictionary<string, string> DatTen(ChuanBi c)
        {
            var res = new Dictionary<string, string>();
            var co = new HashSet<string>();
            foreach (var b in c.Bos)
            {
                string s = Truong.Replace(c.TenTep, m => GiaTri(c, Trong(m).Trim(), b.Ds, b.Stt) ?? m.Value);
                s = Regex.Replace(Regex.Replace(s, "[\\\\/:*?\"<>|\\x00-\\x1f]", "_"), @"\s+", " ");
                s = (s.Length > 120 ? s.Substring(0, 120) : s).Trim(' ', '.');
                if (s == "") s = "Van ban " + b.Stt;
                if (Regex.IsMatch(s, @"^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\..*)?\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) s = "_" + s;
                string ten = s;
                for (int n = 2; !co.Add(ten.ToLowerInvariant()); n++) ten = s + " (" + n + ")";
                res[b.Khoa] = ten;
            }
            return res;
        }

        static void DienDoan(ChuanBi c, XElement p, List<Dong> ds, int so)
        {
            var ts = ChuRieng(p);
            var goc = ts.Select(t => t.Value).ToArray();
            string ca = string.Concat(goc);
            if (ca.IndexOf('[') >= 0 || ca.IndexOf('«') >= 0 || ca.IndexOf("<<", StringComparison.Ordinal) >= 0)
            {
                var chu = (string[])goc.Clone();
                bool doi = false;
                foreach (var m in Truong.Matches(ca).Cast<Match>().Reverse())
                {
                    string v = GiaTri(c, Trong(m).Trim(), ds, so);
                    if (v == null) continue;
                    doi = true;
                    bool dau = true;
                    for (int i = 0, vt = 0; i < ts.Count; vt += goc[i].Length, i++)
                    {
                        int a = Math.Max(m.Index, vt), b = Math.Min(m.Index + m.Length, vt + goc[i].Length);
                        if (a >= b) continue;
                        chu[i] = chu[i].Substring(0, a - vt) + (dau ? v : "") + chu[i].Substring(b - vt);
                        dau = false;
                    }
                }
                for (int i = 0; doi && i < ts.Count; i++)
                {
                    if (chu[i] == goc[i]) continue;
                    var t = ts[i];
                    var dong = chu[i].Split('\n');
                    t.Value = dong[0];
                    t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                    foreach (string d in dong.Skip(1))              // xuống dòng trong ô Excel
                    {
                        var moi = new XElement(T, new XAttribute(XNamespace.Xml + "space", "preserve"), d);
                        t.AddAfterSelf(new XElement(W + "br"), moi);
                        t = (XElement)t.NextNode.NextNode;
                    }
                }
            }
            foreach (var h in HopChu(p)) Dien(c, h, ds, so);
        }

        /// <summary>Điền mọi thứ nằm trong el. ds: các dòng dữ liệu của phạm vi này; so: số thứ tự của phạm vi.</summary>
        static void Dien(ChuanBi c, XElement el, List<Dong> ds, int so)
        {
            var con = el.Elements().ToList();
            bool coKhoi = false;
            for (int i = 0; i < con.Count; i++)
            {
                var x = con[i];
                string cot;
                if (DauKhoi(x, out cot) && cot != null)
                {
                    int j = i + 1;
                    for (int sau = 1; ; j++)
                    {
                        string cot2;
                        if (DauKhoi(con[j], out cot2)) sau += cot2 != null ? 1 : -1;
                        if (sau == 0) break;
                    }
                    int k = 0;
                    coKhoi = true;
                    foreach (var nhom in Khoi(c.Bang, ds, cot))
                    {
                        k++;
                        var tam = new XElement(W + "body");
                        for (int r = i + 1; r < j; r++) tam.Add(k == 1 ? new XElement(con[r]) : NhanBan(con[r]));
                        Dien(c, tam, nhom, LaLoc(cot) ? so : k);
                        var xong = tam.Elements().ToList();
                        xong.ForEach(r => r.Remove());
                        x.AddBeforeSelf(xong);
                    }
                    for (int r = i; r <= j; r++) con[r].Remove();
                    if (el.Name == Tc && (el.Elements().LastOrDefault() == null || el.Elements().Last().Name != P)) el.Add(new XElement(P));        // ô phải kết thúc bằng một đoạn
                    i = j;
                    continue;
                }
                if (x.Name == P) DienDoan(c, x, ds, so);
                else if (LapHang(c, x))
                {
                    int j = i;                                     // các hàng lặp liền nhau: một dòng dữ liệu chiếm cả cụm
                    while (j < con.Count && LapHang(c, con[j])) j++;
                    var cum = con.GetRange(i, j - i);
                    BangGom g;
                    var nhomHang = c.Gom_.TryGetValue(MaBang((string)x.Attribute(MaHang)), out g) && g.Gop ? ds.GroupBy(d => c.Bang.O(d, g.Cot).Chu.Trim()).Select(n => (List<Dong>)new NhomDong(n) { Gop = true }).ToList() : ds.Select(d => new List<Dong> { d }).ToList();
                    foreach (var r in cum)
                    {
                        r.SetAttributeValue(MaHang, null);
                        r.Elements(W + "trPr").Elements(W + "tblHeader").Remove();
                    }
                    for (int k = 1; k <= nhomHang.Count; k++)
                        foreach (var r in cum)
                        {
                            var moi = k == 1 ? new XElement(r) : NhanBan(r);
                            Dien(c, moi, nhomHang[k - 1], k);
                            x.AddBeforeSelf(moi);
                        }
                    cum.ForEach(r => r.Remove());
                    i = j - 1;
                }
                else if (!BoQua.Contains(x.Name))
                {
                    x.SetAttributeValue(MaHang, null);
                    BangGom g;
                    var tr = x.Name == Tbl ? x.Descendants(Tr).Select(r => (string)r.Attribute(MaHang)).FirstOrDefault() : null;
                    Dien(c, x, tr != null && c.Gom_.TryGetValue(MaBang(tr), out g) && !g.Gop ? MoRong(c, g, ds) : ds, so);
                }
            }
            // hai bảng sát nhau sau khi bỏ dấu khối: Word nhập thành một bảng
            if (coKhoi) foreach (var t in el.Elements(Tbl).Where(t => t.ElementsAfterSelf().FirstOrDefault() is XElement s && s.Name == Tbl).ToList()) t.AddAfterSelf(new XElement(P));
        }

        static bool LapHang(ChuanBi c, XElement x) { return x.Name == Tr && c.Lap.Contains((string)x.Attribute(MaHang) ?? ""); }

        /// <summary>Đánh lại mã hình từ tu + 1 (phải khác nhau trong cả tài liệu); trả về mã cuối.</summary>
        static int SoHinh(XElement root, int tu = 0)
        {
            foreach (var x in root.Descendants(WP + "docPr")) x.SetAttributeValue("id", ++tu);
            return tu;
        }

        byte[] Mot(ChuanBi c, Bo b)
        {
            var ra = new Dictionary<string, byte[]>(tep);
            foreach (var kv in phan)
            {
                var root = new XElement(kv.Value);
                Dien(c, root, b.Ds, b.Stt);
                if (kv.Key == chinh) SoHinh(root);
                ra[kv.Key] = Goi.Ghi(root);
            }
            return Goi.Nen(ra);
        }

        /// <summary>Mọi văn bản nối vào một tệp, mỗi văn bản sang trang mới, số trang và danh sách đánh số lại từ đầu. Ghi thẳng ra gói nên không
        /// giữ cả tài liệu trong bộ nhớ (Word 32-bit). bao trả về false = dừng.</summary>
        byte[] Gop(ChuanBi c, List<Bo> bos, Func<int, int, bool> bao)
        {
            var goc = phan[chinh];
            if (goc.Descendants().Any(x => x.Name == W + "footnoteReference" || x.Name == W + "endnoteReference"))
                throw new LoiTron("Mẫu có chú thích chân trang nên không gộp vào một tệp được. Hãy chọn xuất mỗi bộ một tệp.");
            var ra = new Dictionary<string, byte[]>(tep);
            var dauTrang = relDauTrang.Where(kv => Truong.IsMatch(string.Join("\n", phan[kv.Value].Descendants(P).Select(d => string.Concat(ChuRieng(d).Select(t => t.Value)))))).ToList();
            var relsMoi = new XElement(rels);
            var ct = Goi.Parse(tep["[Content_Types].xml"]);
            var relSo = rels.Elements().FirstOrDefault(r => ((string)r.Attribute("Type") ?? "").EndsWith("/numbering"));
            string pSo = relSo == null ? "" : Goi.Noi(Goi.ThuMuc(chinh), (string)relSo.Attribute("Target"));
            var danhSo = tep.ContainsKey(pSo) ? Goi.Parse(tep[pSo]) : null;
            var nums = danhSo == null ? new List<XElement>() : danhSo.Elements(W + "num").ToList();
            var dung = goc.Descendants(W + "numId").Select(x => (string)x.Attribute(Val)).Distinct().Where(i => nums.Any(n => (string)n.Attribute(W + "numId") == i)).ToList();
            int moiSo = nums.Select(n => int.Parse((string)n.Attribute(W + "numId"))).DefaultIfEmpty(0).Max(), hinh = 0;
            var numCuoi = nums.LastOrDefault();

            var than = goc.Element(W + "body");
            using (var m = new MemoryStream())
            {
                using (var z = new ZipArchive(m, ZipArchiveMode.Create, true))
                {
                    using (var s = z.CreateEntry(chinh, CompressionLevel.Fastest).Open())
                    using (var w = Goi.Writer(s))
                    {
                        w.WriteStartDocument(true);
                        w.WriteStartElement(goc.GetPrefixOfNamespace(W), "document", W.NamespaceName);
                        foreach (var a in goc.Attributes())
                            if (a.IsNamespaceDeclaration) { if (a.Name.LocalName == "xmlns") w.WriteAttributeString("xmlns", a.Value); else w.WriteAttributeString("xmlns", a.Name.LocalName, null, a.Value); }
                            else w.WriteAttributeString(goc.GetPrefixOfNamespace(a.Name.Namespace), a.Name.LocalName, a.Name.NamespaceName, a.Value);
                        foreach (var x in goc.Elements())
                        {
                            if (x != than) { x.WriteTo(w); continue; }
                            w.WriteStartElement("body", W.NamespaceName);
                            for (int so = 1; so <= bos.Count; so++)
                            {
                                var bo = bos[so - 1];
                                var b = so == 1 ? new XElement(than) : NhanBan(than);
                                Dien(c, b, bo.Ds, bo.Stt);
                                var cuoi = b.Element(Sect);
                                if (cuoi == null) b.Add(cuoi = new XElement(Sect));
                                var sects = b.Descendants(Sect).ToList();
                                if (so > 1)
                                {
                                    var kieu = ConSect(sects[0], "type");
                                    string kv = (string)kieu.Attribute(Val);
                                    if (kv != "oddPage" && kv != "evenPage") kieu.SetAttributeValue(Val, "nextPage");
                                    var trang = ConSect(sects[0], "pgNumType");
                                    if (trang.Attribute(W + "start") == null) trang.SetAttributeValue(W + "start", "1");
                                    var doi = new Dictionary<string, string>();
                                    foreach (string i in dung)         // danh sách đánh số: mỗi văn bản đếm lại từ đầu
                                    {
                                        doi[i] = (++moiSo).ToString();
                                        var n = NumMoi(danhSo, nums.First(y => (string)y.Attribute(W + "numId") == i), doi[i]);
                                        numCuoi.AddAfterSelf(n);
                                        numCuoi = n;
                                    }
                                    foreach (var y in b.Descendants(W + "numId")) { string moi; if (doi.TryGetValue((string)y.Attribute(Val) ?? "", out moi)) y.SetAttributeValue(Val, moi); }
                                }
                                foreach (var dt in dauTrang) DauTrangRieng(c, ra, relsMoi, ct, sects, dt.Key, dt.Value, bo, so);
                                if (so < bos.Count)
                                {
                                    cuoi.Remove();
                                    var p = b.Elements().LastOrDefault();
                                    if (p == null || p.Name != P || p.Elements(PPr).Elements(Sect).Any()) { b.Add(new XElement(P)); p = b.Elements().Last(); }
                                    var ppr = p.Element(PPr);
                                    if (ppr == null) { p.AddFirst(new XElement(PPr)); ppr = p.Element(PPr); }
                                    var sua = ppr.Element(W + "pPrChange");
                                    if (sua == null) ppr.Add(cuoi); else sua.AddBeforeSelf(cuoi);
                                }
                                hinh = SoHinh(b, hinh);
                                foreach (var y in b.Nodes()) y.WriteTo(w);
                                if (bao != null && !bao(so, bos.Count)) return null;
                            }
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }
                    ra.Remove(chinh);
                    ra[tepRel] = Goi.Ghi(relsMoi);
                    ra["[Content_Types].xml"] = Goi.Ghi(ct);
                    if (danhSo != null) ra[pSo] = Goi.Ghi(danhSo);
                    foreach (var kv in ra) Goi.Them(z, kv.Key, kv.Value);
                }
                return m.ToArray();
            }
        }

        static XElement NumMoi(XElement danhSo, XElement goc, string id)
        {
            var n = new XElement(goc);
            n.SetAttributeValue(W + "numId", id);
            n.Attributes().Where(a => a.Name.LocalName == "durableId").Remove();
            string absId = (string)n.Element(W + "abstractNumId").Attribute(Val);
            var abs = danhSo.Elements(W + "abstractNum").FirstOrDefault(a => (string)a.Attribute(W + "abstractNumId") == absId);
            for (int k = 0; k < 9; k++)
            {
                string cap = k.ToString();
                var o = n.Elements(W + "lvlOverride").FirstOrDefault(x => (string)x.Attribute(W + "ilvl") == cap);
                if (o == null) { n.Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", cap))); o = n.Elements().Last(); }
                if (o.Element(W + "startOverride") != null) continue;
                var lvl = abs == null ? null : abs.Elements(W + "lvl").LastOrDefault(x => (string)x.Attribute(W + "ilvl") == cap && x.Element(W + "start") != null);
                o.AddFirst(new XElement(W + "startOverride", new XAttribute(Val, lvl == null ? "1" : (string)lvl.Element(W + "start").Attribute(Val))));
            }
            return n;
        }

        /// <summary>Đầu trang, chân trang có trường: mỗi văn bản một bản riêng.</summary>
        void DauTrangRieng(ChuanBi c, Dictionary<string, byte[]> ra, XElement relsMoi, XElement ct, List<XElement> sects, string rid, string p, Bo bo, int so)
        {
            string ten = Goi.Ten(p), thuMuc = Goi.ThuMuc(p), duoi = Path.GetExtension(ten), moi = ten.Substring(0, ten.Length - duoi.Length) + "_" + so + duoi, idMoi = rid + "_" + so;
            var h = new XElement(phan[p]);
            Dien(c, h, bo.Ds, bo.Stt);
            ra[thuMuc + "/" + moi] = Goi.Ghi(h);
            byte[] relCu;
            if (ra.TryGetValue(thuMuc + "/_rels/" + ten + ".rels", out relCu)) ra[thuMuc + "/_rels/" + moi + ".rels"] = relCu;
            var r = new XElement(relsMoi.Elements().First(x => (string)x.Attribute("Id") == rid));
            string dich = Goi.ThuMuc((string)r.Attribute("Target"));
            r.SetAttributeValue("Id", idMoi);
            r.SetAttributeValue("Target", (dich == "" ? ((string)r.Attribute("Target")).StartsWith("/") ? "/" : "" : dich + "/") + moi);
            relsMoi.Add(r);
            var loai = ct.Elements().FirstOrDefault(x => (string)x.Attribute("PartName") == "/" + p);
            if (loai != null) { loai = new XElement(loai); loai.SetAttributeValue("PartName", "/" + thuMuc + "/" + moi); ct.Add(loai); }
            foreach (var a in sects.Elements().Attributes(R + "id").Where(a => a.Value == rid)) a.Value = idMoi;
        }

        List<Bo> Chon(ChuanBi c, Dictionary<string, object> o)
        {
            object v;
            var ds = o != null && o.TryGetValue("bo", out v) ? v as IEnumerable<object> : null;
            var chon = ds == null ? null : new HashSet<string>(ds.OfType<string>());
            var res = c.Bos.Where(b => chon == null || chon.Contains(b.Khoa)).ToList();
            if (res.Count == 0) throw new LoiTron("Không có bộ hồ sơ nào để trộn.");
            return res;
        }

        /// <summary>Lần lượt (tên tệp không đuôi, nội dung .docx) cho từng bộ hồ sơ được chọn.</summary>
        public IEnumerable<KeyValuePair<string, byte[]>> TungTep(Dictionary<string, object> o)
        {
            var c = Chuanbi(o);
            var ten = DatTen(c);
            foreach (var b in Chon(c, o)) yield return new KeyValuePair<string, byte[]>(ten[b.Khoa], Mot(c, b));
        }

        /// <summary>Mọi bộ hồ sơ được chọn trong một tệp .docx; null nếu bao trả về false.</summary>
        public byte[] MotTep(Dictionary<string, object> o, Func<int, int, bool> bao = null)
        {
            var c = Chuanbi(o);
            return Gop(c, Chon(c, o), bao);
        }

    }
}
