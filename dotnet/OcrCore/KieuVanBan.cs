using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace OcrTiengViet
{
    /// <summary>Thông số một kiểu văn bản (quy chuẩn thể thức) cho bước xuất Word căn chỉnh – xem kieu_van_ban.py.</summary>
    public sealed class KieuVanBan
    {
        public readonly Dictionary<string, object> Values;
        public KieuVanBan(Dictionary<string, object> values) { Values = values; }

        public string Id { get { return S("id"); } }
        public string Ten { get { return S("ten"); } }
        public bool CoSan { get { return B("co_san"); } }
        public bool DaSua { get { return B("da_sua"); } }
        public List<string> NhanBiet
        {
            get
            {
                object v;
                return Values.TryGetValue("nhan_biet", out v) && v is IEnumerable<object>
                    ? ((IEnumerable<object>)v).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToList() : new List<string>();
            }
        }

        public double N(string key)
        {
            object v;
            if (!Values.TryGetValue(key, out v) || v == null) return 0;
            try { return Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return 0; }
        }
        public bool B(string key) { object v; return Values.TryGetValue(key, out v) && v is bool && (bool)v; }
        public string S(string key) { object v; return Values.TryGetValue(key, out v) && v != null ? Convert.ToString(v, CultureInfo.InvariantCulture) : ""; }

        public bool Ngang { get { return S("huong_giay") == "ngang"; } }
        double ShortSide { get { string p = S("kho_giay"); return p == "A3" ? 297 : p == "A5" ? 148 : 210; } }
        double LongSide { get { string p = S("kho_giay"); return p == "A3" ? 420 : p == "A5" ? 210 : 297; } }
        public double PageW { get { return Ngang ? LongSide : ShortSide; } }
        public double PageH { get { return Ngang ? ShortSide : LongSide; } }
        public double TextW { get { return Math.Max(PageW - N("le_trai") - N("le_phai") - N("le_gay"), 60); } }

        /// <summary>Giãn dòng theo lần, và giãn dòng chính xác (pt; 0 = theo lần).</summary>
        public void Spacing(out double multiple, out double exactPt) { KieuStore.LineSpacingParts(S("gian_dong"), out multiple, out exactPt); }
    }

    /// <summary>Quy chuẩn thể thức dùng CHUNG cho OCR Python, OCR .NET và add-in Word (tệp này được biên dịch vào cả OcrCore.dll
    /// lẫn HnaVB.Core.dll). Định nghĩa: kieu_van_ban\kieu_co_san.json (thông số, bố cục màn hình, giới hạn hợp chuẩn, các quy chuẩn
    /// có sẵn). Phần người dùng sửa: %APPDATA%\HnaVB\kieu_van_ban\kieu_tu_tao.json. Biến KIEU_VAN_BAN_DIR: cả hai tệp ở thư mục đó.
    /// Sửa cách đọc / kiểm tra ở đây thì sửa cả kieu_van_ban.py, rồi chạy kiem_tra_dong_bo.py.</summary>
    public static class KieuStore
    {
        /// <summary>MacDinh: nền cho thông số thiếu. DuPhongDau: văn bản không nhận biết được thì dùng (người dùng đổi được).</summary>
        public const string TuDong = "tu_dong", MacDinh = "nd30", DuPhongDau = "agribank", UserFile = "kieu_tu_tao.json";
        static readonly object Lock = new object();

#if HNA_ADDIN
        static string AppDir { get { return AppDomain.CurrentDomain.BaseDirectory; } }
        /// <summary>Nội dung kieu_co_san.json nhúng trong HnaVB.Core.dll.</summary>
        static string EmbeddedJson()
        {
            using (var s = typeof(KieuStore).Assembly.GetManifestResourceStream("kieu_co_san.json"))
            using (var r = new StreamReader(s, Encoding.UTF8)) return r.ReadToEnd();
        }
#else
        static string AppDir { get { return TesseractEngine.BaseDir; } }
        static string EmbeddedJson() { return null; }
#endif

        static string EnvDir { get { string e = Environment.GetEnvironmentVariable("KIEU_VAN_BAN_DIR"); return string.IsNullOrEmpty(e) ? null : e; } }

        public static string Dir { get { return EnvDir ?? Path.Combine(AppDir, "kieu_van_ban"); } }

        /// <summary>Thư mục cấu hình chung của ba bản.</summary>
        public static string UserDir
        {
            get
            {
                string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                return EnvDir ?? (appData.Length == 0 ? Dir : Path.Combine(Path.Combine(appData, "HnaVB"), "kieu_van_ban"));
            }
        }

        public static string UserPath { get { return Path.Combine(UserDir, UserFile); } }

        public static string Norm(string text)
        {
            string t = (text ?? "").Normalize(NormalizationForm.FormD);
            t = new string(t.Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray());
            t = t.Replace("đ", "d").Replace("Đ", "D").ToUpperInvariant();
            return Regex.Replace(t, "[^A-Z0-9]+", " ").Trim();
        }

        // ------------------------------------------------------------------------------------------------
        // Đọc tệp
        // ------------------------------------------------------------------------------------------------
        /// <summary>Tệp dùng chung có thể đang được bản khác đọc / ghi: thử lại vài lần.</summary>
        static void Retry(Action action)
        {
            for (int i = 0; ; i++)
            {
                try { action(); return; }
                catch (Exception ex)
                {
                    if (i >= 9 || !(ex is IOException || ex is UnauthorizedAccessException)) throw;
                    Thread.Sleep(50);
                }
            }
        }

        static Dictionary<string, object> Read(string path)
        {
            if (!File.Exists(path)) return new Dictionary<string, object>();
            string text = null;
            Retry(() =>
            {
                using (var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var r = new StreamReader(f, Encoding.UTF8)) text = r.ReadToEnd();
            });
            if (string.IsNullOrWhiteSpace(text)) return new Dictionary<string, object>();
            return Json.Parse(text) as Dictionary<string, object> ?? new Dictionary<string, object>();
        }

        /// <summary>Tệp của người dùng hỏng (mất điện lúc đang ghi, sửa tay sai): đổi tên để giữ lại, coi như chưa có gì – không thì
        /// mọi lần xuất Word và cả màn hình cài đặt đều báo lỗi, không tự sửa được.</summary>
        static Dictionary<string, object> ReadUser(string path)
        {
            try { return Read(path); }
            catch (FormatException)
            {
                try { File.Move(path, path + ".hong-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)); }
                catch (IOException) { } catch (UnauthorizedAccessException) { }
                return new Dictionary<string, object>();
            }
        }

        static Dictionary<string, object> BuiltinFile()
        {
            string text = EnvDir == null ? EmbeddedJson() : null;
            return text != null ? Json.Parse(text) as Dictionary<string, object> : Read(Path.Combine(Dir, "kieu_co_san.json"));
        }

        static object Value(Dictionary<string, object> d, string key) { object v; return d != null && d.TryGetValue(key, out v) ? v : null; }

        static List<Dictionary<string, object>> Dicts(Dictionary<string, object> d, string key)
        {
            return ((Value(d, key) as IEnumerable<object>) ?? new object[0]).OfType<Dictionary<string, object>>().ToList();
        }

        static bool IsNum(object v) { return v is double || v is int || v is float || v is decimal || v is long; }
        static double Num(object v) { return Convert.ToDouble(v, CultureInfo.InvariantCulture); }
        static string NumText(double n) { return Math.Round(n, 2).ToString("0.##", CultureInfo.InvariantCulture); }

        // ------------------------------------------------------------------------------------------------
        // Nâng cấp, kiểm tra dữ liệu
        // ------------------------------------------------------------------------------------------------
        /// <summary>Chuẩn hoá giãn dòng: «Single», «1.15 lines» (theo lần) hoặc «Exactly 20pt»; null nếu không hiểu.</summary>
        public static string LineSpacing(object value)
        {
            if (value == null || value is bool) return null;
            string s = Convert.ToString(value, CultureInfo.InvariantCulture).Trim();
            if (s.Equals("Single", StringComparison.OrdinalIgnoreCase)) return "Single";
            var m = Regex.Match(s, @"^(?:(exactly)\s*)?([0-9]+(?:[.,][0-9]+)?)\s*(pt|lines?)?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (!m.Success) return null;
            double n = double.Parse(m.Groups[2].Value.Replace(',', '.'), CultureInfo.InvariantCulture);
            if (m.Groups[1].Success || m.Groups[3].Value.Equals("pt", StringComparison.OrdinalIgnoreCase))
                return "Exactly " + NumText(Math.Min(Math.Max(n, 6), 72)) + "pt";
            n = Math.Min(Math.Max(n, 0.5), 5);
            return Math.Abs(n - 1) < 0.005 ? "Single" : NumText(n) + " lines";
        }

        public static void LineSpacingParts(string value, out double multiple, out double exactPt)
        {
            string s = LineSpacing(value) ?? "1.15 lines";
            multiple = 1; exactPt = 0;
            if (s == "Single") return;
            double n = double.Parse(Regex.Match(s, "[0-9.]+").Value, CultureInfo.InvariantCulture);
            if (s.StartsWith("Exactly", StringComparison.Ordinal)) exactPt = n; else multiple = n;
        }

        /// <summary>Kiểu tự tạo của phiên bản 1.0 (40 thông số) -> bộ thông số chung với add-in.</summary>
        static Dictionary<string, object> Upgrade(Dictionary<string, object> kind)
        {
            if (!kind.ContainsKey("dau_co") || kind.ContainsKey("co_quan_co")) return kind;
            var k = new Dictionary<string, object>(kind);
            string sep = Value(k, "ngan_cach_co_quan") as string;
            if (!k.ContainsKey("goc")) k["goc"] = sep == "*" ? "dang_hd05" : sep == "***" ? "doan_hd29" : MacDinh;
            string goc = k["goc"] as string;
            bool org = goc == "dang_hd05" || goc == "doan_hd29";
            k["quoc_hieu_co"] = org && k.ContainsKey("tieu_de_to_chuc_co") ? k["tieu_de_to_chuc_co"] : k["dau_co"];
            k["tieu_ngu_co"] = k["co_quan_co"] = k["dau_co"];
            if (k.ContainsKey("ky_co")) k["quyen_han_co"] = k["ky_co"];
            if (IsNum(Value(k, "gian_dong_pt")) && Num(k["gian_dong_pt"]) > 0) k["gian_dong"] = "Exactly " + NumText(Num(k["gian_dong_pt"])) + "pt";
            if (IsNum(Value(k, "thut_dau_dong"))) k["thut_dau_dong_cm"] = Num(k["thut_dau_dong"]) / 10;
            switch (Value(k, "so_trang") as string)
            {
                case "dau_giua": k["so_trang_vi_tri"] = "dau"; k["so_trang_can"] = "giua"; break;
                case "cuoi_giua": k["so_trang_vi_tri"] = "cuoi"; k["so_trang_can"] = "giua"; break;
                case "cuoi_phai": k["so_trang_vi_tri"] = "cuoi"; k["so_trang_can"] = "phai"; break;
                case "khong": k["so_trang_vi_tri"] = "khong"; k["so_trang_can"] = "giua"; break;
            }
            if (Value(k, "so_trang_trang_dau") is bool) k["an_so_trang_dau"] = !(bool)k["so_trang_trang_dau"];
            if ((Value(k, "ngan_cach_trich_yeu") as string ?? "").StartsWith("------", StringComparison.Ordinal)) k["ngan_cach_trich_yeu"] = "gach";
            if (IsNum(Value(k, "dong_trong_chu_ky"))) k["dong_trong_chu_ky"] = Num(k["dong_trong_chu_ky"]) + 1;     // trước đây họ tên còn được cách thêm 12 pt
            return k;
        }

        /// <summary>Nội dung hai tệp tại một thời điểm.</summary>
        sealed class Store
        {
            public readonly Dictionary<string, object> Definition = BuiltinFile();
            public readonly List<Dictionary<string, object>> Fields, Builtin, Saved;
            public string DuPhong;
            readonly List<string> daNhap;
            /// <summary>Mức sửa chữa dữ liệu cũ đã ghi vào tệp (sua_chua): mỗi mức chỉ làm một lần, sau đó người dùng sửa sao giữ vậy.</summary>
            const int SuaChua = 1;

            public Store()
            {
                Fields = Dicts(Definition, "truong");
                Builtin = Dicts(Definition, "kieu").Where(k => Json.Str(k, "id").Length > 0).ToList();
                bool existed = File.Exists(UserPath);
                var data = ReadUser(UserPath);
                Saved = Dicts(data, "kieu").Where(k => Json.Str(k, "id").Length > 0).ToList();
                DuPhong = ReadFallback(data);
                daNhap = ((Value(data, "da_nhap") as IEnumerable<object>) ?? new object[0]).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToList();
                if (Json.Int(data, "sua_chua") < SuaChua) RepairImported();
                // kiểu tự tạo của phiên bản cũ nằm trong thư mục app: chuyển một lần sang tệp chung
                string oldPath = Path.Combine(Dir, UserFile);
                if (string.Equals(Path.GetFullPath(oldPath), Path.GetFullPath(UserPath), StringComparison.OrdinalIgnoreCase) || !File.Exists(oldPath)) return;
                var old = ReadUser(oldPath);
                if (!Import(Dicts(old, "kieu"))) return;
                if (!existed) DuPhong = ReadFallback(old);
                try { Write(); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }

            /// <summary>Add-in đến bản 1.1.3 chuyển quy chuẩn có sẵn từ cấu hình cũ sang tệp chung mà để trống tên cơ quan cấp trên
            /// (tên Agribank không còn được ngắt thành hai dòng) và từ khoá nhận biết (tự nhận diện không còn nhận ra văn bản Công an,
            /// Công đoàn...): lấy lại giá trị của quy chuẩn có sẵn. Lần ghi kế tiếp lưu kết quả kèm sua_chua, từ đó không sửa nữa.</summary>
            void RepairImported()
            {
                foreach (var k in Saved)
                {
                    string id = Json.Str(k, "id");
                    var b = Find(Builtin, id);
                    if (b == null || !daNhap.Contains(id)) continue;
                    if (Json.Str(k, "co_quan_tren_chu").Trim().Length == 0 && Json.Str(b, "co_quan_tren_chu").Trim().Length > 0) k["co_quan_tren_chu"] = Json.Str(b, "co_quan_tren_chu");
                    var mine = Value(k, "nhan_biet") as IEnumerable<object>;
                    var std = Value(b, "nhan_biet") as IEnumerable<object>;
                    if ((mine == null || !mine.Any()) && std != null && std.Any()) k["nhan_biet"] = std.ToList();
                }
            }

            /// <summary>Thêm các kiểu chưa từng chuyển sang tệp chung; false nếu không có gì mới.</summary>
            public bool Import(IEnumerable<Dictionary<string, object>> kinds)
            {
                bool any = false;
                foreach (var k in kinds)
                {
                    string id = Json.Str(k, "id");
                    if (id.Length == 0 || daNhap.Contains(id) || Find(Saved, id) != null) continue;
                    Saved.Add(k);
                    daNhap.Add(id);
                    any = true;
                }
                return any;
            }

            public static Dictionary<string, object> Find(List<Dictionary<string, object>> list, string id) { return list.FirstOrDefault(k => Json.Str(k, "id") == id); }
            public bool IsBuiltin(string id) { return Find(Builtin, id) != null; }
            public bool Knows(string id) { return IsBuiltin(id) || Find(Saved, id) != null; }
            public string FallbackId { get { return Knows(DuPhong) ? DuPhong : DuPhongDau; } }

            /// <summary>Tệp trước khi có quy chuẩn Agribank ghi sẵn nd30 (không phải người dùng chọn).</summary>
            static string ReadFallback(Dictionary<string, object> d)
            {
                string v = Json.Str(d, "du_phong", DuPhongDau);
                return v.Length == 0 || v == MacDinh && Json.Int(d, "phien_ban") < 3 ? DuPhongDau : v;
            }

            /// <summary>Giữ thông số đúng kiểu dữ liệu, trong khoảng cho phép; thiếu thì lấy theo quy chuẩn gốc của kiểu.</summary>
            public Dictionary<string, object> Clean(Dictionary<string, object> kind)
            {
                kind = Upgrade(kind);
                string id = Json.Str(kind, "id"), goc = Value(kind, "goc") as string;
                var own = Find(Builtin, id);
                if (own != null) goc = Value(own, "goc") as string ?? id;          // quy chuẩn có sẵn không đổi được gốc (add-in cũ từng ghi nd30 cho Agribank)
                if (goc == null || !IsBuiltin(goc)) goc = own != null ? id : MacDinh;
                var bas = Find(Builtin, id) ?? Find(Builtin, goc) ?? new Dictionary<string, object>();
                var o = new Dictionary<string, object> { { "id", id }, { "co_san", IsBuiltin(id) } };
                foreach (var f in Fields)
                {
                    string key = Json.Str(f, "ma"), loai = Json.Str(f, "loai");
                    object v = kind.ContainsKey(key) ? kind[key] : Value(bas, key);
                    if (key == "goc") o[key] = goc;
                    else if (loai == "so")
                    {
                        double x;
                        if (IsNum(v)) x = Num(v);
                        else if (!(v is string) || !double.TryParse(((string)v).Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out x)) x = double.NaN;
                        if (double.IsNaN(x) || double.IsInfinity(x)) x = IsNum(Value(bas, key)) ? Num(bas[key]) : 0;
                        if (IsNum(Value(f, "min"))) x = Math.Max(x, Num(f["min"]));
                        if (IsNum(Value(f, "max"))) x = Math.Min(x, Num(f["max"]));
                        o[key] = Math.Round(x, Equals(Value(f, "nguyen"), true) ? 0 : 2);
                    }
                    else if (loai == "bat") o[key] = v is bool && (bool)v;
                    else if (loai == "chon")
                    {
                        var allowed = Options(f).Select(c => c.Key).ToList();
                        o[key] = v is string && allowed.Contains((string)v) ? v : Value(bas, key) as string ?? allowed.FirstOrDefault() ?? "";
                    }
                    else if (loai == "gian") o[key] = LineSpacing(v) ?? LineSpacing(Value(bas, key)) ?? "1.15 lines";
                    else if (loai == "ds")
                    {
                        IEnumerable<object> items = v is string ? ((string)v).Split(',') : v as IEnumerable<object> ?? new object[0];
                        o[key] = items.Select(x => Norm(Convert.ToString(x, CultureInfo.InvariantCulture))).Where(x => x.Length > 0).Take(30).Cast<object>().ToList();
                    }
                    else
                    {
                        string s = (v == null ? "" : Convert.ToString(v, CultureInfo.InvariantCulture)).Trim();
                        o[key] = s.Length > 200 ? s.Substring(0, 200) : s;
                    }
                }
                foreach (var d in new[] { new[] { "ten", "Quy chuẩn chưa đặt tên" }, new[] { "phong_chu", "Times New Roman" },
                                          new[] { "noi_nhan_tieu_de_chu", "Nơi nhận:" }, new[] { "noi_nhan_dau_dong", "-" } })
                    if (Json.Str(o, d[0]).Length == 0) o[d[0]] = d[1];
                return o;
            }

            /// <summary>Quy chuẩn có sẵn (kèm chỉnh sửa của người dùng: da_sua) rồi quy chuẩn tự tạo.</summary>
            public List<KieuVanBan> Kinds()
            {
                var o = new List<KieuVanBan>();
                foreach (var k in Builtin)
                {
                    var std = Clean(k);
                    var mine = Find(Saved, Json.Str(k, "id"));
                    var cur = mine != null ? Clean(mine) : Clean(k);
                    cur["da_sua"] = mine != null && !Same(cur, std);
                    o.Add(new KieuVanBan(cur));
                }
                foreach (var k in Saved.Where(k => !IsBuiltin(Json.Str(k, "id"))))
                {
                    var cur = Clean(k);
                    cur["da_sua"] = false;
                    o.Add(new KieuVanBan(cur));
                }
                return o;
            }

            public void Write()
            {
                Directory.CreateDirectory(UserDir);
                var kinds = new List<object>();
                foreach (var k in Saved)
                {
                    var v = Clean(k);
                    var std = Find(Builtin, Json.Str(k, "id"));
                    if (std != null && Same(v, Clean(std))) continue;                  // giống quy chuẩn gốc: khỏi lưu
                    v.Remove("co_san");
                    kinds.Add(v);
                }
                var data = new Dictionary<string, object>
                {
                    { "ghi_chu", "Quy chuẩn thể thức tự tạo / đã chỉnh sửa, dùng chung cho OCR Python, OCR .NET và add-in Word HNA Văn bản." },
                    { "phien_ban", 3.0 }, { "du_phong", FallbackId }, { "da_nhap", daNhap.Cast<object>().ToList() },
                    { "sua_chua", (double)SuaChua }, { "kieu", kinds },
                };
                string path = UserPath, tmp = path + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp";
                File.WriteAllText(tmp, Json.Serialize(data), new UTF8Encoding(false));
                try { Retry(() => { if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path); }); }
                finally { try { File.Delete(tmp); } catch (IOException) { } }
            }
        }

        /// <summary>Hai bộ thông số như nhau (không kể id, co_san, da_sua).</summary>
        public static bool Same(Dictionary<string, object> a, Dictionary<string, object> b)
        {
            foreach (var kv in a)
            {
                if (kv.Key == "id" || kv.Key == "co_san" || kv.Key == "da_sua") continue;
                object v;
                if (!b.TryGetValue(kv.Key, out v) || Json.Serialize(kv.Value) != Json.Serialize(v)) return false;
            }
            return true;
        }

        static readonly Regex Unit = new Regex(@"^(CHI NHANH|PHONG GIAO DICH|PGD|VAN PHONG|TRUNG TAM|SO GIAO DICH|TRUONG)\b");     // đầu tên đơn vị thuộc cơ quan cấp trên

        /// <summary>«VIỆT NAM – CHI NHÁNH SỐ MỘT» -> «VIỆT NAM», «CHI NHÁNH SỐ MỘT» (last: từ cuối của tên cơ quan cấp trên, vd NAM).</summary>
        static IEnumerable<string> SplitUnit(string line, string last)
        {
            var words = Regex.Matches(line, @"[^\s–—-]+").Cast<Match>().ToList();
            for (int i = 0; i + 1 < words.Count; i++)
                if (Norm(words[i].Value) == last && Unit.IsMatch(Norm(line.Substring(words[i + 1].Index))))
                    return new[] { line.Substring(0, words[i].Index + words[i].Length).Trim(), line.Substring(words[i + 1].Index).Trim() };
            return new[] { line };
        }

        /// <summary>Tên cơ quan cấp trên viết thành các dòng theo cấu hình («dòng 1 | dòng 2»), dù văn bản ngắt dòng khác hay OCR sai
        /// vài chữ. upper: số dòng thuộc cơ quan cấp trên – 0 nếu văn bản không có tên đó (khi ấy trả lại nguyên lines). Tên đơn vị viết
        /// liền sau tên cơ quan cấp trên («… VIỆT NAM – CHI NHÁNH …») được đưa xuống dòng riêng. Văn bản của phòng giao dịch: mọi dòng
        /// trước tên phòng là đơn vị quản lý trực tiếp, kể cả chi nhánh.</summary>
        public static List<string> BreakAgency(List<string> lines, string config, out int upper)
        {
            var wantLines = (config ?? "").Split('|').Select(x => x.Trim()).Where(x => x.Length > 0).ToList();
            var want = Words(string.Join(" ", wantLines.ToArray()));
            upper = 0;
            if (want.Count == 0) return lines;
            var parts = lines.SelectMany(x => SplitUnit(x, want[want.Count - 1])).ToList();
            double best = 0;
            int upto = 0;
            for (int m = 1; m <= Math.Min(parts.Count, 4); m++)
            {
                var have = Words(string.Join(" ", parts.Take(m).ToArray()));
                var left = new List<string>(want);
                int common = have.Count(w => left.Remove(w));
                double score = 2.0 * common / (have.Count + want.Count);
                if (score > best + 1e-9) { best = score; upto = m; }
            }
            if (best < 0.85) return lines;
            var o = wantLines.Concat(parts.Skip(upto)).ToList();
            upper = wantLines.Count;
            for (int i = upper; i < o.Count; i++)
                if (Regex.IsMatch(Norm(o[i]), @"^(PHONG GIAO DICH|PGD)\b")) { upper = i; break; }
            return o;
        }

        static List<string> Words(string text) { return Norm(text).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).ToList(); }

        /// <summary>Các lựa chọn (giá trị, nhãn) của thông số loại «chon».</summary>
        public static List<KeyValuePair<string, string>> Options(Dictionary<string, object> field)
        {
            return ((Value(field, "chon") as IEnumerable<object>) ?? new object[0]).OfType<IEnumerable<object>>()
                .Select(c => c.Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToList())
                .Select(c => new KeyValuePair<string, string>(c[0], c.Count > 1 ? c[1] : c[0])).ToList();
        }

        // ------------------------------------------------------------------------------------------------
        // Dùng cho xuất Word và giao diện
        // ------------------------------------------------------------------------------------------------
        /// <summary>Quy chuẩn có sẵn rồi quy chuẩn tự tạo (thứ tự hiển thị).</summary>
        public static List<KieuVanBan> All() { lock (Lock) return new Store().Kinds(); }

        public static KieuVanBan Get(string id)
        {
            var all = All();
            return all.FirstOrDefault(k => k.Id == id) ?? all.FirstOrDefault(k => k.Id == MacDinh) ?? new KieuVanBan(new Dictionary<string, object>());
        }

        /// <summary>Giá trị chuẩn của một quy chuẩn có sẵn (không kể chỉnh sửa của người dùng).</summary>
        public static KieuVanBan Standard(string goc)
        {
            lock (Lock)
            {
                var st = new Store();
                return new KieuVanBan(st.Clean(Store.Find(st.Builtin, goc) ?? Store.Find(st.Builtin, MacDinh) ?? new Dictionary<string, object>()));
            }
        }

        public static KieuVanBan Clean(Dictionary<string, object> kind) { lock (Lock) return new KieuVanBan(new Store().Clean(kind)); }

        public static string FallbackId { get { lock (Lock) return new Store().FallbackId; } }
        public static KieuVanBan Fallback() { return Get(FallbackId); }

        /// <summary>Kiểu hợp với phần đầu văn bản: từ khoá khớp dài nhất (cụ thể nhất) thắng, bằng nhau thì kiểu tự tạo
        /// trước; không khớp thì kiểu dự phòng.</summary>
        public static KieuVanBan Detect(string headerText)
        {
            string text = " " + Norm(headerText) + " ";
            var all = All();
            KieuVanBan best = null;
            int bestLen = 0;
            foreach (var k in all.Where(k => !k.CoSan).Concat(all.Where(k => k.CoSan)))
            {
                int n = k.NhanBiet.Where(w => w.Length > 0 && text.Contains(" " + w + " ")).Select(w => w.Length).DefaultIfEmpty(0).Max();
                if (n > bestLen) { best = k; bestLen = n; }
            }
            return best ?? Fallback();
        }

        /// <summary>Hàm (chữ phần đầu văn bản hoặc null) -> kiểu, theo lựa chọn: id kiểu hay «tu_dong».</summary>
        public static Func<string, KieuVanBan> Resolver(string kieu)
        {
            if (string.IsNullOrEmpty(kieu) || kieu == TuDong) return h => h != null ? Detect(h) : Fallback();
            var fixedKind = Get(kieu);
            return h => fixedKind;
        }

        /// <summary>Mọi thứ màn hình cài đặt cần. goc = giá trị chuẩn của từng quy chuẩn có sẵn.</summary>
        public static Dictionary<string, object> Info()
        {
            lock (Lock)
            {
                var st = new Store();
                return new Dictionary<string, object>
                {
                    { "truong", st.Fields.Cast<object>().ToList() }, { "bo_cuc", Dicts(st.Definition, "bo_cuc").Cast<object>().ToList() }, { "chuan", Value(st.Definition, "chuan") },
                    { "kieu", st.Kinds().Select(k => (object)k.Values).ToList() }, { "goc", st.Builtin.Select(k => (object)st.Clean(k)).ToList() },
                    { "du_phong", st.FallbackId }, { "tu_dong", TuDong },
                };
            }
        }

        static bool ValidId(string id) { return Regex.IsMatch(id, "^[a-z0-9_]{1,40}$"); }
        public static string NewId() { return "tu_tao_" + Guid.NewGuid().ToString("N").Substring(0, 8); }

        /// <summary>{"luu": {...} hoặc [{...}, ...]} thêm/sửa (id rỗng: kiểu mới; id của quy chuẩn có sẵn: lưu bản chỉnh sửa),
        /// {"xoa": id hoặc [id, ...]} (quy chuẩn có sẵn: trả về giá trị chuẩn), {"du_phong": id}. Chỉ ghi những kiểu được gửi lên,
        /// không đụng kiểu mà bản khác vừa sửa. Trả lại Info() (thêm "id" vừa lưu cuối).</summary>
        public static Dictionary<string, object> Edit(Dictionary<string, object> req)
        {
            string saved = null;
            lock (Lock)
            {
                var st = new Store();
                if (req.ContainsKey("luu"))
                {
                    var one = req["luu"] as Dictionary<string, object>;
                    var items = one != null ? new List<object> { one } : (req["luu"] as IEnumerable<object> ?? new object[] { null }).ToList();
                    if (!items.All(x => x is Dictionary<string, object>)) throw new ArgumentException("«luu» phải là một quy chuẩn (đối tượng JSON) hoặc danh sách quy chuẩn.");
                    foreach (Dictionary<string, object> src in items)
                    {
                        var k = new Dictionary<string, object>(src);
                        string id = Json.Str(k, "id");
                        if (!ValidId(id)) id = NewId();
                        k["id"] = id;
                        k = st.Clean(k);
                        int at = st.Saved.FindIndex(x => Json.Str(x, "id") == id);
                        if (at >= 0) st.Saved[at] = k; else st.Saved.Add(k);
                        saved = id;
                    }
                }
                if (req.ContainsKey("xoa"))
                {
                    var ids = req["xoa"] is string ? new List<string> { (string)req["xoa"] }
                        : (req["xoa"] as IEnumerable<object> ?? new object[0]).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToList();
                    st.Saved.RemoveAll(k => ids.Contains(Json.Str(k, "id")));
                }
                if (req.ContainsKey("du_phong") && st.Knows(Json.Str(req, "du_phong"))) st.DuPhong = Json.Str(req, "du_phong");
                st.Write();
            }
            var info = Info();
            if (saved != null) info["id"] = saved;
            return info;
        }

        /// <summary>Chuyển một lần các quy chuẩn từ nơi khác (cấu hình cũ của add-in) sang tệp chung.</summary>
        public static bool Import(IEnumerable<Dictionary<string, object>> kinds)
        {
            lock (Lock)
            {
                var st = new Store();
                if (!st.Import(kinds)) return false;
                st.Write();
                return true;
            }
        }
    }
}
