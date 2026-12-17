using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Thông số một kiểu văn bản (thể thức) cho bước xuất Word căn chỉnh – xem kieu_van_ban.py.</summary>
    public sealed class KieuVanBan
    {
        public readonly Dictionary<string, object> Values;
        public KieuVanBan(Dictionary<string, object> values) { Values = values; }

        public string Id { get { return S("id"); } }
        public string Ten { get { return S("ten"); } }
        public bool CoSan { get { return B("co_san"); } }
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

        public double TextW { get { return 210 - N("le_trai") - N("le_phai"); } }
    }

    /// <summary>Kiểu văn bản có sẵn (kieu_van_ban\kieu_co_san.json, theo VBTM) và kiểu người dùng tự tạo
    /// (kieu_van_ban\kieu_tu_tao.json). Cùng định dạng, cùng cách tự nhận biết với bản Python.</summary>
    public static class KieuStore
    {
        public const string TuDong = "tu_dong", MacDinh = "nd30";
        static readonly object Lock = new object();

        public static string Dir
        {
            get
            {
                string env = Environment.GetEnvironmentVariable("KIEU_VAN_BAN_DIR");
                return !string.IsNullOrEmpty(env) ? env : Path.Combine(TesseractEngine.BaseDir, "kieu_van_ban");
            }
        }

        public static string Norm(string text)
        {
            string t = Py.Nfd(text ?? "");
            t = new string(t.Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray());
            t = t.Replace("đ", "d").Replace("Đ", "D").ToUpperInvariant();
            return string.Join(" ", Py.Split(Regex.Replace(t, "[^A-Z0-9]+", " ")));
        }

        static Dictionary<string, object> Read(string name)
        {
            string p = Path.Combine(Dir, name);
            if (!File.Exists(p)) return new Dictionary<string, object>();
            return Json.Parse(File.ReadAllText(p, Encoding.UTF8)) as Dictionary<string, object> ?? new Dictionary<string, object>();
        }

        static List<Dictionary<string, object>> Dicts(Dictionary<string, object> d, string key)
        {
            object v;
            return d.TryGetValue(key, out v) && v is IEnumerable<object>
                ? ((IEnumerable<object>)v).OfType<Dictionary<string, object>>().ToList() : new List<Dictionary<string, object>>();
        }

        public static List<Dictionary<string, object>> Schema() { return Dicts(Read("kieu_co_san.json"), "truong"); }

        static List<Dictionary<string, object>> Builtin()
        {
            var list = Dicts(Read("kieu_co_san.json"), "kieu");
            foreach (var k in list) k["co_san"] = true;
            return list;
        }

        class UserData { public string DuPhong = MacDinh; public List<Dictionary<string, object>> Kieu = new List<Dictionary<string, object>>(); }

        static UserData User()
        {
            var d = Read("kieu_tu_tao.json");
            var u = new UserData { DuPhong = Json.Str(d, "du_phong", MacDinh) };
            if (u.DuPhong.Length == 0) u.DuPhong = MacDinh;
            u.Kieu = Dicts(d, "kieu").Where(k => Json.Str(k, "id").Length > 0).ToList();
            foreach (var k in u.Kieu) k["co_san"] = false;
            return u;
        }

        static object Get(Dictionary<string, object> d, string key) { object v; return d != null && d.TryGetValue(key, out v) ? v : null; }

        static double Num(object v, double def)
        {
            if (v == null || v is bool) return def;
            try { return Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return def; }
        }

        /// <summary>Giữ thông số đúng kiểu dữ liệu, trong khoảng cho phép; thiếu thì lấy theo Nghị định 30.</summary>
        static KieuVanBan Sanitize(Dictionary<string, object> kind, List<Dictionary<string, object>> schema, Dictionary<string, object> bas)
        {
            var o = new Dictionary<string, object>();
            o["id"] = Json.Str(kind, "id");
            o["co_san"] = Get(kind, "co_san") is bool && (bool)Get(kind, "co_san");
            foreach (var f in schema)
            {
                string key = Json.Str(f, "ma"), loai = Json.Str(f, "loai");
                object v = kind.ContainsKey(key) ? kind[key] : Get(bas, key);
                if (loai == "so")
                {
                    double x = Num(v, Num(Get(bas, key), Num(Get(f, "min"), 0)));
                    if (Get(f, "min") != null) x = Math.Max(x, Num(Get(f, "min"), x));
                    if (Get(f, "max") != null) x = Math.Min(x, Num(Get(f, "max"), x));
                    o[key] = Math.Round(x, 2);
                }
                else if (loai == "bat") o[key] = v is bool && (bool)v;
                else if (loai == "chon")
                {
                    var allowed = (Get(f, "chon") as IEnumerable<object> ?? new object[0]).OfType<IEnumerable<object>>()
                        .Select(c => Convert.ToString(c.First(), CultureInfo.InvariantCulture)).ToList();
                    string s = v as string;
                    o[key] = s != null && allowed.Contains(s) ? s : (Get(bas, key) as string ?? allowed.FirstOrDefault() ?? "");
                }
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
            if (Json.Str(o, "ten").Length == 0) o["ten"] = "Kiểu chưa đặt tên";
            if (Json.Str(o, "phong_chu").Length == 0) o["phong_chu"] = "Times New Roman";
            return new KieuVanBan(o);
        }

        static List<KieuVanBan> AllLocked(UserData user)
        {
            var schema = Schema();
            var builtin = Builtin();
            var bas = builtin.FirstOrDefault(k => Json.Str(k, "id") == MacDinh) ?? new Dictionary<string, object>();
            return builtin.Concat(user.Kieu).Select(k => Sanitize(k, schema, bas)).ToList();
        }

        /// <summary>Kiểu có sẵn rồi kiểu tự tạo (thứ tự hiển thị).</summary>
        public static List<KieuVanBan> All() { lock (Lock) return AllLocked(User()); }

        public static KieuVanBan Get(string id)
        {
            var all = All();
            return all.FirstOrDefault(k => k.Id == id) ?? all.FirstOrDefault(k => k.Id == MacDinh) ?? new KieuVanBan(new Dictionary<string, object>());
        }

        public static string FallbackId { get { lock (Lock) return User().DuPhong; } }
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

        public static Dictionary<string, object> Info()
        {
            lock (Lock)
            {
                var user = User();
                return new Dictionary<string, object>
                {
                    { "truong", Schema() }, { "kieu", AllLocked(user).Select(k => (object)k.Values).ToList() },
                    { "du_phong", user.DuPhong }, { "tu_dong", TuDong },
                };
            }
        }

        static void Write(UserData user)
        {
            Directory.CreateDirectory(Dir);
            var schema = Schema();
            var bas = Builtin().FirstOrDefault(k => Json.Str(k, "id") == MacDinh) ?? new Dictionary<string, object>();
            var data = new Dictionary<string, object>
            {
                { "ghi_chu", "Kiểu văn bản tự tạo (sửa trong ứng dụng OCR). du_phong: kiểu dùng khi tự nhận biết không ra." },
                { "du_phong", user.DuPhong },
                { "kieu", user.Kieu.Select(k => { var v = new Dictionary<string, object>(Sanitize(k, schema, bas).Values); v.Remove("co_san"); return (object)v; }).ToList() },
            };
            string p = Path.Combine(Dir, "kieu_tu_tao.json"), tmp = p + ".tmp";
            File.WriteAllText(tmp, Json.Serialize(data), new UTF8Encoding(false));
            if (File.Exists(p)) File.Replace(tmp, p, null); else File.Move(tmp, p);
        }

        /// <summary>{"luu": {...}} tạo/sửa kiểu tự tạo, {"xoa": id}, {"du_phong": id}. Trả lại Info() (thêm "id" của kiểu vừa lưu).</summary>
        public static Dictionary<string, object> Edit(Dictionary<string, object> req)
        {
            string saved = null;
            lock (Lock)
            {
                var user = User();
                var ids = new HashSet<string>(Builtin().Select(k => Json.Str(k, "id")));
                if (req.ContainsKey("luu"))
                {
                    var src = req["luu"] as Dictionary<string, object>;
                    if (src == null) throw new ArgumentException("«luu» phải là một kiểu văn bản (đối tượng JSON).");
                    var kind = new Dictionary<string, object>(src);
                    string kid = Json.Str(kind, "id");
                    if (kid.Length == 0 || ids.Contains(kid) || !Regex.IsMatch(kid, "^[a-z0-9_]{1,40}$"))
                        kid = "tu_tao_" + Guid.NewGuid().ToString("N").Substring(0, 8);
                    kind["id"] = kid; kind["co_san"] = false;
                    int at = user.Kieu.FindIndex(k => Json.Str(k, "id") == kid);
                    if (at >= 0) user.Kieu[at] = kind; else user.Kieu.Add(kind);
                    saved = kid;
                }
                if (req.ContainsKey("xoa"))
                {
                    string kid = Json.Str(req, "xoa");
                    user.Kieu.RemoveAll(k => Json.Str(k, "id") == kid);
                    if (user.DuPhong == kid) user.DuPhong = MacDinh;
                }
                if (req.ContainsKey("du_phong"))
                {
                    string kid = Json.Str(req, "du_phong");
                    if (ids.Contains(kid) || user.Kieu.Any(k => Json.Str(k, "id") == kid)) user.DuPhong = kid;
                }
                Write(user);
            }
            var info = Info();
            if (saved != null) info["id"] = saved;
            return info;
        }
    }
}
