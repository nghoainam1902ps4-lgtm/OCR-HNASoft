using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>So một quy chuẩn với giới hạn của văn bản quy định thể thức («chuan» trong kieu_co_san.json). Cùng luật với
    /// kiemChuan() trong static/kieu.js. Dùng cho màn hình cài đặt của app OCR và add-in Word.</summary>
    public static class HopChuan
    {
        static Dictionary<string, object> D(Dictionary<string, object> d, string key)
        {
            object v;
            return d != null && d.TryGetValue(key, out v) ? v as Dictionary<string, object> : null;
        }
        static List<object> L(object v) { return v as List<object> ?? new List<object>(); }
        static double N(object v) { try { return v == null ? double.NaN : Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return double.NaN; } }
        static string F(double n) { return n.ToString("0.##", CultureInfo.InvariantCulture); }
        static string Show(object v) { return v is bool ? ((bool)v ? "có" : "không") : v == null || v is string ? "«" + v + "»" : F(N(v)); }

        public static string Guide(Dictionary<string, object> chuan, string goc) { return Json.Str(D(D(chuan, "theo_goc"), goc), "huong_dan"); }

        /// <summary>Các thông số ngoài quy định: mã -> giá trị nên dùng. messages: mô tả từng chỗ.</summary>
        public static Dictionary<string, object> Check(Dictionary<string, object> chuan, IEnumerable<Dictionary<string, object>> schema,
                                                       Dictionary<string, object> kind, List<string> messages = null)
        {
            var fix = new Dictionary<string, object>();
            var std = D(D(chuan, "theo_goc"), Json.Str(kind, "goc"));
            if (std == null) return fix;
            var names = schema.ToDictionary(f => Json.Str(f, "ma"), f => Json.Str(f, "nhan"));
            Action<string> drop = key =>                   // mỗi thông số chỉ báo một lần
            {
                fix.Remove(key);
                if (messages != null) messages.RemoveAll(m => m.StartsWith((names.ContainsKey(key) ? names[key] : key) + ": ", StringComparison.Ordinal));
            };
            Action<string, object> bad = (key, want) =>
            {
                object cur;
                drop(key);
                fix[key] = want;
                kind.TryGetValue(key, out cur);
                if (messages != null) messages.Add((names.ContainsKey(key) ? names[key] : key) + ": " + Show(cur) + " → " + Show(want));
            };

            string paper = Json.Str(kind, "kho_giay");
            if (!L(std["kho_giay"]).Contains(paper) || paper == "A3" && Json.Str(kind, "huong_giay") != "ngang") { bad("kho_giay", "A4"); paper = "A4"; }
            var a5 = paper == "A5" ? D(std, "khoang_a5") : null;
            var equal = D(std, "bang") ?? new Dictionary<string, object>();
            object v;
            bool noMotto = equal.TryGetValue("co_tieu_ngu", out v) && Equals(v, false) && kind.TryGetValue("co_tieu_ngu", out v) && Equals(v, false);
            foreach (var kv in D(std, "khoang"))
            {
                if (kv.Key == "tieu_ngu_co" && noMotto) continue;
                object r;
                var range = L(a5 != null && a5.TryGetValue(kv.Key, out r) ? r : kv.Value);
                double lo = N(range[0]), hi = N(range[1]), x = kind.TryGetValue(kv.Key, out v) ? N(v) : double.NaN;
                if (double.IsNaN(x) || x < lo - 0.01 || x > hi + 0.01) bad(kv.Key, double.IsNaN(x) ? lo : Math.Min(Math.Max(x, lo), hi));
            }
            foreach (var rule in L(std.TryGetValue("di_cung", out v) ? v : null).Cast<List<object>>())      // vd Quốc hiệu 12 thì Tiêu ngữ 13, ngày tháng 13
            {
                string lead = (string)rule[0];
                object now = fix.ContainsKey(lead) ? fix[lead] : kind.TryGetValue(lead, out v) ? v : null;
                if (Math.Abs(N(now) - N(rule[1])) > 0.01) continue;
                foreach (var kv in (Dictionary<string, object>)rule[2])
                    if (!(Math.Abs(N(kind.TryGetValue(kv.Key, out v) ? v : null) - N(kv.Value)) <= 0.01)) bad(kv.Key, kv.Value);
                    else drop(kv.Key);
            }
            foreach (var kv in equal)
            {
                kind.TryGetValue(kv.Key, out v);
                bool same = !(kv.Value is string) ? Equals(v, kv.Value)
                    : string.Equals((v as string ?? "").Trim(), (string)kv.Value, kv.Key == "phong_chu" ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
                if (!same) bad(kv.Key, kv.Value);
            }
            foreach (var kv in D(std, "trong") ?? new Dictionary<string, object>())
                if (!L(kv.Value).Contains(Json.Str(kind, kv.Key))) bad(kv.Key, L(kv.Value)[0]);

            string ls = KieuStore.LineSpacing(Json.Str(kind, "gian_dong")), good = ls ?? "1.15 lines";
            if (ls != null && ls != "Single")
            {
                bool exact = ls.StartsWith("Exactly", StringComparison.Ordinal);
                double n = double.Parse(Regex.Match(ls, "[0-9.]+").Value, CultureInfo.InvariantCulture);
                var r = L(chuan[exact ? "gian_pt" : "gian_lan"]);
                double lo = N(r[0]), hi = N(r[1]);
                if (n < lo - 0.001 || n > hi + 0.001)
                    good = exact ? "Exactly " + F(Math.Min(Math.Max(n, lo), hi)) + "pt" : F(Math.Min(Math.Max(n, N(chuan["gian_lan_toi_thieu_khi_sua"])), hi)) + " lines";
            }
            if (good != ls) bad("gian_dong", good);
            return fix;
        }
    }
}
