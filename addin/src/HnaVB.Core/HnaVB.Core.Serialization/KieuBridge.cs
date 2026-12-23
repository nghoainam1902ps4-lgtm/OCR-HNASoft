using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using OcrTiengViet;

namespace HnaVB.Core.Serialization
{
	/// <summary>Nối cấu hình thể thức dùng chung (KieuStore: kieu_co_san.json + %APPDATA%\HnaVB\kieu_van_ban\kieu_tu_tao.json, cùng
	/// với app OCR Python và .NET) với RulePackConfig mà engine Word dùng. Thêm thông số vào kieu_co_san.json thì thêm một dòng vào
	/// Map và thuộc tính trong RulePackConfig; kiem_tra_dong_bo.py báo lỗi nếu quên.</summary>
	public static class KieuBridge
	{
		/// <summary>mã thông số -> thuộc tính của RulePackConfig.</summary>
		private static readonly Dictionary<string, string> Map = new Dictionary<string, string>
		{
			{ "ten", "Name" }, { "goc", "KindBase" }, { "nguon", "Description" },
			{ "quoc_hieu_chu", "RightHeaderTitle" }, { "quoc_hieu_co", "SizeQuocHieu" }, { "quoc_hieu_dam", "BoldQuocHieu" }, { "quoc_hieu_nghieng", "ItalicQuocHieu" },
			{ "co_tieu_ngu", "HasTieuNgu" }, { "tieu_ngu_chu", "TieuNguText" }, { "tieu_ngu_co", "SizeTieuNgu" }, { "tieu_ngu_dam", "BoldTieuNgu" }, { "tieu_ngu_nghieng", "ItalicTieuNgu" },
			{ "ke_quoc_hieu", "RightHeaderLineStyle" },
			{ "co_quan_tren_chu", "ParentAgencyLines" }, { "co_quan_tren_co", "SizeCoQuanCapTren" }, { "co_quan_tren_dam", "BoldCoQuanCapTren" }, { "co_quan_tren_nghieng", "ItalicCoQuanCapTren" }, { "co_quan_tren_hoa", "UppercaseCoQuanCapTren" },
			{ "co_quan_co", "SizeCoQuan" }, { "co_quan_dam", "BoldCoQuan" }, { "co_quan_nghieng", "ItalicCoQuan" }, { "co_quan_hoa", "UppercaseCoQuan" }, { "ngan_cach_co_quan", "AgencySeparatorStyle" },
			{ "so_co", "SizeSoKyHieu" }, { "so_dam", "BoldSoKyHieu" }, { "so_nghieng", "ItalicSoKyHieu" }, { "ngay_co", "SizeDiaDanh" }, { "ngay_dam", "BoldDiaDanh" }, { "ngay_nghieng", "ItalicDiaDanh" },
			{ "ten_loai_co", "SizeTenLoai" }, { "ten_loai_dam", "BoldTenLoai" }, { "ten_loai_nghieng", "ItalicTenLoai" },
			{ "trich_yeu_co", "SizeTrichYeu" }, { "trich_yeu_dam", "BoldTrichYeu" }, { "trich_yeu_nghieng", "ItalicTrichYeu" },
			{ "trich_yeu_cv_co", "SizeTrichYeuCongVan" }, { "trich_yeu_cv_dam", "BoldTrichYeuCongVan" }, { "trich_yeu_cv_nghieng", "ItalicTrichYeuCongVan" }, { "ngan_cach_trich_yeu", "SubjectSeparatorStyle" },
			{ "noi_nhan_tieu_de_chu", "RecipientHeaderText" }, { "noi_nhan_tieu_de_co", "SizeTieuDeNoiNhan" }, { "noi_nhan_tieu_de_dam", "BoldTieuDeNoiNhan" },
			{ "noi_nhan_tieu_de_nghieng", "ItalicTieuDeNoiNhan" }, { "noi_nhan_tieu_de_gach_chan", "UnderlineTieuDeNoiNhan" },
			{ "noi_nhan_co", "SizeNoiNhan" }, { "noi_nhan_dam", "BoldNoiNhan" }, { "noi_nhan_nghieng", "ItalicNoiNhan" }, { "noi_nhan_dau_dong", "RecipientBulletChar" }, { "noi_nhan_ket_thuc", "RecipientItemPunctuation" },
			{ "quyen_han_co", "SizeQuyenHanKy" }, { "quyen_han_dam", "BoldQuyenHanKy" }, { "quyen_han_nghieng", "ItalicQuyenHanKy" }, { "chuc_vu_dam", "BoldChucVuKy" }, { "chuc_vu_nghieng", "ItalicChucVuKy" },
			{ "ky_co", "SizeChuKy" }, { "ky_dam", "BoldChuKy" }, { "ky_nghieng", "ItalicChuKy" }, { "dong_trong_chu_ky", "SignatureBlankLines" },
			{ "kho_giay", "PaperSize" }, { "huong_giay", "IsPortrait" }, { "le_tren", "MarginTopMm" }, { "le_duoi", "MarginBottomMm" }, { "le_trai", "MarginLeftMm" }, { "le_phai", "MarginRightMm" },
			{ "le_gay", "MarginGutterMm" }, { "in_doi_xung", "MirrorMargins" },
			{ "phong_chu", "FontName" }, { "co_chu", "FontSize" }, { "co_chu_thich", "SizeFootnote" }, { "gian_dong", "LineSpacing" }, { "thut_dau_dong_cm", "FirstLineIndentCm" },
			{ "cach_truoc", "SpacingBeforePt" }, { "cach_sau", "SpacingAfterPt" },
			{ "so_trang_vi_tri", "PageNumberPosition" }, { "so_trang_can", "PageNumberAlign" }, { "an_so_trang_dau", "HideFirstPageNumber" },
			{ "bang_giua", "TableCenter" }, { "bang_lap_tieu_de", "RepeatTableHeader" },
			{ "can_cu_nghieng", "ItalicCanCu" }, { "cot_noi_nhan", "RecipientColumnMm" }, { "nhan_biet", "DetectKeywords" },
		};

		/// <summary>Giá trị chữ của engine khác với giá trị trong cấu hình chung.</summary>
		private static readonly Dictionary<string, string[]> Words = new Dictionary<string, string[]>
		{
			{ "ke_quoc_hieu", new[] { "gach_dai", "FullWidth", "gach", "HalfWidth", "*", "Asterisk", "***", "ThreeAsterisks", "khong", "None" } },
			{ "ngan_cach_co_quan", new[] { "gach", "SolidLine", "gach_dai", "FullLine", "*", "Asterisk", "***", "ThreeAsterisks", "khong", "None" } },
			{ "ngan_cach_trich_yeu", new[] { "gach", "SolidLine", "-----", "FiveDashes", "*", "Asterisk", "***", "ThreeAsterisks", "khong", "None" } },
			{ "so_trang_vi_tri", new[] { "dau", "Header", "cuoi", "Footer", "khong", "None" } },
			{ "so_trang_can", new[] { "giua", "Center", "phai", "Right" } },
		};

		/// <summary>Mã quy chuẩn có sẵn -> mã và loại trong engine.</summary>
		private static readonly Dictionary<string, KeyValuePair<string, RulePackType>> Builtins = new Dictionary<string, KeyValuePair<string, RulePackType>>
		{
			{ "nd30", new KeyValuePair<string, RulePackType>("ND30_2020", RulePackType.ND30_2020) },
			{ "dang_hd05", new KeyValuePair<string, RulePackType>("HD05_VPTW", RulePackType.HD05_VPTW) },
			{ "cand_tt26", new KeyValuePair<string, RulePackType>("CAND_TT26_BCA", RulePackType.CAND_TT26_BCA) },
			{ "quan_doi_tt68", new KeyValuePair<string, RulePackType>("TT68_2023_BQP", RulePackType.TT68_2023_BQP) },
			{ "doan_hd29", new KeyValuePair<string, RulePackType>("HD29_TWDTN", RulePackType.HD29_TWDTN) },
			{ "cong_doan_qd933", new KeyValuePair<string, RulePackType>("CONGDOAN_QD933_TLD", RulePackType.CONGDOAN_QD933_TLD) },
			{ "agribank", new KeyValuePair<string, RulePackType>("AGRIBANK", RulePackType.ND30_2020) },        // sau nd30: loại ND30_2020 ứng với mã nd30
		};

		private static readonly Dictionary<string, PropertyInfo> Properties = Map.ToDictionary(kv => kv.Key, kv => typeof(RulePackConfig).GetProperty(kv.Value));

		// ---------------------------------------------------------------- đổi qua lại
		/// <summary>Mã trong cấu hình chung của một mã engine («ND30_2020» -> «nd30»; mã tự tạo: chữ thường, số, gạch dưới).</summary>
		public static string KindId(string configId)
		{
			string known = Builtins.Where(b => string.Equals(b.Value.Key, configId, StringComparison.OrdinalIgnoreCase)).Select(b => b.Key).FirstOrDefault();
			string id = known ?? Regex.Replace((configId ?? "").ToLowerInvariant(), "[^a-z0-9_]+", "_");
			return id.Length > 40 ? id.Substring(0, 40) : id;
		}

		public static string ConfigId(string kindId) { return kindId != null && Builtins.ContainsKey(kindId) ? Builtins[kindId].Key : kindId; }

		private static string GocOf(RulePackConfig c)
		{
			return c.KindBase != null && Builtins.TryGetValue(c.KindBase, out var b) && b.Value == c.BaseType ? c.KindBase : GocOf(c.BaseType);
		}

		private static string GocOf(RulePackType type) { return Builtins.Where(b => b.Value.Value == type).Select(b => b.Key).FirstOrDefault() ?? KieuStore.MacDinh; }

		private static string Translate(string key, string value, int from)
		{
			string[] pairs = Words[key];
			for (int i = 0; i < pairs.Length; i += 2)
				if (string.Equals(pairs[i + from], value, StringComparison.OrdinalIgnoreCase)) return pairs[i + 1 - from];
			return pairs[1 - from];
		}

		public static RulePackConfig ToConfig(Dictionary<string, object> kind)
		{
			var c = new RulePackConfig { Id = ConfigId(Json.Str(kind, "id")), IsBuiltIn = Builtins.ContainsKey(Json.Str(kind, "id")) };
			foreach (var p in Properties)
			{
				if (!kind.TryGetValue(p.Key, out object v)) continue;
				Type t = p.Value.PropertyType;
				if (p.Key == "goc") c.BaseType = Builtins.TryGetValue(v as string ?? "", out var b) ? b.Value : RulePackType.ND30_2020;
				else if (p.Key == "huong_giay") v = !"ngang".Equals(v);
				else if (p.Key == "nhan_biet") v = string.Join(", ", ((IEnumerable<object>)v).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)));
				else if (Words.ContainsKey(p.Key)) v = Translate(p.Key, v as string, 0);
				else if (t == typeof(float)) v = Convert.ToSingle(v, CultureInfo.InvariantCulture);
				else if (t == typeof(int)) v = Convert.ToInt32(v, CultureInfo.InvariantCulture);
				p.Value.SetValue(c, v);
			}
			return c;
		}

		public static Dictionary<string, object> ToKind(RulePackConfig c)
		{
			string id = KindId(c.Id);
			var k = new Dictionary<string, object> { { "id", id }, { "co_san", Builtins.ContainsKey(id) } };
			foreach (var p in Properties)
			{
				object v = p.Value.GetValue(c);
				if (p.Key == "goc") v = GocOf(c);
				else if (p.Key == "huong_giay") v = c.IsPortrait ? "doc" : "ngang";
				else if (p.Key == "nhan_biet") v = (c.DetectKeywords ?? "").Split(',').Select(KieuStore.Norm).Where(x => x.Length > 0).Cast<object>().ToList();
				else if (Words.ContainsKey(p.Key)) v = Translate(p.Key, v as string, 1);
				else if (v is float f) v = Math.Round((double)(decimal)f, 2);
				else if (v is int i) v = (double)i;
				k[p.Key] = v;
			}
			return k;
		}

		/// <summary>Cho kiem_tra_dong_bo.py: đổi từng quy chuẩn sang RulePackConfig rồi đổi lại; kèm định nghĩa nhúng trong DLL này.</summary>
		public static string SelfCheck(string kindsJson)
		{
			var back = ((List<object>)Json.Parse(kindsJson)).Cast<Dictionary<string, object>>().Select(k => (object)ToKind(ToConfig(k))).ToList();
			using (var r = new StreamReader(typeof(KieuBridge).Assembly.GetManifestResourceStream("kieu_co_san.json")))
			{
				return Json.Serialize(new Dictionary<string, object> { { "dinh_nghia", r.ReadToEnd() }, { "kieu", back } });
			}
		}

		// ---------------------------------------------------------------- đọc / ghi cấu hình chung
		private static readonly object Lock = new object();
		private static List<RulePackConfig> _cache;
		private static string _cacheStamp;

		private static string Stamp()
		{
			var f = new FileInfo(KieuStore.UserPath);
			return f.Exists ? f.LastWriteTimeUtc.Ticks + ":" + f.Length : "";
		}

		/// <summary>Các quy chuẩn hiện hành (có sẵn rồi tự tạo).</summary>
		public static List<RulePackConfig> Load()
		{
			lock (Lock)
			{
				string now = Stamp();
				if (_cache == null || now != _cacheStamp)
				{
					_cache = KieuStore.All().Select(k => ToConfig(k.Values)).ToList();
					_cacheStamp = now;
				}
				return _cache.Select(c => c.Clone()).ToList();
			}
		}

		public static RulePackConfig Standard(RulePackType type) { return ToConfig(KieuStore.Standard(GocOf(type)).Values); }

		/// <summary>Giá trị chuẩn của mọi quy chuẩn có sẵn, đúng thứ tự hiển thị (Agribank đầu tiên).</summary>
		public static List<RulePackConfig> StandardAll() { return ((IEnumerable<object>)KieuStore.Info()["goc"]).Select(k => ToConfig((Dictionary<string, object>)k)).ToList(); }

		/// <summary>Ngắt dòng tên cơ quan cấp trên theo quy chuẩn (KieuStore.BreakAgency). Trả về số dòng thuộc cơ quan cấp trên, 0 nếu
		/// văn bản không có tên đó.</summary>
		public static int BreakAgency(ref List<string> lines, RulePackConfig config)
		{
			if (lines == null || lines.Count == 0 || string.IsNullOrWhiteSpace(config?.ParentAgencyLines)) return 0;
			lines = KieuStore.BreakAgency(lines, config.ParentAgencyLines, out int upper);
			return upper;
		}

		private static string Fingerprint(RulePackConfig c) { return Json.Serialize(ToKind(c)); }

		/// <summary>Gắn các quy chuẩn chung vào cấu hình vừa đọc và nhớ trạng thái lúc đọc.</summary>
		public static void Attach(UserPersonalization p)
		{
			if (p == null) return;
			// Tệp cấu hình riêng của add-in vẫn chép kèm các quy chuẩn (thiếu thông số mới): chỉ chuyển một lần, không thì quy chuẩn đã
			// xoá hay đã khôi phục bên app OCR lại sống dậy mỗi lần mở Word.
			if (!p.KindsMigrated) ImportOnce(p.RulePackConfigs);
			p.KindsMigrated = true;
			p.RulePackConfigs = Load();
			Remember(p);
		}

		public static void Remember(UserPersonalization p) { p.RulePackBaseline = p.RulePackConfigs.ToDictionary(c => c.Id, Fingerprint); }

		/// <summary>Ghi những quy chuẩn đã đổi kể từ lúc đọc. Cấu hình không đọc qua Attach (mặc định, nhập từ tệp) thì không ghi.</summary>
		public static void SaveChanges(UserPersonalization p)
		{
			if (p?.RulePackBaseline == null || p.RulePackConfigs == null) return;
			var changed = p.RulePackConfigs.Where(c => c?.Id != null && (!p.RulePackBaseline.TryGetValue(c.Id, out string old) || old != Fingerprint(c))).ToList();
			var gone = p.RulePackBaseline.Keys.Where(id => p.RulePackConfigs.All(c => c?.Id != id)).ToList();
			if (changed.Count == 0 && gone.Count == 0) return;
			Save(changed, gone);
			Remember(p);
		}

		/// <summary>Quy chuẩn trong bản sao lưu của bản add-in đầu tiên (chưa có phần «kieu»): bổ sung thông số mới rồi mới ghi, không
		/// thì từ khoá nhận biết của mọi quy chuẩn có sẵn bị xoá trắng.</summary>
		public static void SaveOld(IEnumerable<RulePackConfig> old) { Save(old.Where(c => c?.Id != null && !string.IsNullOrEmpty(c.RightHeaderTitle)).Select(WithNewFields).ToList()); }

		public static void Save(IEnumerable<RulePackConfig> changed, IEnumerable<string> gone = null)
		{
			var req = new Dictionary<string, object> { { "luu", changed.Select(c => (object)ToKind(c)).ToList() } };
			if (gone != null) req["xoa"] = gone.Select(id => (object)KindId(id)).ToList();
			KieuStore.Edit(req);
			OwnWrite = Stamp();
		}

		/// <summary>Dấu của lần ghi gần nhất do chính add-in thực hiện.</summary>
		public static string OwnWrite { get; private set; }

		/// <summary>Đúng một lần cho mỗi lần app OCR (hay bản khác) ghi cấu hình chung khi Word đang mở.</summary>
		public static bool ChangedOutside(ref string last)
		{
			string now = Stamp();
			if (last == null) { last = now; return false; }
			if (now == last) return false;
			last = now;
			return now != OwnWrite;
		}

		public static void NoteOwnWrite() { OwnWrite = Stamp(); }

		// ---------------------------------------------------------------- cấu hình của bản add-in đầu tiên (hnavb_presets.json)
		private static bool _imported;

		/// <summary>Quy chuẩn tự tạo và quy chuẩn có sẵn đã chỉnh trong cấu hình cũ của add-in: chuyển một lần sang cấu hình chung.</summary>
		private static void ImportOnce(List<RulePackConfig> old)
		{
			if (_imported) return;
			_imported = true;
			if (old == null || old.Count == 0) return;
			try
			{
				var first = UserPersonalization.FirstReleaseBuiltIns().ToDictionary(c => c.Id, c => c, StringComparer.OrdinalIgnoreCase);
				var current = new HashSet<string>(Load().Select(Fingerprint));
				var moved = old.Where(c => c?.Id != null && !string.IsNullOrEmpty(c.RightHeaderTitle)).Where(c => !current.Contains(Fingerprint(c)))
					.Where(c => !first.TryGetValue(c.Id, out var f) || Fingerprint(WithTextOf(c, f)) != Fingerprint(f))
					.Where(c => !Builtins.ContainsKey(KindId(c.Id)) || Fingerprint(WithTextOf(c, StandardOf(c))) != Fingerprint(StandardOf(c))).ToList();          // quy chuẩn có sẵn chưa sửa: không chép
				if (moved.Count > 0 && KieuStore.Import(moved.Select(WithNewFields).Select(ToKind))) NoteOwnWrite();
			}
			catch (Exception ex)
			{
				System.Diagnostics.Trace.WriteLine("KieuBridge.ImportOnce: " + ex.Message);
			}
		}

		private static RulePackConfig WithTextOf(RulePackConfig c, RulePackConfig text)
		{
			var o = c.Clone();
			o.Name = text.Name; o.Description = text.Description;
			return WithNewFields(o, text);
		}

		/// <summary>Cấu hình cũ chưa có các thông số thêm về sau: lấy của quy chuẩn chuẩn cùng mã (không thì theo loại gốc).</summary>
		private static RulePackConfig WithNewFields(RulePackConfig c)
		{
			var std = StandardOf(c);
			var o = c.Clone();
			if (o.RecipientColumnMm <= 0) { o.RecipientColumnMm = std.RecipientColumnMm; o.ItalicCanCu = std.ItalicCanCu; }
			if (string.IsNullOrWhiteSpace(o.ParentAgencyLines)) o.ParentAgencyLines = std.ParentAgencyLines;          // Agribank ngắt hai dòng
			if (Builtins.ContainsKey(KindId(o.Id)))
			{
				o.KindBase = std.KindBase;          // quy chuẩn có sẵn không đổi được gốc; cấu hình cũ đọc lên thành nd30 cho cả Agribank
				if (string.IsNullOrWhiteSpace(o.DetectKeywords)) o.DetectKeywords = std.DetectKeywords;
			}
			return o;
		}

		/// <summary>Giá trị chuẩn cùng mã (quy chuẩn có sẵn, kể cả Agribank), không thì theo loại gốc.</summary>
		private static RulePackConfig StandardOf(RulePackConfig c)
		{
			string id = KindId(c.Id);
			return Builtins.ContainsKey(id) ? ToConfig(KieuStore.Standard(id).Values) : Standard(c.BaseType);
		}

		private static RulePackConfig WithNewFields(RulePackConfig c, RulePackConfig from)
		{
			c.ParentAgencyLines = from.ParentAgencyLines; c.ItalicCanCu = from.ItalicCanCu; c.RecipientColumnMm = from.RecipientColumnMm;
			if (c.IsBuiltIn || Builtins.ContainsKey(KindId(c.Id))) { c.DetectKeywords = from.DetectKeywords; c.KindBase = from.KindBase; }
			return c;
		}
	}
}
