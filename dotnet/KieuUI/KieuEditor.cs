using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Shapes;
using Kind = System.Collections.Generic.Dictionary<string, object>;

namespace OcrTiengViet.KieuUI
{
    /// <summary>Màn hình cấu hình quy chuẩn thể thức, biên dịch vào cả app OCR (.NET) và add-in Word. Mọi ô cài đặt dựng theo
    /// «truong» và «bo_cuc» trong kieu_van_ban\kieu_co_san.json: thêm thông số chỉ sửa tệp đó, cả ba bản có ô mới (web: static/kieu.js).
    /// Sửa trên bản sao trong bộ nhớ; bấm Lưu mới ghi, và chỉ ghi những quy chuẩn đã đổi.</summary>
    public sealed class KieuEditor : UserControl
    {
        public event Action<string> Status;
        public event Action SelectedChanged;

        readonly ListBox list = new ListBox { BorderThickness = new Thickness(0), Background = Brushes.Transparent };
        readonly StackPanel cards = new StackPanel();
        readonly ScrollViewer scroll = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Padding = new Thickness(0, 0, 6, 0), Focusable = false };
        readonly Button delete;
        readonly TextBlock complianceText = new TextBlock(), guideText = new TextBlock();

        Kind info, chuan;
        List<Kind> schema, layout, standards, kinds;
        readonly Dictionary<string, string> original = new Dictionary<string, string>();      // id -> nội dung lúc mở
        string fallback, fallbackAtOpen;
        Kind cur;
        bool loading;
        readonly Dictionary<string, Action> refresh = new Dictionary<string, Action>();       // ma -> vẽ lại ô theo cur
        readonly List<KeyValuePair<string, UIElement>> gated = new List<KeyValuePair<string, UIElement>>();

        public KieuEditor()
        {
            Resources.MergedDictionaries.Add(LoadStyles());
            FontFamily = new FontFamily("Segoe UI, Arial");
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            UseLayoutRounding = true;

            var root = new Grid();
            root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(232) });
            root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(14) });
            root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

            var left = new DockPanel();
            var buttons = new DockPanel { Margin = new Thickness(0, 0, 0, 10) };
            delete = MakeButton(null, "KSecondaryButton", DeleteCurrent, null);
            delete.Content = Icon("M3,4.5 H13 L12.2,15 H3.8 Z M6,0.8 H10 V1.8 H14 V3.4 H2 V1.8 H6 Z", "#EF4444", 13);
            delete.Width = 36; delete.Padding = new Thickness(0); delete.Margin = new Thickness(8, 0, 0, 0);
            ToolTipService.SetShowOnDisabled(delete, true);
            DockPanel.SetDock(delete, Dock.Right);
            buttons.Children.Add(delete);
            var add = MakeButton(null, "KPrimaryButton", AddNew, "Thêm quy chuẩn mới theo giá trị chuẩn của loại hình đang chọn");
            var addContent = new StackPanel { Orientation = Orientation.Horizontal };
            addContent.Children.Add(Icon("M5,0 H7 V5 H12 V7 H7 V12 H5 V7 H0 V5 H5 Z", "#FFFFFF", 11));
            addContent.Children.Add(new TextBlock { Text = "Thêm quy chuẩn", Margin = new Thickness(7, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center });
            add.Content = addContent;
            buttons.Children.Add(add);
            DockPanel.SetDock(buttons, Dock.Top);
            left.Children.Add(buttons);
            list.ItemContainerStyle = (Style)FindResource("KListItem");
            ScrollViewer.SetHorizontalScrollBarVisibility(list, ScrollBarVisibility.Disabled);
            list.SelectionChanged += (s, e) => { if (!loading && list.SelectedIndex >= 0) Show(kinds[list.SelectedIndex]); };
            left.Children.Add(new Border { Background = Brushes.White, BorderBrush = Res("KBorderLight"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(12), Padding = new Thickness(6), Child = list });
            root.Children.Add(left);

            scroll.Content = cards;
            Grid.SetColumn(scroll, 2);
            root.Children.Add(scroll);
            Content = root;
        }

        public static ResourceDictionary LoadStyles()
        {
            using (var s = typeof(KieuEditor).Assembly.GetManifestResourceStream("KieuStyles.xaml")) return (ResourceDictionary)XamlReader.Load(s);
        }

        // ------------------------------------------------------------------------------------------------ dữ liệu
        /// <summary>Nạp cấu hình (KieuStore.Info()), bỏ mọi sửa đổi chưa lưu.</summary>
        public void Load(Dictionary<string, object> data, string selectId)
        {
            info = data;
            chuan = (Kind)info["chuan"];
            schema = Dicts("truong"); layout = Dicts("bo_cuc"); standards = Dicts("goc");
            kinds = Dicts("kieu").Select(Copy).ToList();
            original.Clear();
            foreach (var k in kinds) original[Id(k)] = Fingerprint(k);
            fallback = fallbackAtOpen = Json.Str(info, "du_phong");
            if (cards.Children.Count == 0) BuildCards();
            FillList(selectId);
        }

        List<Kind> Dicts(string key) { return ((IEnumerable<object>)info[key]).Cast<Kind>().ToList(); }
        static Kind Copy(Kind k) { return new Kind(k); }
        static string Id(Kind k) { return Json.Str(k, "id"); }
        static string Fingerprint(Kind k) { return Json.Serialize(k.Where(kv => kv.Key != "da_sua").OrderBy(kv => kv.Key, StringComparer.Ordinal).ToDictionary(kv => kv.Key, kv => kv.Value)); }
        static bool IsBuiltin(Kind k) { object v; return k.TryGetValue("co_san", out v) && Equals(v, true); }
        Kind Standard(string goc) { return standards.FirstOrDefault(k => Id(k) == goc) ?? standards[0]; }

        /// <summary>Mã quy chuẩn đang chọn.</summary>
        public string SelectedId { get { return cur == null ? null : Id(cur); } }
        public int Count { get { return kinds == null ? 0 : kinds.Count; } }
        public string SelectedName { get { return Json.Str(cur, "ten"); } }

        /// <summary>Các sửa đổi chưa lưu, dạng yêu cầu của KieuStore.Edit(); null nếu không có gì đổi.</summary>
        public Dictionary<string, object> Changes()
        {
            Commit();
            var changed = kinds.Where(k => !original.ContainsKey(Id(k)) || original[Id(k)] != Fingerprint(k)).Cast<object>().ToList();
            var gone = original.Keys.Where(id => kinds.All(k => Id(k) != id)).Cast<object>().ToList();
            var req = new Dictionary<string, object>();
            if (changed.Count > 0) req["luu"] = changed;
            if (gone.Count > 0) req["xoa"] = gone;
            if (fallback != fallbackAtOpen) req["du_phong"] = fallback;
            return req.Count > 0 ? req : null;
        }

        /// <summary>Ghi các sửa đổi vào cấu hình chung rồi nạp lại. Trả về số quy chuẩn đã ghi / xoá.</summary>
        public int Save()
        {
            var req = Changes();
            if (req == null) return 0;
            int n = (req.ContainsKey("luu") ? ((List<object>)req["luu"]).Count : 0) + (req.ContainsKey("xoa") ? ((List<object>)req["xoa"]).Count : 0);
            string sel = SelectedId;
            Load(KieuStore.Edit(req), sel);
            return n;
        }

        /// <summary>Trả các quy chuẩn có sẵn về giá trị chuẩn (quy chuẩn tự tạo giữ nguyên). Chưa ghi cho tới khi lưu.</summary>
        public void RestoreBuiltins()
        {
            string sel = SelectedId;
            for (int i = 0; i < kinds.Count; i++) if (IsBuiltin(kinds[i])) kinds[i] = Copy(Standard(Id(kinds[i])));
            FillList(sel);
        }

        /// <summary>Nội dung để xuất ra tệp .json (cùng dạng với tệp cấu hình chung).</summary>
        public Dictionary<string, object> Export()
        {
            Commit();
            return new Dictionary<string, object> { { "ghi_chu", "Cấu hình thể thức HNA Soft (OCR tiếng Việt và add-in Word HNA Văn bản)" }, { "phien_ban", 3 }, { "du_phong", fallback }, { "kieu", kinds.Cast<object>().ToList() } };
        }

        /// <summary>Nhập tệp đã xuất: quy chuẩn trùng mã được thay, còn lại thêm vào. Chưa ghi cho tới khi lưu. Trả về số quy chuẩn.</summary>
        public int Import(string json)
        {
            var data = Json.Parse(json) as Kind;
            object v;
            var items = data != null && data.TryGetValue("kieu", out v) && v is IEnumerable<object> ? ((IEnumerable<object>)v).OfType<Kind>().ToList() : new List<Kind>();
            if (items.Count == 0) throw new FormatException("Tệp không có quy chuẩn thể thức nào.");
            string last = null;
            foreach (var item in items)
            {
                if (Id(item).Length == 0) item["id"] = KieuStore.NewId();
                var k = KieuStore.Clean(item).Values;
                int at = kinds.FindIndex(x => Id(x) == Id(k));
                if (at >= 0) kinds[at] = k; else kinds.Add(k);
                last = Id(k);
            }
            string fb = Json.Str(data, "du_phong");
            if (kinds.Any(k => Id(k) == fb)) fallback = fb;
            FillList(last);
            return items.Count;
        }

        /// <summary>Đưa giá trị ô đang gõ dở vào dữ liệu.</summary>
        public void Commit()
        {
            var box = Keyboard.FocusedElement as TextBox;
            if (box != null && IsAncestorOf(box)) box.RaiseEvent(new RoutedEventArgs(LostFocusEvent, box));
        }

        void Say(string text) { if (Status != null) Status(text); }

        // ------------------------------------------------------------------------------------------------ danh sách
        void FillList(string selectId)
        {
            loading = true;
            list.Items.Clear();
            foreach (var k in kinds) list.Items.Add(ListItem(k));
            loading = false;
            int at = Math.Max(0, kinds.FindIndex(k => Id(k) == selectId));
            list.SelectedIndex = at;
            Show(kinds[at]);
            if (refresh.ContainsKey("#du_phong")) refresh["#du_phong"]();
        }

        static object ListItem(Kind k)
        {
            var p = new StackPanel();
            p.Children.Add(new TextBlock { Text = Json.Str(k, "ten"), FontWeight = FontWeights.Bold, FontSize = 12.5, TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = Json.Str(k, "ten"), Foreground = Hex("#1E293B") });
            p.Children.Add(new TextBlock { Text = Json.Str(k, "nguon"), FontSize = 11, TextTrimming = TextTrimming.CharacterEllipsis, Margin = new Thickness(0, 2, 0, 0), Foreground = Hex("#64748B") });
            return p;
        }

        void UpdateListItem()
        {
            int i = kinds.IndexOf(cur);
            if (i < 0) return;
            var p = (StackPanel)list.Items[i];
            ((TextBlock)p.Children[0]).Text = Json.Str(cur, "ten");
            ((TextBlock)p.Children[1]).Text = Json.Str(cur, "nguon");
            if (refresh.ContainsKey("#du_phong")) refresh["#du_phong"]();
        }

        void AddNew()
        {
            var std = Standard(Json.Str(cur, "goc"));
            var k = Copy(std);
            k["ten"] = "Quy chuẩn mới " + (kinds.Count(x => !IsBuiltin(x)) + 1);
            k["nguon"] = "";
            k["nhan_biet"] = new List<object>();
            Append(k, "Đã thêm quy chuẩn mới – đặt tên, chỉnh thông số rồi bấm «Lưu cài đặt».");
        }

        void Duplicate()
        {
            var k = Copy(cur);
            k["ten"] = Json.Str(cur, "ten") + " (Tùy chỉnh)";
            k["nhan_biet"] = new List<object>();
            Append(k, "Đã tạo bản sao – chỉnh thông số rồi bấm «Lưu cài đặt».");
        }

        void Append(Kind k, string message)
        {
            k["id"] = KieuStore.NewId();
            k["co_san"] = false;
            kinds.Add(k);
            FillList(Id(k));
            list.ScrollIntoView(list.SelectedItem);
            scroll.ScrollToTop();
            Say(message);
        }

        void DeleteCurrent()
        {
            if (IsBuiltin(cur)) return;
            int i = kinds.IndexOf(cur);
            string name = Json.Str(cur, "ten");
            if (fallback == Id(cur)) fallback = KieuStore.DuPhongDau;
            kinds.RemoveAt(i);
            FillList(Id(kinds[Math.Max(0, i - 1)]));
            Say("Đã bỏ «" + name + "». Bấm «Lưu cài đặt» để xóa hẳn.");
        }

        /// <summary>Nạp giá trị chuẩn của loại hình goc vào quy chuẩn đang chọn; giữ tên, mô tả, từ khóa của quy chuẩn tự tạo.</summary>
        void ApplyStandard(string goc)
        {
            var std = Standard(goc);
            bool whole = IsBuiltin(cur) && Id(cur) == goc;
            foreach (var kv in std)
                if (kv.Key != "id" && kv.Key != "co_san" && (whole || kv.Key != "ten" && kv.Key != "nguon" && kv.Key != "nhan_biet")) cur[kv.Key] = kv.Value;
            RefreshAll();
            UpdateListItem();
        }

        void FixCompliance()
        {
            var fix = HopChuan.Check(chuan, schema, cur);
            foreach (var kv in fix) cur[kv.Key] = kv.Value;
            RefreshAll();
            Say(fix.Count == 0 ? "Quy chuẩn này đã hợp chuẩn." : "Đã đưa " + fix.Count + " thông số về đúng giới hạn quy định.");
        }

        // ------------------------------------------------------------------------------------------------ hiển thị quy chuẩn
        void Show(Kind k)
        {
            if (cur != null && cur != k) Commit();
            cur = k;
            delete.IsEnabled = !IsBuiltin(k);
            delete.ToolTip = IsBuiltin(k) ? "Quy chuẩn có sẵn không xóa được; bấm «Khôi phục thông số chuẩn» để bỏ chỉnh sửa" : "Xóa quy chuẩn đang chọn";
            RefreshAll();
            if (SelectedChanged != null) SelectedChanged();
        }

        void RefreshAll()
        {
            loading = true;
            foreach (var a in refresh.Values.ToList()) a();
            loading = false;
            AfterChange();
        }

        void AfterChange()
        {
            foreach (var g in gated) g.Value.IsEnabled = Equals(cur[g.Key], true);
            var messages = new List<string>();
            HopChuan.Check(chuan, schema, cur, messages);
            complianceText.Text = messages.Count == 0 ? "✓ Hợp chuẩn quy định thể thức hiện hành"
                : "⚠ " + messages.Count + " thông số ngoài quy định: " + string.Join("; ", messages.Take(6).ToArray()) + (messages.Count > 6 ? "; …" : "");
            complianceText.Foreground = Hex(messages.Count == 0 ? "#0369A1" : "#B45309");
            guideText.Text = HopChuan.Guide(chuan, Json.Str(cur, "goc"));
        }

        void Set(string key, object value)
        {
            if (loading || cur == null) return;
            cur[key] = value;
            AfterChange();
            if (key == "ten" || key == "nguon") UpdateListItem();
        }

        // ------------------------------------------------------------------------------------------------ dựng các thẻ theo bo_cuc
        void BuildCards()
        {
            Grid pair = null;
            foreach (var c in layout)
            {
                var card = Card(c);
                if (!c.ContainsKey("nua")) { cards.Children.Add(card); pair = null; continue; }
                if (pair != null) { Grid.SetColumn(card, 2); pair.Children.Add(card); pair = null; continue; }       // thẻ nửa bề ngang: hai thẻ một hàng
                pair = new Grid();
                foreach (double w in new[] { 1.0, 0, 1.0 }) pair.ColumnDefinitions.Add(new ColumnDefinition { Width = w > 0 ? new GridLength(w, GridUnitType.Star) : new GridLength(12) });
                pair.Children.Add(card);
                cards.Children.Add(pair);
            }
        }

        static List<object> Items(Kind d, string key) { object v; return d.TryGetValue(key, out v) ? v as List<object> ?? new List<object>() : new List<object>(); }
        static bool Has(Kind d, string key) { object v; return d.TryGetValue(key, out v) && Equals(v, true); }

        UIElement Card(Kind c)
        {
            var body = new StackPanel();
            var head = new DockPanel { Margin = new Thickness(0, 0, 0, 12), LastChildFill = true };
            if (Has(c, "khoi_phuc"))
            {
                var b = MakeButton("↺ Khôi phục thông số chuẩn", "KLinkButton", () => { ApplyStandard(Json.Str(cur, "goc")); Say("Đã nạp lại giá trị chuẩn cho «" + Json.Str(cur, "ten") + "»."); },
                    "Nạp bộ thông số chuẩn theo loại hình thể thức đang chọn");
                DockPanel.SetDock(b, Dock.Right);
                head.Children.Add(b);
            }
            head.Children.Add(new Border { Width = 3.5, Height = 14, CornerRadius = new CornerRadius(1.75), Background = Res("KPrimary"), Margin = new Thickness(0, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center });
            head.Children.Add(new TextBlock { Text = Json.Str(c, "tieu_de"), FontWeight = FontWeights.Bold, FontSize = 13, Foreground = Hex("#0F172A"), VerticalAlignment = VerticalAlignment.Center });
            body.Children.Add(head);
            AddRows(body, c, 0);
            return new Border
            {
                Background = Brushes.White, BorderBrush = Res("KBorderLight"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(12), Padding = new Thickness(16, 14, 16, 14),
                Margin = new Thickness(0, 0, 0, 12), Child = body, Effect = new DropShadowEffect { Color = Color.FromRgb(0x0F, 0x17, 0x2A), Opacity = 0.06, BlurRadius = 12, ShadowDepth = 2, Direction = 270 },
            };
        }

        void AddRows(StackPanel into, Kind holder, int depth)
        {
            var rows = Items(holder, "hang").Cast<Kind>().ToList();
            for (int i = 0; i < rows.Count; i++)
            {
                var e = rows[i].ContainsKey("hop_chuan") ? ComplianceBox() : rows[i].ContainsKey("du_phong") ? FallbackRow() : Row(rows[i], depth);
                e.Margin = new Thickness(0, 0, 0, i == rows.Count - 1 ? 0 : 10);
                into.Children.Add(e);
            }
        }

        FrameworkElement Row(Kind row, int depth)
        {
            var g = new Grid();
            var widths = Items(row, "cot");
            var items = Items(row, "o").Cast<Kind>().ToList();
            for (int i = 0; i < items.Count; i++)
            {
                if (i > 0) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(12) });
                object w = widths[i];
                g.ColumnDefinitions.Add(new ColumnDefinition { Width = w is double ? new GridLength((double)w) : "auto".Equals(w) ? GridLength.Auto : new GridLength(1, GridUnitType.Star) });
                var e = Cell(items[i], depth);
                Grid.SetColumn(e, i * 2);
                g.Children.Add(e);
            }
            string gate = Json.Str(row, "khi");
            if (gate.Length > 0) gated.Add(new KeyValuePair<string, UIElement>(gate, g));
            return g;
        }

        FrameworkElement Cell(Kind item, int depth)
        {
            if (item.ContainsKey("khung"))                                // ô con có khung xám
            {
                var inner = new StackPanel();
                inner.Children.Add(new TextBlock { Text = Json.Str(item, "khung"), FontSize = 11.5, FontWeight = FontWeights.Bold, Foreground = Has(item, "do") ? Res("KPrimary") : Res("KText"), Margin = new Thickness(0, 0, 0, 6), TextWrapping = TextWrapping.Wrap });
                AddRows(inner, item, depth + 1);
                return new Border { Background = Hex("#F8FAFC"), BorderBrush = Res("KBorderLight"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(11, 9, 11, 10), Child = inner };
            }
            var p = new StackPanel { VerticalAlignment = item.ContainsKey("bat") ? VerticalAlignment.Bottom : VerticalAlignment.Top };
            string label = Json.Str(item, "nhan");
            if (label.Length > 0)
                p.Children.Add(new TextBlock
                {
                    Text = label, FontSize = depth > 0 ? 10.5 : 11, FontWeight = depth > 0 ? FontWeights.Normal : FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap,
                    Foreground = Has(item, "do") ? Res("KPrimary") : Res("KText2"), Margin = new Thickness(0, 0, 0, depth > 0 ? 3 : 4),
                });
            if (!item.ContainsKey("bat")) { p.Children.Add(Field(item)); return p; }
            bool vertical = Has(item, "doc"), inline = !vertical && label.Length == 0;
            Panel checks = vertical ? (Panel)new StackPanel() : new WrapPanel { Margin = new Thickness(0, 0, 0, inline ? 5 : 0) };
            foreach (List<object> b in Items(item, "bat"))
            {
                var c = Check((string)b[0], (string)b[1]);
                if (vertical) c.Margin = new Thickness(0, 0, 0, 8);
                else c.Margin = new Thickness(0, 2, 12, 2);
                checks.Children.Add(c);
            }
            p.Children.Add(checks);
            return p;
        }

        CheckBox Check(string ma, string text)
        {
            var c = new CheckBox { Content = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap }, Style = (Style)FindResource("KCheckBox"), ToolTip = Name(ma) };
            refresh[ma] = () => c.IsChecked = Equals(cur[ma], true);
            c.Click += (s, e) => Set(ma, c.IsChecked == true);
            return c;
        }

        string Name(string ma) { return Json.Str(schema.First(x => Json.Str(x, "ma") == ma), "nhan"); }

        static string NumText(object v) { return Convert.ToDouble(v, CultureInfo.InvariantCulture).ToString("0.##", CultureInfo.InvariantCulture); }

        FrameworkElement Field(Kind item)
        {
            string ma = Json.Str(item, "ma");
            var f = schema.First(x => Json.Str(x, "ma") == ma);
            string loai = Json.Str(f, "loai");
            if (loai == "chon" && Has(item, "tron"))
            {
                var p = new WrapPanel();
                foreach (var o in KieuStore.Options(f))
                {
                    string value = o.Key;
                    var r = new RadioButton { Content = o.Value, Style = (Style)FindResource("KRadio"), GroupName = "kieu_" + ma + GetHashCode() };
                    refresh[ma + "#" + value] = () => r.IsChecked = value.Equals(cur[ma]);
                    r.Click += (s, e) => Set(ma, value);
                    p.Children.Add(r);
                }
                return p;
            }
            if (loai == "chon")
            {
                var cb = Combo(KieuStore.Options(f), () => cur[ma] as string, v =>
                {
                    if (ma != "goc") { Set(ma, v); return; }
                    cur[ma] = v;                                             // đổi loại hình gốc: nạp giá trị chuẩn của loại đó
                    ApplyStandard(v);
                    Say("Đã nạp giá trị chuẩn của «" + Json.Str(Standard(v), "ten") + "».");
                }, ma);
                if (ma == "goc") refresh["goc#khoa"] = () => { cb.IsEnabled = !IsBuiltin(cur); cb.ToolTip = IsBuiltin(cur) ? "Quy chuẩn có sẵn: bấm «Nhân bản» để làm quy chuẩn riêng" : null; };
                return cb;
            }
            var hints = Items(f, "goi_y").Cast<string>().ToList();
            if (hints.Count > 0)                                             // ô chọn gõ được: phông chữ, giãn dòng
            {
                var cb = new ComboBox { Style = (Style)FindResource("KComboBox"), IsEditable = true, IsTextSearchEnabled = false };
                foreach (string h in hints) cb.Items.Add(h);
                refresh[ma] = () => cb.Text = Json.Str(cur, ma);
                cb.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler((s, e) =>
                {
                    string t = cb.Text.Trim();
                    if (loai != "gian") { if (t.Length > 0) Set(ma, t); }
                    else if (KieuStore.LineSpacing(t) != null) Set(ma, KieuStore.LineSpacing(t));
                }));
                cb.LostKeyboardFocus += (s, e) => { if (!cb.IsKeyboardFocusWithin) { loading = true; refresh[ma](); loading = false; } };
                return cb;
            }
            var box = new TextBox { Style = (Style)FindResource("KTextBox"), MaxLength = loai == "ds" ? 1000 : 200 };
            if (item.ContainsKey("goi_y")) box.ToolTip = Json.Str(item, "goi_y");
            if (loai == "so")
            {
                double min = Convert.ToDouble(f["min"], CultureInfo.InvariantCulture), max = Convert.ToDouble(f["max"], CultureInfo.InvariantCulture), step = Convert.ToDouble(f["buoc"], CultureInfo.InvariantCulture);
                Func<double?> read = () => { double x; return double.TryParse(box.Text.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out x) && x >= min && x <= max ? Math.Round(x, 2) : (double?)null; };
                refresh[ma] = () => box.Text = NumText(cur[ma]);
                box.ToolTip = Name(ma) + ": từ " + NumText(min) + " đến " + NumText(max) + " (phím ↑ ↓ để tăng, giảm)";
                box.TextChanged += (s, e) => { var x = read(); box.BorderBrush = x == null && !loading ? Hex("#EF4444") : Res("KBorder"); if (x != null) Set(ma, x.Value); };
                box.LostFocus += (s, e) => { loading = true; refresh[ma](); loading = false; box.BorderBrush = Res("KBorder"); };
                box.PreviewKeyDown += (s, e) =>
                {
                    if (e.Key != Key.Up && e.Key != Key.Down) return;
                    double x = (read() ?? Convert.ToDouble(cur[ma], CultureInfo.InvariantCulture)) + (e.Key == Key.Up ? step : -step);
                    box.Text = NumText(Math.Min(Math.Max(x, min), max));
                    box.SelectAll();
                    e.Handled = true;
                };
            }
            else if (loai == "ds")
            {
                refresh[ma] = () => box.Text = string.Join(", ", ((IEnumerable<object>)cur[ma]).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToArray());
                box.TextChanged += (s, e) => Set(ma, box.Text.Split(',').Select(KieuStore.Norm).Where(x => x.Length > 0).Cast<object>().ToList());
                box.LostFocus += (s, e) => { loading = true; refresh[ma](); loading = false; };
            }
            else
            {
                refresh[ma] = () => box.Text = Json.Str(cur, ma);
                box.TextChanged += (s, e) => Set(ma, box.Text.Trim());
            }
            return box;
        }

        sealed class Choice
        {
            public readonly string Value;
            readonly string text;
            public Choice(string value, string shown) { Value = value; text = shown; }
            public override string ToString() { return text; }
        }

        ComboBox Combo(List<KeyValuePair<string, string>> options, Func<string> get, Action<string> set, string key)
        {
            var cb = new ComboBox { Style = (Style)FindResource("KComboBox") };
            foreach (var o in options) cb.Items.Add(new Choice(o.Key, o.Value));
            refresh[key] = () => cb.SelectedItem = cb.Items.Cast<Choice>().FirstOrDefault(x => x.Value == get());
            cb.SelectionChanged += (s, e) => { if (!loading && cb.SelectedItem != null) set(((Choice)cb.SelectedItem).Value); };
            return cb;
        }

        FrameworkElement FallbackRow()
        {
            var p = new StackPanel();
            p.Children.Add(new TextBlock { Text = "Không nhận biết được thì dùng:", FontSize = 11, FontWeight = FontWeights.SemiBold, Foreground = Res("KText2"), Margin = new Thickness(0, 0, 0, 4) });
            var cb = new ComboBox { Style = (Style)FindResource("KComboBox") };
            refresh["#du_phong"] = () =>
            {
                bool was = loading;
                loading = true;
                cb.Items.Clear();
                foreach (var k in kinds) cb.Items.Add(new Choice(Id(k), Json.Str(k, "ten")));
                cb.SelectedIndex = Math.Max(0, kinds.FindIndex(k => Id(k) == fallback));
                loading = was;
            };
            cb.SelectionChanged += (s, e) => { if (!loading && cb.SelectedItem != null) fallback = ((Choice)cb.SelectedItem).Value; };
            p.Children.Add(cb);
            return p;
        }

        FrameworkElement ComplianceBox()
        {
            complianceText.FontSize = 11; complianceText.FontWeight = FontWeights.Bold; complianceText.TextWrapping = TextWrapping.Wrap; complianceText.VerticalAlignment = VerticalAlignment.Center;
            guideText.FontSize = 10.5; guideText.Foreground = Hex("#334155"); guideText.TextWrapping = TextWrapping.Wrap;
            var top = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
            var links = new StackPanel { Orientation = Orientation.Horizontal };
            links.Children.Add(MakeButton("Nhân bản", "KLinkButton", Duplicate, "Tạo bản sao để tùy biến mà không làm mất mẫu chuẩn"));
            links.Children.Add(MakeButton("✓ Chuẩn hóa hợp chuẩn", "KLinkButton", FixCompliance, "Đưa mọi thông số vượt ngưỡng về đúng giới hạn quy định"));
            DockPanel.SetDock(links, Dock.Right);
            top.Children.Add(links);
            top.Children.Add(complianceText);
            var p = new StackPanel();
            p.Children.Add(top);
            p.Children.Add(guideText);
            return new Border { Background = Hex("#F0F9FF"), BorderBrush = Hex("#BAE6FD"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(10, 7, 8, 8), Child = p };
        }

        // ------------------------------------------------------------------------------------------------ tiện ích
        Button MakeButton(string text, string style, Action click, string tip)
        {
            var b = new Button { Content = text, Style = (Style)FindResource(style), ToolTip = tip };
            b.Click += (s, e) => click();
            return b;
        }

        Brush Res(string key) { return (Brush)FindResource(key); }
        static Brush Hex(string color) { var b = (Brush)new BrushConverter().ConvertFromString(color); b.Freeze(); return b; }
        internal static Path Icon(string data, string color, double size)
        {
            return new Path { Data = Geometry.Parse(data), Fill = Hex(color), Width = size, Height = size, Stretch = Stretch.Uniform, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        }
    }
}
