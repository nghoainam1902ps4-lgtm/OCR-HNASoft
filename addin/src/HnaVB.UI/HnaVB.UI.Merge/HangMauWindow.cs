using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using HnaVB.Core.Merge;
using OcrTiengViet;
using OcrTiengViet.KieuUI;

namespace HnaVB.UI.Merge
{
    /// <summary>Chọn cột Excel cho từng ô của hàng mẫu và điều kiện lọc dòng của bảng (RibbonTron.AddRow). Chỉ hỏi, không đụng tới Word.</summary>
    public sealed class HangMauWindow : Window
    {
        sealed class Muc { public string Nhan, Chu; public override string ToString() { return Nhan; } }

        readonly List<ComboBox> chon = new List<ComboBox>();
        bool chonDanhSach;

        // điều kiện của bảng: [LỌC: cột phép giá trị]
        static readonly string[][] PhepLoc = { new[] { "bằng", "=" }, new[] { "khác", "<>" }, new[] { "chứa", "chứa" }, new[] { "lớn hơn", ">" }, new[] { "từ (≥)", ">=" }, new[] { "nhỏ hơn", "<" }, new[] { "đến (≤)", "<=" }, new[] { "để trống", "=" }, new[] { "có dữ liệu", "<>" } };
        const int PhepTrong = 7;                       // từ đây trở đi không cần giá trị
        readonly ComboBox cotLoc = new ComboBox(), phepLoc = new ComboBox(), giaTriLoc = new ComboBox { IsEditable = true, IsTextSearchEnabled = false };
        readonly TextBlock baoLoc = TronWindow.Chu("", 11.5, "#64748B");
        readonly Grid hangGiaTri = new Grid { Visibility = Visibility.Collapsed };
        readonly Dictionary<string, object> nho = TronWindow.DocNho();
        string giuLoc;                                 // điều kiện gõ tay không hiện được thành cột, phép, giá trị

        static DanhSach danhSach;                      // danh sách đọc lần gần nhất
        static string danhSachCua;

        static readonly HashSet<string> TenStt = new HashSet<string> { "stt", "tt", "sott", "sothutu" };

        /// <summary>Hỏi người dùng. Trả về chữ của từng ô (null = giữ nguyên ô đó), hoặc null khi bấm Hủy; danhSachKhac = muốn chọn danh sách Excel khác.</summary>
        /// <param name="tieuDe">Chữ hàng tiêu đề, theo ô; trống nếu bảng chưa có tiêu đề.</param>
        /// <param name="hienCo">Chữ đang có ở hàng mẫu, theo ô; null khi hàng mẫu sẽ được thêm mới.</param>
        /// <param name="loc">Điều kiện đang bao bảng, "" = chưa có, null = bảng ở chỗ không đặt được điều kiện (không hỏi). Trả về điều kiện mới, null = giữ nguyên.</param>
        /// <param name="soBang">Số bảng cùng nằm trong điều kiện đó.</param>
        public static List<string> Hoi(IntPtr owner, IList<string> tieuDe, IList<string> hienCo, ref string loc, int soBang, out bool danhSachKhac)
        {
            var w = new HangMauWindow(tieuDe, hienCo, loc, soBang);
            if (owner != IntPtr.Zero) new WindowInteropHelper(w).Owner = owner;
            bool dongY = w.ShowDialog() == true;
            danhSachKhac = w.chonDanhSach;
            string moi = dongY && loc != null ? w.DieuKien() : null;
            loc = moi == loc ? null : moi;
            return dongY ? w.chon.Select(c => ((Muc)c.SelectedItem).Chu).ToList() : null;
        }

        HangMauWindow(IList<string> tieuDe, IList<string> hienCo, string loc, int soBang)
        {
            var cots = TronWindow.CotNho();
            Title = "Hàng mẫu của bảng";
            FontFamily = new FontFamily("Segoe UI, Arial");
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            UseLayoutRounding = true;
            Background = TronWindow.Mau("#F8FAFC");
            Resources.MergedDictionaries.Add(KieuEditor.LoadStyles());
            ShowInTaskbar = false;
            ResizeMode = ResizeMode.NoResize;
            Width = 480;
            SizeToContent = SizeToContent.Height;
            MaxHeight = SystemParameters.WorkArea.Height * 0.9;
            WindowStartupLocation = WindowStartupLocation.CenterOwner;

            string tep = Path.GetFileName(Json.Str(nho, "du_lieu") ?? ""), trang = Json.Str(nho, "trang");
            var ds = TronWindow.Chu(cots.Count == 0 ? "Chưa chọn danh sách Excel nên chưa có tên cột." : "Danh sách: " + tep + (string.IsNullOrEmpty(trang) ? "" : ", trang «" + trang + "»"), 12, cots.Count == 0 ? "#92400E" : "#1E293B");
            var khac = Nut(cots.Count == 0 ? "Chọn danh sách Excel…" : "Chọn danh sách khác…", "KLinkButton", () => { chonDanhSach = true; DialogResult = false; });
            DockPanel.SetDock(khac, Dock.Right);
            var hangDs = new DockPanel { Margin = new Thickness(0, 0, 0, 10) };
            hangDs.Children.Add(khac);
            hangDs.Children.Add(ds);

            var dau = new StackPanel { Margin = new Thickness(16, 14, 16, 0) };
            var gioiThieu = TronWindow.Chu("Chọn cột Excel cho từng ô. Khi trộn, hàng này nhân lên: mỗi dòng dữ liệu thành một hàng.", 12, "#64748B");
            gioiThieu.Margin = new Thickness(0, 0, 0, 8);
            dau.Children.Add(gioiThieu);
            dau.Children.Add(hangDs);
            if (loc != null) dau.Children.Add(KhungLoc(cots, loc, soBang));

            var luoi = new Grid();
            luoi.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(170) });
            luoi.ColumnDefinitions.Add(new ColumnDefinition());
            int so = hienCo != null ? hienCo.Count : tieuDe.Count;
            for (int i = 0; i < so; i++)
            {
                string td = i < tieuDe.Count ? Regex.Replace(tieuDe[i], @"\s+", " ").Trim() : "";
                luoi.RowDefinitions.Add(new RowDefinition());
                var nhan = TronWindow.Chu("Ô " + (i + 1) + (td == "" ? "" : ": " + td), 12);
                nhan.Margin = new Thickness(0, 0, 10, 0);
                nhan.TextWrapping = TextWrapping.NoWrap;
                nhan.TextTrimming = TextTrimming.CharacterEllipsis;
                nhan.ToolTip = td == "" ? null : td;
                var o = new ComboBox { Style = (Style)FindResource("KComboBox"), ItemContainerStyle = (Style)FindResource("KComboItem"), Margin = new Thickness(0, 0, 0, 6) };
                AutomationProperties.SetName(o, nhan.Text);
                Muc san;
                o.ItemsSource = CacMuc(cots, td, hienCo != null ? hienCo[i].Trim() : null, out san);
                o.SelectedItem = san;
                Grid.SetRow(nhan, i); Grid.SetRow(o, i); Grid.SetColumn(o, 1);
                luoi.Children.Add(nhan); luoi.Children.Add(o);
                chon.Add(o);
            }

            var ok = Nut(hienCo != null && hienCo.Any(s => s.Trim() != "") ? "Cập nhật hàng mẫu" : "Thêm hàng mẫu", "KPrimaryButton", () => { if (LocDuoc()) DialogResult = true; });
            ok.IsDefault = true;
            var huy = Nut("Hủy", "KSecondaryButton", () => DialogResult = false);
            huy.IsCancel = true;
            huy.Margin = new Thickness(10, 0, 0, 0);
            var nut = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            nut.Children.Add(ok); nut.Children.Add(huy);
            var chan = new Border { Background = Brushes.White, BorderBrush = TronWindow.Mau("#E2E8F0"), BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(16, 10, 16, 10), Child = nut };

            var g = new DockPanel();
            DockPanel.SetDock(dau, Dock.Top); DockPanel.SetDock(chan, Dock.Bottom);
            g.Children.Add(dau); g.Children.Add(chan);
            g.Children.Add(new ScrollViewer { Content = luoi, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false, Padding = new Thickness(16, 0, 16, 8) });
            Content = g;
            Loaded += (s, e) => { Activate(); if (chon.Count > 0) chon[0].Focus(); };
        }

        // ---------------------------------------------------------------------------------------- điều kiện của bảng
        FrameworkElement KhungLoc(List<string> cots, string loc, int soBang)
        {
            foreach (var c in new[] { cotLoc, phepLoc, giaTriLoc }) { c.Style = (Style)FindResource("KComboBox"); c.ItemContainerStyle = (Style)FindResource("KComboItem"); }
            AutomationProperties.SetName(cotLoc, "Bảng này lấy");
            AutomationProperties.SetName(phepLoc, "Phép so");
            AutomationProperties.SetName(giaTriLoc, "Giá trị");
            var muc = new List<Muc> { new Muc { Nhan = "Mọi dòng của bộ hồ sơ", Chu = "" } };
            muc.AddRange(cots.Select(c => new Muc { Nhan = "Chỉ dòng có «" + c + "»…", Chu = c }));
            phepLoc.ItemsSource = PhepLoc.Select(p => p[0]).ToList();
            phepLoc.SelectedIndex = 0;
            string cot = null, phep, giaTri;
            if (loc != "" && !TronVanBan.TachDieuKien(loc, cots, out cot, out phep, out giaTri))
            {
                giuLoc = loc;
                muc.Insert(1, new Muc { Nhan = "(giữ nguyên) " + loc, Chu = null });
                cotLoc.ItemsSource = muc;
                cotLoc.SelectedIndex = 1;
            }
            else
            {
                cotLoc.ItemsSource = muc;
                cotLoc.SelectedItem = muc.First(m => m.Chu == (cot ?? ""));
                if (cot != null)
                {
                    TronVanBan.TachDieuKien(loc, cots, out cot, out phep, out giaTri);
                    phepLoc.SelectedIndex = Array.FindIndex(PhepLoc, giaTri == "" && (phep == "=" || phep == "<>") ? PhepTrong : 0, p => p[1] == phep);
                    NapGiaTri();
                    giaTriLoc.Text = giaTri;
                }
            }
            giaTriLoc.MaxDropDownHeight = 260;
            giaTriLoc.ToolTip = "Nhiều giá trị thì cách nhau bằng dấu chấm phẩy: Ngắn hạn; Trung hạn";
            hangGiaTri.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(110) });
            hangGiaTri.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(8) });
            hangGiaTri.ColumnDefinitions.Add(new ColumnDefinition());
            hangGiaTri.Margin = new Thickness(0, 6, 0, 0);
            Grid.SetColumn(giaTriLoc, 2);
            hangGiaTri.Children.Add(phepLoc); hangGiaTri.Children.Add(giaTriLoc);
            baoLoc.TextWrapping = TextWrapping.Wrap;
            baoLoc.Margin = new Thickness(0, 6, 0, 0);

            var phai = new StackPanel();
            phai.Children.Add(cotLoc); phai.Children.Add(hangGiaTri); phai.Children.Add(baoLoc);
            var nhan = TronWindow.Chu("Bảng này lấy", 12);
            nhan.VerticalAlignment = VerticalAlignment.Top;
            nhan.Margin = new Thickness(0, 8, 0, 0);
            var g = new Grid();
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(110) });
            g.ColumnDefinitions.Add(new ColumnDefinition());
            Grid.SetColumn(phai, 1);
            g.Children.Add(nhan); g.Children.Add(phai);
            Action ve = () =>
            {
                bool co = !string.IsNullOrEmpty(((Muc)cotLoc.SelectedItem).Chu);
                hangGiaTri.Visibility = co ? Visibility.Visible : Visibility.Collapsed;
                giaTriLoc.Visibility = phepLoc.SelectedIndex < PhepTrong ? Visibility.Visible : Visibility.Hidden;
                DemDong(soBang);
            };
            cotLoc.SelectionChanged += (s, e) => { NapGiaTri(); giaTriLoc.Text = ""; ve(); };
            phepLoc.SelectionChanged += (s, e) => ve();
            giaTriLoc.AddHandler(System.Windows.Controls.Primitives.TextBoxBase.TextChangedEvent, new TextChangedEventHandler((s, e) => ve()));
            ve();
            return new Border { Background = Brushes.White, BorderBrush = TronWindow.Mau("#E2E8F0"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(10, 8, 10, 8), Margin = new Thickness(0, 0, 0, 12), Child = g };
        }

        /// <summary>Điều kiện đang chọn; "" = mọi dòng.</summary>
        string DieuKien()
        {
            string cot = ((Muc)cotLoc.SelectedItem).Chu;
            if (string.IsNullOrEmpty(cot)) return cot ?? giuLoc;
            int p = phepLoc.SelectedIndex;
            return (cot + " " + PhepLoc[p][1] + " " + (p < PhepTrong ? Regex.Replace(giaTriLoc.Text, @"\s+", " ").Trim() : "")).Trim();
        }

        bool ThieuGiaTri { get { return !string.IsNullOrEmpty(((Muc)cotLoc.SelectedItem).Chu) && phepLoc.SelectedIndex < PhepTrong && giaTriLoc.Text.Trim(' ', ';', '\t') == ""; } }

        bool LocDuoc()
        {
            if (cotLoc.SelectedItem == null) return true;                 // không hỏi điều kiện
            string loi = ThieuGiaTri ? "Hãy chọn hoặc gõ giá trị của điều kiện." : giaTriLoc.Text.IndexOfAny("[]«»".ToCharArray()) >= 0 && hangGiaTri.IsVisible && giaTriLoc.IsVisible ? "Giá trị có dấu [ ] « » không dùng được: hãy chọn «chứa» rồi gõ phần chữ không có dấu đó." : null;
            if (loi == null) return true;
            BaoLoc(loi, "#B91C1C");
            giaTriLoc.Focus();
            return false;
        }

        void BaoLoc(string s, string mau)
        {
            baoLoc.Text = s;
            baoLoc.Foreground = TronWindow.Mau(mau);
            baoLoc.Visibility = s == "" ? Visibility.Collapsed : Visibility.Visible;
        }

        int HangTieuDe { get { object v; return nho.TryGetValue("dong_tieu_de", out v) ? Convert.ToInt32(v) : 0; } }

        /// <summary>Danh sách Excel dùng gần nhất, đọc khi cần tới giá trị; lỗi thì ném ra cho nơi gọi báo.</summary>
        DanhSach DocDanhSach()
        {
            string tep = Json.Str(nho, "du_lieu");
            string khoa = tep + "|" + File.GetLastWriteTimeUtc(tep).Ticks;
            if (danhSachCua != khoa)
            {
                Mouse.OverrideCursor = Cursors.Wait;
                try { danhSach = new DanhSach(TronVanBan.DocTep(tep), tep); danhSachCua = khoa; }
                finally { Mouse.OverrideCursor = null; }
            }
            return danhSach;
        }

        static bool LoiDoc(Exception ex) { return ex is LoiTron || ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException; }

        void NapGiaTri()
        {
            string cot = ((Muc)cotLoc.SelectedItem).Chu;
            try { giaTriLoc.ItemsSource = string.IsNullOrEmpty(cot) ? null : DocDanhSach().GiaTri(Json.Str(nho, "trang"), HangTieuDe, cot).Take(300).ToList(); }
            catch (Exception ex) when (LoiDoc(ex)) { giaTriLoc.ItemsSource = null; }                 // DemDong báo lỗi; giá trị vẫn gõ tay được
        }

        void DemDong(int soBang)
        {
            string dk = DieuKien();
            string chung = soBang > 1 ? " Điều kiện đang dùng chung cho " + soBang + " bảng, sửa ở đây là đổi cả." : "";
            if (dk == "" || ThieuGiaTri)
            {
                BaoLoc(dk == "" ? chung.Trim() : "Nhiều giá trị thì cách nhau bằng dấu ;" + chung, "#64748B");
                return;
            }
            try
            {
                int tong, khop = DocDanhSach().Dem(Json.Str(nho, "trang"), HangTieuDe, dk, out tong);
                BaoLoc("Khớp " + khop + " / " + tong + " dòng của danh sách." + (khop == 0 ? " Xem lại giá trị." : "") + chung, khop == 0 ? "#B45309" : "#64748B");
            }
            catch (Exception ex) when (LoiDoc(ex)) { BaoLoc("Chưa đếm được số dòng khớp: " + ex.Message + chung, "#B45309"); }
        }

        static List<Muc> CacMuc(List<string> cots, string tieuDe, string hienCo, out Muc san)
        {
            var trong = new Muc { Nhan = "(để trống)", Chu = "" };
            var stt = new Muc { Nhan = "STT (số thứ tự, tự đánh)", Chu = "[STT]" };
            var ds = new List<Muc> { trong, stt };
            ds.AddRange(cots.Where(c => TronVanBan.Chuan(c) != "stt").Select(c => new Muc { Nhan = c, Chu = TronWindow.Truong(c) }));
            Func<string, Muc> tim = ten =>
            {
                string k = TronVanBan.Chuan(ten);
                if (k == "") return null;
                if (TenStt.Contains(k)) return stt;
                return ds.Skip(2).FirstOrDefault(m => m.Nhan == ten) ?? ds.Skip(2).FirstOrDefault(m => TronVanBan.Chuan(m.Nhan) == k);
            };
            if (!string.IsNullOrEmpty(hienCo))
            {
                // ô chỉ có một trường thì hiện đúng cột của nó; ô ghi thêm chữ hay cách ghi («[Dư nợ:số] đồng») thì giữ nguyên, trừ khi chọn cột khác
                var m = Regex.Match(hienCo, @"^(?:\[([^\[\]«»]+)\]|«([^«»]+)»)$");
                san = m.Success ? tim((m.Groups[1].Success ? m.Groups[1] : m.Groups[2]).Value) : null;
                var giu = new Muc { Nhan = "(giữ nguyên) " + Regex.Replace(hienCo, @"\s+", " "), Chu = null };
                if (san == null) { ds.Insert(0, giu); san = giu; }
                else { ds[ds.IndexOf(san)] = san = new Muc { Nhan = san.Nhan, Chu = null }; }
                return ds;
            }
            san = tim(tieuDe) ?? tim(Regex.Replace(tieuDe, @"\([^)]*\)", "").Trim());        // «Số tiền (đồng)» -> «Số tiền»
            if (san == null && cots.Count == 0 && tieuDe != "")
            {
                san = new Muc { Nhan = tieuDe + " (theo chữ tiêu đề)", Chu = TronWindow.Truong(tieuDe.Replace(":", " ")) };
                ds.Add(san);
            }
            san = san ?? trong;
            return ds;
        }

        Button Nut(string s, string kieu, Action bam)
        {
            var b = new Button { Content = s, Style = (Style)FindResource(kieu) };
            b.Click += (o, e) => bam();
            return b;
        }
    }
}
