using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Shell;
using System.Windows.Threading;
using HnaVB.Core.Merge;
using OcrTiengViet;
using OcrTiengViet.KieuUI;

namespace HnaVB.UI.Merge
{
    /// <summary>Việc cửa sổ trộn nhờ Word làm (RibbonTron.cs). Hàm trả về chuỗi: lời nhắn cho người dùng, null = đã xong.</summary>
    public interface IWordTron
    {
        /// <summary>Lấy văn bản đang mở trước mặt làm mẫu; false nếu Word không mở văn bản nào.</summary>
        bool ChonDangMo();
        string Ten { get; }
        string ThuMuc { get; }
        /// <summary>Nội dung mẫu (Document.WordOpenXML); lỗi COM nếu văn bản đã đóng.</summary>
        string NoiDung();
        /// <summary>Cửa sổ Word đang hiện mẫu.</summary>
        IntPtr CuaSo { get; }
        void Mo(string tep);
        /// <summary>Chèn vào chỗ con trỏ của mẫu. tag: «truong|…» hay «lap|…».</summary>
        string Chen(string tag);
        /// <summary>Hỏi cột cho từng ô rồi thêm hàng mẫu vào bảng ở chỗ con trỏ; "" = người dùng thôi.</summary>
        string ThemHangMau();
        /// <summary>Như trên, cho bảng thứ bang trong Document.Tables; hộp chọn mở trên cửa sổ cuaSo.</summary>
        string ThemHangMau(int bang, IntPtr cuaSo);
    }

    /// <summary>Cửa sổ «Trộn văn bản» (mẫu Word + danh sách Excel), mở từ nhóm «Trộn Văn Bản» trên ribbon. Phần trộn: HnaVB.Core.Merge/TronVanBan.cs.
    /// Không khóa Word: vừa mở cửa sổ vừa sửa mẫu được; mẫu đổi thì đọc lại khi quay về cửa sổ. «Chèn trường vào mẫu» thu cửa sổ
    /// thành bảng tên cột đứng cạnh văn bản. Lựa chọn lần trước: %APPDATA%\HnaVB\tron.json (menu «Chèn trường» lấy tên cột ở đó).</summary>
    public sealed class TronWindow : Window
    {
        /// <summary>Một bộ hồ sơ trong danh sách.</summary>
        public sealed class BoHoSo : INotifyPropertyChanged
        {
            bool chon = true;
            public int Stt { get; set; }
            public string Trong { get; set; }              // các cột trống mà mẫu cần
            public string Khoa { get; set; }
            public string SoDong { get; set; }
            public string Ten { get; set; }
            public bool Chon { get { return chon; } set { chon = value; if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("Chon")); } }
            public event PropertyChangedEventHandler PropertyChanged;
        }

        // ---------------------------------------------------------------------------------------- lựa chọn lần trước
        static string TepNho { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB", "tron.json"); } }

        public static Dictionary<string, object> DocNho()
        {
            try { return Json.Parse(File.ReadAllText(TepNho, Encoding.UTF8)) as Dictionary<string, object> ?? new Dictionary<string, object>(); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is FormatException) { return new Dictionary<string, object>(); }
        }

        /// <summary>Tên cột của danh sách Excel chọn gần nhất.</summary>
        public static List<string> CotNho()
        {
            object v;
            return DocNho().TryGetValue("cot", out v) && v is List<object> ? ((List<object>)v).OfType<string>().ToList() : new List<string>();
        }

        void GhiNho()
        {
            nho["mau"] = mauTep ?? "";
            if (duLieuTep != null) nho["du_lieu"] = duLieuTep;
            nho["mot_tep"] = motTep.IsChecked == true;
            nho["thu_muc"] = thuMuc.Text;
            if (xem != null)          // chưa đọc được mẫu hay danh sách thì giữ lựa chọn đã nhớ, không ghi đè bằng ô trống
            {
                nho["trang"] = trang.SelectedItem as string ?? "";
                nho["gom_theo"] = GomTheo;
                nho["ten_tep"] = tenTep.Text;
                nho["cot"] = xem["cot"];
                nho["dong_tieu_de"] = xem["dong_tieu_de"];
            }
            var tat = GomMoiMau();
            foreach (string k in tat.Keys.Where(k => !(tat[k] is Dictionary<string, object>) || ((Dictionary<string, object>)tat[k]).Count == 0).ToList()) tat.Remove(k);
            if (tenMau != null && gomBang.Count > 0) tat[tenMau] = gomBang;
            try { Directory.CreateDirectory(Path.GetDirectoryName(TepNho)); File.WriteAllText(TepNho, Json.Serialize(nho), new UTF8Encoding(false)); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { Trace.WriteLine("tron.json: " + ex.Message); }
        }

        readonly Dictionary<string, object> nho = DocNho();

        /// <summary>Cột gom riêng của các bảng, nhớ cho từng mẫu: tên tệp mẫu -> {khoá bảng -> {gom, kieu}}.</summary>
        Dictionary<string, object> GomMoiMau()
        {
            object v;
            var tat = nho.TryGetValue("gom_bang_mau", out v) ? v as Dictionary<string, object> : null;
            if (tat == null) nho["gom_bang_mau"] = tat = new Dictionary<string, object>();
            string cu = Json.Str(nho, "gom_bang_cua");          // tron.json kiểu cũ chỉ nhớ được một mẫu
            if (!string.IsNullOrEmpty(cu) && !tat.ContainsKey(cu) && nho.TryGetValue("gom_bang", out v) && v is Dictionary<string, object>) tat[cu] = v;
            nho.Remove("gom_bang");
            nho.Remove("gom_bang_cua");
            return tat;
        }
        readonly IWordTron word;

        string tenMau;                                // cột gom của từng bảng nhớ theo tên mẫu
        string mauTep, duLieuTep;                     // mauTep null = văn bản đang mở
        string mauXml;                                // nội dung mẫu đang mở ở lần đọc trước, bỏ những chỗ Word tự đổi
        byte[] mau, duLieu;
        TronVanBan tron, danhSachDaDoc;
        List<string> cots = new List<string>();
        bool dangSuaMau;                              // hộp hàng mẫu đang mở: chưa đọc lại mẫu
        readonly Dictionary<string, object> tuChonLap = new Dictionary<string, object>();          // hàng người dùng tự đánh dấu, bỏ dấu «nhân lên»: «khoá bảng.số hàng» -> bật/tắt; mẫu được sửa thì vẫn giữ
        Dictionary<string, object> xem;
        bool dangNap, dangChay, dung;

        const string CaDs = "Không gom: cả danh sách vào một văn bản", MoiDong = "Không gom: mỗi dòng một văn bản";
        readonly TextBlock mauChu = Chu("", 12), duLieuChu = Chu("", 12), trangThai = Chu("", 12), demBo = Chu("", 11.5, "#64748B"), canhBao = Chu("", 12, "#92400E");
        readonly ComboBox trang = new ComboBox(), gom = new ComboBox();
        readonly TextBox tieuDe = new TextBox { Width = 56 }, tenTep = new TextBox(), thuMuc = new TextBox(), loc = new TextBox(), tuSo = new TextBox { Width = 52 }, denSo = new TextBox { Width = 52 };
        readonly StackPanel hangLap = new StackPanel();
        readonly RadioButton tungTep = new RadioButton { Content = "Mỗi bộ một tệp Word", IsChecked = true }, motTep = new RadioButton { Content = "Gộp tất cả vào một tệp (để in một lượt)" };
        readonly Border khungCanhBao = new Border { Background = Mau("#FFFBEB"), BorderBrush = Mau("#FCD34D"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(12, 8, 12, 8), Margin = new Thickness(0, 0, 0, 10) };
        readonly ListView danhSach = new ListView { BorderThickness = new Thickness(0), Foreground = Mau("#1E293B"), Background = Brushes.Transparent };
        readonly ProgressBar tienDo = new ProgressBar { Height = 4, BorderThickness = new Thickness(0), Foreground = Mau("#AE1C3F"), Background = Mau("#E2E8F0"), Visibility = Visibility.Collapsed };
        readonly Button nutTron, nutXem, nutDong, nutThuMuc;
        readonly FrameworkElement than;
        readonly DispatcherTimer cho = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(350) };
        List<BoHoSo> bos = new List<BoHoSo>();
        string ketQua;                                // thư mục hoặc tệp vừa tạo

        public TronWindow(IWordTron word)
        {
            this.word = word;
            Title = "Trộn văn bản";
            DonXemThu();
            WindowStyle = WindowStyle.None;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI, Arial");
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            UseLayoutRounding = true;
            WindowChrome.SetWindowChrome(this, new WindowChrome { CaptionHeight = 0, CornerRadius = new CornerRadius(0), GlassFrameThickness = new Thickness(1), ResizeBorderThickness = new Thickness(6), UseAeroCaptionButtons = false });
            Resources.MergedDictionaries.Add(KieuEditor.LoadStyles());
            var area = SystemParameters.WorkArea;
            MinWidth = Math.Min(860, area.Width); MinHeight = Math.Min(520, area.Height);
            Width = Math.Min(1080, Math.Max(MinWidth, area.Width * 0.92));
            Height = Math.Min(760, Math.Max(MinHeight, area.Height * 0.92));
            WindowStartupLocation = WindowStartupLocation.CenterOwner;

            nutTron = Nut("Trộn văn bản", "KPrimaryButton", () => { if (dangChay) dung = true; else Chay(); });
            nutXem = Nut("Xem thử bộ đầu", "KSecondaryButton", XemThu, "Trộn bộ đầu tiên đang được chọn rồi mở ra xem, chưa lưu vào thư mục kết quả");
            nutDong = Nut("Đóng", "KSecondaryButton", Close);
            nutThuMuc = Nut("Mở thư mục kết quả", "KLinkButton", () => { if (ketQua != null) MoThuMuc(ketQua); });
            nutThuMuc.Visibility = Visibility.Collapsed;

            var root = new DockPanel { Background = Mau("#F8FAFC") };
            foreach (var x in new[] { new KeyValuePair<UIElement, Dock>(DauCuaSo(), Dock.Top), new KeyValuePair<UIElement, Dock>(ChanCuaSo(), Dock.Bottom) }) { DockPanel.SetDock(x.Key, x.Value); root.Children.Add(x.Key); }
            root.Children.Add(than = Than());
            manHinhTron = root;
            bangChen = BangChen();
            bangChen.Visibility = Visibility.Collapsed;
            var hai = new Grid { Children = { root, bangChen } };
            var khung = new Border { BorderBrush = Mau("#CBD5E1"), BorderThickness = new Thickness(1), Child = hai };
            Content = khung;
            StateChanged += (s, e) => khung.Margin = new Thickness(WindowState == WindowState.Maximized ? 7 : 0);
            // KeyDown chứ không phải PreviewKeyDown: ô chọn đang xổ xuống nhận Esc trước để tự thu lại
            KeyDown += (s, e) => { if (e.Key == Key.Escape && !dangChay) { e.Handled = true; if (DangChen) VeManHinhTron(); else Close(); } };
            Activated += (s, e) => { if (!DangChen && !dangSuaMau) DocLaiMau(); };
            Closing += (s, e) => { if (dangChay) { e.Cancel = true; dung = true; } else GhiNho(); };
            AllowDrop = true;
            DragOver += (s, e) => { e.Effects = TepTha(e) != null ? DragDropEffects.Copy : DragDropEffects.None; e.Handled = true; };
            Drop += (s, e) => { foreach (string f in TepTha(e) ?? new string[0]) if (LaDuLieu(f)) ChonDuLieu(f); else ChonMau(f); };

            cho.Tick += (s, e) => { cho.Stop(); CapNhat(false); };
            trang.SelectionChanged += (s, e) => { if (!dangNap) { tieuDe.Text = ""; CapNhat(true); } };
            gom.SelectionChanged += (s, e) => { if (!dangNap) { dangNap = true; tenTep.Text = ""; dangNap = false; CapNhat(false); } };
            foreach (var t in new[] { tieuDe, tenTep }) t.TextChanged += (s, e) => { if (!dangNap) { cho.Stop(); cho.Start(); } };
            loc.TextChanged += (s, e) => Loc();
            foreach (var t in new[] { tuSo, denSo }) t.TextChanged += (s, e) => { if (!dangNap) ChonKhoang(); };
            foreach (var r in new[] { tungTep, motTep }) r.Checked += (s, e) => NhanNut();

            dangNap = true;
            motTep.IsChecked = nho.ContainsKey("mot_tep") && Equals(nho["mot_tep"], true);
            dangNap = false;
            string dl = Json.Str(nho, "du_lieu");
            Loaded += (s, e) =>
            {
                ChonMau(null);
                if (File.Exists(dl)) ChonDuLieu(dl, true);
                else CapNhat(true);
            };
        }

        // ---------------------------------------------------------------------------------------- dựng màn hình
        internal static Brush Mau(string hex) { return (Brush)new BrushConverter().ConvertFromString(hex); }
        internal static TextBlock Chu(string s, double co, string mau = "#1E293B", bool dam = false)
        {
            return new TextBlock { Text = s, FontSize = co, Foreground = Mau(mau), FontWeight = dam ? FontWeights.SemiBold : FontWeights.Normal, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        }
        Button Nut(string s, string style, Action click, string tip = null)
        {
            var b = new Button { Content = s, Style = (Style)FindResource(style), ToolTip = tip };
            b.Click += (o, e) => click();
            return b;
        }
        static T Cach<T>(T x, double trai = 0, double tren = 0, double phai = 0, double duoi = 0) where T : FrameworkElement { x.Margin = new Thickness(trai, tren, phai, duoi); return x; }
        static DockPanel Hang(FrameworkElement giua, params FrameworkElement[] phai)
        {
            var d = new DockPanel();
            foreach (var x in phai.Reverse()) { DockPanel.SetDock(x, Dock.Right); d.Children.Add(x); }
            d.Children.Add(giua);
            return d;
        }
        static Border The(string ten, params UIElement[] con)
        {
            var s = new StackPanel();
            s.Children.Add(Cach(Chu(ten, 12.5, "#881632", true), 0, 0, 0, 8));
            foreach (var c in con) s.Children.Add(c);
            return new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(10), Padding = new Thickness(14, 10, 14, 12), Margin = new Thickness(0, 0, 0, 10), Child = s };
        }

        UIElement DauCuaSo()
        {
            var o = new Border { Width = 34, Height = 34, CornerRadius = new CornerRadius(8), Background = Mau("#AE1C3F"), Margin = new Thickness(0, 0, 12, 0) };
            o.Child = new System.Windows.Shapes.Path { Data = Geometry.Parse("M1,1 H11 V4 H4 V12 H1 Z M6,6 H16 V16 H6 Z M8,8 V9.5 H14 V8 Z M8,11 V12.5 H14 V11 Z"), Fill = Brushes.White, Width = 17, Height = 17, Stretch = Stretch.Uniform };
            var ten = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            ten.Children.Add(new TextBlock { Text = "TRỘN VĂN BẢN", FontWeight = FontWeights.Bold, FontSize = 15, Foreground = Mau("#0F172A") });
            ten.Children.Add(Cach(Chu("Mẫu Word + danh sách Excel: các dòng cùng hợp đồng, cùng khách hàng vào chung một văn bản, mỗi dòng một hàng trong bảng", 11.5, "#64748B"), 0, 3));
            var trai = new DockPanel();
            trai.Children.Add(o);
            trai.Children.Add(ten);
            var to = Nut("□", "KSecondaryButton", () => WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized, "Phóng to / Thu gọn cửa sổ");
            var dong = Nut("✕", "KLinkButton", Close, "Đóng");
            foreach (var b in new[] { to, dong }) { b.Width = b.Height = 32; b.Padding = new Thickness(0); b.Margin = new Thickness(8, 0, 0, 0); }
            var bar = new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(0, 0, 0, 1), Padding = new Thickness(20, 12, 20, 12), Child = Hang(trai, to, dong) };
            bar.MouseLeftButtonDown += (s, e) =>
            {
                if (e.ClickCount == 2) WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
                else if (e.ButtonState == MouseButtonState.Pressed) DragMove();
            };
            return bar;
        }

        UIElement ChanCuaSo()
        {
            trangThai.Margin = new Thickness(0, 0, 8, 0);
            var trai = new DockPanel { LastChildFill = false };
            trai.Children.Add(trangThai);
            trai.Children.Add(nutThuMuc);
            var s = new StackPanel();
            s.Children.Add(tienDo);
            s.Children.Add(new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(20, 12, 20, 12), Child = Hang(trai, Cach(nutXem, 0, 0, 10), Cach(nutTron, 0, 0, 10), nutDong) });
            return s;
        }

        FrameworkElement Than()
        {
            foreach (var c in new[] { trang, gom }) { c.Style = (Style)FindResource("KComboBox"); c.ItemContainerStyle = (Style)FindResource("KComboItem"); }
            foreach (var t in new[] { tieuDe, tenTep, thuMuc, loc, tuSo, denSo }) t.Style = (Style)FindResource("KTextBox");
            foreach (var r in new[] { tungTep, motTep }) { r.Style = (Style)FindResource("KRadio"); r.GroupName = "xuat"; r.Margin = new Thickness(0, 0, 0, 6); }
            foreach (var t in new[] { mauChu, duLieuChu }) { t.TextWrapping = TextWrapping.NoWrap; t.TextTrimming = TextTrimming.CharacterEllipsis; }

            var chonMau = Nut("Chọn tệp…", "KSecondaryButton", () => { string f = Hoi("Mẫu Word (*.docx;*.dotx;*.docm)|*.docx;*.dotx;*.docm", mauTep); if (f != null) ChonMau(f); });
            var chonDl = Nut("Chọn tệp…", "KSecondaryButton", () => { string f = Hoi(LoaiDuLieu, duLieuTep); if (f != null) ChonDuLieu(f); });
            var the1 = new List<UIElement> { Hang(mauChu, Cach(chonMau, 8)) };
            var dungDangMo = Nut("Dùng văn bản đang mở", "KLinkButton", () => ChonMau(null), "Lấy văn bản đang ở trước mặt trong Word làm mẫu");
            dungDangMo.HorizontalAlignment = HorizontalAlignment.Left;
            dungDangMo.Padding = new Thickness(0);
            the1.Add(dungDangMo);
            the1.Add(Cach(Nut("Chèn trường vào mẫu…", "KSecondaryButton", MoBangChen, "Thu cửa sổ thành bảng tên cột đứng cạnh văn bản: đặt con trỏ trong Word rồi bấm tên cột"), 0, 8, 0, 2));
            the1.Add(Cach(Chu("Trong mẫu, gõ tên cột Excel trong ngoặc vuông: [TenKH]. Trong bảng chỉ cần một hàng mẫu có [STT] và các cột; hàng đó tự nhân lên theo số dòng dữ liệu.", 11.5, "#64748B"), 0, 6));
            tieuDe.ToolTip = "Số thứ tự của hàng chứa tên cột. Để trống: tự tìm.";
            var trai = new StackPanel();
            trai.Children.Add(The("1. Mẫu Word", the1.ToArray()));
            trai.Children.Add(The("2. Danh sách Excel", Hang(duLieuChu, Cach(chonDl, 8)), Cach(Hang(trang, Cach(Chu("Hàng tiêu đề", 12), 10, 0, 6), tieuDe), 0, 8)));
            trai.Children.Add(The("3. Gom dòng", Cach(Chu("Tách danh sách thành từng văn bản theo cột:", 12), 0, 0, 0, 5), gom, hangLap));
            var chonTm = Nut("…", "KSecondaryButton", () =>
            {
                using (var d = new System.Windows.Forms.FolderBrowserDialog { SelectedPath = thuMuc.Text, Description = "Thư mục lưu văn bản đã trộn" })
                    if (d.ShowDialog(new Chu32(new WindowInteropHelper(this).Handle)) == System.Windows.Forms.DialogResult.OK) thuMuc.Text = d.SelectedPath;
            }, "Chọn thư mục");
            tenTep.ToolTip = "Ghép chữ và tên cột, vd: Thong bao [SoHDTD] - [TenKH]";
            thuMuc.ToolTip = "Mỗi lần trộn tạo một thư mục con mới ở đây, không ghi đè kết quả cũ";
            trai.Children.Add(The("4. Kết quả", tungTep, motTep, Cach(Chu("Tên tệp", 12), 0, 4, 0, 3), tenTep, Cach(Chu("Lưu vào", 12), 0, 8, 0, 3), Hang(thuMuc, Cach(chonTm, 6))));

            khungCanhBao.Child = new ScrollViewer { Content = canhBao, MaxHeight = 130, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
            khungCanhBao.Visibility = Visibility.Collapsed;
            loc.Width = 190;
            loc.ToolTip = "Lọc theo khoá hoặc tên tệp";
            var het = Nut("Chọn hết", "KLinkButton", () => DatChon(true), "Chọn mọi bộ đang hiện trong danh sách");
            var bo = Nut("Bỏ chọn", "KLinkButton", () => DatChon(false), "Bỏ chọn mọi bộ đang hiện trong danh sách");
            danhSach.View = (ViewBase)XamlReader.Parse(@"<GridView xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'>
  <GridViewColumn Width='34'><GridViewColumn.CellTemplate><DataTemplate><CheckBox IsChecked='{Binding Chon, Mode=TwoWay}' Focusable='False'/></DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
  <GridViewColumn Header='Số' Width='44' DisplayMemberBinding='{Binding Stt}'/>
  <GridViewColumn Header='Bộ hồ sơ' Width='165' DisplayMemberBinding='{Binding Khoa}'/>
  <GridViewColumn Header='Số dòng' Width='60' DisplayMemberBinding='{Binding SoDong}'/>
  <GridViewColumn Header='Thiếu dữ liệu' Width='120'><GridViewColumn.CellTemplate><DataTemplate><TextBlock Text='{Binding Trong}' ToolTip='{Binding Trong}' Foreground='#B45309' TextTrimming='CharacterEllipsis'/></DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
  <GridViewColumn Header='Tên tệp' Width='170' DisplayMemberBinding='{Binding Ten}'/></GridView>");
            VirtualizingStackPanel.SetIsVirtualizing(danhSach, true);
            VirtualizingStackPanel.SetVirtualizationMode(danhSach, VirtualizationMode.Recycling);
            danhSach.KeyDown += (s, e) => { if (e.Key == Key.Space) { foreach (BoHoSo b in danhSach.SelectedItems) b.Chon = !b.Chon; e.Handled = true; } };
            var dauDs = Cach(Hang(demBo, Cach(Chu("Lọc", 12), 0, 0, 6), loc, het, bo), 0, 0, 0, 8);
            foreach (var t in new[] { tuSo, denSo }) t.ToolTip = "Số ở cột đầu của danh sách. Để trống ô nào thì lấy từ đầu, hoặc đến hết";
            System.Windows.Automation.AutomationProperties.SetName(tuSo, "Từ số");
            System.Windows.Automation.AutomationProperties.SetName(gom, "Tách văn bản theo");
            System.Windows.Automation.AutomationProperties.SetName(denSo, "Đến số");
            var khoang = Cach(new StackPanel { Orientation = Orientation.Horizontal }, 0, 0, 0, 8);
            foreach (var x in new FrameworkElement[] { Cach(Chu("Trộn từ số", 12), 0, 0, 6), tuSo, Cach(Chu("đến số", 12), 8, 0, 6), denSo, Cach(Chu("(để trống: tất cả)", 11.5, "#64748B"), 8) }) khoang.Children.Add(x);
            DockPanel.SetDock(dauDs, Dock.Top);
            DockPanel.SetDock(khoang, Dock.Top);
            var ds = new DockPanel();
            ds.Children.Add(dauDs);
            ds.Children.Add(khoang);
            ds.Children.Add(danhSach);
            var phai = new DockPanel();
            DockPanel.SetDock(khungCanhBao, Dock.Top);
            phai.Children.Add(khungCanhBao);
            phai.Children.Add(new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(10), Padding = new Thickness(12, 10, 12, 10), Child = ds });

            var g = new Grid { Margin = new Thickness(16, 14, 16, 12) };
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(400) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(12) });
            g.ColumnDefinitions.Add(new ColumnDefinition());
            g.Children.Add(new ScrollViewer { Content = trai, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false, Padding = new Thickness(0, 0, 4, 0) });
            Grid.SetColumn(phai, 2);
            g.Children.Add(phai);
            return g;
        }

        sealed class Chu32 : System.Windows.Forms.IWin32Window { readonly IntPtr h; public Chu32(IntPtr h) { this.h = h; } public IntPtr Handle { get { return h; } } }

        // ---------------------------------------------------------------------------------------- mẫu, dữ liệu
        const string LoaiDuLieu = "Danh sách (*.xlsx;*.xlsm;*.csv)|*.xlsx;*.xlsm;*.csv";

        string Hoi(string loai, string cu)
        {
            var d = new Microsoft.Win32.OpenFileDialog { Filter = loai + "|Tất cả|*.*" };
            string tm = string.IsNullOrEmpty(cu) ? null : Path.GetDirectoryName(cu);
            if (tm != null && Directory.Exists(tm)) d.InitialDirectory = tm;
            return d.ShowDialog(this) == true ? d.FileName : null;
        }

        static string[] TepTha(DragEventArgs e) { return e.Data.GetData(DataFormats.FileDrop) as string[]; }
        static bool LaDuLieu(string f) { return new[] { ".xlsx", ".xlsm", ".xls", ".csv", ".txt" }.Contains(Path.GetExtension(f).ToLowerInvariant()); }

        /// <summary>f null: văn bản đang mở trước mặt. giu: vẫn là mẫu đó, vừa mở ra trong Word, nên giữ các lựa chọn.</summary>
        void ChonMau(string f, bool giu = false)
        {
            if (dangChay) return;
            string tm;
            try
            {
                if (f == null)
                {
                    if (!word.ChonDangMo()) { BaoLoi("Word không mở văn bản nào. Hãy mở mẫu rồi bấm «Dùng văn bản đang mở»."); return; }
                    string xml = word.NoiDung();
                    mau = TronVanBan.TuFlatOpc(xml);
                    mauXml = Gon(xml);
                    mauChu.Text = "Đang mở: " + word.Ten;
                    tm = word.ThuMuc;
                }
                else
                {
                    mau = TronVanBan.DocTep(f);
                    mauChu.Text = Path.GetFileName(f);
                    tm = Path.GetDirectoryName(f);
                }
            }
            catch (Exception ex) { BaoLoi("Không đọc được mẫu: " + ex.Message); return; }
            mauTep = f;
            mauChu.ToolTip = f;
            string tenCu = tenMau;
            tenMau = f == null ? word.Ten : Path.GetFileName(f);
            if (tenMau != tenCu)
            {
                object gb;
                gomBang = GomMoiMau().TryGetValue(tenMau, out gb) && gb is Dictionary<string, object> ? (Dictionary<string, object>)gb : new Dictionary<string, object>();
            }
            if (giu) { tron = null; CapNhat(false); return; }
            if (string.IsNullOrEmpty(tm) || !Directory.Exists(tm)) tm = Json.Str(nho, "thu_muc");
            thuMuc.Text = Directory.Exists(tm) ? tm : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            tron = null;
            CapNhat(true);
        }

        void ChonDuLieu(string f, bool nhoCu = false)
        {
            if (dangChay) return;
            try { duLieu = TronVanBan.DocTep(f); }
            catch (Exception ex) { BaoLoi("Không đọc được danh sách: " + ex.Message); return; }
            duLieuTep = f;
            duLieuChu.Text = Path.GetFileName(f);
            duLieuChu.ToolTip = f;
            tron = danhSachDaDoc = null;
            dangNap = true;
            trang.ItemsSource = null;
            tieuDe.Text = tenTep.Text = "";
            dangNap = false;
            CapNhat(true, nhoCu);
        }

        /// <summary>Bỏ những chỗ Word tự đổi dù người dùng không sửa gì: thuộc tính tệp, thiết lập, dấu soát lỗi, mã lần sửa.</summary>
        static string Gon(string xml)
        {
            return Regex.Replace(xml, "<pkg:part pkg:name=\"/(?:docProps/|word/settings\\.xml).*?</pkg:part>|<w:proofErr[^>]*/>|<w:lastRenderedPageBreak/>| w(?:14)?:(?:rsid\\w*|paraId|textId)=\"[^\"]*\"", "", RegexOptions.Singleline);
        }

        /// <summary>Quay lại cửa sổ sau khi sửa mẫu trong Word: đọc lại, giữ các lựa chọn. Văn bản đã đóng hay Word đang bận: dùng bản đọc lần trước.</summary>
        void DocLaiMau(bool giuHet = false)
        {
            if (mauTep != null || mau == null || dangChay) return;
            try
            {
                string xml = word.NoiDung(), gon = Gon(xml);
                if (gon == mauXml) return;
                mau = TronVanBan.TuFlatOpc(xml);
                mauXml = gon;
                mauChu.Text = "Đang mở: " + word.Ten;
            }
            catch (Exception ex) { Trace.WriteLine("Doc lai mau: " + ex.Message); return; }
            tron = null;
            if (giuHet) CapNhat(false); else CapNhat(true, false, true);
        }

        // ---------------------------------------------------------------------------------------- bảng chèn trường
        static readonly string[][] CachChen =
        {
            new[] { "Như trong Excel", "", "" }, new[] { "Số có dấu chấm hàng nghìn", "", ":số" }, new[] { "Số tiền bằng chữ", "", ":chữ" }, new[] { "CHỮ IN HOA", "", ":hoa" },
            new[] { "Ngày (của ngày tháng năm)", "", ":ngày" }, new[] { "Tháng", "", ":tháng" }, new[] { "Năm", "", ":năm" },
            new[] { "Tổng của cột", "TỔNG: ", "" }, new[] { "Tổng của cột, bằng chữ", "TỔNG: ", ":chữ" }, new[] { "Lặp phần đang bôi đen theo cột", "LẶP: ", "" },
        };
        readonly FrameworkElement manHinhTron, bangChen;
        readonly StackPanel dsCot = new StackPanel();
        readonly ComboBox cachChen = new ComboBox();
        readonly TextBox locCot = new TextBox();
        readonly TextBlock baoChen = Chu("", 12);
        Rect khungCu;
        bool DangChen { get { return bangChen != null && bangChen.Visibility == Visibility.Visible; } }

        /// <summary>Tên cột có ngoặc vuông thì dùng «…».</summary>
        public static string Truong(string cot, string truoc = "", string sau = "")
        {
            return cot.IndexOfAny(new[] { '[', ']' }) >= 0 ? "«" + truoc + cot + sau + "»" : "[" + truoc + cot + sau + "]";
        }

        FrameworkElement BangChen()
        {
            cachChen.Style = (Style)FindResource("KComboBox"); cachChen.ItemContainerStyle = (Style)FindResource("KComboItem");
            cachChen.ItemsSource = CachChen.Select(c => c[0]).ToList();
            cachChen.SelectedIndex = 0;
            locCot.Style = (Style)FindResource("KTextBox");
            locCot.TextChanged += (s, e) => VeCot();
            var dau = new DockPanel();
            var dong = Nut("✕", "KLinkButton", Close, "Đóng");
            dong.Width = dong.Height = 28; dong.Padding = new Thickness(0);
            DockPanel.SetDock(dong, Dock.Right);
            dau.Children.Add(dong);
            dau.Children.Add(Chu("CHÈN TRƯỜNG VÀO MẪU", 13, "#0F172A", true));
            var thanh = new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(0, 0, 0, 1), Padding = new Thickness(12, 8, 8, 8), Child = dau };
            thanh.MouseLeftButtonDown += (s, e) => { if (e.ButtonState == MouseButtonState.Pressed) DragMove(); };

            var tren = new StackPanel { Margin = new Thickness(12, 10, 12, 6) };
            tren.Children.Add(Cach(Chu("Đặt con trỏ vào chỗ cần điền trong văn bản, rồi bấm tên cột:", 12, "#64748B"), 0, 0, 0, 8));
            tren.Children.Add(Cach(Hang(cachChen), 0, 0, 0, 6));
            cachChen.ToolTip = "Cách ghi giá trị của cột ra văn bản";
            var tim = new DockPanel();
            var nhanTim = Cach(Chu("Tìm cột", 12), 0, 0, 8, 0);
            nhanTim.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(nhanTim, Dock.Left);
            tim.Children.Add(nhanTim);
            tim.Children.Add(locCot);
            tren.Children.Add(tim);
            locCot.ToolTip = "Gõ để tìm cột";

            var khac = new WrapPanel { Margin = new Thickness(8, 6, 8, 4) };
            foreach (var x in new[] { new[] { "STT", "[STT]", "Số thứ tự của dòng trong bảng" }, new[] { "Số dòng", "[SỐ DÒNG]", "Số dòng của bộ hồ sơ" }, new[] { "Hôm nay", "[HÔM NAY]", "Ngày trộn, dạng 31/12/2026" },
                new[] { "Ngày … tháng … năm …", "ngày [HÔM NAY:ngày] tháng [HÔM NAY:tháng] năm [HÔM NAY:năm]", "Ngày trộn, viết đủ ngày tháng năm" } })
            {
                var b = Nut(x[0], "KSecondaryButton", () => Chen("truong|" + x[1]), x[2]);
                b.Padding = new Thickness(9, 4, 9, 4); b.Margin = new Thickness(4, 0, 0, 4); b.FontSize = 12;
                khac.Children.Add(b);
            }
            var duoi = new StackPanel { Margin = new Thickness(12, 2, 12, 12) };
            duoi.Children.Add(Nut("Thêm hàng mẫu vào bảng", "KSecondaryButton", () => LamTrongWord(word.ThemHangMau, "Đã ghi hàng mẫu."), "Đặt con trỏ ở hàng tiêu đề của bảng rồi chọn cột Excel cho từng ô; khi trộn, hàng mẫu nhân lên theo số dòng dữ liệu. Mẫu có nhiều bảng: làm lần lượt từng bảng"));
            duoi.Children.Add(Cach(baoChen, 0, 8, 0, 8));
            duoi.Children.Add(Nut("Xong, quay lại trộn", "KPrimaryButton", VeManHinhTron));

            var g = new DockPanel { Background = Mau("#F8FAFC") };
            foreach (var x in new[] { new KeyValuePair<UIElement, Dock>(thanh, Dock.Top), new KeyValuePair<UIElement, Dock>(tren, Dock.Top), new KeyValuePair<UIElement, Dock>(duoi, Dock.Bottom), new KeyValuePair<UIElement, Dock>(khac, Dock.Bottom) }) { DockPanel.SetDock(x.Key, x.Value); g.Children.Add(x.Key); }
            g.Children.Add(new Border { Background = Brushes.White, BorderBrush = Mau("#E2E8F0"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(4), Margin = new Thickness(12, 0, 12, 0), Child = new ScrollViewer { Content = dsCot, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false } });
            return g;
        }

        void VeCot()
        {
            string s = TronVanBan.Chuan(locCot.Text);
            dsCot.Children.Clear();
            foreach (string cot in cots.Where(c => TronVanBan.Chuan(c).Contains(s)))
            {
                var b = Nut(cot, "KLinkButton", () =>
                {
                    var c = CachChen[Math.Max(0, cachChen.SelectedIndex)];
                    Chen((c[1] == "LẶP: " ? "lap|" : "truong|") + Truong(cot, c[1], c[2]));
                });
                b.Content = new TextBlock { Text = cot, TextTrimming = TextTrimming.CharacterEllipsis, Width = 236, FontSize = 12.5, Foreground = Mau("#1E293B"), FontWeight = FontWeights.Normal };
                b.ToolTip = cot;
                System.Windows.Automation.AutomationProperties.SetName(b, cot);
                b.Height = 28; b.Padding = new Thickness(4, 0, 4, 0);
                dsCot.Children.Add(b);
            }
        }

        void Chen(string tag) { LamTrongWord(() => word.Chen(tag), "Đã chèn " + tag.Substring(tag.IndexOf('|') + 1)); }

        void LamTrongWord(Func<string> viec, string xong)
        {
            string loi;
            try { loi = viec(); }
            catch (Exception ex) { loi = "Không làm được: " + ex.Message; }
            baoChen.Text = loi ?? xong;                   // "": người dùng bấm Hủy
            baoChen.Foreground = Mau(loi == null ? "#15803D" : "#B45309");
        }

        /// <summary>Thu cửa sổ thành bảng tên cột ở mép phải để vừa thấy văn bản vừa chèn.</summary>
        void MoBangChen()
        {
            if (dangChay) return;
            if (duLieu == null)
            {
                string f = Hoi(LoaiDuLieu, null);
                if (f == null) return;
                ChonDuLieu(f);
            }
            if (cots.Count == 0) return;                  // trạng thái ở cuối cửa sổ đã nói vì sao chưa đọc được danh sách
            if (mauTep != null)
                try { word.Mo(mauTep); ChonMau(null, true); }          // vẫn là mẫu đó: giữ cột tách, tên tệp, thư mục lưu, các bộ đã chọn
                catch (Exception ex) { BaoLoi("Không mở được mẫu trong Word: " + ex.Message); return; }
            WindowState = WindowState.Normal;
            khungCu = new Rect(Left, Top, Width, Height);
            manHinhTron.Visibility = Visibility.Collapsed;
            bangChen.Visibility = Visibility.Visible;
            baoChen.Text = "";
            var m = System.Windows.Forms.Screen.FromHandle(new WindowInteropHelper(this).Handle).WorkingArea;
            var ve = PresentationSource.FromVisual(this).CompositionTarget.TransformFromDevice;
            Point a = ve.Transform(new Point(m.Left, m.Top)), z = ve.Transform(new Point(m.Right, m.Bottom));
            MinWidth = 250; MinHeight = 380;
            Width = 300; Height = Math.Min(660, z.Y - a.Y - 20);
            Left = z.X - Width - 24; Top = Math.Max(a.Y + 10, z.Y - Height - 40);
            try { GanVao(word.CuaSo); }
            catch (COMException ex) { Trace.WriteLine("Mau da dong: " + ex.Message); }          // bấm tên cột sẽ báo «Văn bản mẫu đã đóng»
            Activate();
        }

        void VeManHinhTron()
        {
            bangChen.Visibility = Visibility.Collapsed;
            manHinhTron.Visibility = Visibility.Visible;
            Left = khungCu.Left; Top = khungCu.Top; Width = khungCu.Width; Height = khungCu.Height;
            var area = SystemParameters.WorkArea;
            MinWidth = Math.Min(860, area.Width); MinHeight = Math.Min(520, area.Height);
            DocLaiMau();
        }

        string GomTheo { get { return gom.SelectedIndex == 0 ? TronVanBan.CaDanhSach : gom.SelectedIndex <= 1 ? "" : (string)gom.SelectedItem; } }

        /// <summary>mauDoi: mẫu vừa được sửa trong Word, chỉ giữ những gì người dùng đã tự chọn.</summary>
        Dictionary<string, object> TuyChon(bool moi, bool nhoCu, bool mauDoi = false)
        {
            var o = new Dictionary<string, object> { { "trang", trang.SelectedItem as string ?? (nhoCu ? Json.Str(nho, "trang") : "") }, { "dong_tieu_de", 0 } };
            int n;
            if (int.TryParse(tieuDe.Text.Trim(), out n) && n > 0) o["dong_tieu_de"] = n;
            // mẫu vừa sửa hay chỉ đổi một lựa chọn: giữ cột tách và tên tệp đang hiện (kể cả khi chúng được nạp từ lần trước); ô chọn chưa có gì thì để phần trộn đoán
            if (mauDoi || !moi) { if (gom.SelectedIndex >= 0) o["gom_theo"] = GomTheo; if (tenTep.Text.Trim() != "") o["ten_tep"] = tenTep.Text.Trim(); }
            else if (nhoCu && nho.ContainsKey("gom_theo")) { o["gom_theo"] = Json.Str(nho, "gom_theo"); o["ten_tep"] = Json.Str(nho, "ten_tep"); }
            if (moi && mauDoi) o["lap_khoa"] = new Dictionary<string, object>(tuChonLap);
            o["gom_bang"] = gomBang;
            o["lap"] = moi ? new Dictionary<string, object>() : hangLap.Children.OfType<CheckBox>().ToDictionary(c => (string)c.Tag, c => (object)(c.IsChecked == true));
            return o;
        }

        /// <summary>Phân tích lại rồi vẽ lại màn hình. moi: mẫu, tệp hay trang tính vừa đổi nên chọn lại cột gom, hàng lặp, tên tệp.</summary>
        void CapNhat(bool moi, bool nhoCu = false, bool mauDoi = false)
        {
            if (dangChay) return;
            xem = null;
            string loi = null;
            if (mau == null || duLieu == null) loi = mau == null ? "Hãy chọn mẫu Word." : "Hãy chọn danh sách Excel.";
            else
            {
                Cursor = Cursors.Wait;
                try
                {
                    tron = tron ?? (danhSachDaDoc != null ? new TronVanBan(mau, danhSachDaDoc) : new TronVanBan(mau, duLieu, duLieuTep));
                    danhSachDaDoc = tron;
                    var o = TuyChon(moi, nhoCu, mauDoi);
                    try { xem = tron.Xem(o); }
                    catch (LoiTron)
                    {
                        string g = Json.Str(o, "gom_theo");
                        if (nhoCu) xem = tron.Xem(new Dictionary<string, object>());      // tệp đã đổi so với lần trước
                        else if (!string.IsNullOrEmpty(g) && g != TronVanBan.CaDanhSach) { o.Remove("gom_theo"); o.Remove("ten_tep"); xem = tron.Xem(o); }      // cột tách không còn (vừa đổi hàng tiêu đề): đoán lại
                        else throw;
                    }
                }
                catch (LoiTron ex) { loi = ex.Message; }
                catch (Exception ex) { loi = "Không đọc được: " + ex.Message; }
                finally { Cursor = null; }
            }
            var boChon = new HashSet<string>(moi && !mauDoi ? new string[0] : bos.Where(b => !b.Chon).Select(b => b.Khoa));
            var khoaCu = bos.Select(b => b.Khoa).ToList();
            bos = new List<BoHoSo>();
            if (moi && !mauDoi) { XoaKhoang(); tuChonLap.Clear(); }
            if (xem != null)
            {
                dangNap = true;
                if (trang.ItemsSource == null) trang.ItemsSource = Chuoi("trang");
                trang.SelectedItem = xem["trang_chon"];
                if (!tieuDe.IsKeyboardFocused) tieuDe.Text = Convert.ToString(xem["dong_tieu_de"]);
                if (moi || !gom.Items.Cast<string>().Skip(2).SequenceEqual(Chuoi("cot"))) gom.ItemsSource = new[] { CaDs, MoiDong }.Concat(Chuoi("cot")).ToList();
                string g = (string)xem["gom_theo"];
                gom.SelectedIndex = g == TronVanBan.CaDanhSach ? 0 : g == "" ? 1 : Chuoi("cot").IndexOf(g) + 2;
                if (!tenTep.IsKeyboardFocused) tenTep.Text = (string)xem["ten_tep"];
                VeHangLap();
                dangNap = false;
                var trongCua = Muc("trong").SelectMany(t => ((List<object>)t["bo"]).Select(k => new { Khoa = (string)k, Cot = Json.Str(t, "cot") })).ToLookup(t => t.Khoa, t => t.Cot);
                bos = Muc("bo").Select((b, i) => new BoHoSo { Stt = i + 1, Trong = string.Join(", ", trongCua[Json.Str(b, "khoa")]), Khoa = Json.Str(b, "khoa"), SoDong = Convert.ToString(b["so_dong"]), Ten = Json.Str(b, "ten"), Chon = !boChon.Contains(Json.Str(b, "khoa")) }).ToList();
                foreach (var b in bos) b.PropertyChanged += (s, e) => { if (!dangNap) NhanNut(); };
                if (!cots.SequenceEqual(Chuoi("cot"))) { cots = Chuoi("cot"); VeCot(); GhiNho(); }      // menu «Chèn trường» trên ribbon có cột mới ngay
            }
            Loc();
            Bao(loi ?? "", loi != null && mau != null && duLieu != null);
            if ((tuSo.Text + denSo.Text).Trim() != "" && !khoaCu.SequenceEqual(bos.Select(b => b.Khoa))) ChonKhoang();          // đổi cột gom: số thứ tự chỉ bộ khác
        }

        List<string> Chuoi(string k) { return ((List<object>)xem[k]).Cast<string>().ToList(); }
        List<Dictionary<string, object>> Muc(string k) { return ((List<object>)xem[k]).Cast<Dictionary<string, object>>().ToList(); }

        static string MaBang(string maHang) { return maHang.Substring(0, maHang.LastIndexOf('.')); }

        /// <summary>Các bảng của mẫu: hàng nào nhân lên, gom theo cột nào; bảng kẻ chưa có hàng mẫu cũng kê ra để thêm. Khung tiêu đề, khối chữ ký thì không.</summary>
        void VeHangLap()
        {
            var dangHien = new HashSet<string>(hangLap.Children.OfType<CheckBox>().Select(c => (string)c.Tag));
            hangLap.Children.Clear();
            var hang = Muc("hang").Where(h => Equals(h["lap"], true) || Equals(h["mau"], true) || dangHien.Contains(Json.Str(h, "ma"))).ToList();
            var chua = Muc("bang_chua").Where(b => hang.All(h => MaBang(Json.Str(h, "ma")) != Json.Str(b, "ma"))).ToList();
            int so;
            Func<string, int> thuTu = ma => int.TryParse(ma, out so) ? so : int.MaxValue;                  // bảng ở đầu, chân trang xếp cuối
            var cacBang = hang.Select(h => MaBang(Json.Str(h, "ma"))).Distinct().Concat(chua.Select(b => Json.Str(b, "ma"))).OrderBy(thuTu).ToList();
            if (cacBang.Count == 0) return;
            hangLap.Children.Add(Cach(Chu("Các bảng trong mẫu (" + cacBang.Count + "), mỗi bảng ghi những dòng nào:", 12), 0, 12, 0, 2));
            for (int i = 0; i < cacBang.Count; i++)
            {
                string ten = "Bảng " + (i + 1) + (cacBang[i].Contains(":") ? " (đầu / chân trang)" : "");
                hangLap.Children.Add(new Border { Height = 1, Background = Mau("#E2E8F0"), Margin = new Thickness(0, 6, 0, 8) });
                var trongBang = hang.Where(h => MaBang(Json.Str(h, "ma")) == cacBang[i]).ToList();
                if (trongBang.Count == 0) VeBangChua(ten, chua.First(b => Json.Str(b, "ma") == cacBang[i])); else VeBang(ten, trongBang);
            }
        }

        void VeBangChua(string ten, Dictionary<string, object> b)
        {
            int viTri = Convert.ToInt32(b["bang"]);
            var them = Nut("Thêm hàng mẫu…", "KLinkButton", () => SuaHangMau(viTri), "Chọn cột Excel cho từng ô của bảng này");
            System.Windows.Automation.AutomationProperties.SetName(them, "Thêm hàng mẫu " + ten);
            hangLap.Children.Add(Hang(Chu(ten + ": chưa có hàng mẫu", 12, "#B45309"), them));
        }

        void VeBang(string ten, List<Dictionary<string, object>> hang)
        {
            foreach (var h in hang)
            {
                string ma = Json.Str(h, "ma"), cot = string.Join(", ", ((List<object>)h["truong"]).Cast<string>().Distinct());
                var c = new CheckBox
                {
                    Style = (Style)FindResource("KCheckBox"), Tag = ma, IsChecked = Equals(h["lap"], true), Margin = new Thickness(0, 0, 0, 4), ToolTip = "Hàng " + ma.Substring(ma.LastIndexOf('.') + 1) + " của bảng: " + cot + "\nBỏ dấu thì hàng này chỉ ghi một lần, không nhân lên",
                    Content = new TextBlock { Text = ten + (hang.Count > 1 ? ", hàng " + ma.Substring(ma.LastIndexOf('.') + 1) : "") + ": " + cot, FontSize = 12, TextTrimming = TextTrimming.CharacterEllipsis, MaxWidth = 312 },
                };
                string khoaHang = Json.Str(h, "khoa") + "." + ma.Substring(ma.LastIndexOf('.') + 1);
                c.Click += (s, e) => { tuChonLap[khoaHang] = c.IsChecked == true; CapNhat(false); };
                hangLap.Children.Add(c);
            }
            string khoa = Json.Str(hang[0], "khoa"), gomCua = Json.Str(hang[0], "gom"), loc = string.Join("; ", ((List<object>)hang[0]["loc"]).Cast<string>());
            bool gop = Json.Str(hang[0], "kieu") == "gop";
            var cotGom = HopChon("Cột gom " + ten, new[] { "Không gom: từng dòng của văn bản" }.Concat(Chuoi("cot")), gomCua == "" ? 0 : Chuoi("cot").IndexOf(gomCua) + 1);
            var kieu = HopChon("Cách ghi " + ten, new[] { "Liệt kê mọi dòng cùng " + gomCua, "Mỗi " + gomCua + " một hàng, cộng số tiền" }, gop ? 1 : 0);
            SelectionChangedEventHandler doi = (s, e) => DatGom(khoa, hang, cotGom.SelectedIndex <= 0 ? "" : (string)cotGom.SelectedItem, kieu.SelectedIndex == 1 || gomCua == "" && GomTheo == TronVanBan.CaDanhSach);        // cả danh sách một văn bản: liệt kê cùng giá trị thì vẫn là mọi dòng, nên gộp
            cotGom.SelectionChanged += doi;
            kieu.SelectionChanged += doi;
            hangLap.Children.Add(Cach(Hang2("Gom theo", cotGom), 26, 0, 0, 4));
            if (gomCua != "")
            {
                hangLap.Children.Add(Cach(Hang2("Cách ghi", kieu), 26, 0, 0, 4));
                var cong = hang.Where(h => Equals(h["lap"], true)).SelectMany(h => ((List<object>)h["cong"]).Cast<string>()).Distinct().ToList();
                hangLap.Children.Add(Cach(Chu(!gop ? "Lấy trong cả danh sách Excel, kể cả dòng của bộ hồ sơ khác." : (cong.Count == 0 ? "Hàng mẫu không có cột số tiền để cộng." : "Cộng: " + string.Join(", ", cong) + ".") + " Cột khác có nhiều giá trị thì ghi cách nhau bằng dấu ;", 11.5, "#64748B"), 26, 0, 0, 4));
            }
            int viTri = Convert.ToInt32(hang[0]["bang"]);
            if (loc == "" && viTri == 0) return;
            var chuLoc = Chu(loc == "" ? "" : "Chỉ dòng có " + loc, 12, "#B45309");
            chuLoc.TextWrapping = TextWrapping.NoWrap; chuLoc.TextTrimming = TextTrimming.CharacterEllipsis; chuLoc.ToolTip = loc == "" ? null : loc;
            var sua = Nut("Sửa hàng mẫu…", "KLinkButton", () => SuaHangMau(viTri), "Đổi cột Excel của từng ô trong hàng mẫu");
            System.Windows.Automation.AutomationProperties.SetName(sua, "Sửa hàng mẫu " + ten);
            if (viTri == 0) sua.Visibility = Visibility.Collapsed;          // bảng lồng, bảng ở đầu trang: sửa tay trong Word
            hangLap.Children.Add(Cach(Hang(chuLoc, sua), 26));
        }

        ComboBox HopChon(string ten, IEnumerable<string> muc, int chon)
        {
            var c = new ComboBox { Style = (Style)FindResource("KComboBox"), ItemContainerStyle = (Style)FindResource("KComboItem"), ItemsSource = muc.ToList(), SelectedIndex = chon, MaxDropDownHeight = 280 };
            System.Windows.Automation.AutomationProperties.SetName(c, ten);
            return c;
        }

        static DockPanel Hang2(string nhan, FrameworkElement x)
        {
            var d = new DockPanel();
            var n = Chu(nhan, 12, "#64748B");
            n.Width = 64;
            d.Children.Add(n); d.Children.Add(x);
            return d;
        }

        /// <summary>Cột gom riêng của các bảng: chữ hàng đầu và lần gặp của bảng -> {gom, kieu}.</summary>
        Dictionary<string, object> gomBang = new Dictionary<string, object>();

        void DatGom(string khoa, List<Dictionary<string, object>> hang, string cot, bool gop)
        {
            if (dangNap || dangChay) return;
            if (cot == "") gomBang.Remove(khoa); else gomBang[khoa] = new Dictionary<string, object> { { "gom", cot }, { "kieu", gop ? "gop" : "" } };
            var ma = new HashSet<string>(hang.Select(h => Json.Str(h, "ma")));
            foreach (string k in tuChonLap.Keys.Where(k => k.StartsWith(khoa + ".", StringComparison.Ordinal) && !Equals(tuChonLap[k], true)).ToList()) tuChonLap.Remove(k);
            // vẽ lại sau khi ô chọn đóng xong; hàng nào nhân lên thì tính lại cho bảng này
            Dispatcher.BeginInvoke(new Action(() => { foreach (var c in hangLap.Children.OfType<CheckBox>().Where(c => ma.Contains((string)c.Tag) && c.IsChecked != true).ToList()) c.Tag = "-" + c.Tag; CapNhat(false); GhiNho(); }));
        }

        /// <summary>Hỏi cột cho từng ô rồi ghi hàng mẫu vào bảng thứ bang của mẫu. Mẫu chọn từ tệp phải mở ra trong Word rồi mới ghi được.</summary>
        void SuaHangMau(int bang)
        {
            if (dangChay) return;
            dangSuaMau = true;
            GhiNho();                                     // hộp chọn đọc danh sách, trang tính ở tron.json
            string loi;
            try
            {
                if (mauTep != null) { word.Mo(mauTep); ChonMau(null, true); }
                loi = mauTep != null ? "Không mở được mẫu trong Word." : word.ThemHangMau(bang, new WindowInteropHelper(this).Handle);
            }
            catch (Exception ex) { loi = "Không ghi được hàng mẫu: " + ex.Message; }
            Activate();
            dangSuaMau = false;
            if (loi == "") return;
            DocLaiMau(true);
            if (loi != null) BaoLoi(loi);
            else if (xem != null) Bao("Đã ghi hàng mẫu vào mẫu đang mở trong Word. Lưu mẫu để lần sau dùng lại.");
        }

        void Loc()
        {
            string s = TronVanBan.Chuan(loc.Text);
            danhSach.ItemsSource = s == "" ? bos : bos.Where(b => TronVanBan.Chuan(b.Khoa + " " + b.Ten).Contains(s)).ToList();
            NhanNut();
        }

        void XoaKhoang() { bool cu = dangNap; dangNap = true; tuSo.Text = denSo.Text = ""; dangNap = cu; }

        /// <summary>Chọn đúng các bộ có số thứ tự trong khoảng người dùng nhập.</summary>
        void ChonKhoang()
        {
            int tu = 1, den = int.MaxValue;
            string a = tuSo.Text.Trim(), z = denSo.Text.Trim(), loi = null;
            if (a != "" && (!int.TryParse(a, out tu) || tu < 1) || z != "" && (!int.TryParse(z, out den) || den < 1)) loi = "Ô «từ số», «đến số» chỉ nhận số từ 1 trở lên.";
            else if (bos.Count > 0 && tu > bos.Count) loi = "Danh sách chỉ có " + bos.Count + " bộ.";
            else if (tu > den) loi = "«Từ số» đang lớn hơn «đến số».";
            dangNap = true;
            foreach (var b in bos) b.Chon = loi == null && b.Stt >= tu && b.Stt <= den;
            dangNap = false;
            NhanNut();
            Bao(loi ?? "", loi != null);
        }

        /// <summary>Trường không có dữ liệu ở các bộ đang được chọn, mỗi cột một câu.</summary>
        List<string> CauTrong()
        {
            var chon = bos.Where(b => b.Chon).ToList();
            var so = chon.ToDictionary(b => b.Khoa, b => b.Stt);
            return Muc("trong").Select(t => new { Cot = Json.Str(t, "cot"), Bo = ((List<object>)t["bo"]).Cast<string>().Where(so.ContainsKey).ToList() }).Where(t => t.Bo.Count > 0)
                .Select(t => "Trường " + Truong(t.Cot) + " không có dữ liệu ở " + (t.Bo.Count == chon.Count ? "tất cả các bộ được chọn" : t.Bo.Count + " bộ: " + string.Join(", ", t.Bo.Take(5).Select(k => "số " + so[k] + " (" + k + ")")) + (t.Bo.Count > 5 ? " …" : ""))).ToList();
        }

        void VeCanhBao()
        {
            var cb = xem == null ? new List<string>() : Chuoi("canh_bao").Concat(CauTrong()).ToList();
            canhBao.Text = string.Join("\n", cb.Select(c => "• " + c));
            khungCanhBao.Visibility = cb.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        void DatChon(bool v)
        {
            XoaKhoang();
            dangNap = true;
            foreach (BoHoSo b in danhSach.Items) b.Chon = v;
            dangNap = false;
            NhanNut();
        }

        void NhanNut()
        {
            if (nutTron == null || than == null) return;
            int n = bos.Count(b => b.Chon);
            VeCanhBao();
            demBo.Text = bos.Count == 0 ? "Danh sách bộ hồ sơ" : "Đã chọn " + n + " / " + bos.Count + " bộ";
            nutTron.IsEnabled = nutXem.IsEnabled = n > 0;
            nutTron.Content = n == 0 ? "Trộn văn bản" : motTep.IsChecked == true ? "Trộn " + n + " bộ vào một tệp" : "Trộn ra " + n + " tệp";
        }

        void Bao(string s, bool loi = false) { trangThai.Text = s; trangThai.Foreground = Mau(loi ? "#DC2626" : "#334155"); nutThuMuc.Visibility = Visibility.Collapsed; }
        void BaoLoi(string s) { Bao(s, true); }

        // ---------------------------------------------------------------------------------------- trộn
        static string TenGoc(string s) { return string.Concat(Path.GetFileNameWithoutExtension(s).Split(Path.GetInvalidFileNameChars())); }

        static string ThuMucXemThu { get { return Path.Combine(Path.GetTempPath(), "HnaVB_Tron"); } }

        /// <summary>Bản xem thử có dữ liệu khách hàng: xoá các bản của lần trước, bản còn mở trong Word thì để lần sau.</summary>
        static void DonXemThu()
        {
            if (!Directory.Exists(ThuMucXemThu)) return;
            foreach (string d in Directory.GetDirectories(ThuMucXemThu))
                try { Directory.Delete(d, true); }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { Trace.WriteLine("HnaVB_Tron: " + ex.Message); }
        }

        void XemThu()
        {
            if (dangChay) return;
            DocLaiMau();
            if (xem == null || !bos.Any(b => b.Chon)) return;
            var o = TuyChon(false, false);
            o["bo"] = bos.Where(b => b.Chon).Take(1).Select(b => (object)b.Khoa).ToList();
            try
            {
                var kv = tron.TungTep(o).First();
                string tm = Path.Combine(ThuMucXemThu, DateTime.Now.ToString("HHmmssfff")), f = Path.Combine(tm, "Xem thu " + kv.Key + ".docx");
                Directory.CreateDirectory(tm);
                File.WriteAllBytes(f, kv.Value);
                word.Mo(f);
                Bao("Đã mở bản xem thử của " + kv.Key + ".");
            }
            catch (Exception ex) { BaoLoi("Không xem thử được: " + ex.Message); }
        }

        void Chay()
        {
            if (xem == null) return;
            if (cho.IsEnabled) { cho.Stop(); CapNhat(false); }
            DocLaiMau();
            if (xem == null || !bos.Any(b => b.Chon)) return;
            var hut = Chuoi("thieu").Select(t => "Trường [" + t + "] không có cột nào trong Excel: văn bản còn nguyên chữ [" + t + "]").Concat(CauTrong()).ToList();
            if (hut.Count > 0 && !Common.ModernMessageDialog.ShowConfirm("Mẫu có trường không có dữ liệu:\n\n" + string.Join("\n", hut.Take(8).Select(c => "• " + c)) + (hut.Count > 8 ? "\n… và " + (hut.Count - 8) + " trường khác" : "")
                + "\n\nVẫn trộn thì những chỗ đó để trống hoặc giữ nguyên tên trường.", "Trường không có dữ liệu", "Vẫn trộn", "Xem lại", new WindowInteropHelper(this).Handle)) return;
            var o = TuyChon(false, false);
            var chon = bos.Where(b => b.Chon).Select(b => (object)b.Khoa).ToList();
            o["bo"] = chon;
            string dich = thuMuc.Text.Trim(), ten = TenGoc(mauTep ?? mauChu.Text.Substring("Đang mở: ".Length)), luc = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            bool gop = motTep.IsChecked == true;
            GhiNho();
            dangChay = true; dung = false;
            than.IsEnabled = nutXem.IsEnabled = nutDong.IsEnabled = false;
            nutTron.Content = "Dừng";
            tienDo.Maximum = chon.Count; tienDo.Value = 0; tienDo.Visibility = Visibility.Visible;
            Bao("Đang trộn…");
            var dem = Stopwatch.StartNew();
            Action<int> bao = n => Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => { if (dangChay) { tienDo.Value = n; trangThai.Text = "Đang trộn " + n + " / " + chon.Count + "…"; } }));
            Task.Run(() =>
            {
                if (dich == "") throw new LoiTron("Hãy chọn thư mục lưu kết quả.");
                Directory.CreateDirectory(dich);
                if (gop)
                {
                    var data = tron.MotTep(o, (n, tong) => { if (n % 10 == 0) bao(n); return !dung; });
                    if (data == null) return 0;
                    ketQua = Path.Combine(dich, ten + "_gop_" + luc + ".docx");
                    File.WriteAllBytes(ketQua, data);
                    return chon.Count;
                }
                ketQua = Path.Combine(dich, "Tron_" + luc);
                Directory.CreateDirectory(ketQua);
                int xong = 0;
                foreach (var kv in tron.TungTep(o))
                {
                    if (dung) break;
                    File.WriteAllBytes(Path.Combine(ketQua, kv.Key + ".docx"), kv.Value);
                    if (++xong % 10 == 0) bao(xong);
                }
                return xong;
            }).ContinueWith(t => Dispatcher.BeginInvoke(new Action(() =>
            {
                dangChay = false;
                than.IsEnabled = nutDong.IsEnabled = true;
                tienDo.Visibility = Visibility.Collapsed;
                NhanNut();
                if (t.IsFaulted) { BaoLoi("Không trộn được: " + t.Exception.GetBaseException().Message); return; }
                string s = t.Result == 0 ? "Đã dừng, chưa có tệp nào." : (gop ? "Đã gộp " + t.Result + " bộ vào " + Path.GetFileName(ketQua) : (dung ? "Đã dừng sau " : "Đã tạo ") + t.Result + " tệp") + " (" + (dem.ElapsedMilliseconds / 1000.0).ToString("0.0").Replace(".", ",") + " giây).";
                Bao(s);
                if (t.Result == 0) return;
                nutThuMuc.Visibility = Visibility.Visible;
                if (gop) try { word.Mo(ketQua); } catch (Exception ex) { BaoLoi(s + " Chưa mở được tệp: " + ex.Message); }
            })));
        }

        static void MoThuMuc(string p)
        {
            try { Process.Start("explorer.exe", File.Exists(p) ? "/select,\"" + p + "\"" : "\"" + p + "\""); }
            catch (Win32Exception ex) { Trace.WriteLine("explorer: " + ex.Message); }
        }

        // ---------------------------------------------------------------------------------------- mở, đóng
        static TronWindow dangCo;

        /// <summary>Mở cửa sổ đứng trên cửa sổ owner của Word mà không khóa Word; đang mở rồi thì đưa ra trước. Phải chạy trên luồng của Word: để ở
        /// luồng riêng thì hai luồng chung hàng đợi bàn phím (cửa sổ này thuộc cửa sổ Word), Word đổi cửa sổ là hai bên đợi nhau mãi.</summary>
        public static void Mo(IntPtr owner, IWordTron word)
        {
            var w = dangCo;
            if (w != null)
            {
                if (w.WindowState == WindowState.Minimized) w.WindowState = WindowState.Normal;
                if (w.DangChen) w.VeManHinhTron();
                w.GanVao(owner);
                w.Activate();
                return;
            }
            w = new TronWindow(word);
            w.chuWord = owner;
            if (owner != IntPtr.Zero) new WindowInteropHelper(w).Owner = owner;
            w.Closed += (s, e) => { dangCo = null; w.BoMoc(); };
            w.SourceInitialized += (s, e) => w.DatMoc();
            w.Show();
            dangCo = w;
            w.Activate();
        }

        /// <summary>Word đang thoát.</summary>
        public static void DongLai()
        {
            var w = dangCo;
            if (w == null) return;
            w.dung = true;
            w.dangChay = false;
            w.Close();
        }

        // Mỗi văn bản là một cửa sổ Word riêng, cửa sổ này chỉ đứng trên cửa sổ Word nó gắn vào: mở mẫu từ tệp hay chuyển sang văn bản khác mà không
        // gắn lại thì nó nằm khuất phía sau, và cửa sổ Word cũ đóng thì Windows xóa nó theo. Móc WH_CBT báo trước cả hai việc.
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr sau, int x, int y, int cx, int cy, uint co);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        IntPtr chuWord, mocCuaSo;
        Moc giuMocCuaSo;

        void GanVao(IntPtr cuaSoWord)
        {
            var h = new WindowInteropHelper(this);
            if (cuaSoWord == IntPtr.Zero || cuaSoWord == h.Handle || !IsWindow(cuaSoWord)) return;          // không gắn vào chính nó (hộp hàng mẫu mở từ cửa sổ này gọi lại)
            if (cuaSoWord != chuWord) h.Owner = chuWord = cuaSoWord;
            SetWindowPos(h.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x13);          // lên trên cùng, giữ chỗ, giữ cỡ, không giành bàn phím
        }

        IntPtr CuaSoDoi(int ma, IntPtr w, IntPtr l)
        {
            try
            {
                if (ma == 4 && w == chuWord) new WindowInteropHelper(this).Owner = chuWord = IntPtr.Zero;          // HCBT_DESTROYWND
                else if (ma == 5 && w != chuWord)          // HCBT_ACTIVATE
                {
                    var ten = new StringBuilder(32);
                    GetClassName(w, ten, 32);
                    if (ten.ToString() == "OpusApp") Dispatcher.BeginInvoke(new Action(() =>
                    {
                        // ở màn hình trộn thì để yên cho bản xem thử, kết quả hiện ra trước, trừ khi cửa sổ Word cũ đã đóng (Word 2010 chỉ ẩn đi)
                        if (dangCo == this && (DangChen || !IsWindowVisible(chuWord))) GanVao(w);
                    }));
                }
            }
            catch (Exception ex) { Trace.WriteLine("Gan cua so tron: " + ex.Message); }
            return CallNextHookEx(mocCuaSo, ma, w, l);
        }

        // Vòng lặp thông điệp là của Word, WPF không được đưa phím qua: Tab, mũi tên, Enter, Esc và phím tắt trong cửa sổ này sẽ mất, hoặc Word nhận
        // nhầm. Móc WH_GETMESSAGE của riêng luồng này đưa thông điệp phím của cửa sổ này cho WPF trước.
        delegate IntPtr Moc(int ma, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int loai, Moc moc, IntPtr dll, uint luong);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr moc);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr moc, int ma, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG m);
        [DllImport("user32.dll")] static extern IntPtr DispatchMessage(ref MSG m);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
        Moc giuMoc;                                   // giữ tham chiếu để bộ dọn rác không thu mất
        IntPtr moc;

        void DatMoc()
        {
            var nguon = (HwndSource)PresentationSource.FromVisual(this);
            giuMoc = (ma, w, l) =>
            {
                try
                {
                    if (ma == 0 && w == (IntPtr)1)               // HC_ACTION, PM_REMOVE
                    {
                        var m = (MSG)Marshal.PtrToStructure(l, typeof(MSG));
                        if (m.message >= 0x100 && m.message <= 0x109 && m.hwnd == nguon.Handle)
                        {
                            Marshal.WriteInt32(l, IntPtr.Size, 0);          // WM_NULL: Word không thấy phím này nữa
                            if (!ComponentDispatcher.RaiseThreadMessage(ref m)) { TranslateMessage(ref m); DispatchMessage(ref m); }
                        }
                    }
                }
                catch (Exception ex) { Trace.WriteLine("Phim trong cua so tron: " + ex.Message); }
                return CallNextHookEx(moc, ma, w, l);
            };
            moc = SetWindowsHookEx(3, giuMoc, IntPtr.Zero, GetCurrentThreadId());
            giuMocCuaSo = CuaSoDoi;
            mocCuaSo = SetWindowsHookEx(5, giuMocCuaSo, IntPtr.Zero, GetCurrentThreadId());
        }

        void BoMoc()
        {
            if (moc != IntPtr.Zero) UnhookWindowsHookEx(moc);
            if (mocCuaSo != IntPtr.Zero) UnhookWindowsHookEx(mocCuaSo);
            moc = mocCuaSo = IntPtr.Zero;
        }
    }
}
