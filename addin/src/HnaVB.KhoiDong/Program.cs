using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using System.Windows.Threading;
using Path = System.IO.Path;

namespace HnaVB.KhoiDong
{
    /// <summary>HNA-VanBan.exe: xem trạng thái, bật, tắt add-in trong Word. Dòng lệnh /bat, /tat: làm ngay không hiện cửa sổ (mã thoát 0 xong, 1 lỗi).</summary>
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            bool Co(string a) { return args.Any(x => x.Equals(a, StringComparison.OrdinalIgnoreCase)); }
            if (Co("/bat") || Co("/tat"))
                try { if (Co("/bat")) DangKy.Bat(dir); else DangKy.Tat(); return 0; }
                catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
            if (args.Length == 3 && args[0] == "/don" && int.TryParse(args[1], out int pid)) { try { GoBo.Don(pid, args[2]); return 0; } catch (IOException) { return 1; } catch (UnauthorizedAccessException) { return 1; } }
            GoBo.XoaBanTam();
            new Application().Run(new CuaSo(dir).Cua);
            return 0;
        }
    }

    /// <summary>Một cửa sổ, ba trang: chính (trạng thái, Word, bật), xác nhận gỡ, đã gỡ.</summary>
    sealed class CuaSo
    {
        enum Trang { Chinh, Go, DaGo }

        public readonly Window Cua; readonly string dir; string loi; Trang trang; bool dangVe;
        List<BanWord> words = new List<BanWord>();

        T Tim<T>(string ten) where T : class { return (T)Cua.FindName(ten); }
        static Visibility Hien(bool b) { return b ? Visibility.Visible : Visibility.Collapsed; }
        static bool WordMo { get { int s = Process.GetCurrentProcess().SessionId; return Process.GetProcessesByName("WINWORD").Any(p => p.SessionId == s); } }
        bool Bat { get { return DangKy.Du(dir); } }
        /// <summary>Bật xong là mở Word và đóng cửa sổ này; Word đang mở sẵn thì phải đóng Word trước mới thấy thẻ.</summary>
        bool MoDuocWord { get { return !WordMo && Word != null && Word.DungDuoc; } }
        BanWord Word { get { return words.Count > 1 ? Tim<ComboBox>("NhieuWord").SelectedItem as BanWord : words.FirstOrDefault(); } }

        public CuaSo(string thuMuc)
        {
            dir = thuMuc;
            var a = Assembly.GetExecutingAssembly(); var v = a.GetName().Version;
            using (var s = a.GetManifestResourceStream("CuaSo.xaml")) Cua = (Window)XamlReader.Load(s);
            var logo = new BitmapImage(); logo.BeginInit(); logo.CacheOption = BitmapCacheOption.OnLoad; logo.StreamSource = a.GetManifestResourceStream("Logo-HNA.png"); logo.EndInit();
            Tim<Image>("Logo").Source = logo; Cua.Icon = logo; Cua.Title = "HNA Văn bản";
            Tim<TextBlock>("TieuDe").Text = "HNA Văn bản";
            Tim<TextBlock>("TieuDePhu").Text = "Add-in cho Word 2010 trở lên · phiên bản " + v.Major + "." + v.Minor + "." + v.Build;
            Tim<TextBlock>("HangSanXuat").Text = "HNA Soft - Nguyễn Hoài Nam";
            Tim<TextBlock>("XoaThuMucChu").Text = "Xóa luôn thư mục add-in (đưa vào Thùng rác):\n" + dir;
            Tim<Button>("NutChinh").Click += (s, e) => Lam(BamChinh);
            Tim<Button>("NutGo").Click += (s, e) => Lam(() => trang = trang == Trang.Go ? Trang.Chinh : Trang.Go);
            Tim<Button>("NutHuongDan").Click += (s, e) => Lam(() => Process.Start(Path.Combine(dir, "docs", "HuongDan_HNA_VanBan.html")));
            Tim<Button>("NutTim").Click += (s, e) => Lam(ChiWord);
            Tim<ComboBox>("NhieuWord").SelectionChanged += (s, e) => { if (!dangVe && Word != null) { TimWord.Nho(Word.Tep); Ve(); } };
            NapWord();
            var gio = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1.5) }; gio.Tick += (s, e) => Ve(); gio.Start();
            Cua.Activated += (s, e) => { if (words.Count == 0) { NapWord(); Ve(); } };          // vừa đi tìm hay cài Word rồi quay lại
            Ve();
        }

        void NapWord()
        {
            words = TimWord.TatCa(); dangVe = true;
            var o = Tim<ComboBox>("NhieuWord"); o.ItemsSource = words; o.SelectedIndex = words.Count > 0 ? 0 : -1; dangVe = false;
        }

        void ChiWord()
        {
            var hop = new Microsoft.Win32.OpenFileDialog { Title = "Chọn tệp WINWORD.EXE", Filter = "Microsoft Word (WINWORD.EXE)|WINWORD.EXE", InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) };
            if (hop.ShowDialog(Cua) != true) return;
            if (TimWord.Doc(hop.FileName) == null) throw new InvalidOperationException("Tệp vừa chọn không phải Word. Hãy chọn đúng tệp tên WINWORD.EXE.");
            TimWord.Nho(hop.FileName); NapWord();
        }

        void BamChinh()
        {
            if (trang == Trang.DaGo) { Cua.Close(); return; }
            if (trang == Trang.Go) { GoBo.Go(dir, Tim<CheckBox>("XoaThuMuc").IsChecked == true, Tim<CheckBox>("XoaDuLieu").IsChecked == true); trang = Trang.DaGo; return; }
            bool vuaBat = !Bat;
            if (vuaBat) DangKy.Bat(dir);
            if (MoDuocWord)
            {
                Process.Start(new ProcessStartInfo(Word.Tep) { WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) });
                Cua.Close();
            }
            else if (!vuaBat) Cua.Close();          // vừa bật mà Word đang mở hay chưa tìm thấy Word: giữ cửa sổ để đọc lời nhắc
        }

        void Lam(Action viec)
        {
            loi = null;
            try { viec(); } catch (Exception ex) { loi = ex.Message; }
            Ve();
        }

        void Ve()
        {
            if (trang == Trang.Chinh) VeChinh(); else VeGo();
            Tim<TextBlock>("CanhChu").Text = loi ?? canh ?? ""; Tim<Border>("Canh").Visibility = Hien((loi ?? canh) != null);
            Tim<StackPanel>("KhungWord").Visibility = Hien(trang == Trang.Chinh); Tim<StackPanel>("KhungGo").Visibility = Hien(trang == Trang.Go);
            Tim<Button>("NutHuongDan").Visibility = Hien(trang == Trang.Chinh); Tim<Button>("NutGo").Visibility = Hien(trang != Trang.DaGo);
            Tim<Button>("NutGo").Content = trang == Trang.Go ? "Quay lại" : "Gỡ add-in";
        }

        string canh;

        void DatTrangThai(string chu, int mau, string noiDung, string nut, bool duoc)
        {
            Tim<Ellipse>("Cham").Fill = new SolidColorBrush(Color.FromRgb((byte)(mau >> 16), (byte)(mau >> 8), (byte)mau));
            Tim<TextBlock>("TrangThai").Text = chu; Tim<TextBlock>("NoiDung").Text = noiDung;
            var b = Tim<Button>("NutChinh"); b.Content = nut; b.IsEnabled = duoc;
        }

        void VeGo()
        {
            canh = null;
            if (trang == Trang.DaGo) { DatTrangThai("Đã gỡ HNA Văn bản", 0x16865C, "Word sẽ không còn thẻ HNA Văn bản từ lần mở sau." + (Tim<CheckBox>("XoaThuMuc").IsChecked == true ? (GoBo.ConLai == null ? " Thư mục add-in đã vào Thùng rác, lấy lại được nếu cần. Đóng cửa sổ này là xong." : " Thư mục add-in đã vào Thùng rác. Còn lại tệp " + GoBo.ConLai + ", hãy xóa nốt sau khi đóng cửa sổ này.") : " Thư mục add-in vẫn còn, bật lại lúc nào cũng được."), "Đóng", true); return; }
            string khac = DangKy.DangBat();
            DatTrangThai("Gỡ HNA Văn bản?", 0xB45309, "Add-in sẽ được bỏ khỏi Word." + (khac != null && !string.Equals(khac, dir, StringComparison.OrdinalIgnoreCase) ? "\nWord đang dùng bản ở " + khac + "; bản đó cũng thôi chạy (thư mục của nó vẫn còn)." : ""), "Gỡ", true);
            if (WordMo) canh = "Word đang mở. Hãy lưu tài liệu và đóng hết cửa sổ Word trước khi gỡ.";
        }

        void VeChinh()
        {
            bool bat = Bat, word = WordMo; string khac = bat ? null : DangKy.DangBat();
            bool tuTat = khac != null && string.Equals(khac, dir, StringComparison.OrdinalIgnoreCase);
            DatTrangThai(bat ? "Đang bật trong Word" : khac == null ? "Chưa bật trong Word" : tuTat ? "Word đã tự tắt add-in" : "Đang bật từ thư mục khác",
                bat ? 0x16865C : khac != null ? 0xB45309 : 0x8A94A6,
                bat ? "Mở Word, thẻ «HNA Văn bản» nằm trên thanh công cụ. Word chạy add-in ngay từ thư mục này; nếu dời thư mục đi thì mở lại tệp này và bấm «Bật trong Word»."
                : khac == null ? "Bấm «Bật trong Word» để dùng, Word sẽ tự mở. Không cài đặt, không cần quyền quản trị."
                : tuTat ? "Bấm «Bật trong Word» để bật lại."
                : "Word đang dùng bản ở:\n" + khac + "\nBấm «Dùng bản này» để chuyển sang bản trong thư mục này.",
                bat ? MoDuocWord ? "Mở Word" : "Đóng" : khac != null && !tuTat ? "Dùng bản này" : "Bật trong Word", true);
            canh = !word ? null : bat ? "Word đang mở. Nếu chưa thấy thẻ «HNA Văn bản», hãy lưu tài liệu, đóng hết cửa sổ Word rồi mở lại." : "Word đang mở. Sau khi bật, hãy đóng hết cửa sổ Word rồi mở lại.";
            bool cu = words.Count > 0 && Word != null && !Word.DungDuoc;
            Tim<TextBlock>("MotWord").Visibility = Hien(words.Count <= 1); Tim<ComboBox>("NhieuWord").Visibility = Hien(words.Count > 1);
            Tim<TextBlock>("MotWord").Text = words.Count == 0 ? "Chưa tìm thấy Word" : words[0].Ten; Tim<TextBlock>("MotWord").ToolTip = words.Count == 0 ? null : words[0].Tep;
            Tim<Button>("NutTim").Visibility = Hien(words.Count == 0 || cu);
            Tim<TextBlock>("GoiY").Visibility = Hien(words.Count != 1 || cu);
            Tim<TextBlock>("GoiY").Text = cu ? "Add-in cần Word 2010 trở lên. Nếu máy còn bản Word mới hơn, hãy bấm «Tìm WINWORD.EXE…» để chỉ tới bản đó."
                : words.Count > 1 ? "Add-in chạy được ở mọi bản trên. Bản đang chọn là bản nút «Mở Word» sẽ mở."
                : "Cách tìm Word trên máy:\n1. Mở Start, gõ «Word», bấm chuột phải vào Word và chọn «Open file location» (Mở vị trí tệp); ở cửa sổ hiện ra lại bấm chuột phải vào biểu tượng Word, chọn mục đó lần nữa. Tệp cần tìm tên là WINWORD.EXE.\n"
                + "2. Hoặc xem trong C:\\Program Files\\Microsoft Office và C:\\Program Files (x86)\\Microsoft Office: thư mục Office14 là Word 2010, Office15 là Word 2013, root\\Office16 là Word 2016 trở lên.\n"
                + "3. Thấy rồi thì bấm «Tìm WINWORD.EXE…» và chọn tệp đó; lần sau không phải chọn lại.\nChưa tìm ra vẫn bật add-in được, rồi mở Word như thường ngày.";
        }
    }
}
