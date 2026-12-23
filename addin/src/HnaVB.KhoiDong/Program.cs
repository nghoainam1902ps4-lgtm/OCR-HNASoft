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
            new Application().Run(new CuaSo(dir).Cua);
            return 0;
        }
    }

    /// <summary>Trạng thái add-in, bản Word sẽ mở, bật và gỡ khỏi Word. Gỡ chỉ bỏ khai báo với Word, không xóa tệp nào.</summary>
    sealed class CuaSo
    {
        public readonly Window Cua; readonly string dir; string loi; bool dangVe, vuaGo;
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
            Tim<Button>("NutChinh").Click += (s, e) => Lam(BamChinh);
            Tim<Button>("NutGo").Click += (s, e) => Lam(() => { DangKy.Tat(); vuaGo = true; });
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
            vuaGo = false;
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
            string canh = VeChinh();
            Tim<TextBlock>("CanhChu").Text = loi ?? canh ?? ""; Tim<Border>("Canh").Visibility = Hien((loi ?? canh) != null);
        }

        void DatTrangThai(string chu, int mau, string noiDung, string nut, bool duoc)
        {
            Tim<Ellipse>("Cham").Fill = new SolidColorBrush(Color.FromRgb((byte)(mau >> 16), (byte)(mau >> 8), (byte)mau));
            Tim<TextBlock>("TrangThai").Text = chu; Tim<TextBlock>("NoiDung").Text = noiDung;
            var b = Tim<Button>("NutChinh"); b.Content = nut; b.IsEnabled = duoc;
        }

        /// <summary>Dòng cuối của tệp nhật ký bộ nạp (%APPDATA%\HnaVB\loader.log: bộ nạp ghi một dòng mỗi lần Word nạp add-in hỏng), kèm lời dẫn,
        /// để người dùng báo lại cho người hỗ trợ; "" nếu chưa có.</summary>
        static string LoiNap(string tep)
        {
            try
            {
                string dong = File.Exists(tep) ? File.ReadAllLines(tep).LastOrDefault(d => d.Trim().Length > 0) : null;
                return dong == null ? "" : "\nLần nạp hỏng gần nhất (loader.log): " + (dong.Length > 400 ? dong.Substring(0, 400) + "…" : dong);
            }
            catch (IOException) { return ""; }
            catch (UnauthorizedAccessException) { return ""; }
        }

        /// <summary>Vẽ lại theo trạng thái hiện tại; trả về lời nhắc (null: không có).</summary>
        string VeChinh()
        {
            bool bat = Bat, word = WordMo; string khac = bat ? null : DangKy.DangBat();
            bool tuTat = khac != null && string.Equals(khac, dir, StringComparison.OrdinalIgnoreCase);
            Tim<Button>("NutGo").IsEnabled = bat || khac != null;
            DatTrangThai(bat ? "Đang bật trong Word" : khac == null ? vuaGo ? "Đã gỡ khỏi Word" : "Chưa bật trong Word" : tuTat ? "Word đã tự tắt add-in" : "Đang bật từ thư mục khác",
                bat ? 0x16865C : khac != null ? 0xB45309 : 0x8A94A6,
                bat ? "Mở Word, thẻ «HNA Văn bản» nằm trên thanh công cụ. Word chạy add-in ngay từ thư mục này; nếu dời thư mục đi thì mở lại tệp này và bấm «Bật trong Word»."
                : khac == null && vuaGo ? "Word sẽ không còn thẻ HNA Văn bản từ lần mở sau. Thư mục add-in, cấu hình và từ điển của bạn vẫn giữ nguyên; muốn dùng lại thì bấm «Bật trong Word»."
                : khac == null ? "Bấm «Bật trong Word» để dùng, Word sẽ tự mở. Không cài đặt, không cần quyền quản trị."
                : tuTat ? "Bấm «Bật trong Word» để bật lại." + LoiNap(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB", "loader.log"))
                : "Word đang dùng bản ở:\n" + khac + "\nBấm «Dùng bản này» để chuyển sang bản trong thư mục này.",
                bat ? MoDuocWord ? "Mở Word" : "Đóng" : khac != null && !tuTat ? "Dùng bản này" : "Bật trong Word", true);
            string canh = !word ? null : bat ? "Word đang mở. Nếu chưa thấy thẻ «HNA Văn bản», hãy lưu tài liệu, đóng hết cửa sổ Word rồi mở lại." : "Word đang mở. Sau khi bật hoặc gỡ, hãy đóng hết cửa sổ Word rồi mở lại.";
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
            return canh;
        }
    }
}
