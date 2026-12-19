using System;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Shell;
using OcrTiengViet.KieuUI;

namespace OcrTiengViet.App
{
    /// <summary>Cửa sổ «Cài đặt mẫu thể thức» của app OCR: khung và nút giống cửa sổ cài đặt của add-in Word, phần giữa là
    /// KieuEditor dùng chung cho cả hai.</summary>
    sealed class KieuWindow : Window
    {
        readonly KieuEditor editor = new KieuEditor();
        readonly TextBlock status = new TextBlock
        {
            FontSize = 11.5, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(14, 0, 14, 0), TextTrimming = TextTrimming.CharacterEllipsis,
        };
        readonly TextBlock maxIcon = new TextBlock { Text = "□", FontSize = 13, Margin = new Thickness(0, -1, 0, 0) };

        /// <summary>Mã quy chuẩn đang chọn khi lưu lần cuối (để cửa sổ chính chọn sẵn), hoặc null.</summary>
        public string SavedId { get; private set; }

        public KieuWindow(string selectId)
        {
            Title = "Cài đặt mẫu thể thức";
            WindowStyle = WindowStyle.None;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI, Arial");
            WindowChrome.SetWindowChrome(this, new WindowChrome { CaptionHeight = 0, CornerRadius = new CornerRadius(0), GlassFrameThickness = new Thickness(1), ResizeBorderThickness = new Thickness(6), UseAeroCaptionButtons = false });
            Resources.MergedDictionaries.Add(KieuEditor.LoadStyles());
            var area = SystemParameters.WorkArea;
            MinWidth = 820; MinHeight = 520;
            Width = Math.Min(1120, Math.Max(MinWidth, area.Width * 0.92));
            Height = Math.Min(840, Math.Max(MinHeight, area.Height * 0.92));
            WindowStartupLocation = WindowStartupLocation.CenterOwner;

            var root = new DockPanel { Background = new LinearGradientBrush(Color.FromRgb(0xFA, 0xFC, 0xFF), Color.FromRgb(0xF1, 0xF5, 0xF9), 45) };
            var header = Header();
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);
            var footer = Footer();
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);
            editor.Margin = new Thickness(14, 12, 14, 10);
            root.Children.Add(editor);
            var frame = new Border { BorderBrush = Brush("#CBD5E1"), BorderThickness = new Thickness(1), Child = root };
            Content = frame;
            StateChanged += (s, e) => { frame.Margin = new Thickness(WindowState == WindowState.Maximized ? 7 : 0); maxIcon.Text = WindowState == WindowState.Maximized ? "❐" : "□"; };
            editor.Status += Say;
            PreviewKeyDown += (s, e) => { if (e.Key == Key.Escape) Close(); else if (e.Key == Key.S && Keyboard.Modifiers == ModifierKeys.Control) { SaveAll(); e.Handled = true; } };
            Closing += (s, e) =>
            {
                if (editor.Changes() == null) return;
                var ans = MessageBox.Show(this, "Các thay đổi chưa được lưu. Lưu trước khi đóng?", Title, MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
                if (ans == MessageBoxResult.Cancel || ans == MessageBoxResult.Yes && !SaveAll()) e.Cancel = true;
            };

            editor.Load(KieuStore.Info(), selectId);
            Say("Cấu hình dùng chung với add-in Word HNA Văn bản.");
        }

        static Brush Brush(string hex) { return (Brush)new BrushConverter().ConvertFromString(hex); }
        void Say(string text) { status.Text = text; status.ToolTip = text; }

        UIElement Header()
        {
            var tile = new Border { Width = 34, Height = 34, CornerRadius = new CornerRadius(8), Background = Brush("#AE1C3F"), Margin = new Thickness(0, 0, 12, 0) };
            tile.Child = KieuEditor.Icon("M1,2.5 H8 V4.5 H1 Z M12,2.5 H15 V4.5 H12 Z M8.5,1 H11.5 V6 H8.5 Z M1,11.5 H4 V13.5 H1 Z M8,11.5 H15 V13.5 H8 Z M4.5,10 H7.5 V15 H4.5 Z", "#FFFFFF", 16);
            var titles = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            titles.Children.Add(new TextBlock { Text = "CÀI ĐẶT MẪU THỂ THỨC", FontWeight = FontWeights.Bold, FontSize = 15, Foreground = Brush("#0F172A") });
            titles.Children.Add(new TextBlock { Text = "Quy chuẩn văn bản cho Word căn chỉnh – dùng chung với add-in Word", FontSize = 11.5, Foreground = Brush("#64748B"), Margin = new Thickness(0, 3, 0, 0) });
            var left = new StackPanel { Orientation = Orientation.Horizontal };
            left.Children.Add(tile);
            left.Children.Add(titles);
            var max = Btn(null, "KSecondaryButton", () => WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized, "Phóng to / Thu gọn cửa sổ");
            max.Content = maxIcon;
            var close = Btn("✕", "KLinkButton", Close, "Đóng");
            close.Foreground = Brush("#475569");
            foreach (var b in new[] { max, close }) { b.Width = b.Height = 32; b.Padding = new Thickness(0); }
            max.Margin = new Thickness(0, 0, 8, 0);
            var right = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            right.Children.Add(max);
            right.Children.Add(close);
            var dock = new DockPanel();
            DockPanel.SetDock(right, Dock.Right);
            dock.Children.Add(right);
            dock.Children.Add(left);
            var bar = new Border { Background = Brushes.White, BorderBrush = Brush("#E2E8F0"), BorderThickness = new Thickness(0, 0, 0, 1), Padding = new Thickness(20, 12, 20, 12), Child = dock };
            bar.MouseLeftButtonDown += (s, e) =>
            {
                if (e.ClickCount == 2) WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
                else if (e.ButtonState == MouseButtonState.Pressed) DragMove();
            };
            return bar;
        }

        UIElement Footer()
        {
            var left = new StackPanel { Orientation = Orientation.Horizontal };
            left.Children.Add(Btn("Khôi phục mặc định", "KSecondaryButton", Restore, "Trả các quy chuẩn có sẵn về giá trị chuẩn; quy chuẩn tự tạo giữ nguyên"));
            var export = Btn("Xuất cài đặt (.json)", "KSecondaryButton", Export, "Lưu mọi quy chuẩn ra tệp để sao lưu hoặc chuyển sang máy khác");
            var import = Btn("Nhập cài đặt (.json)", "KSecondaryButton", Import, "Nhập tệp cài đặt đã xuất từ app OCR hoặc add-in Word");
            export.Foreground = import.Foreground = Brush("#AE1C3F");
            export.Margin = import.Margin = new Thickness(8, 0, 0, 0);
            left.Children.Add(export);
            left.Children.Add(import);
            var right = new StackPanel { Orientation = Orientation.Horizontal };
            right.Children.Add(Btn("Lưu cài đặt", "KPrimaryButton", () => SaveAll(), "Ctrl + S"));
            var close = Btn("Đóng", "KSecondaryButton", Close, null);
            close.Margin = new Thickness(10, 0, 0, 0);
            right.Children.Add(close);
            status.Foreground = Brush("#AE1C3F");
            var dock = new DockPanel();
            DockPanel.SetDock(left, Dock.Left);
            DockPanel.SetDock(right, Dock.Right);
            dock.Children.Add(left);
            dock.Children.Add(right);
            dock.Children.Add(status);
            return new Border { Background = Brushes.White, BorderBrush = Brush("#E2E8F0"), BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(20, 12, 20, 12), Child = dock };
        }

        Button Btn(string text, string style, Action click, string tip)
        {
            var b = new Button { Content = text, Style = (Style)FindResource(style), ToolTip = tip };
            b.Click += (s, e) => click();
            return b;
        }

        bool SaveAll()
        {
            try
            {
                editor.Save();
                SavedId = editor.SelectedId;
                Say("Đã lưu. Lần xuất Word sau và add-in Word dùng ngay cấu hình này.");
                return true;
            }
            catch (Exception ex) { MessageBox.Show(this, "Không lưu được: " + ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning); return false; }
        }

        void Restore()
        {
            if (MessageBox.Show(this, "Trả các quy chuẩn có sẵn về giá trị chuẩn?\nQuy chuẩn tự tạo giữ nguyên.", Title, MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
            editor.RestoreBuiltins();
            Say("Đã nạp lại các quy chuẩn có sẵn. Bấm «Lưu cài đặt» để áp dụng.");
        }

        void Export()
        {
            var dlg = new Microsoft.Win32.SaveFileDialog { Filter = "Cài đặt (*.json)|*.json", FileName = "HNA_cai_dat_the_thuc.json", Title = "Xuất cài đặt thể thức" };
            if (dlg.ShowDialog(this) != true) return;
            try { File.WriteAllText(dlg.FileName, Json.Serialize(editor.Export()), new UTF8Encoding(false)); Say("Đã xuất ra " + dlg.FileName); }
            catch (Exception ex) { MessageBox.Show(this, "Không ghi được: " + ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning); }
        }

        void Import()
        {
            var dlg = new Microsoft.Win32.OpenFileDialog { Filter = "Cài đặt (*.json)|*.json|Tất cả|*.*", Title = "Nhập cài đặt thể thức" };
            if (dlg.ShowDialog(this) != true) return;
            try { Say("Đã nạp " + editor.Import(File.ReadAllText(dlg.FileName, Encoding.UTF8).TrimStart('\uFEFF')) + " quy chuẩn. Bấm «Lưu cài đặt» để áp dụng."); }
            catch (Exception ex) { MessageBox.Show(this, "Không nhập được: " + ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning); }
        }

        /// <summary>Mở từ cửa sổ WinForms (owner). Trả về mã quy chuẩn đã lưu, hoặc null.</summary>
        public static string Open(IntPtr owner, string selectId)
        {
            var w = new KieuWindow(selectId);
            new WindowInteropHelper(w).Owner = owner;
            w.ShowDialog();
            return w.SavedId;
        }
    }
}
