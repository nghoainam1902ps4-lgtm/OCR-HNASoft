using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Token giao diện «Agribank Modern Workspace» (5400MauBieu Design Handoff, DESIGN_TOKENS.json, bản Light):
    /// màu, phông, kích thước – dùng chung cho mọi cửa sổ của app.</summary>
    static class Theme
    {
        public static readonly Color Bg = Hex(0xF5F6F8), Surface = Hex(0xFFFFFF), Surface2 = Hex(0xF1F3F5);
        public static readonly Color Border = Hex(0xE2E5EA), BorderStrong = Hex(0xCBD2DB), InputBorder = Hex(0x8A94A6);
        public static readonly Color Text = Hex(0x1F2937), Text2 = Hex(0x5E6A7D);
        public static readonly Color Primary = Hex(0xAE1C3F), PrimaryHover = Hex(0x881632), PrimaryActive = Hex(0x74132B);
        public static readonly Color Selection = Hex(0xFBECEF), SelectionText = Hex(0x881632), Group = Hex(0xFDF1F4);
        public static readonly Color Ok = Hex(0x16865C), Warn = Hex(0xB45309), Error = Hex(0xDC2626), Info = Hex(0x2563EB);
        public static readonly Color OkBg = Hex(0xECFDF5), WarnBg = Hex(0xFFFBEB);
        public static readonly Color Hover = Hex(0xF1F3F5), Disabled = Hex(0xA0A8B5);

        public const string FontName = "Segoe UI", IconFont = "Segoe MDL2 Assets";
        public static readonly Font Body = new Font(FontName, 9.75f);                       // 13 px
        public static readonly Font Label = new Font(FontName, 9.5f);                       // 12.5 px
        public static readonly Font Caption = new Font(FontName, 9f);                       // 12 px
        public static readonly Font Semibold = SemiboldFont(9.75f);                         // tiêu đề nhóm
        public static readonly Font AppTitle = SemiboldFont(9.75f);                         // thanh tiêu đề
        public static readonly Font ScreenTitle = SemiboldFont(12f);                        // 16 px
        public static readonly Font Brand = SemiboldFont(11.25f);                           // tên app ở thanh bên
        public static readonly Font GroupLabel = SemiboldFont(8.6f);                        // nhãn nhóm thanh công cụ

        // Biểu tượng (Segoe MDL2 Assets, có sẵn từ Windows 10)
        public const string IcoDoc = "", IcoAdd = "", IcoDelete = "", IcoClear = "", IcoPlay = "",
            IcoStop = "", IcoSave = "", IcoFolder = "", IcoOpen = "", IcoSettings = "",
            IcoBook = "", IcoCopy = "", IcoSearch = "", IcoInfo = "", IcoScan = "",
            IcoMin = "", IcoMax = "", IcoRestore = "", IcoClose = "", IcoCheck = "",
            IcoPage = "", IcoWord = "", IcoPicture = "", IcoEdit = "", IcoTable = "";

        static Color Hex(int rgb) { return Color.FromArgb((rgb >> 16) & 255, (rgb >> 8) & 255, rgb & 255); }

        public const string Brand2 = "HNA Soft", AppName = "OCR tiếng Việt";

        static Image logo;
        /// <summary>Logo HNA Soft (ảnh vuông 256 px nhúng trong exe), null nếu không đọc được.</summary>
        public static Image Logo
        {
            get
            {
                if (logo == null)
                    try
                    {
                        using (var st = typeof(Theme).Assembly.GetManifestResourceStream("Logo-HNA.png"))
                            if (st != null) logo = new Bitmap(st);
                    }
                    catch { }
                return logo;
            }
        }

        public static void DrawLogo(Graphics g, Rectangle r)
        {
            if (Logo == null) { DrawIcon(g, IcoDoc, r, Primary, 11f); return; }
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(Logo, r);
        }

        /// <summary>Danh sách xổ xuống rộng bằng mục dài nhất (ô chọn hẹp không làm mất chữ); chú thích hiện chữ đầy đủ.</summary>
        public static void FitDropDown(ComboBox c, ToolTip tips = null)
        {
            int w = c.Width;
            foreach (var it in c.Items) w = Math.Max(w, TextRenderer.MeasureText(Convert.ToString(it), c.Font).Width + SystemInformation.VerticalScrollBarWidth + S(12));
            c.DropDownWidth = w;
            if (tips != null)
            {
                EventHandler upd = (s, e) => tips.SetToolTip(c, Convert.ToString(c.SelectedItem));
                c.SelectedIndexChanged -= upd;
                c.SelectedIndexChanged += upd;
                upd(c, EventArgs.Empty);
            }
        }

        static Font SemiboldFont(float pt)
        {
            try
            {
                var f = new Font("Segoe UI Semibold", pt);
                if (f.Name == "Segoe UI Semibold") return f;
            }
            catch { }
            return new Font(FontName, pt, FontStyle.Bold);
        }

        public static int Px(Control c, int px) { return (int)Math.Round(px * (c.IsHandleCreated ? c.DeviceDpi : DpiOfScreen()) / 96.0); }

        static int dpi;
        public static int DpiOfScreen()
        {
            if (dpi == 0) using (var g = Graphics.FromHwnd(IntPtr.Zero)) dpi = (int)g.DpiX;
            return dpi;
        }

        public static int S(int px) { return (int)Math.Round(px * DpiOfScreen() / 96.0); }

        public static GraphicsPath Round(Rectangle r, int radius)
        {
            var p = new GraphicsPath();
            int d = Math.Max(1, radius * 2);
            if (radius <= 0) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        public static void DrawIcon(Graphics g, string glyph, Rectangle r, Color color, float pt = 11f)
        {
            using (var f = new Font(IconFont, pt))
                TextRenderer.DrawText(g, glyph, f, r, color, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }

        /// <summary>Ô chọn (ComboBox) / ô nhập: nền trắng, chữ thường, phẳng.</summary>
        public static void Style(ComboBox c) { c.FlatStyle = FlatStyle.Flat; c.BackColor = Surface; c.ForeColor = Text; c.Font = Body; c.DropDownStyle = ComboBoxStyle.DropDownList; }
        public static void Style(TextBox t) { t.BorderStyle = BorderStyle.FixedSingle; t.BackColor = Surface; t.ForeColor = Text; t.Font = Body; }

        public static Label Caption2(string text, int maxWidth = 0)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = Text2, Font = Caption, MaximumSize = new Size(maxWidth, 0), Margin = new Padding(0, S(2), 0, S(6)) };
        }

        public static Label Section(string text)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = Text, Font = Semibold, Margin = new Padding(0, S(12), 0, S(6)) };
        }
    }

    public enum UiKind { Primary, Secondary, Ghost, Danger, Link }

    /// <summary>Nút theo thiết kế: cao 32, bo góc 4, chính = nền đỏ đô; phụ = nền trắng viền xám; ghost = không viền.
    /// Kế thừa Button nên vẫn nhận phím Enter / Space, AcceptButton, CancelButton, DialogResult.</summary>
    class UiButton : Button
    {
        UiKind kind;
        string icon;
        bool hover, down;

        public UiButton(string text, UiKind kind = UiKind.Secondary, string icon = null)
        {
            Text = text;
            this.kind = kind;
            this.icon = icon;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Font = kind == UiKind.Primary ? Theme.Semibold : Theme.Label;
            Cursor = Cursors.Hand;
            Height = Theme.S(32);
            Margin = new Padding(0, 0, Theme.S(6), 0);
            AutoSizeToText();
        }

        [Browsable(false)] public UiKind Kind { get { return kind; } set { kind = value; Font = kind == UiKind.Primary ? Theme.Semibold : Theme.Label; Invalidate(); } }
        [Browsable(false)] public string Icon { get { return icon; } set { icon = value; AutoSizeToText(); Invalidate(); } }

        public void AutoSizeToText()
        {
            int w = TextRenderer.MeasureText(Text, Font).Width + Theme.S(24) + (icon != null ? Theme.S(22) : 0);
            Width = Math.Max(w, Theme.S(40));
        }

        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); AutoSizeToText(); }
        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            Color fill, border, fore;
            switch (kind)
            {
                case UiKind.Primary:
                    fill = !Enabled ? Theme.BorderStrong : down ? Theme.PrimaryActive : hover ? Theme.PrimaryHover : Theme.Primary;
                    border = fill; fore = Color.White; break;
                case UiKind.Danger:
                    fill = hover && Enabled ? Hex(0xFEF2F2) : Theme.Surface; border = Enabled ? Hex(0xF3B4B4) : Theme.Border;
                    fore = Enabled ? Theme.Error : Theme.Disabled; break;
                case UiKind.Ghost:
                case UiKind.Link:
                    fill = hover && Enabled ? Theme.Hover : Parent != null ? Parent.BackColor : Theme.Surface; border = fill;
                    fore = !Enabled ? Theme.Disabled : kind == UiKind.Link ? Theme.Primary : Theme.Text; break;
                default:
                    fill = down && Enabled ? Hex(0xE7EAEE) : hover && Enabled ? Theme.Hover : Theme.Surface;
                    border = Enabled ? Theme.BorderStrong : Theme.Border; fore = Enabled ? Theme.Text : Theme.Disabled; break;
            }
            using (var path = Theme.Round(r, Theme.S(4)))
            {
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                using (var p = new Pen(border)) g.DrawPath(p, path);
            }
            if (Focused && ShowFocusCues)
                using (var path = Theme.Round(new Rectangle(1, 1, Width - 3, Height - 3), Theme.S(4)))
                using (var p = new Pen(kind == UiKind.Primary ? Color.White : Theme.Primary, 1f) { DashStyle = DashStyle.Dot })
                    g.DrawPath(p, path);
            int iconW = icon != null ? Theme.S(20) : 0;
            var textSize = TextRenderer.MeasureText(Text, Font);
            int x = (Width - textSize.Width - iconW) / 2;
            if (icon != null) Theme.DrawIcon(g, icon, new Rectangle(x, 0, Theme.S(16), Height), fore, 10f);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(x + iconW, 0, textSize.Width + 2, Height), fore,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPadding);
        }

        static Color Hex(int rgb) { return Color.FromArgb((rgb >> 16) & 255, (rgb >> 8) & 255, rgb & 255); }
    }

    /// <summary>Công tắc gạt (thay ô tích): rãnh 34×18 bo tròn, bật = đỏ đô, kèm nhãn bên phải.</summary>
    class UiToggle : CheckBox
    {
        bool hover;

        public UiToggle(string text)
        {
            Text = text;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Theme.Label;
            ForeColor = Theme.Text;
            Cursor = Cursors.Hand;
            AutoSize = false;
            Height = Theme.S(28);
            Margin = new Padding(0, Theme.S(1), 0, Theme.S(1));
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int tw = Theme.S(34), th = Theme.S(18), y = (Height - th) / 2;
            var track = new Rectangle(0, y, tw, th);
            Color on = Enabled ? (hover ? Theme.PrimaryHover : Theme.Primary) : Theme.BorderStrong;
            Color off = Enabled ? (hover ? Theme.Text2 : Theme.InputBorder) : Theme.Border;
            using (var path = Theme.Round(track, th / 2))
            using (var b = new SolidBrush(Checked ? on : off)) g.FillPath(b, path);
            int k = th - Theme.S(4);
            var knob = new Rectangle(Checked ? track.Right - k - Theme.S(2) : track.X + Theme.S(2), y + Theme.S(2), k, k);
            using (var b = new SolidBrush(Color.White)) g.FillEllipse(b, knob);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(tw + Theme.S(10), 0, Width - tw - Theme.S(10), Height),
                Enabled ? Theme.Text : Theme.Disabled, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.WordBreak);
            if (Focused && ShowFocusCues)
                using (var p = new Pen(Theme.Primary) { DashStyle = DashStyle.Dot })
                using (var path = Theme.Round(new Rectangle(track.X, track.Y, track.Width, track.Height), th / 2))
                    g.DrawPath(p, path);
        }
    }

    /// <summary>Thẻ (panel) trắng, viền 1 px, bo góc 8. Header tuỳ chọn: tiêu đề + chú thích trên nền xám nhạt.</summary>
    class Card : Panel
    {
        public string Title, Note;
        public string TitleIcon;
        /// <summary>Chú thích màu ở góc phải header: (màu, nhãn).</summary>
        public System.Collections.Generic.List<System.Collections.Generic.KeyValuePair<Color, string>> Legend;

        public Card()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = Theme.Surface;
            Padding = new Padding(Theme.S(1));
        }

        public int HeaderHeight { get { return string.IsNullOrEmpty(Title) ? 0 : Theme.S(34); } }

        public void UseHeader(string title, string note = null, string icon = null)
        {
            Title = title; Note = note; TitleIcon = icon;
            Padding = new Padding(Theme.S(1), HeaderHeight + Theme.S(1), Theme.S(1), Theme.S(1));
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = Theme.Round(r, Theme.S(8)))
            {
                using (var b = new SolidBrush(Theme.Surface)) g.FillPath(b, path);
                if (HeaderHeight > 0)
                {
                    var hr = new Rectangle(0, 0, Width - 1, HeaderHeight);
                    g.SetClip(path);
                    using (var b = new SolidBrush(Theme.Surface2)) g.FillRectangle(b, hr);
                    g.ResetClip();
                    using (var p = new Pen(Theme.Border)) g.DrawLine(p, 0, HeaderHeight, Width, HeaderHeight);
                    int x = Theme.S(12);
                    if (TitleIcon != null) { Theme.DrawIcon(g, TitleIcon, new Rectangle(x, 0, Theme.S(16), HeaderHeight), Theme.Primary, 10f); x += Theme.S(22); }
                    var sz = TextRenderer.MeasureText(Title, Theme.Semibold);
                    TextRenderer.DrawText(g, Title, Theme.Semibold, new Rectangle(x, 0, sz.Width + 4, HeaderHeight), Theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
                    int right = Width - Theme.S(12);
                    if (Legend != null)
                        for (int i = Legend.Count - 1; i >= 0; i--)
                        {
                            var kv = Legend[i];
                            int tw = TextRenderer.MeasureText(kv.Value, Theme.Caption).Width, sw = Theme.S(12);
                            int lx = right - tw;
                            TextRenderer.DrawText(g, kv.Value, Theme.Caption, new Rectangle(lx, 0, tw + 2, HeaderHeight), Theme.Text2, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
                            var sr = new Rectangle(lx - sw - Theme.S(5), (HeaderHeight - sw) / 2, sw, sw);
                            using (var b = new SolidBrush(kv.Key)) g.FillRectangle(b, sr);
                            using (var p = new Pen(Theme.BorderStrong)) g.DrawRectangle(p, sr);
                            right = sr.X - Theme.S(14);
                        }
                    if (!string.IsNullOrEmpty(Note))
                        TextRenderer.DrawText(g, Note, Theme.Caption, new Rectangle(x + sz.Width + Theme.S(6), 0, Width - x - sz.Width - Theme.S(18), HeaderHeight),
                            Theme.Text2, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
                }
                using (var p = new Pen(Theme.Border)) g.DrawPath(p, path);
            }
        }
    }

    /// <summary>Thanh tab gạch chân (như «Ảnh | QR Code» ở SCREEN-06): tab đang chọn chữ đỏ đô, gạch dưới 2 px.</summary>
    class UiTabs : Control
    {
        public readonly System.Collections.Generic.List<string> Items = new System.Collections.Generic.List<string>();
        int selected, hover = -1;
        public event EventHandler SelectedIndexChanged;

        public UiTabs()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Height = Theme.S(38);
            Font = Theme.Body;
            Cursor = Cursors.Hand;
        }

        public int SelectedIndex
        {
            get { return selected; }
            set { if (value == selected || value < 0 || value >= Items.Count) return; selected = value; Invalidate(); if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty); }
        }

        public void SetText(int i, string text) { Items[i] = text; Invalidate(); }

        Rectangle TabRect(int i)
        {
            int x = 0;
            for (int k = 0; k < i; k++) x += TextRenderer.MeasureText(Items[k], Font).Width + Theme.S(32);
            return new Rectangle(x, 0, TextRenderer.MeasureText(Items[i], Font).Width + Theme.S(32), Height);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int h = -1;
            for (int i = 0; i < Items.Count; i++) if (TabRect(i).Contains(e.Location)) h = i;
            if (h != hover) { hover = h; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e) { hover = -1; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            for (int i = 0; i < Items.Count; i++) if (TabRect(i).Contains(e.Location)) SelectedIndex = i;
            base.OnMouseDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);
            using (var p = new Pen(Theme.Border)) g.DrawLine(p, 0, Height - 1, Width, Height - 1);
            for (int i = 0; i < Items.Count; i++)
            {
                var r = TabRect(i);
                bool sel = i == selected;
                if (i == hover && !sel) using (var b = new SolidBrush(Theme.Hover)) g.FillRectangle(b, r.X, r.Y, r.Width, r.Height - 1);
                TextRenderer.DrawText(g, Items[i], sel ? Theme.Semibold : Font, r, sel ? Theme.Primary : Theme.Text2, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                if (sel) using (var b = new SolidBrush(Theme.Primary)) g.FillRectangle(b, r.X + Theme.S(8), Height - Theme.S(3), r.Width - Theme.S(16), Theme.S(3));
            }
        }
    }

    /// <summary>Thanh tiến độ phẳng: rãnh xám, phần chạy đỏ đô (xong: xanh).</summary>
    class UiProgress : Control
    {
        int value, maximum = 100;
        public bool Done;

        public UiProgress()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Height = Theme.S(6);
        }

        public int Value { get { return value; } set { this.value = Math.Max(0, Math.Min(value, maximum)); Invalidate(); } }
        public int Maximum { get { return maximum; } set { maximum = Math.Max(1, value); Invalidate(); } }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = Theme.Round(new Rectangle(0, 0, Width - 1, Height - 1), Height / 2))
            using (var b = new SolidBrush(Theme.Surface2)) g.FillPath(b, path);
            int w = (int)((Width - 1) * (double)value / maximum);
            if (w > 0)
                using (var path = Theme.Round(new Rectangle(0, 0, Math.Max(w, Height), Height - 1), Height / 2))
                using (var b = new SolidBrush(Done ? Theme.Ok : Theme.Primary)) g.FillPath(b, path);
        }
    }

    /// <summary>Nhóm trên thanh công cụ dưới (như SCREEN-02): khung viền, nhãn nhóm nhỏ có biểu tượng, các nút xếp ngang.</summary>
    class ToolGroup : Panel
    {
        readonly string label, icon;
        public readonly FlowLayoutPanel Items = new FlowLayoutPanel { AutoSize = true, WrapContents = false, BackColor = Theme.Surface, Margin = new Padding(0) };

        public ToolGroup(string label, string icon)
        {
            this.label = label; this.icon = icon;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = Theme.Surface;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(Theme.S(10), Theme.S(26), Theme.S(4), Theme.S(8));
            Margin = new Padding(0, 0, Theme.S(8), 0);
            Items.Location = new Point(Padding.Left, Padding.Top);
            Controls.Add(Items);
        }

        public T Add<T>(T c) where T : Control { Items.Controls.Add(c); return c; }

        public override Size GetPreferredSize(Size proposed)
        {
            var ps = Items.GetPreferredSize(Size.Empty);
            return new Size(Padding.Left + ps.Width + Padding.Right, Padding.Top + ps.Height + Padding.Bottom);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = Theme.Round(new Rectangle(0, 0, Width - 1, Height - 1), Theme.S(8)))
            {
                using (var b = new SolidBrush(Theme.Surface)) g.FillPath(b, path);
                using (var p = new Pen(Theme.Border)) g.DrawPath(p, path);
            }
            Theme.DrawIcon(g, icon, new Rectangle(Theme.S(10), Theme.S(5), Theme.S(14), Theme.S(18)), Theme.Text2, 9f);
            TextRenderer.DrawText(g, label, Theme.GroupLabel, new Point(Theme.S(28), Theme.S(7)), Theme.Text2);
        }
    }

    /// <summary>Cửa sổ có thanh tiêu đề riêng màu đỏ đô (40 px; hộp thoại 36 px) theo thiết kế – không viền hệ thống, vẫn kéo,
    /// bám mép (Aero Snap), thay đổi cỡ, thu nhỏ / phóng to như cửa sổ thường.</summary>
    class ChromeForm : Form
    {
        readonly Panel titleBar = new Panel();
        readonly Label titleLabel = new Label();
        readonly Panel buttons = new Panel();
        readonly FlowLayoutPanel actions = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, WrapContents = false, BackColor = Theme.Primary };
        readonly Panel body = new Panel();
        readonly bool dialog;
        Button maxBtn;
        string titleIcon = Theme.IcoDoc;

        public ChromeForm(bool dialog = false)
        {
            this.dialog = dialog;
            FormBorderStyle = FormBorderStyle.None;
            BackColor = Theme.BorderStrong;                    // viền 1 px quanh cửa sổ
            Padding = new Padding(1);
            Font = Theme.Body;
            ForeColor = Theme.Text;
            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;

            titleBar.Dock = DockStyle.Top;
            titleBar.Height = Theme.S(dialog ? 36 : 40);
            titleBar.BackColor = Theme.Primary;
            titleBar.Paint += PaintTitle;
            titleBar.MouseDown += DragWindow;
            titleBar.DoubleClick += (s, e) => { if (Sizable && !dialog) ToggleMax(); };
            titleLabel.Visible = false;
            buttons.Dock = DockStyle.Right;
            buttons.BackColor = Theme.Primary;
            titleBar.Controls.Add(actions);
            titleBar.Controls.Add(buttons);
            body.Dock = DockStyle.Fill;
            body.BackColor = Theme.Bg;
            Controls.Add(body);
            Controls.Add(titleBar);
            TextChanged += (s, e) => titleBar.Invalidate();
            Resize += (s, e) => { if (maxBtn != null) maxBtn.Text = WindowState == FormWindowState.Maximized ? Theme.IcoRestore : Theme.IcoMax; Padding = WindowState == FormWindowState.Maximized ? new Padding(0) : new Padding(1); };
            Load += (s, e) => { BuildButtons(); HookEdges(this); };
            ControlAdded += (s, e) => HookEdges(e.Control);
        }

        /// <summary>Các control sát mép cửa sổ trả thao tác chuột ở mép (6 px) về cho cửa sổ để kéo giãn được.</summary>
        readonly System.Collections.Generic.HashSet<Control> hooked = new System.Collections.Generic.HashSet<Control>();

        void HookEdges(Control c)
        {
            if (c != this && hooked.Add(c))
            {
                if (c.IsHandleCreated) new EdgeHook(this, c);
                c.HandleCreated += (s, e) => new EdgeHook(this, (Control)s);
                c.ControlAdded += (s, e) => HookEdges(e.Control);
            }
            foreach (Control k in c.Controls) HookEdges(k);
        }

        sealed class EdgeHook : NativeWindow
        {
            readonly ChromeForm form;
            public EdgeHook(ChromeForm form, Control c) { this.form = form; AssignHandle(c.Handle); c.HandleDestroyed += (s, e) => ReleaseHandle(); }
            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_NCHITTEST && form.Sizable && form.WindowState != FormWindowState.Maximized)
                {
                    var p = form.PointToClient(new Point(m.LParam.ToInt32() & 0xFFFF, (short)(m.LParam.ToInt32() >> 16)));
                    int b = Theme.S(6);
                    if (p.X < b || p.Y < b || p.X >= form.ClientSize.Width - b || p.Y >= form.ClientSize.Height - b) { m.Result = new IntPtr(-1); return; }  // HTTRANSPARENT
                }
                base.WndProc(ref m);
            }
        }

        /// <summary>Nút viền trắng trên thanh tiêu đề (như nút «Tối» của thiết kế), ngay trước các nút cửa sổ.</summary>
        public Button AddTitleAction(string text, string icon, EventHandler click)
        {
            var b = new TitleAction(text, icon) { Height = titleBar.Height - Theme.S(14) };
            b.Margin = new Padding(0, Theme.S(7), Theme.S(10), 0);
            b.Click += click;
            actions.Controls.Add(b);
            return b;
        }

        sealed class TitleAction : Button
        {
            readonly string icon; bool hover;
            public TitleAction(string text, string icon)
            {
                Text = text; this.icon = icon;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
                FlatStyle = FlatStyle.Flat; FlatAppearance.BorderSize = 0; TabStop = false; Cursor = Cursors.Hand; Font = Theme.Label;
                Width = TextRenderer.MeasureText(text, Font).Width + Theme.S(42);
            }
            protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
            protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.Clear(Theme.Primary);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var path = Theme.Round(new Rectangle(0, 0, Width - 1, Height - 1), Theme.S(4)))
                {
                    if (hover) using (var b = new SolidBrush(Theme.PrimaryHover)) g.FillPath(b, path);
                    using (var p = new Pen(Color.FromArgb(150, 255, 255, 255))) g.DrawPath(p, path);
                }
                Theme.DrawIcon(g, icon, new Rectangle(Theme.S(9), 0, Theme.S(16), Height), Color.White, 9.5f);
                TextRenderer.DrawText(g, Text, Font, new Rectangle(Theme.S(30), 0, Width - Theme.S(32), Height), Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
            }
        }

        /// <summary>Vùng chứa nội dung (dưới thanh tiêu đề).</summary>
        public Panel Body { get { return body; } }
        public bool Sizable = true, Minimizable = true;
        public string TitleIcon { get { return titleIcon; } set { titleIcon = value; titleBar.Invalidate(); } }

        void BuildButtons()
        {
            buttons.Controls.Clear();
            int w = Theme.S(46), x = 0;
            var list = new System.Collections.Generic.List<Button>();
            if (Minimizable) list.Add(CaptionButton(Theme.IcoMin, (s, e) => WindowState = FormWindowState.Minimized, false));
            if (Sizable && !dialog) list.Add(maxBtn = CaptionButton(WindowState == FormWindowState.Maximized ? Theme.IcoRestore : Theme.IcoMax, (s, e) => ToggleMax(), false));
            list.Add(CaptionButton(Theme.IcoClose, (s, e) => Close(), true));
            buttons.Width = w * list.Count;
            foreach (var b in list) { b.SetBounds(x, 0, w, titleBar.Height); buttons.Controls.Add(b); x += w; }
        }

        Button CaptionButton(string glyph, EventHandler click, bool close)
        {
            var b = new Button { Text = glyph, Font = new Font(Theme.IconFont, 8f), ForeColor = Color.White, FlatStyle = FlatStyle.Flat, TabStop = false, BackColor = Theme.Primary };
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = close ? Color.FromArgb(0xE8, 0x11, 0x23) : Theme.PrimaryHover;
            b.FlatAppearance.MouseDownBackColor = close ? Color.FromArgb(0xF1, 0x70, 0x7A) : Theme.PrimaryActive;
            b.Click += click;
            return b;
        }

        void ToggleMax()
        {
            if (WindowState == FormWindowState.Maximized) WindowState = FormWindowState.Normal;
            else { MaximizedBounds = Screen.FromHandle(Handle).WorkingArea; WindowState = FormWindowState.Maximized; }
        }

        void PaintTitle(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int h = titleBar.Height, s = Theme.S(dialog ? 18 : 20), x = Theme.S(12);
            if (!dialog)
            {
                var tile = new Rectangle(x, (h - s) / 2, s, s);              // ô trắng bo góc có logo (như logo 5400MauBieu)
                using (var path = Theme.Round(tile, Theme.S(4)))
                using (var b = new SolidBrush(Color.White)) g.FillPath(b, path);
                if (Theme.Logo != null) Theme.DrawLogo(g, Rectangle.Inflate(tile, -Theme.S(2), -Theme.S(2)));
                else Theme.DrawIcon(g, titleIcon, tile, Theme.Primary, 9f);
            }
            else Theme.DrawIcon(g, titleIcon, new Rectangle(x, 0, s, h), Color.White, 10f);
            x += s + Theme.S(10);
            string t = Text ?? "";
            int dash = t.IndexOf(" — ", StringComparison.Ordinal);
            var flags = TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis;
            int maxW = titleBar.Width - buttons.Width - actions.Width - x - Theme.S(12);
            if (dash > 0)
            {
                string a = t.Substring(0, dash), rest = t.Substring(dash);
                int aw = TextRenderer.MeasureText(g, a, Theme.AppTitle, Size.Empty, TextFormatFlags.NoPadding).Width;
                TextRenderer.DrawText(g, a, Theme.AppTitle, new Rectangle(x, 0, Math.Min(aw + 2, maxW), h), Color.White, flags);
                TextRenderer.DrawText(g, rest, Theme.Body, new Rectangle(x + aw, 0, Math.Max(0, maxW - aw), h), Color.FromArgb(235, 255, 255, 255), flags);
            }
            else TextRenderer.DrawText(g, t, Theme.AppTitle, new Rectangle(x, 0, maxW, h), Color.White, flags);
        }

        // ---- kéo, bám mép, thay đổi cỡ
        [DllImport("user32.dll")] static extern bool ReleaseCapture();
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        const int WM_NCLBUTTONDOWN = 0xA1, HTCAPTION = 2, WM_NCHITTEST = 0x84;

        void DragWindow(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left || e.Clicks > 1) return;
            MaximizedBounds = Screen.FromHandle(Handle).WorkingArea;
            ReleaseCapture();
            SendMessage(Handle, WM_NCLBUTTONDOWN, new IntPtr(HTCAPTION), IntPtr.Zero);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ClassStyle |= 0x20000;                       // CS_DROPSHADOW
                cp.Style |= 0x20000 | 0x10000 * (Sizable ? 1 : 0); // WS_MINIMIZEBOX (thu nhỏ từ thanh tác vụ), WS_MAXIMIZEBOX
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg != WM_NCHITTEST || !Sizable || WindowState == FormWindowState.Maximized) return;
            var p = PointToClient(new Point(m.LParam.ToInt32() & 0xFFFF, (short)(m.LParam.ToInt32() >> 16)));
            int b = Theme.S(6);
            bool l = p.X < b, r = p.X >= ClientSize.Width - b, t = p.Y < b, d = p.Y >= ClientSize.Height - b;
            int hit = t && l ? 13 : t && r ? 14 : d && l ? 16 : d && r ? 17 : l ? 10 : r ? 11 : t ? 12 : d ? 15 : 0;
            if (hit != 0) m.Result = new IntPtr(hit);
        }

        protected override void OnPaddingChanged(EventArgs e) { base.OnPaddingChanged(e); Invalidate(); }
    }
}
