using System;
using System.Drawing;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Hộp «Giới thiệu»: logo, tên app, phiên bản, thương hiệu HNA Soft, thông tin tác giả.</summary>
    sealed class AboutForm : ChromeForm
    {
        public const string Author = "Nguyễn Hoài Nam", Phone = "0972.173.064";

        public AboutForm() : base(true)
        {
            Text = "Giới thiệu";
            TitleIcon = Theme.IcoInfo;
            Minimizable = false;
            Sizable = false;
            ClientSize = new Size(Theme.S(460), Theme.S(330));
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var page = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Surface, Padding = new Padding(Theme.S(24), Theme.S(20), Theme.S(24), Theme.S(16)) };
            Body.Controls.Add(page);

            var head = new Panel { Dock = DockStyle.Top, Height = Theme.S(84), BackColor = Theme.Surface };
            head.Paint += (s, e) =>
            {
                var g = e.Graphics;
                Theme.DrawLogo(g, new Rectangle(0, Theme.S(4), Theme.S(68), Theme.S(68)));
                TextRenderer.DrawText(g, Theme.AppName, Theme.ScreenTitle, new Point(Theme.S(84), Theme.S(8)), Theme.Primary);
                TextRenderer.DrawText(g, "Nhận dạng PDF / ảnh văn bản tiếng Việt thành Word, Excel", Theme.Body, new Point(Theme.S(84), Theme.S(34)), Theme.Text);
                TextRenderer.DrawText(g, "Phiên bản " + typeof(AboutForm).Assembly.GetName().Version.ToString(3), Theme.Caption, new Point(Theme.S(85), Theme.S(56)), Theme.Text2);
            };

            var info = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, BackColor = Theme.Surface2, Padding = new Padding(Theme.S(16), Theme.S(12), Theme.S(16), Theme.S(12)) };
            info.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            info.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            Action<string, string, bool> row = (k, v, strong) =>
            {
                info.Controls.Add(new Label { Text = k, AutoSize = true, ForeColor = Theme.Text2, Font = Theme.Label, BackColor = Theme.Surface2, Margin = new Padding(0, Theme.S(4), Theme.S(14), Theme.S(4)) });
                info.Controls.Add(new Label { Text = v, AutoSize = true, ForeColor = strong ? Theme.Primary : Theme.Text, Font = strong ? Theme.Semibold : Theme.Body, BackColor = Theme.Surface2, Margin = new Padding(0, Theme.S(4), 0, Theme.S(4)) });
            };
            row("Đơn vị", Theme.Brand2, true);
            row("Tác giả", Author, false);
            row("Zalo / Số ĐT", Phone, false);

            var gap = new Panel { Dock = DockStyle.Top, Height = Theme.S(14), BackColor = Theme.Surface };
            var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, BackColor = Theme.Surface };
            var close = new UiButton("Đóng", UiKind.Primary, Theme.IcoClose) { DialogResult = DialogResult.OK, Margin = new Padding(0) };
            var copy = new UiButton("Sao chép số điện thoại", UiKind.Secondary, Theme.IcoCopy);
            copy.Margin = new Padding(0, 0, Theme.S(8), 0);
            copy.Click += (s, e) => { try { Clipboard.SetText(Phone.Replace(".", "")); copy.Text = "Đã sao chép"; } catch { } };
            bottom.Controls.Add(close);
            bottom.Controls.Add(copy);
            AcceptButton = close;
            CancelButton = close;

            page.Controls.Add(gap);
            page.Controls.Add(info);
            page.Controls.Add(head);
            info.BringToFront();
            gap.BringToFront();
            page.Controls.Add(bottom);
        }
    }
}
