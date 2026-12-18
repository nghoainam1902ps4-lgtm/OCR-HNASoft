using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Quản lý từ điển như hộp thoại «Quản lý từ điển AI» của VBTM: từ đúng (tudung.txt), từ sai (tusai.txt).</summary>
    sealed class DictionaryForm : ChromeForm
    {
        readonly UiTabs tabs = new UiTabs();
        readonly TextBox search = new TextBox(), input = new TextBox();
        readonly ListBox list = new ListBox();
        readonly Label guide = new Label(), msg = new Label(), info = new Label();
        readonly UiButton addBtn = new UiButton("Thêm", UiKind.Primary, Theme.IcoAdd), delBtn = new UiButton("Xoá từ đã chọn", UiKind.Danger, Theme.IcoDelete);

        bool WrongTab { get { return tabs.SelectedIndex == 1; } }

        public DictionaryForm(string word, bool wrongList) : base(true)
        {
            Text = "Quản lý từ điển";
            TitleIcon = Theme.IcoBook;
            Minimizable = false;
            ClientSize = new Size(Theme.S(580), Theme.S(600));
            MinimumSize = new Size(Theme.S(480), Theme.S(440));
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(Theme.S(18), Theme.S(10), Theme.S(18), Theme.S(14)), BackColor = Theme.Surface };
            Body.Controls.Add(layout);
            tabs.Items.Add("Từ đúng");
            tabs.Items.Add("Từ sai");
            tabs.Dock = DockStyle.Top;
            tabs.SelectedIndexChanged += (s, e) => { msg.Text = ""; Render(); };
            layout.Controls.Add(tabs);
            guide.AutoSize = true;
            guide.MaximumSize = new Size(Theme.S(540), 0);
            guide.ForeColor = Theme.Text2;
            guide.Font = Theme.Caption;
            guide.Margin = new Padding(3, 6, 3, 6);
            layout.Controls.Add(guide);

            var addRow = new TableLayoutPanel { ColumnCount = 2, Dock = DockStyle.Top, AutoSize = true, BackColor = Theme.Surface };
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            input.Dock = DockStyle.Fill;
            input.MaxLength = 200;
            Theme.Style(input);
            Theme.Style(search);
            input.Margin = new Padding(0, Theme.S(4), Theme.S(8), 0);
            addBtn.Click += (s, e) => Edit(input.Text, false);
            addRow.Controls.Add(input);
            addRow.Controls.Add(addBtn);
            layout.Controls.Add(addRow);
            AcceptButton = addBtn;

            layout.Controls.Add(new Label { Text = "Tìm trong danh sách", AutoSize = true, ForeColor = Theme.Text2, Font = Theme.Label, Margin = new Padding(0, Theme.S(12), 0, Theme.S(4)) });
            search.Dock = DockStyle.Top;
            search.TextChanged += (s, e) => Render();
            layout.Controls.Add(search);
            list.Dock = DockStyle.Fill;
            list.IntegralHeight = false;
            list.BorderStyle = BorderStyle.FixedSingle;
            list.Font = Theme.Body;
            list.ForeColor = Theme.Text;
            list.Margin = new Padding(0, Theme.S(8), 0, Theme.S(8));
            list.SelectionMode = SelectionMode.MultiExtended;
            list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) DeleteSelected(); };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.Controls.Add(list);

            var bottom = new TableLayoutPanel { ColumnCount = 3, Dock = DockStyle.Top, AutoSize = true, BackColor = Theme.Surface };
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            delBtn.Click += (s, e) => DeleteSelected();
            var close = new UiButton("Đóng", UiKind.Secondary, Theme.IcoClose) { DialogResult = DialogResult.Cancel };
            CancelButton = close;
            info.AutoSize = true;
            info.ForeColor = Theme.Text2;
            info.Font = Theme.Caption;
            info.Anchor = AnchorStyles.Left;
            bottom.Controls.Add(info);
            bottom.Controls.Add(delBtn);
            bottom.Controls.Add(close);
            layout.Controls.Add(bottom);
            msg.AutoSize = true;
            msg.MaximumSize = new Size(Theme.S(540), 0);
            msg.Font = Theme.Caption;
            msg.Margin = new Padding(3, 6, 3, 0);
            layout.Controls.Add(msg);

            tabs.SelectedIndex = wrongList ? 1 : 0;
            input.Text = word ?? "";
            Render();
            Shown += (s, e) => { input.Focus(); input.SelectAll(); };
        }

        void Render()
        {
            var d = VnDictionary.Shared;
            var all = WrongTab ? d.WrongWords : d.CustomWords;
            tabs.SetText(0, "Từ đúng (" + d.CustomWords.Count + ")");
            tabs.SetText(1, "Từ sai (" + d.WrongWords.Count + ")");
            guide.Text = WrongTab
                ? "Từ sai luôn bị tô vàng để xem lại. Viết «từ sai => từ đúng» (ví dụ: tổ chưc => tổ chức) để app tự sửa."
                : "Từ đúng luôn được giữ nguyên: không bị sửa, không bị tô vàng (tên riêng, thuật ngữ, từ địa phương…).";
            string q = search.Text.Trim().ToLowerInvariant();
            var shown = all.Where(w => q.Length == 0 || w.ToLowerInvariant().Contains(q)).ToList();
            list.BeginUpdate();
            list.Items.Clear();
            list.Items.AddRange(shown.Cast<object>().ToArray());
            list.EndUpdate();
            info.Text = "Hiển thị " + shown.Count + "/" + all.Count + " · từ điển chính " + d.MainCount.ToString("N0") + " từ";
        }

        void Edit(string word, bool remove)
        {
            word = (word ?? "").Trim();
            if (word.Length == 0) return;
            try
            {
                bool changed = VnDictionary.EditShared(WrongTab, word, remove);
                msg.ForeColor = changed ? Theme.Ok : Theme.Text2;
                msg.Text = !changed ? (remove ? "Không có «" + word + "»." : "«" + word + "» đã có trong danh sách.")
                    : (remove ? "Đã xoá «" + word + "»." : "Đã thêm «" + word + "».") + " Áp dụng từ lần sửa chính tả sau.";
                if (changed && !remove) input.Clear();
            }
            catch (Exception ex)
            {
                msg.ForeColor = Theme.Error;
                msg.Text = "Không ghi được từ điển: " + ex.Message;
            }
            Render();
        }

        void DeleteSelected()
        {
            var sel = list.SelectedItems.Cast<string>().ToList();
            if (sel.Count == 0) return;
            string what = sel.Count == 1 ? "«" + sel[0] + "»" : sel.Count + " từ";
            if (MessageBox.Show(this, "Xoá " + what + " khỏi danh sách " + (WrongTab ? "từ sai" : "từ đúng") + "?", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            foreach (string w in sel)
            {
                int k = WrongTab ? w.IndexOf("=>", StringComparison.Ordinal) : -1;
                Edit(k >= 0 ? w.Substring(0, k) : w, true);
            }
        }
    }
}
