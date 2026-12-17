using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Quản lý từ điển như hộp thoại «Quản lý từ điển AI» của VBTM: từ đúng (tudung.txt), từ sai (tusai.txt).</summary>
    sealed class DictionaryForm : Form
    {
        readonly TabControl tabs = new TabControl();
        readonly TextBox search = new TextBox(), input = new TextBox();
        readonly ListBox list = new ListBox();
        readonly Label guide = new Label(), msg = new Label(), info = new Label();
        readonly Button addBtn = new Button(), delBtn = new Button();

        bool WrongTab { get { return tabs.SelectedIndex == 1; } }

        public DictionaryForm(string word, bool wrongList)
        {
            Text = "Quản lý từ điển";
            Font = new Font("Segoe UI", 9.75f);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(560, 560);
            MinimumSize = new Size(460, 420);
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(10) };
            Controls.Add(layout);
            tabs.TabPages.Add("Từ đúng");
            tabs.TabPages.Add("Từ sai");
            tabs.Dock = DockStyle.Top;
            tabs.Height = 28;
            tabs.SelectedIndexChanged += (s, e) => { msg.Text = ""; Render(); };
            layout.Controls.Add(tabs);
            guide.AutoSize = true;
            guide.MaximumSize = new Size(530, 0);
            guide.ForeColor = Color.DimGray;
            guide.Margin = new Padding(3, 6, 3, 6);
            layout.Controls.Add(guide);

            var addRow = new TableLayoutPanel { ColumnCount = 2, Dock = DockStyle.Top, AutoSize = true };
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            addRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            input.Dock = DockStyle.Fill;
            input.MaxLength = 200;
            addBtn.Text = "Thêm";
            addBtn.AutoSize = true;
            addBtn.Click += (s, e) => Edit(input.Text, false);
            addRow.Controls.Add(input);
            addRow.Controls.Add(addBtn);
            layout.Controls.Add(addRow);
            AcceptButton = addBtn;

            layout.Controls.Add(new Label { Text = "Tìm trong danh sách:", AutoSize = true, Margin = new Padding(3, 8, 3, 2) });
            search.Dock = DockStyle.Top;
            search.TextChanged += (s, e) => Render();
            layout.Controls.Add(search);
            list.Dock = DockStyle.Fill;
            list.IntegralHeight = false;
            list.SelectionMode = SelectionMode.MultiExtended;
            list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) DeleteSelected(); };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.Controls.Add(list);

            var bottom = new TableLayoutPanel { ColumnCount = 3, Dock = DockStyle.Top, AutoSize = true };
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            delBtn.Text = "Xoá từ đã chọn";
            delBtn.AutoSize = true;
            delBtn.Click += (s, e) => DeleteSelected();
            var close = new Button { Text = "Đóng", AutoSize = true, DialogResult = DialogResult.Cancel };
            CancelButton = close;
            info.AutoSize = true;
            info.ForeColor = Color.DimGray;
            info.Anchor = AnchorStyles.Left;
            bottom.Controls.Add(info);
            bottom.Controls.Add(delBtn);
            bottom.Controls.Add(close);
            layout.Controls.Add(bottom);
            msg.AutoSize = true;
            msg.MaximumSize = new Size(530, 0);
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
            tabs.TabPages[0].Text = "Từ đúng (" + d.CustomWords.Count + ")";
            tabs.TabPages[1].Text = "Từ sai (" + d.WrongWords.Count + ")";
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
                msg.ForeColor = changed ? Color.DarkGreen : Color.DimGray;
                msg.Text = !changed ? (remove ? "Không có «" + word + "»." : "«" + word + "» đã có trong danh sách.")
                    : (remove ? "Đã xoá «" + word + "»." : "Đã thêm «" + word + "».") + " Áp dụng từ lần sửa chính tả sau.";
                if (changed && !remove) input.Clear();
            }
            catch (Exception ex)
            {
                msg.ForeColor = Color.Firebrick;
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
