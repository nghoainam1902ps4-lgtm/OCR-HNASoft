using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Xem các kiểu văn bản (thể thức) cho Word căn chỉnh; tạo, sửa, xoá kiểu tự tạo (kieu_van_ban\kieu_tu_tao.json).
    /// Ô sửa dựng theo danh sách thông số «truong» trong kieu_co_san.json – thêm thông số chỉ cần sửa tệp đó.</summary>
    sealed class KieuForm : ChromeForm
    {
        readonly ListBox list = new ListBox();
        readonly FlowLayoutPanel fields = new FlowLayoutPanel();
        readonly ComboBox fallback = new ComboBox();
        readonly UiButton copyBtn = new UiButton("Tạo bản sao để sửa", UiKind.Secondary, Theme.IcoCopy), saveBtn = new UiButton("Lưu kiểu này", UiKind.Primary, Theme.IcoSave),
            delBtn = new UiButton("Xoá", UiKind.Danger, Theme.IcoDelete);
        readonly Label msg = new Label(), roNote = new Label();
        readonly Dictionary<string, Control> inputs = new Dictionary<string, Control>();
        List<Dictionary<string, object>> schema = new List<Dictionary<string, object>>();
        List<KieuVanBan> kinds = new List<KieuVanBan>();
        Dictionary<string, object> cur;          // kiểu đang xem (bản sao chưa lưu: id rỗng)
        bool loading;

        /// <summary>Mã kiểu vừa lưu gần nhất (để cửa sổ chính chọn sẵn), hoặc null.</summary>
        public string SavedId { get; private set; }

        public KieuForm(string selectId) : base(true)
        {
            Text = "Kiểu văn bản cho Word căn chỉnh";
            TitleIcon = Theme.IcoSettings;
            Minimizable = false;
            ClientSize = new Size(Theme.S(980), Theme.S(700));
            MinimumSize = new Size(Theme.S(760), Theme.S(500));
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 3, Padding = new Padding(Theme.S(16), Theme.S(14), Theme.S(16), Theme.S(12)), BackColor = Theme.Surface };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Theme.S(290)));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Body.Controls.Add(layout);

            var leftCol = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = new Padding(0, 0, Theme.S(12), 0), BackColor = Theme.Surface };
            leftCol.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            leftCol.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            leftCol.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            list.Dock = DockStyle.Fill;
            list.IntegralHeight = false;
            list.BorderStyle = BorderStyle.FixedSingle;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.ItemHeight = Theme.S(32);
            list.DrawItem += (s, e) =>
            {
                if (e.Index < 0 || e.Index >= kinds.Count) return;
                bool sel = (e.State & DrawItemState.Selected) != 0;
                using (var b = new SolidBrush(sel ? Theme.Selection : Theme.Surface)) e.Graphics.FillRectangle(b, e.Bounds);
                var k = kinds[e.Index];
                Theme.DrawIcon(e.Graphics, k.CoSan ? Theme.IcoDoc : Theme.IcoEdit, new Rectangle(e.Bounds.X + Theme.S(8), e.Bounds.Y, Theme.S(16), e.Bounds.Height), k.CoSan ? Theme.Text2 : Theme.Primary, 9.5f);
                TextRenderer.DrawText(e.Graphics, k.Ten, Theme.Label, new Rectangle(e.Bounds.X + Theme.S(30), e.Bounds.Y, e.Bounds.Width - Theme.S(34), e.Bounds.Height),
                    sel ? Theme.SelectionText : Theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            };
            list.SelectedIndexChanged += (s, e) => { if (!loading && list.SelectedIndex >= 0 && list.SelectedIndex < kinds.Count) ShowKind(kinds[list.SelectedIndex].Values); };
            leftCol.Controls.Add(list);
            var leftBtns = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true, BackColor = Theme.Surface, Margin = new Padding(0, Theme.S(8), 0, 0) };
            copyBtn.Click += (s, e) => CopyCurrent();
            delBtn.Click += (s, e) => DeleteCurrent();
            leftBtns.Controls.Add(copyBtn);
            leftBtns.Controls.Add(delBtn);
            leftCol.Controls.Add(leftBtns);
            leftCol.Controls.Add(new Label
            {
                Text = "Kiểu có sẵn lấy theo VBTM, chỉ xem được.\nMuốn kiểu riêng (vd theo quy định thực tế của đơn vị): chọn kiểu gần nhất, bấm «Tạo bản sao để sửa».",
                AutoSize = true, MaximumSize = new Size(Theme.S(280), 0), ForeColor = Theme.Text2, Font = Theme.Caption, Margin = new Padding(0, Theme.S(6), 0, 0),
            });
            layout.Controls.Add(leftCol, 0, 0);

            var rightCol = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = new Padding(0), BackColor = Theme.Surface };
            rightCol.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            rightCol.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            roNote.AutoSize = true;
            roNote.ForeColor = Theme.Warn;
            roNote.BackColor = Theme.WarnBg;
            roNote.Padding = new Padding(Theme.S(10), Theme.S(6), Theme.S(10), Theme.S(6));
            roNote.Margin = new Padding(0, 0, 0, Theme.S(8));
            rightCol.Controls.Add(roNote);
            fields.Dock = DockStyle.Fill;
            fields.FlowDirection = FlowDirection.TopDown;
            fields.WrapContents = false;
            fields.AutoScroll = true;
            fields.BackColor = Theme.Surface;
            fields.Resize += (s, e) => FitGroups();
            rightCol.Controls.Add(fields);
            layout.Controls.Add(rightCol, 1, 0);

            var bottom = new TableLayoutPanel { ColumnCount = 5, Dock = DockStyle.Top, AutoSize = true, Margin = new Padding(0, Theme.S(12), 0, 0), BackColor = Theme.Surface };
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bottom.Controls.Add(new Label { Text = "Tự nhận biết không ra thì dùng:", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Theme.Text2, Font = Theme.Label, Margin = new Padding(0, Theme.S(7), Theme.S(8), 0) });
            Theme.Style(fallback);
            fallback.Width = Theme.S(320);
            fallback.Anchor = AnchorStyles.Left;
            fallback.SelectedIndexChanged += (s, e) => ChangeFallback();
            bottom.Controls.Add(fallback);
            bottom.Controls.Add(new Label());
            saveBtn.Click += (s, e) => SaveCurrent();
            bottom.Controls.Add(saveBtn);
            var close = new UiButton("Đóng", UiKind.Secondary, Theme.IcoClose) { DialogResult = DialogResult.Cancel };
            CancelButton = close;
            bottom.Controls.Add(close);
            layout.Controls.Add(bottom, 0, 1);
            layout.SetColumnSpan(bottom, 2);
            msg.AutoSize = true;
            msg.ForeColor = Theme.Text2;
            msg.Font = Theme.Caption;
            msg.MaximumSize = new Size(Theme.S(940), 0);
            msg.Margin = new Padding(0, Theme.S(8), 0, 0);
            layout.Controls.Add(msg, 0, 2);
            layout.SetColumnSpan(msg, 2);

            Reload(selectId);
        }

        void Reload(string selectId)
        {
            loading = true;
            try
            {
                schema = KieuStore.Schema();
                kinds = KieuStore.All();
                list.Items.Clear();
                foreach (var k in kinds) list.Items.Add(k.Ten + (k.CoSan ? "" : "  (tự tạo)"));
                list.Invalidate();
                fallback.Items.Clear();
                foreach (var k in kinds) fallback.Items.Add(k.Ten);
                string fid = KieuStore.FallbackId;
                fallback.SelectedIndex = Math.Max(0, kinds.FindIndex(k => k.Id == fid));
                int at = kinds.FindIndex(k => k.Id == selectId);
                if (at < 0) at = Math.Max(0, kinds.FindIndex(k => k.Id == fid));
                if (kinds.Count > 0) list.SelectedIndex = at;
            }
            finally { loading = false; }
            if (kinds.Count > 0) ShowKind(kinds[list.SelectedIndex].Values);
            else msg.Text = "Không đọc được " + System.IO.Path.Combine(KieuStore.Dir, "kieu_co_san.json");
        }

        static double Num(object v) { try { return Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return 0; } }

        /// <summary>Dựng các ô sửa theo «truong», nhóm theo «nhom».</summary>
        void ShowKind(Dictionary<string, object> values)
        {
            cur = new Dictionary<string, object>(values);
            bool ro = cur.ContainsKey("co_san") && cur["co_san"] is bool && (bool)cur["co_san"];
            fields.SuspendLayout();
            foreach (Control c in fields.Controls.Cast<Control>().ToList()) c.Dispose();
            fields.Controls.Clear();
            inputs.Clear();
            foreach (var grp in schema.GroupBy(f => Json.Str(f, "nhom")))
            {
                var box = new Card { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 0, Theme.S(10)) };
                box.UseHeader(grp.Key);
                box.Padding = new Padding(Theme.S(14), box.HeaderHeight + Theme.S(8), Theme.S(14), Theme.S(10));
                var t = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Top, BackColor = Theme.Surface };
                t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                foreach (var f in grp)
                {
                    string key = Json.Str(f, "ma"), loai = Json.Str(f, "loai"), nhan = Json.Str(f, "nhan");
                    object v;
                    cur.TryGetValue(key, out v);
                    Control input;
                    if (loai == "so")
                    {
                        double step = f.ContainsKey("buoc") ? Num(f["buoc"]) : 1;
                        var n = new NumericUpDown
                        {
                            Minimum = (decimal)(f.ContainsKey("min") ? Num(f["min"]) : 0), Maximum = (decimal)(f.ContainsKey("max") ? Num(f["max"]) : 1000),
                            Increment = (decimal)step, DecimalPlaces = step >= 1 ? 0 : step >= 0.1 ? 1 : 2, Width = Theme.S(96), TextAlign = HorizontalAlignment.Right,
                            BorderStyle = BorderStyle.FixedSingle, Font = Theme.Body,
                        };
                        n.Value = Math.Min(n.Maximum, Math.Max(n.Minimum, (decimal)Num(v)));
                        input = n;
                    }
                    else if (loai == "bat") input = new UiToggle("") { Checked = v is bool && (bool)v, Width = Theme.S(44), Margin = new Padding(3, Theme.S(2), 3, Theme.S(2)) };
                    else if (loai == "chon")
                    {
                        var cb = new ComboBox { Width = Theme.S(240) };
                        Theme.Style(cb);
                        var opts = ((f.ContainsKey("chon") ? f["chon"] : null) as IEnumerable<object> ?? new object[0]).OfType<IEnumerable<object>>().Select(o => o.ToList()).ToList();
                        foreach (var o in opts) cb.Items.Add(new Opt(Convert.ToString(o[0], CultureInfo.InvariantCulture), Convert.ToString(o.Count > 1 ? o[1] : o[0], CultureInfo.InvariantCulture)));
                        cb.SelectedIndex = Math.Max(0, opts.FindIndex(o => Convert.ToString(o[0], CultureInfo.InvariantCulture) == Convert.ToString(v, CultureInfo.InvariantCulture)));
                        input = cb;
                    }
                    else
                    {
                        string text = loai == "ds" && v is IEnumerable<object> ? string.Join(", ", ((IEnumerable<object>)v).Select(x => Convert.ToString(x, CultureInfo.InvariantCulture)).ToArray())
                                                                               : Convert.ToString(v ?? "", CultureInfo.InvariantCulture);
                        var tb = new TextBox { Text = text, MaxLength = 200, Dock = DockStyle.Fill };
                        Theme.Style(tb);
                        input = tb;
                    }
                    input.Enabled = !ro;
                    inputs[key] = input;
                    bool wide = loai == "chu" || loai == "ds";
                    var label = new Label { Text = nhan, AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Theme.Text, Font = Theme.Label, Margin = new Padding(0, Theme.S(6), Theme.S(10), Theme.S(3)) };
                    if (wide)
                    {
                        t.Controls.Add(label);
                        t.SetColumnSpan(label, 2);
                        t.Controls.Add(input);
                        t.SetColumnSpan(input, 2);
                    }
                    else
                    {
                        t.Controls.Add(label);
                        t.Controls.Add(input);
                    }
                }
                box.Controls.Add(t);
                fields.Controls.Add(box);
            }
            fields.ResumeLayout();
            FitGroups();
            string id = Json.Str(cur, "id");
            roNote.Text = ro ? "Kiểu có sẵn: chỉ xem. Bấm «Tạo bản sao để sửa» để làm kiểu riêng dựa trên kiểu này."
                        : id.Length == 0 ? "Bản sao chưa lưu: đặt tên, sửa thông số rồi bấm «Lưu kiểu này»." : "Kiểu tự tạo: sửa xong bấm «Lưu kiểu này».";
            saveBtn.Enabled = !ro;
            delBtn.Enabled = !ro && id.Length > 0;
        }

        void FitGroups()
        {
            int w = fields.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - Theme.S(6);
            foreach (Control c in fields.Controls)
            {
                c.MinimumSize = new Size(w, 0);
                c.MaximumSize = new Size(w, 0);
                foreach (Control t in c.Controls)
                    foreach (Control l in t.Controls.OfType<Label>()) l.MaximumSize = new Size(Math.Max(Theme.S(200), w - Theme.S(300)), 0);
            }
        }

        sealed class Opt
        {
            public readonly string Value, Text;
            public Opt(string v, string t) { Value = v; Text = t; }
            public override string ToString() { return Text; }
        }

        Dictionary<string, object> ReadForm()
        {
            var o = new Dictionary<string, object>(cur);
            foreach (var f in schema)
            {
                string key = Json.Str(f, "ma"), loai = Json.Str(f, "loai");
                Control c;
                if (!inputs.TryGetValue(key, out c)) continue;
                if (c is NumericUpDown) o[key] = (double)((NumericUpDown)c).Value;
                else if (c is CheckBox) o[key] = ((CheckBox)c).Checked;
                else if (c is ComboBox) o[key] = ((ComboBox)c).SelectedItem is Opt ? ((Opt)((ComboBox)c).SelectedItem).Value : "";
                else if (loai == "ds") o[key] = c.Text.Split(',').Select(x => x.Trim()).Where(x => x.Length > 0).Cast<object>().ToList();
                else o[key] = c.Text;
            }
            return o;
        }

        void CopyCurrent()
        {
            bool ro = cur.ContainsKey("co_san") && cur["co_san"] is bool && (bool)cur["co_san"];
            var src = ro ? cur : ReadForm();
            var copy = new Dictionary<string, object>(src);
            copy["id"] = "";
            copy["co_san"] = false;
            copy["ten"] = Json.Str(src, "ten") + " (bản sao)";
            loading = true;
            list.ClearSelected();
            loading = false;
            ShowKind(copy);
            msg.Text = "Muốn app tự chọn kiểu này khi xuất Word: điền từ khoá ở ô «Tự chọn kiểu này khi phần đầu văn bản có» (vd: AGRIBANK, NGAN HANG NONG NGHIEP).";
            Control ten;
            if (inputs.TryGetValue("ten", out ten)) { ten.Focus(); ((TextBox)ten).SelectAll(); }
        }

        void SaveCurrent()
        {
            try
            {
                var res = KieuStore.Edit(new Dictionary<string, object> { { "luu", ReadForm() } });
                SavedId = Json.Str(res, "id");
                Reload(SavedId);
                msg.Text = "Đã lưu vào " + System.IO.Path.Combine(KieuStore.Dir, "kieu_tu_tao.json") + ". Lần lưu Word căn chỉnh sau dùng thông số mới.";
            }
            catch (Exception ex) { MessageBox.Show(this, "Không lưu được: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        void DeleteCurrent()
        {
            string id = Json.Str(cur, "id");
            if (id.Length == 0) return;
            if (MessageBox.Show(this, "Xoá kiểu «" + Json.Str(cur, "ten") + "»?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            try
            {
                KieuStore.Edit(new Dictionary<string, object> { { "xoa", id } });
                if (SavedId == id) SavedId = null;
                Reload(null);
                msg.Text = "Đã xoá.";
            }
            catch (Exception ex) { MessageBox.Show(this, "Không xoá được: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        void ChangeFallback()
        {
            if (loading || fallback.SelectedIndex < 0 || fallback.SelectedIndex >= kinds.Count) return;
            try
            {
                KieuStore.Edit(new Dictionary<string, object> { { "du_phong", kinds[fallback.SelectedIndex].Id } });
                msg.Text = "Văn bản không nhận ra kiểu sẽ dùng: " + kinds[fallback.SelectedIndex].Ten + ".";
            }
            catch (Exception ex) { MessageBox.Show(this, "Không lưu được: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }
    }
}
