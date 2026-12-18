using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    /// <summary>Cửa sổ chính: chọn / kéo thả PDF, ảnh → OCR (Tesseract, đọc kỹ, sửa chính tả) → xem, sửa → lưu Word.</summary>
    sealed class MainForm : Form
    {
        static readonly Color Green = Color.FromArgb(0xC6, 0xF6, 0xC1), Yellow = Color.FromArgb(0xFF, 0xF1, 0xA6);

        readonly ListView fileList = new ListView();
        readonly ComboBox langBox = new ComboBox(), psmBox = new ComboBox(), carefulBox = new ComboBox(), wordStyleBox = new ComboBox();
        readonly TextBox pagesBox = new TextBox();
        readonly CheckBox joinLines = new CheckBox(), spellBox = new CheckBox(), pageBreak = new CheckBox(), tablesBox = new CheckBox();
        readonly Button startBtn = new Button(), stopBtn = new Button(), saveNd30Btn = new Button(), saveWordBtn = new Button();
        readonly ProgressBar progress = new ProgressBar();
        readonly Label statusLabel = new Label(), legend = new Label();
        readonly ListBox pageList = new ListBox();
        readonly PictureBox preview = new PictureBox();
        readonly RichTextBox textBox = new RichTextBox();
        readonly ToolTip tips = new ToolTip();
        readonly System.Windows.Forms.Timer ticker = new System.Windows.Forms.Timer { Interval = 300 };
        readonly ToolStripStatusLabel savedLabel = new ToolStripStatusLabel();
        readonly ToolStripDropDownButton openSaved = new ToolStripDropDownButton("Mở…");

        OcrJob job;
        Thread worker;
        bool rendering;
        string lastSaved;
        readonly List<string> files = new List<string>();
        // file đã OCR xong (mọi trang): bấm Bắt đầu chỉ chạy file chưa OCR; thêm file mới thì các file này tự rời danh sách
        readonly HashSet<string> doneFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public MainForm(IEnumerable<string> initialFiles = null)
        {
            Text = "OCR tiếng Việt – PDF / Ảnh → Word";
            Font = new Font("Segoe UI", 9.75f);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(1240, 780);
            MinimumSize = new Size(960, 600);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            AllowDrop = true;
            DragEnter += OnDragEnter;
            DragDrop += OnDragDrop;

            BuildLayout();
            LoadOptions();
            if (initialFiles != null) AddFiles(initialFiles);
            ticker.Tick += (s, e) => UpdateStatus();
            FormClosing += OnClosing;
        }

        // ================================================================== bố cục
        void BuildLayout()
        {
            var split = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, SplitterWidth = 6 };
            Controls.Add(split);
            var status = new StatusStrip();
            status.Items.Add(savedLabel);
            savedLabel.Spring = true;
            savedLabel.TextAlign = ContentAlignment.MiddleLeft;
            openSaved.Visible = false;
            openSaved.DropDownItems.Add("Mở file Word", null, (s, e) => OpenPath(lastSaved));
            openSaved.DropDownItems.Add("Mở thư mục chứa file", null, (s, e) => { if (lastSaved != null) Process.Start("explorer.exe", "/select,\"" + lastSaved + "\""); });
            status.Items.Add(openSaved);
            Controls.Add(status);
            Load += (s, e) => { split.SplitterDistance = Scale(390); };

            // ---------------- cột trái: file + tuỳ chọn
            var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(10), AutoScroll = true };
            split.Panel1.Controls.Add(left);

            left.Controls.Add(Heading("1. File PDF hoặc ảnh"));
            fileList.View = View.Details;
            fileList.FullRowSelect = true;
            fileList.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            fileList.Columns.Add("Tên file", Scale(240));
            fileList.Columns.Add("Trang", Scale(60), HorizontalAlignment.Right);
            fileList.Height = Scale(150);
            fileList.Dock = DockStyle.Top;
            fileList.AllowDrop = true;
            fileList.DragEnter += OnDragEnter;
            fileList.DragDrop += OnDragDrop;
            fileList.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) RemoveSelected(); };
            left.Controls.Add(fileList);
            var fileBtns = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = false };
            fileBtns.Controls.Add(MakeButton("Thêm file…", (s, e) => BrowseFiles()));
            fileBtns.Controls.Add(MakeButton("Bỏ file chọn", (s, e) => RemoveSelected()));
            fileBtns.Controls.Add(MakeButton("Bỏ hết", (s, e) => { files.Clear(); doneFiles.Clear(); fileList.Items.Clear(); }));
            left.Controls.Add(fileBtns);
            left.Controls.Add(Hint("Kéo thả file vào cửa sổ này cũng được. Nhận PDF, PNG, JPG, BMP, TIFF."));

            left.Controls.Add(Heading("2. Tuỳ chọn"));
            var opts = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Top };
            opts.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            opts.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            AddRow(opts, "Dữ liệu nhận dạng", langBox);
            AddRow(opts, "Bố cục trang", psmBox);
            AddRow(opts, "Đọc kỹ", carefulBox);
            AddRow(opts, "Trang PDF", pagesBox);
            AddRow(opts, "File Word", wordStyleBox);
            left.Controls.Add(opts);
            var kieuLink = new LinkLabel { Text = "⚙ Kiểu văn bản (NĐ 30, Đảng, Đoàn…)", AutoSize = true, Margin = new Padding(3, 2, 3, 4) };
            kieuLink.LinkClicked += (s, e) => OpenKieu();
            left.Controls.Add(kieuLink);
            tips.SetToolTip(wordStyleBox, "Word căn chỉnh theo thể thức văn bản. «Tự nhận biết»: chọn kiểu theo phần đầu từng văn bản (quốc hiệu, tên cơ quan).");
            foreach (var c in new[] { langBox, psmBox, carefulBox, wordStyleBox }) { c.DropDownStyle = ComboBoxStyle.DropDownList; c.Dock = DockStyle.Fill; }
            pagesBox.Dock = DockStyle.Fill;
            tips.SetToolTip(pagesBox, "Để trống = tất cả. Ví dụ: 1-3,5");
            tips.SetToolTip(carefulBox, "Đọc trang nhiều lần rồi bỏ phiếu từng từ; chỗ các lần đọc không khớp được tô vàng.");
            joinLines.Text = "Nối các dòng bị ngắt trong cùng đoạn";
            spellBox.Text = "Sửa chính tả bằng AI (ProtonX)";
            pageBreak.Text = "Ngắt trang Word giữa các trang";
            tablesBox.Text = "Dựng lại bảng kẻ khung thành bảng Word";
            tips.SetToolTip(tablesBox, "Tìm bảng có kẻ khung trên trang, xếp chữ vào từng ô rồi dựng lại thành bảng Word (kể cả ô gộp). Bảng không kẻ khung vẫn ra dòng chữ.");
            foreach (var c in new[] { joinLines, tablesBox, pageBreak, spellBox }) { c.AutoSize = true; c.Margin = new Padding(3, 4, 3, 2); left.Controls.Add(c); }
            var dictLink = new LinkLabel { Text = "📖 Quản lý từ điển (từ đúng / từ sai)…", AutoSize = true, Margin = new Padding(22, 0, 3, 6) };
            dictLink.LinkClicked += (s, e) => OpenDictionary(null);
            left.Controls.Add(dictLink);
            left.Controls.Add(Hint("Sửa chính tả: tự sửa chỗ chắc chắn (tô xanh), tô vàng chỗ cần xem lại. Mô hình ProtonX chỉ dùng cho mục đích phi thương mại."));

            var runBtns = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = false, Margin = new Padding(0, 12, 0, 0) };
            startBtn.Text = "▶  Bắt đầu";
            startBtn.Font = new Font(Font, FontStyle.Bold);
            startBtn.Size = new Size(Scale(150), Scale(36));
            startBtn.Click += (s, e) => StartJob();
            stopBtn.Text = "■  Dừng";
            stopBtn.Size = new Size(Scale(90), Scale(36));
            stopBtn.Enabled = false;
            stopBtn.Click += (s, e) => { if (job != null) { job.Cancel = true; stopBtn.Enabled = false; } };
            runBtns.Controls.Add(startBtn);
            runBtns.Controls.Add(stopBtn);
            left.Controls.Add(runBtns);
            AcceptButton = startBtn;

            // ---------------- cột phải: tiến độ + kết quả
            var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(6, 10, 10, 6) };
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            split.Panel2.Controls.Add(right);
            statusLabel.AutoSize = true;
            statusLabel.Text = "Chọn file PDF hoặc ảnh rồi bấm Bắt đầu.";
            right.Controls.Add(statusLabel);
            progress.Dock = DockStyle.Top;
            progress.Height = Scale(14);
            right.Controls.Add(progress);

            var results = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, SplitterWidth = 6 };
            pageList.Dock = DockStyle.Fill;
            pageList.IntegralHeight = false;
            pageList.SelectedIndexChanged += (s, e) => ShowPage();
            results.Panel1.Controls.Add(pageList);
            var view = new SplitContainer { Dock = DockStyle.Fill, SplitterWidth = 6 };
            preview.Dock = DockStyle.Fill;
            preview.SizeMode = PictureBoxSizeMode.Zoom;
            preview.BackColor = Color.FromArgb(0xF0, 0xF2, 0xF5);
            view.Panel1.Controls.Add(preview);
            textBox.Dock = DockStyle.Fill;
            textBox.Font = new Font("Consolas", 10.5f);
            textBox.HideSelection = false;
            textBox.DetectUrls = false;
            textBox.TextChanged += OnTextEdited;
            textBox.MouseUp += OnTextMouseUp;
            view.Panel2.Controls.Add(textBox);
            results.Panel2.Controls.Add(view);
            right.Controls.Add(results);
            Load += (s, e) => { results.SplitterDistance = Scale(190); view.SplitterDistance = (int)(view.Width * 0.42); };

            var bottom = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true };
            saveNd30Btn.Text = "Lưu Word căn chỉnh…";
            saveWordBtn.Text = "Lưu Word giữ nguyên…";
            foreach (var b in new[] { saveNd30Btn, saveWordBtn }) { b.AutoSize = true; b.Padding = new Padding(8, 3, 8, 3); b.Enabled = false; bottom.Controls.Add(b); }
            saveNd30Btn.Click += (s, e) => SaveWord(true);
            saveWordBtn.Click += (s, e) => SaveWord(false);
            legend.AutoSize = true;
            legend.Margin = new Padding(12, 8, 3, 3);
            legend.ForeColor = Color.DimGray;
            legend.Text = "Nền xanh: đã tự sửa · Nền vàng: cần xem lại · Chuột phải vào chữ tô màu để sửa / thêm vào từ điển · Sửa tay trực tiếp được.";
            bottom.Controls.Add(legend);
            right.Controls.Add(bottom);
        }

        int Scale(int px) { return (int)Math.Round(px * DeviceDpi / 96.0); }

        static Label Heading(string text) { return new Label { Text = text, AutoSize = true, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), Margin = new Padding(3, 10, 3, 4) }; }

        Label Hint(string text)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = Color.DimGray, MaximumSize = new Size(Scale(360), 0), Margin = new Padding(3, 2, 3, 6) };
        }

        static Button MakeButton(string text, EventHandler click)
        {
            var b = new Button { Text = text, AutoSize = true, Padding = new Padding(4, 1, 4, 1) };
            b.Click += click;
            return b;
        }

        static void AddRow(TableLayoutPanel t, string label, Control c)
        {
            t.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 8, 3) });
            t.Controls.Add(c);
        }

        sealed class Item
        {
            public string Value, Text;
            public Item(string v, string t) { Value = v; Text = t; }
            public override string ToString() { return Text; }
        }

        void LoadOptions()
        {
            foreach (string l in TesseractEngine.ListLangs()) langBox.Items.Add(new Item(l, l + " – " + TesseractEngine.LangLabel(l)));
            SelectValue(langBox, TesseractEngine.DefaultLang());
            psmBox.Items.AddRange(new object[] { new Item("3", "Tự động (khuyên dùng)"), new Item("4", "Một cột chữ"), new Item("6", "Một khối văn bản đều"), new Item("11", "Chữ rải rác") });
            psmBox.SelectedIndex = 0;
            carefulBox.Items.AddRange(new object[] { new Item("auto", "Tự động khi bản quét mờ (khuyên dùng)"), new Item("on", "Luôn đọc kỹ"), new Item("off", "Tắt") });
            carefulBox.SelectedIndex = 0;
            FillWordStyles(KieuStore.TuDong);
            joinLines.Checked = true;
            pageBreak.Checked = true;
            tablesBox.Checked = true;
            string note;
            bool spellOk = SpellCorrector.Availability(out note);
            spellBox.Enabled = spellOk;
            spellBox.Checked = spellOk;
            if (!spellOk) tips.SetToolTip(spellBox, note);
            string tessNote;
            if (!TesseractEngine.Availability(out tessNote))
            {
                statusLabel.Text = "Không chạy được Tesseract: " + tessNote;
                startBtn.Enabled = false;
            }
        }

        /// <summary>«File Word»: căn chỉnh tự nhận biết kiểu, căn chỉnh theo từng kiểu văn bản, hoặc giữ như bản OCR.</summary>
        void FillWordStyles(string select)
        {
            wordStyleBox.Items.Clear();
            wordStyleBox.Items.Add(new Item(KieuStore.TuDong, "Căn chỉnh – tự nhận biết kiểu văn bản"));
            try
            {
                foreach (var k in KieuStore.All()) wordStyleBox.Items.Add(new Item(k.Id, "Căn chỉnh – " + k.Ten + (k.CoSan ? "" : " (tự tạo)")));
            }
            catch (Exception ex) { tips.SetToolTip(wordStyleBox, "Không đọc được kiểu văn bản: " + ex.Message); }
            wordStyleBox.Items.Add(new Item("plain", "Giữ như bản OCR (không căn chỉnh)"));
            SelectValue(wordStyleBox, select);
        }

        void OpenKieu()
        {
            string cur = Value(wordStyleBox);
            using (var f = new KieuForm(cur == KieuStore.TuDong || cur == "plain" ? null : cur))
            {
                f.ShowDialog(this);
                FillWordStyles(f.SavedId ?? cur);
            }
        }

        static void SelectValue(ComboBox box, string value)
        {
            for (int i = 0; i < box.Items.Count; i++) if (((Item)box.Items[i]).Value == value) { box.SelectedIndex = i; return; }
            if (box.Items.Count > 0) box.SelectedIndex = 0;
        }

        static string Value(ComboBox box) { return box.SelectedItem == null ? null : ((Item)box.SelectedItem).Value; }

        // ================================================================== chọn file
        static readonly string[] Exts = { ".pdf", ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif" };

        void OnDragEnter(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) && !Busy ? DragDropEffects.Copy : DragDropEffects.None;
        }

        void OnDragDrop(object sender, DragEventArgs e)
        {
            var dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (dropped == null) return;
            var all = new List<string>();
            foreach (string p in dropped)
            {
                if (Directory.Exists(p)) all.AddRange(Directory.GetFiles(p).OrderBy(f => f, StringComparer.OrdinalIgnoreCase));
                else all.Add(p);
            }
            AddFiles(all);
        }

        void BrowseFiles()
        {
            using (var dlg = new OpenFileDialog { Multiselect = true, Title = "Chọn file PDF hoặc ảnh", Filter = "PDF và ảnh|*.pdf;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.gif|Tất cả|*.*" })
                if (dlg.ShowDialog(this) == DialogResult.OK) AddFiles(dlg.FileNames);
        }

        void AddFiles(IEnumerable<string> paths)
        {
            var skipped = new List<string>();
            var list = paths.ToList();
            // thêm file mới: các file đã OCR xong là của lần trước – bỏ khỏi danh sách để không chạy lại
            if (doneFiles.Count > 0 && list.Any(p => File.Exists(p) && !files.Any(f => string.Equals(f, p, StringComparison.OrdinalIgnoreCase))))
                for (int i = files.Count - 1; i >= 0; i--)
                    if (doneFiles.Contains(files[i])) { doneFiles.Remove(files[i]); files.RemoveAt(i); fileList.Items.RemoveAt(i); }
            foreach (string p in list)
            {
                if (!File.Exists(p) || !Exts.Contains(Path.GetExtension(p).ToLowerInvariant())) { skipped.Add(Path.GetFileName(p)); continue; }
                if (files.Any(f => string.Equals(f, p, StringComparison.OrdinalIgnoreCase))) continue;
                string pages;
                try
                {
                    if (Path.GetExtension(p).ToLowerInvariant() == ".pdf") using (var pdf = new PdfDocument(p)) pages = pdf.PageCount.ToString();
                    else pages = Imaging.FrameCount(p).ToString();
                }
                catch (Exception ex) { skipped.Add(Path.GetFileName(p) + " (" + ex.Message + ")"); continue; }
                files.Add(p);
                fileList.Items.Add(new ListViewItem(new[] { Path.GetFileName(p), pages }) { ToolTipText = p });
            }
            if (skipped.Count > 0)
                MessageBox.Show(this, "Bỏ qua (không phải PDF / ảnh, hoặc không đọc được):\n" + string.Join("\n", skipped.Take(15)), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        void RemoveSelected()
        {
            foreach (int i in fileList.SelectedIndices.Cast<int>().OrderByDescending(i => i)) { doneFiles.Remove(files[i]); files.RemoveAt(i); fileList.Items.RemoveAt(i); }
        }

        // ================================================================== chạy
        bool Busy { get { return worker != null && worker.IsAlive; } }

        void StartJob()
        {
            if (Busy) return;
            if (files.Count == 0) { BrowseFiles(); if (files.Count == 0) return; }
            var todo = files.Where(f => !doneFiles.Contains(f)).ToList();
            if (todo.Count == 0)
            {
                var ans = MessageBox.Show(this, "Các file trong danh sách đã OCR xong.\n\nChạy lại các file này?\n(Chọn No để chọn file mới.)",
                                          Text, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (ans == DialogResult.Cancel) return;
                if (ans == DialogResult.No) { BrowseFiles(); todo = files.Where(f => !doneFiles.Contains(f)).ToList(); if (todo.Count == 0) return; }
                else { doneFiles.Clear(); RefreshFileMarks(); todo = files.ToList(); }
            }
            var o = new OcrOptions
            {
                Lang = Value(langBox) ?? TesseractEngine.DefaultLang(), Psm = int.Parse(Value(psmBox) ?? "3"), Careful = Value(carefulBox) ?? "auto",
                JoinLines = joinLines.Checked, Spell = spellBox.Enabled && spellBox.Checked, PageBreak = pageBreak.Checked, Tables = tablesBox.Checked,
            };
            var j = new OcrJob { Id = Guid.NewGuid().ToString("N"), Name = Path.GetFileNameWithoutExtension(todo[0]), Options = o };
            j.Dir = Path.Combine(Path.Combine(Path.GetTempPath(), "ocr_tieng_viet"), j.Id);
            try
            {
                foreach (string f in todo)
                {
                    if (Path.GetExtension(f).ToLowerInvariant() == ".pdf")
                    {
                        int n;
                        using (var pdf = new PdfDocument(f)) n = pdf.PageCount;
                        foreach (int pg in OcrPipeline.ParsePageRange(pagesBox.Text, n))
                            j.Pages.Add(new OcrPage { Label = Path.GetFileName(f) + " – trang " + (pg + 1), Source = f, PageIndex = pg });
                    }
                    else
                    {
                        int frames = Imaging.FrameCount(f);
                        for (int k = 0; k < frames; k++)
                            j.Pages.Add(new OcrPage { Label = Path.GetFileName(f) + (frames > 1 ? " – trang " + (k + 1) : ""), Source = f, PageIndex = k });
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            Directory.CreateDirectory(j.Dir);
            job = j;
            pageList.Items.Clear();
            foreach (var p in j.Pages) pageList.Items.Add(PageTitle(p));
            preview.Image = null;
            SetText("", null);
            progress.Maximum = j.Pages.Count;
            progress.Value = 0;
            SetBusy(true);
            worker = new Thread(() => RunJob(j)) { IsBackground = true, Name = "OCR" };
            worker.Start();
            ticker.Start();
        }

        void RunJob(OcrJob j)
        {
            j.Status = "running";
            j.Started = DateTime.UtcNow;
            try
            {
                for (int i = 0; i < j.Pages.Count; i++)
                {
                    if (j.Cancel) break;
                    var page = j.Pages[i];
                    page.Status = "running";
                    int idx = i;
                    try { OcrPipeline.ProcessPage(j, page, i); page.Status = "done"; }
                    catch (Exception ex) { page.Status = "error"; page.SpellError = ex.Message; }
                    BeginInvoke((Action)(() => PageDone(idx)));
                }
                j.Status = j.Cancel ? "cancelled" : "done";
            }
            catch (Exception ex) { j.Error = ex.Message; j.Status = "error"; }
            finally
            {
                j.Finished = DateTime.UtcNow;
                foreach (var p in j.Pages) if (p.Status == "pending") p.Status = "cancelled";
                try { BeginInvoke((Action)(() => JobDone(j))); } catch (InvalidOperationException) { }
            }
        }

        static string PageTitle(OcrPage p)
        {
            string mark = p.Status == "done" ? "✓ " : p.Status == "running" ? "… " : p.Status == "error" ? "✗ " : p.Status == "cancelled" ? "– " : "   ";
            int nFix = p.Fixes.Count(f => f.Applied), nReview = p.Fixes.Count(f => !f.Applied);
            return mark + p.Label + (nFix + nReview > 0 ? "  (sửa " + nFix + ", xem " + nReview + ")" : "");
        }

        void PageDone(int idx)
        {
            if (job == null || idx >= job.Pages.Count) return;
            pageList.Items[idx] = PageTitle(job.Pages[idx]);
            progress.Value = Math.Min(progress.Maximum, job.Pages.Count(p => p.Status == "done" || p.Status == "error"));
            if (pageList.SelectedIndex < 0 || pageList.SelectedIndex == idx - 1) pageList.SelectedIndex = idx;
            else if (pageList.SelectedIndex == idx) ShowPage();
        }

        void UpdateStatus()
        {
            if (job == null || !Busy) return;
            var cur = job.Pages.FirstOrDefault(p => p.Status == "running");
            int done = job.Pages.Count(p => p.Status == "done" || p.Status == "error");
            if (cur == null) return;
            string stage = cur.Stage == "careful" ? " – đang đọc kỹ" : cur.Stage == "spell" ? " – đang sửa chính tả" : "";
            statusLabel.Text = "Đang xử lý trang " + (done + 1) + "/" + job.Pages.Count + ": " + cur.Label + stage + (job.Cancel ? " (đang dừng…)" : "");
        }

        void JobDone(OcrJob j)
        {
            ticker.Stop();
            SetBusy(false);
            if (j != job) return;
            int ok = j.Pages.Count(p => p.Status == "done");
            var errors = j.Pages.Where(p => p.Status == "error").ToList();
            double secs = j.Finished.HasValue && j.Started.HasValue ? (j.Finished.Value - j.Started.Value).TotalSeconds : 0;
            statusLabel.Text = (j.Status == "cancelled" ? "Đã dừng. " : "Xong. ") + ok + "/" + j.Pages.Count + " trang, " + secs.ToString("0") + " giây."
                + (errors.Count > 0 ? " Lỗi ở " + errors.Count + " trang: " + errors[0].SpellError : "")
                + (j.Error != null ? " Lỗi: " + j.Error : "");
            for (int i = 0; i < j.Pages.Count; i++) pageList.Items[i] = PageTitle(j.Pages[i]);
            foreach (var g in j.Pages.GroupBy(p => p.Source, StringComparer.OrdinalIgnoreCase))   // file đọc xong mọi trang
                if (g.All(p => p.Status == "done")) doneFiles.Add(g.Key);
            RefreshFileMarks();
            bool any = j.Pages.Any(Usable);
            saveNd30Btn.Enabled = saveWordBtn.Enabled = any;
            if (any && j.Status == "done") SaveWord(Value(wordStyleBox) != "plain");
        }

        /// <summary>Đánh dấu file đã OCR xong trong danh sách: "✓" và chữ xám.</summary>
        void RefreshFileMarks()
        {
            for (int i = 0; i < files.Count && i < fileList.Items.Count; i++)
            {
                bool done = doneFiles.Contains(files[i]);
                var it = fileList.Items[i];
                it.Text = (done ? "✓ " : "") + Path.GetFileName(files[i]);
                it.ForeColor = done ? SystemColors.GrayText : SystemColors.WindowText;
                it.ToolTipText = files[i] + (done ? "\nĐã OCR xong – bấm Bắt đầu sẽ không chạy lại file này" : "");
            }
        }

        void SetBusy(bool busy)
        {
            startBtn.Enabled = !busy;
            stopBtn.Enabled = busy;
            fileList.Enabled = !busy;
            if (busy) { saveNd30Btn.Enabled = saveWordBtn.Enabled = false; statusLabel.Text = "Đang bắt đầu…"; }
            UseWaitCursor = false;
        }

        void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (Busy)
            {
                if (MessageBox.Show(this, "Đang xử lý. Dừng và thoát?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) { e.Cancel = true; return; }
                job.Cancel = true;
            }
            ticker.Stop();
            try { SpellCorrector.Shutdown(); } catch { }
            if (job != null) try { Directory.Delete(job.Dir, true); } catch { }
        }

        static bool Usable(OcrPage p) { return (p.Status == "done" || p.Status == "cancelled") && p.Text.Trim().Length > 0; }

        // ================================================================== xem trang
        void ShowPage()
        {
            int i = pageList.SelectedIndex;
            if (job == null || i < 0 || i >= job.Pages.Count) return;
            var p = job.Pages[i];
            var old = preview.Image;
            preview.Image = null;
            if (old != null) old.Dispose();
            string f = Path.Combine(job.Dir, "preview_" + i + ".jpg");
            if (p.HasPreview && File.Exists(f))
                try { using (var ms = new MemoryStream(File.ReadAllBytes(f))) preview.Image = new Bitmap(ms); } catch { }
            SetText(p.Status == "done" ? p.Text : p.Status == "error" ? "Lỗi: " + p.SpellError : p.Status == "running" ? "Đang xử lý…" : "", p.Status == "done" ? p : null);
            textBox.ReadOnly = p.Status != "done";
        }

        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        const int WM_SETREDRAW = 0x0B;

        void SetText(string text, OcrPage page)
        {
            rendering = true;
            SendMessage(textBox.Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero);
            try
            {
                textBox.Clear();
                textBox.Text = text;
                if (page != null)
                    foreach (var fx in page.Fixes)
                    {
                        if (fx.Start < 0 || fx.End > text.Length || fx.End <= fx.Start) continue;
                        textBox.Select(fx.Start, fx.End - fx.Start);
                        textBox.SelectionBackColor = fx.Applied ? Green : Yellow;
                    }
                textBox.Select(0, 0);
            }
            finally
            {
                SendMessage(textBox.Handle, WM_SETREDRAW, new IntPtr(1), IntPtr.Zero);
                textBox.Invalidate();
                rendering = false;
            }
        }

        OcrPage CurrentPage
        {
            get
            {
                int i = pageList.SelectedIndex;
                return job != null && i >= 0 && i < job.Pages.Count && job.Pages[i].Status == "done" ? job.Pages[i] : null;
            }
        }

        /// <summary>Sửa tay: văn bản trang lấy theo ô chữ; các chỗ tô màu không còn khớp vị trí nên bỏ.</summary>
        void OnTextEdited(object sender, EventArgs e)
        {
            if (rendering) return;
            var p = CurrentPage;
            if (p == null) return;
            p.Text = textBox.Text;
            if (p.Fixes.Count > 0)
            {
                p.Fixes = new List<Fix>();
                int sel = textBox.SelectionStart;
                rendering = true;
                textBox.SelectAll();
                textBox.SelectionBackColor = textBox.BackColor;
                textBox.Select(sel, 0);
                rendering = false;
                pageList.Items[pageList.SelectedIndex] = PageTitle(p);
            }
        }

        void OnTextMouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Right) return;
            var p = CurrentPage;
            var menu = new ContextMenuStrip();
            int at = textBox.GetCharIndexFromPosition(e.Location);
            var fx = p == null ? null : p.Fixes.FirstOrDefault(f => f.Start <= at && at < f.End);
            if (fx != null)
            {
                string shown = p.Text.Substring(fx.Start, fx.End - fx.Start);
                if (!fx.Applied && fx.Right.Length > 0) menu.Items.Add("Sửa thành «" + fx.Right + "»", null, (s, a) => ReplaceFix(p, fx, true));
                if (fx.Applied) menu.Items.Add("Trả lại chữ OCR «" + fx.Wrong + "»", null, (s, a) => ReplaceFix(p, fx, false));
                if (!fx.Applied) menu.Items.Add("Giữ nguyên «" + shown + "» (bỏ tô vàng)", null, (s, a) => { p.Fixes.Remove(fx); RefreshPage(); });
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add("Thêm «" + fx.Wrong + "» vào Từ đúng…", null, (s, a) => OpenDictionary(fx.Wrong, false));
                menu.Items.Add("Thêm «" + fx.Wrong + "» vào Từ sai…", null, (s, a) => OpenDictionary(fx.Wrong + (fx.Right.Length > 0 ? " => " + fx.Right : ""), true));
                menu.Items.Add(new ToolStripSeparator());
            }
            else if (textBox.SelectionLength > 0 && textBox.SelectionLength < 60)
            {
                string sel = textBox.SelectedText.Trim();
                menu.Items.Add("Thêm «" + sel + "» vào Từ đúng…", null, (s, a) => OpenDictionary(sel, false));
                menu.Items.Add("Thêm «" + sel + "» vào Từ sai…", null, (s, a) => OpenDictionary(sel, true));
                menu.Items.Add(new ToolStripSeparator());
            }
            menu.Items.Add("Sao chép", null, (s, a) => textBox.Copy()).Enabled = textBox.SelectionLength > 0;
            menu.Items.Add("Chọn hết", null, (s, a) => textBox.SelectAll());
            menu.Items.Add("Sao chép cả trang", null, (s, a) => { if (textBox.TextLength > 0) Clipboard.SetText(textBox.Text); });
            menu.Show(textBox, e.Location);
        }

        /// <summary>Đổi chỗ tô màu sang gợi ý (useRight) hoặc trả lại chữ OCR; dời vị trí các chỗ phía sau.</summary>
        void ReplaceFix(OcrPage p, Fix fx, bool useRight)
        {
            string piece = useRight ? fx.Right : fx.Wrong;
            int delta = piece.Length - (fx.End - fx.Start);
            p.Text = p.Text.Substring(0, fx.Start) + piece + p.Text.Substring(fx.End);
            foreach (var other in p.Fixes)
                if (other != fx && other.Start >= fx.End) { other.Start += delta; other.End += delta; }
            fx.End = fx.Start + piece.Length;
            fx.Applied = useRight;
            if (!useRight) p.Fixes.Remove(fx);
            RefreshPage();
        }

        void RefreshPage()
        {
            var p = CurrentPage;
            if (p == null) return;
            int scroll = textBox.SelectionStart;
            SetText(p.Text, p);
            textBox.Select(Math.Min(scroll, textBox.TextLength), 0);
            textBox.ScrollToCaret();
            pageList.Items[pageList.SelectedIndex] = PageTitle(p);
        }

        // ================================================================== lưu Word
        void SaveWord(bool nd30)
        {
            if (job == null || !job.Pages.Any(Usable)) return;
            string first = job.Pages.Count > 0 ? job.Pages[0].Source : files.Count > 0 ? files[0] : null;
            using (var dlg = new SaveFileDialog
            {
                Title = nd30 ? "Lưu Word căn chỉnh – " + KieuLabel() : "Lưu Word giữ như bản OCR",
                Filter = "Tài liệu Word (*.docx)|*.docx",
                FileName = (first != null ? Path.GetFileNameWithoutExtension(first) : "ket_qua") + (nd30 ? "" : "_OCR") + ".docx",
                InitialDirectory = first != null ? Path.GetDirectoryName(first) : "",
                OverwritePrompt = true,
            })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    if (nd30) OcrPipeline.BuildNd30(job, dlg.FileName, KieuChoice());
                    else DocxExport.Build(job.Pages.Where(Usable).Select(OcrPipeline.MarkedText).ToList(), dlg.FileName, job.Options.PageBreak);
                }
                catch (IOException ex)
                {
                    MessageBox.Show(this, "Không ghi được file (có thể đang mở trong Word – đóng lại hoặc chọn tên khác).\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Không tạo được file Word: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                lastSaved = dlg.FileName;
                savedLabel.Text = "Đã lưu: " + lastSaved;
                openSaved.Visible = true;
                if (MessageBox.Show(this, "Đã lưu file Word:\n" + lastSaved + "\n\nMở file ngay?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    OpenPath(lastSaved);
            }
        }

        /// <summary>Kiểu văn bản cho «Lưu Word căn chỉnh»: theo ô «File Word»; ô đang là «Giữ như bản OCR» thì tự nhận biết.</summary>
        string KieuChoice() { string v = Value(wordStyleBox); return v == null || v == "plain" ? KieuStore.TuDong : v; }

        string KieuLabel()
        {
            string v = KieuChoice();
            return v == KieuStore.TuDong ? "tự nhận biết kiểu văn bản" : KieuStore.Get(v).Ten;
        }

        void OpenPath(string path)
        {
            if (path == null) return;
            try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
            catch (Exception ex) { MessageBox.Show(this, "Không mở được: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        // ================================================================== từ điển
        void OpenDictionary(string word, bool wrongList = false)
        {
            using (var f = new DictionaryForm(word, wrongList)) f.ShowDialog(this);
        }
    }
}
