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
    /// <summary>Cửa sổ chính: chọn / kéo thả PDF, ảnh → OCR (Tesseract, đọc kỹ, sửa chính tả) → xem, sửa → lưu Word.
    /// Giao diện theo bộ thiết kế «Agribank Modern Workspace» (5400MauBieu): thanh tiêu đề đỏ đô, thanh bên trắng, vùng làm
    /// việc xám nhạt với các thẻ, thanh công cụ dưới chia nhóm.</summary>
    sealed class MainForm : ChromeForm
    {
        static readonly Color Green = Color.FromArgb(0xC6, 0xF6, 0xC1), Yellow = Color.FromArgb(0xFF, 0xF1, 0xA6);

        readonly ListBox fileList = new ListBox();
        readonly Dictionary<string, string> pagesOf = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        readonly ComboBox langBox = new ComboBox(), psmBox = new ComboBox(), carefulBox = new ComboBox(), wordStyleBox = new ComboBox();
        readonly TextBox pagesBox = new TextBox();
        readonly UiToggle joinLines = new UiToggle("Nối dòng bị ngắt trong đoạn"), tablesBox = new UiToggle("Dựng lại bảng kẻ khung"),
            pageBreak = new UiToggle("Ngắt trang Word giữa các trang"), spellBox = new UiToggle("Sửa chính tả bằng AI");
        readonly UiButton startBtn = new UiButton("Bắt đầu OCR", UiKind.Primary, Theme.IcoPlay), stopBtn = new UiButton("Dừng", UiKind.Secondary, Theme.IcoStop),
            saveNd30Btn = new UiButton("Word căn chỉnh", WordLink.Active ? UiKind.Secondary : UiKind.Primary, Theme.IcoSave), saveWordBtn = new UiButton("Word thường", UiKind.Secondary, Theme.IcoWord), saveExcelBtn = new UiButton("Excel", UiKind.Secondary, Theme.IcoTable),
            openFileBtn = new UiButton("Mở file", UiKind.Secondary, Theme.IcoOpen), openDirBtn = new UiButton("Thư mục", UiKind.Secondary, Theme.IcoFolder),
            copyBtn = new UiButton("Sao chép", UiKind.Secondary, Theme.IcoCopy),
            toWordBtn = new UiButton("Đưa vào Word", UiKind.Primary, Theme.IcoWord), insertBtn = new UiButton("Chèn tại con trỏ", UiKind.Secondary, Theme.IcoEdit);
        readonly bool fromWord = WordLink.Active;        // mở từ add-in Word
        readonly UiProgress progress = new UiProgress();
        readonly Label statusLabel = new Label(), detailLabel = new Label(), savedLabel = new Label(), fileCount = new Label(), engineNote = new Label();
        readonly ListBox pageList = new ListBox();
        readonly PictureBox preview = new PictureBox();
        readonly RichTextBox textBox = new RichTextBox();
        readonly ToolTip tips = new ToolTip();
        readonly System.Windows.Forms.Timer ticker = new System.Windows.Forms.Timer { Interval = 300 };
        readonly Card emptyCard = new Card(), resultCard = new Card(), statusCard = new Card();
        readonly Panel jobView = new Panel(), dropHint = new Panel();

        OcrJob job;
        Thread worker;
        bool rendering;
        string lastSaved;
        readonly List<string> files = new List<string>();
        // file đã OCR xong (mọi trang): bấm Bắt đầu chỉ chạy file chưa OCR; thêm file mới thì các file này tự rời danh sách
        readonly HashSet<string> doneFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        static string Version
        {
            get { var v = typeof(MainForm).Assembly.GetName().Version; return v.Major + "." + v.Minor + "." + v.Build; }
        }

        public MainForm(IEnumerable<string> initialFiles = null)
        {
            Text = "OCR tiếng Việt — Nhận dạng PDF / ảnh thành Word, Excel · HNA Soft";
            TitleIcon = Theme.IcoDoc;
            ClientSize = new Size(Theme.S(1280), Theme.S(800));
            MinimumSize = new Size(Theme.S(1000), Theme.S(620));
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            AllowDrop = true;
            DragEnter += OnDragEnter;
            DragDrop += OnDragDrop;

            BuildLayout();
            AddTitleAction("Giới thiệu", Theme.IcoInfo, (s, e) => { using (var f = new AboutForm()) f.ShowDialog(this); });
            LoadOptions();
            UpdateFileCount();
            if (initialFiles != null) AddFiles(initialFiles);
            ticker.Tick += (s, e) => UpdateStatus();
            if (fromWord) LinkWord();
            FormClosing += OnClosing;
            ThreadPool.QueueUserWorkItem(_ => OcrTemp.Sweep());      // ảnh trang của lần chạy trước bị tắt ngang
        }

        // ================================================================== bố cục
        void BuildLayout()
        {
            var workspace = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg, Padding = new Padding(Theme.S(12)) };
            var sidebar = BuildSidebar();
            Body.Controls.Add(workspace);
            Body.Controls.Add(sidebar);
            foreach (Control c in new Control[] { workspace, Body }) { c.AllowDrop = true; c.DragEnter += OnDragEnter; c.DragDrop += OnDragDrop; }

            BuildEmptyState();
            BuildJobView();
            workspace.Controls.Add(jobView);
            workspace.Controls.Add(emptyCard);
            jobView.Visible = false;
        }

        Panel BuildSidebar()
        {
            var side = new Panel { Dock = DockStyle.Left, Width = Theme.S(340), BackColor = Theme.Surface };
            side.Paint += (s, e) => { using (var p = new Pen(Theme.Border)) e.Graphics.DrawLine(p, side.Width - 1, 0, side.Width - 1, side.Height); };

            // tên app, phiên bản (như «5400MauBieu / Phiên bản» ở thanh bên)
            var brand = new Panel { Dock = DockStyle.Top, Height = Theme.S(62), BackColor = Theme.Surface };
            brand.Paint += (s, e) =>
            {
                var g = e.Graphics;
                Theme.DrawLogo(g, new Rectangle(Theme.S(14), Theme.S(12), Theme.S(36), Theme.S(36)));
                TextRenderer.DrawText(g, "OCR tiếng Việt", Theme.Brand, new Point(Theme.S(56), Theme.S(10)), Theme.Primary);
                TextRenderer.DrawText(g, "HNA Soft · Phiên bản: " + Version, Theme.Caption, new Point(Theme.S(57), Theme.S(34)), Theme.Text2);
                using (var p = new Pen(Theme.Border)) g.DrawLine(p, Theme.S(16), brand.Height - 1, side.Width - Theme.S(17), brand.Height - 1);
            };

            // nút chạy ở cuối thanh bên (như nút «Tìm kiếm mẫu biểu»)
            var bottom = new Panel { Dock = DockStyle.Bottom, Height = Theme.S(96), BackColor = Theme.Surface, Padding = new Padding(Theme.S(12), Theme.S(12), Theme.S(12), Theme.S(8)) };
            bottom.Paint += (s, e) => { using (var p = new Pen(Theme.Border)) e.Graphics.DrawLine(p, 0, 0, bottom.Width, 0); };
            startBtn.Height = Theme.S(40);
            startBtn.Click += (s, e) => StartJob();
            stopBtn.Height = Theme.S(40);
            stopBtn.Enabled = false;
            stopBtn.Click += (s, e) => { if (job != null) { job.Cancel = true; stopBtn.Enabled = false; } };
            var runRow = new TableLayoutPanel { Dock = DockStyle.Top, Height = Theme.S(40), ColumnCount = 2, BackColor = Theme.Surface, Margin = new Padding(0) };
            runRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            runRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Theme.S(96)));
            startBtn.Dock = DockStyle.Fill; startBtn.Margin = new Padding(0, 0, Theme.S(8), 0);
            stopBtn.Dock = DockStyle.Fill; stopBtn.Margin = new Padding(0);
            runRow.Controls.Add(startBtn, 0, 0);
            runRow.Controls.Add(stopBtn, 1, 0);
            engineNote.Dock = DockStyle.Bottom; engineNote.Height = Theme.S(24); engineNote.ForeColor = Theme.Text2; engineNote.Font = Theme.Caption;
            engineNote.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(engineNote);
            bottom.Controls.Add(runRow);
            AcceptButton = startBtn;

            // phần giữa cuộn được: tệp + tuỳ chọn
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Theme.Surface, Padding = new Padding(Theme.S(16), Theme.S(4), Theme.S(14), Theme.S(8)) };
            var col = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, BackColor = Theme.Surface };
            col.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            scroll.Controls.Add(col);
            Action<Control> add = c => { c.Dock = DockStyle.Fill; col.Controls.Add(c); };

            var head = new Panel { Height = Theme.S(34), BackColor = Theme.Surface, Margin = new Padding(0, Theme.S(6), 0, 0) };
            head.Paint += (s, e) => TextRenderer.DrawText(e.Graphics, "Tệp cần OCR", Theme.Semibold, new Point(0, Theme.S(10)), Theme.Text);
            fileCount.AutoSize = true; fileCount.ForeColor = Theme.Text2; fileCount.Font = Theme.Caption; fileCount.Location = new Point(Theme.S(96), Theme.S(12));
            head.Controls.Add(fileCount);
            add(head);

            var listFrame = new Panel { Height = Theme.S(128), BackColor = Theme.Border, Padding = new Padding(1), Margin = new Padding(0, 0, 0, Theme.S(8)) };
            fileList.Dock = DockStyle.Fill;
            fileList.BorderStyle = BorderStyle.None;
            fileList.IntegralHeight = false;
            fileList.SelectionMode = SelectionMode.MultiExtended;
            fileList.DrawMode = DrawMode.OwnerDrawFixed;
            fileList.ItemHeight = Theme.S(30);
            fileList.BackColor = Theme.Surface;
            fileList.DrawItem += DrawFileItem;
            fileList.AllowDrop = true;
            fileList.DragEnter += OnDragEnter;
            fileList.DragDrop += OnDragDrop;
            fileList.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) RemoveSelected(); };
            fileList.MouseMove += (s, e) =>
            {
                int i = fileList.IndexFromPoint(e.Location);
                string tip = i >= 0 && i < files.Count ? files[i] + (doneFiles.Contains(files[i]) ? "\nĐã OCR xong – bấm Bắt đầu sẽ không chạy lại file này" : "") : "";
                if (tips.GetToolTip(fileList) != tip) tips.SetToolTip(fileList, tip);
            };
            dropHint.Dock = DockStyle.Fill;
            dropHint.BackColor = Theme.Surface;
            dropHint.Cursor = Cursors.Hand;
            dropHint.Paint += (s, e) =>
            {
                var g = e.Graphics; int w = dropHint.Width, h = dropHint.Height;
                using (var p = new Pen(Theme.BorderStrong) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash })
                    g.DrawRectangle(p, Theme.S(6), Theme.S(6), w - Theme.S(13), h - Theme.S(13));
                Theme.DrawIcon(g, "\uE898", new Rectangle(0, h / 2 - Theme.S(30), w, Theme.S(26)), Theme.Text2, 14f);
                TextRenderer.DrawText(g, "Kéo thả file PDF / ảnh vào đây", Theme.Label, new Rectangle(0, h / 2, w, Theme.S(18)), Theme.Text2, TextFormatFlags.HorizontalCenter);
                TextRenderer.DrawText(g, "hoặc bấm để chọn file", Theme.Caption, new Rectangle(0, h / 2 + Theme.S(18), w, Theme.S(18)), Theme.Disabled, TextFormatFlags.HorizontalCenter);
            };
            dropHint.Click += (s, e) => BrowseFiles();
            dropHint.AllowDrop = true; dropHint.DragEnter += OnDragEnter; dropHint.DragDrop += OnDragDrop;
            listFrame.Controls.Add(dropHint);
            listFrame.Controls.Add(fileList);
            add(listFrame);

            var fileBtns = new FlowLayoutPanel { AutoSize = true, WrapContents = false, BackColor = Theme.Surface, Margin = new Padding(0) };
            var addBtn = new UiButton("Thêm file…", UiKind.Secondary, Theme.IcoAdd);
            addBtn.Click += (s, e) => BrowseFiles();
            var remBtn = new UiButton("", UiKind.Ghost, Theme.IcoDelete) { Width = Theme.S(34) };
            remBtn.Click += (s, e) => RemoveSelected();
            tips.SetToolTip(remBtn, "Bỏ các file đang chọn khỏi danh sách (phím Delete)");
            var clrBtn = new UiButton("", UiKind.Ghost, Theme.IcoClear) { Width = Theme.S(34) };
            clrBtn.Click += (s, e) => { files.Clear(); doneFiles.Clear(); fileList.Items.Clear(); UpdateFileCount(); };
            tips.SetToolTip(clrBtn, "Bỏ hết các file trong danh sách");
            fileBtns.Controls.AddRange(new Control[] { addBtn, remBtn, clrBtn });
            col.Controls.Add(fileBtns);

            add(Theme.Section("Tuỳ chọn"));
            var grid = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, BackColor = Theme.Surface, Margin = new Padding(0) };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Theme.S(98)));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (var kv in new[]
            {
                new KeyValuePair<string, Control>("Dữ liệu", langBox), new KeyValuePair<string, Control>("Bố cục trang", psmBox),
                new KeyValuePair<string, Control>("Đọc kỹ", carefulBox), new KeyValuePair<string, Control>("Trang PDF", pagesBox),
                new KeyValuePair<string, Control>("File lưu", wordStyleBox),
            })
            {
                grid.Controls.Add(new Label { Text = kv.Key, AutoSize = true, ForeColor = Theme.Text2, Font = Theme.Label, Anchor = AnchorStyles.Left, Margin = new Padding(0, Theme.S(4), Theme.S(4), Theme.S(4)) });
                kv.Value.Dock = DockStyle.Fill;
                kv.Value.Margin = new Padding(0, Theme.S(3), 0, Theme.S(3));
                grid.Controls.Add(kv.Value);
            }
            add(grid);
            pagesBox.Text = "";
            SetCue(pagesBox, "tất cả – hoặc vd 1-3,5");
            foreach (var c in new[] { langBox, psmBox, carefulBox, wordStyleBox }) Theme.Style(c);
            Theme.Style(pagesBox);
            tips.SetToolTip(wordStyleBox, "File app lưu khi OCR xong. Word căn chỉnh theo thể thức văn bản, «Tự nhận biết»: chọn kiểu theo phần đầu từng văn bản (quốc hiệu, tên cơ quan).");
            tips.SetToolTip(pagesBox, "Để trống = tất cả. Ví dụ: 1-3,5");
            tips.SetToolTip(carefulBox, "Đọc trang nhiều lần rồi bỏ phiếu từng từ; chỗ các lần đọc không khớp được tô vàng.");
            tips.SetToolTip(tablesBox, "Tìm bảng có kẻ khung trên trang, xếp chữ vào từng ô rồi dựng lại thành bảng Word (kể cả ô gộp). Bảng không kẻ khung vẫn ra dòng chữ.");
            var gap = new Panel { Height = Theme.S(6), BackColor = Theme.Surface };
            add(gap);
            foreach (var t in new[] { joinLines, tablesBox, pageBreak, spellBox }) add(t);
            tips.SetToolTip(spellBox, "Tự sửa chỗ chắc chắn (tô xanh), tô vàng chỗ cần xem lại.");

            var links = new FlowLayoutPanel { AutoSize = true, WrapContents = true, BackColor = Theme.Surface, Margin = new Padding(0, Theme.S(4), 0, 0) };
            var kieuBtn = new UiButton("Cài đặt thể thức", UiKind.Secondary, Theme.IcoSettings);
            kieuBtn.Click += (s, e) => OpenKieu();
            tips.SetToolTip(kieuBtn, "Quy chuẩn thể thức cho Word căn chỉnh: NĐ 30, Đảng, Đoàn, Công đoàn… và quy chuẩn tự tạo (dùng chung với add-in Word)");
            var dictBtn = new UiButton("Từ điển", UiKind.Secondary, Theme.IcoBook);
            dictBtn.Click += (s, e) => OpenDictionary(null);
            tips.SetToolTip(dictBtn, "Quản lý từ đúng / từ sai cho bước sửa chính tả");
            links.Controls.Add(kieuBtn);
            links.Controls.Add(dictBtn);
            col.Controls.Add(links);

            side.Controls.Add(scroll);
            side.Controls.Add(bottom);
            side.Controls.Add(brand);
            return side;
        }

        /// <summary>Màn hình trống (như SCREEN-01): biểu tượng, tiêu đề, mô tả, ba bước, nút chính.</summary>
        void BuildEmptyState()
        {
            emptyCard.Dock = DockStyle.Fill;
            var inner = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, BackColor = Theme.Surface, Anchor = AnchorStyles.None };
            Action<Control> add = c => { c.Anchor = AnchorStyles.None; inner.Controls.Add(c); };
            var tile = new Panel { Size = new Size(Theme.S(56), Theme.S(56)), BackColor = Theme.Surface, Margin = new Padding(0, 0, 0, Theme.S(14)) };
            tile.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (var path = Theme.Round(new Rectangle(0, 0, tile.Width - 1, tile.Height - 1), Theme.S(10)))
                using (var b = new SolidBrush(Theme.Selection)) e.Graphics.FillPath(b, path);
                Theme.DrawIcon(e.Graphics, Theme.IcoDoc, new Rectangle(0, 0, tile.Width, tile.Height), Theme.Primary, 18f);
            };
            add(tile);
            add(new Label { Text = "Chưa có văn bản nào", AutoSize = true, Font = Theme.ScreenTitle, ForeColor = Theme.Text, Margin = new Padding(0, 0, 0, Theme.S(8)) });
            add(new Label
            {
                Text = "Đưa file PDF hoặc ảnh văn bản vào, app nhận dạng chữ tiếng Việt, sửa chính tả\r\nrồi lưu thành file Word – giữ bảng biểu, căn chỉnh theo thể thức văn bản.",
                AutoSize = true, Font = Theme.Body, ForeColor = Theme.Text2, TextAlign = ContentAlignment.MiddleCenter, Margin = new Padding(0, 0, 0, Theme.S(14)),
            });
            var steps = new Label
            {
                Text = "1.  Kéo thả file PDF / ảnh vào cửa sổ, hoặc bấm «Chọn file».\r\n" +
                       "2.  Chọn tuỳ chọn ở thanh bên trái (mặc định đã hợp với văn bản Agribank).\r\n" +
                       "3.  Bấm «Bắt đầu OCR», xem lại chữ tô xanh / vàng rồi lưu Word.",
                AutoSize = true, Font = Theme.Body, ForeColor = Theme.Text, BackColor = Theme.Surface2,
                Padding = new Padding(Theme.S(22), Theme.S(14), Theme.S(22), Theme.S(14)), Margin = new Padding(0, 0, 0, Theme.S(16)),
            };
            add(steps);
            var btns = new FlowLayoutPanel { AutoSize = true, WrapContents = false, BackColor = Theme.Surface, Margin = new Padding(0, 0, 0, Theme.S(12)) };
            var pick = new UiButton("Chọn file PDF / ảnh", UiKind.Primary, Theme.IcoFolder);
            pick.Click += (s, e) => BrowseFiles();
            var kieu = new UiButton("Cài đặt thể thức", UiKind.Secondary, Theme.IcoSettings);
            kieu.Click += (s, e) => OpenKieu();
            var dict = new UiButton("Từ điển", UiKind.Secondary, Theme.IcoBook);
            dict.Click += (s, e) => OpenDictionary(null);
            btns.Controls.AddRange(new Control[] { pick, kieu, dict });
            add(btns);
            add(new Label { Text = "HNA Soft · Phiên bản " + Version + " · chạy hoàn toàn trên máy, không gửi dữ liệu ra ngoài", AutoSize = true, Font = Theme.Caption, ForeColor = Theme.Text2 });
            emptyCard.Controls.Add(inner);
            emptyCard.Resize += (s, e) => inner.Location = new Point(Math.Max(0, (emptyCard.Width - inner.Width) / 2), Math.Max(0, (emptyCard.Height - inner.Height) / 2 - Theme.S(20)));
            inner.SizeChanged += (s, e) => inner.Location = new Point(Math.Max(0, (emptyCard.Width - inner.Width) / 2), Math.Max(0, (emptyCard.Height - inner.Height) / 2 - Theme.S(20)));
            emptyCard.AllowDrop = true; emptyCard.DragEnter += OnDragEnter; emptyCard.DragDrop += OnDragDrop;
        }

        /// <summary>Vùng kết quả (như SCREEN-02): thẻ tiến độ, thẻ trang | ảnh | văn bản, thanh công cụ dưới chia nhóm.</summary>
        void BuildJobView()
        {
            jobView.Dock = DockStyle.Fill;
            jobView.BackColor = Theme.Bg;

            statusCard.Dock = DockStyle.Top;
            statusCard.Height = Theme.S(70);
            statusLabel.AutoSize = false; statusLabel.Font = Theme.Semibold; statusLabel.ForeColor = Theme.Text; statusLabel.BackColor = Theme.Surface;
            statusLabel.SetBounds(Theme.S(16), Theme.S(12), Theme.S(600), Theme.S(22));
            statusLabel.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;
            detailLabel.AutoSize = false; detailLabel.Font = Theme.Caption; detailLabel.ForeColor = Theme.Text2; detailLabel.BackColor = Theme.Surface;
            detailLabel.TextAlign = ContentAlignment.MiddleRight;
            detailLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            progress.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            statusCard.Controls.Add(statusLabel);
            statusCard.Controls.Add(detailLabel);
            statusCard.Controls.Add(progress);
            statusCard.Resize += (s, e) =>
            {
                statusLabel.Width = statusCard.Width - Theme.S(260);
                detailLabel.SetBounds(statusCard.Width - Theme.S(236), Theme.S(12), Theme.S(220), Theme.S(22));
                progress.SetBounds(Theme.S(16), Theme.S(44), statusCard.Width - Theme.S(32), Theme.S(6));
            };

            // thanh công cụ dưới: các nhóm có nhãn
            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, WrapContents = true, BackColor = Theme.Bg, Padding = new Padding(0, Theme.S(10), 0, 0) };
            var gWord = new ToolGroup("Word đang mở", Theme.IcoWord);
            gWord.Add(toWordBtn); gWord.Add(insertBtn);
            toWordBtn.Click += (s, e) => GiveToWord(false);
            insertBtn.Click += (s, e) => GiveToWord(true);
            tips.SetToolTip(toWordBtn, "Mở kết quả thành tài liệu mới trong Word, căn chỉnh theo quy chuẩn ở ô «File lưu»");
            tips.SetToolTip(insertBtn, "Chèn nội dung (như bản OCR) vào chỗ con trỏ trong tài liệu Word đang mở");
            var gSave = new ToolGroup(fromWord ? "Lưu ra tệp" : "Lưu kết quả", Theme.IcoSave);
            gSave.Add(saveNd30Btn); gSave.Add(saveWordBtn); gSave.Add(saveExcelBtn);
            saveNd30Btn.Click += (s, e) => SaveWord(true);
            saveWordBtn.Click += (s, e) => SaveWord(false);
            saveExcelBtn.Click += (s, e) => SaveExcel();
            tips.SetToolTip(saveWordBtn, "Giữ như bản OCR, không căn chỉnh theo thể thức");
            tips.SetToolTip(copyBtn, "Sao chép chữ của trang đang xem");
            tips.SetToolTip(saveExcelBtn, "Cả văn bản trên một trang tính, chữ và bảng đúng thứ tự, căn chỉnh như file Word; số tiền, phần trăm, ngày trong bảng tính được");
            var gText = new ToolGroup("Văn bản", Theme.IcoEdit);
            gText.Add(copyBtn);
            copyBtn.Click += (s, e) => CopyPage();
            var gFile = new ToolGroup("Tệp đã lưu", Theme.IcoFolder);
            gFile.Add(openFileBtn); gFile.Add(openDirBtn);
            openFileBtn.Click += (s, e) => OpenPath(lastSaved);
            openDirBtn.Click += (s, e) => { if (lastSaved != null) Process.Start("explorer.exe", "/select,\"" + lastSaved + "\""); };
            foreach (var b in new[] { saveNd30Btn, saveWordBtn, saveExcelBtn, openFileBtn, openDirBtn, copyBtn, toWordBtn, insertBtn }) b.Enabled = false;
            savedLabel.AutoSize = true; savedLabel.Font = Theme.Caption; savedLabel.ForeColor = Theme.Text2; savedLabel.BackColor = Theme.Surface;
            savedLabel.Margin = new Padding(Theme.S(4), Theme.S(8), Theme.S(8), 0);
            savedLabel.MaximumSize = new Size(Theme.S(260), 0);
            savedLabel.Text = "Chưa lưu";
            gFile.Add(savedLabel);
            toolbar.Controls.AddRange(fromWord ? new Control[] { gWord, gSave, gText } : new Control[] { gSave, gText, gFile });

            resultCard.Dock = DockStyle.Fill;
            resultCard.UseHeader("Kết quả", null, Theme.IcoPage);
            resultCard.Legend = new List<KeyValuePair<Color, string>>
            {
                new KeyValuePair<Color, string>(Green, "đã tự sửa"), new KeyValuePair<Color, string>(Yellow, "cần xem lại – chuột phải để sửa"),
            };
            var results = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, SplitterWidth = Theme.S(5), BackColor = Theme.Border };
            results.Panel1.BackColor = results.Panel2.BackColor = Theme.Surface;
            pageList.Dock = DockStyle.Fill;
            pageList.BorderStyle = BorderStyle.None;
            pageList.IntegralHeight = false;
            pageList.DrawMode = DrawMode.OwnerDrawFixed;
            pageList.ItemHeight = Theme.S(34);
            pageList.DrawItem += DrawPageItem;
            pageList.SelectedIndexChanged += (s, e) => ShowPage();
            results.Panel1.Padding = new Padding(Theme.S(6));
            results.Panel1.Controls.Add(pageList);
            var view = new SplitContainer { Dock = DockStyle.Fill, SplitterWidth = Theme.S(5), BackColor = Theme.Border };
            view.Panel1.BackColor = view.Panel2.BackColor = Theme.Surface;
            preview.Dock = DockStyle.Fill;
            preview.SizeMode = PictureBoxSizeMode.Zoom;
            preview.BackColor = Theme.Surface2;
            view.Panel1.Controls.Add(preview);
            textBox.Dock = DockStyle.Fill;
            textBox.BorderStyle = BorderStyle.None;
            textBox.Font = new Font("Consolas", 10.5f);
            textBox.ForeColor = Theme.Text;
            textBox.HideSelection = false;
            textBox.DetectUrls = false;
            textBox.TextChanged += OnTextEdited;
            textBox.MouseUp += OnTextMouseUp;
            view.Panel2.Padding = new Padding(Theme.S(10), Theme.S(8), Theme.S(4), Theme.S(4));
            view.Panel2.Controls.Add(textBox);
            results.Panel2.Controls.Add(view);
            resultCard.Controls.Add(results);
            resultCard.VisibleChanged += (s, e) =>
            {
                if (!resultCard.Visible || results.Width < Theme.S(400)) return;
                results.SplitterDistance = Theme.S(220);
                view.SplitterDistance = (int)(view.Width * 0.44);
            };

            var spacer = new Panel { Dock = DockStyle.Top, Height = Theme.S(10), BackColor = Theme.Bg };
            jobView.Controls.Add(resultCard);
            jobView.Controls.Add(spacer);
            jobView.Controls.Add(statusCard);
            jobView.Controls.Add(toolbar);
        }

        void DrawFileItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= files.Count) return;
            string f = files[e.Index];
            bool sel = (e.State & DrawItemState.Selected) != 0, done = doneFiles.Contains(f);
            var g = e.Graphics;
            using (var b = new SolidBrush(sel ? Theme.Selection : Theme.Surface)) g.FillRectangle(b, e.Bounds);
            var r = e.Bounds;
            string ext = Path.GetExtension(f).ToLowerInvariant();
            Color ic = done ? Theme.Ok : ext == ".pdf" ? Theme.Primary : Theme.Info;
            Theme.DrawIcon(g, done ? Theme.IcoCheck : ext == ".pdf" ? Theme.IcoDoc : Theme.IcoPicture, new Rectangle(r.X + Theme.S(8), r.Y, Theme.S(18), r.Height), ic, 10f);
            string pages = pagesOf.ContainsKey(f) ? pagesOf[f] + " tr" : "";
            int pw = TextRenderer.MeasureText(pages, Theme.Caption).Width;
            TextRenderer.DrawText(g, Path.GetFileName(f), Theme.Label, new Rectangle(r.X + Theme.S(32), r.Y, r.Width - Theme.S(44) - pw, r.Height),
                done ? Theme.Text2 : sel ? Theme.SelectionText : Theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(g, pages, Theme.Caption, new Rectangle(r.Right - pw - Theme.S(10), r.Y, pw + 4, r.Height), Theme.Text2, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
        }

        void DrawPageItem(object sender, DrawItemEventArgs e)
        {
            if (job == null || e.Index < 0 || e.Index >= job.Pages.Count) return;
            var p = job.Pages[e.Index];
            bool sel = (e.State & DrawItemState.Selected) != 0;
            var g = e.Graphics;
            var r = e.Bounds;
            using (var b = new SolidBrush(Theme.Surface)) g.FillRectangle(b, r);
            if (sel)
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (var path = Theme.Round(new Rectangle(r.X, r.Y + 1, r.Width - 1, r.Height - 2), Theme.S(6)))
                using (var b = new SolidBrush(Theme.Selection)) g.FillPath(b, path);
            }
            string glyph; Color col;
            switch (p.Status)
            {
                case "done": glyph = Theme.IcoCheck; col = Theme.Ok; break;
                case "error": glyph = Theme.IcoClose; col = Theme.Error; break;
                case "running": glyph = ""; col = Theme.Warn; break;
                case "cancelled": glyph = ""; col = Theme.Text2; break;
                default: glyph = ""; col = Theme.Disabled; break;
            }
            Theme.DrawIcon(g, glyph, new Rectangle(r.X + Theme.S(6), r.Y, Theme.S(16), r.Height), col, 9f);
            int nFix = p.Fixes.Count(f => f.Applied), nReview = p.Fixes.Count(f => !f.Applied);
            string note = nFix + nReview > 0 ? "sửa " + nFix + " · xem " + nReview : p.Status == "running" ? "đang xử lý…" : "";
            int top = r.Y + Theme.S(2);
            TextRenderer.DrawText(g, p.Label, Theme.Label, new Rectangle(r.X + Theme.S(28), top, r.Width - Theme.S(32), Theme.S(17)),
                sel ? Theme.SelectionText : Theme.Text, TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(g, note, Theme.Caption, new Rectangle(r.X + Theme.S(28), top + Theme.S(15), r.Width - Theme.S(32), Theme.S(16)),
                nReview > 0 ? Theme.Warn : Theme.Text2, TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, string l);

        /// <summary>Chữ gợi ý mờ trong ô nhập (EM_SETCUEBANNER).</summary>
        static void SetCue(TextBox t, string cue)
        {
            if (t.IsHandleCreated) SendMessage(t.Handle, 0x1501, new IntPtr(1), cue);
            else t.HandleCreated += (s, e) => SendMessage(t.Handle, 0x1501, new IntPtr(1), cue);
        }

        void UpdateFileCount()
        {
            int todo = files.Count(f => !doneFiles.Contains(f));
            dropHint.Visible = files.Count == 0;
            if (dropHint.Visible) dropHint.BringToFront();
            fileCount.Text = files.Count == 0 ? "" : files.Count + " tệp" + (doneFiles.Count > 0 ? " · " + todo + " chưa OCR" : "");
            fileList.Invalidate();
        }

        int Scale(int px) { return Theme.S(px); }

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
            carefulBox.Items.AddRange(new object[] { new Item("auto", "Tự động (khi bản quét mờ)"), new Item("on", "Luôn đọc kỹ"), new Item("off", "Tắt") });
            carefulBox.SelectedIndex = 0;
            FillWordStyles(KieuStore.TuDong);
            foreach (var c in new[] { langBox, psmBox, carefulBox, wordStyleBox }) Theme.FitDropDown(c, tips);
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
                engineNote.Text = "Không chạy được Tesseract: " + tessNote;
                engineNote.ForeColor = Theme.Error;
                startBtn.Enabled = false;
            }
            else engineNote.Text = "● Tesseract sẵn sàng" + (spellOk ? " · sửa chính tả sẵn sàng" : " · không có sửa chính tả");
            tips.SetToolTip(engineNote, engineNote.Text);
        }

        /// <summary>«File lưu»: Word căn chỉnh tự nhận biết kiểu, căn chỉnh theo từng kiểu văn bản, hoặc giữ như bản OCR; Excel.</summary>
        void FillWordStyles(string select)
        {
            wordStyleBox.Items.Clear();
            wordStyleBox.Items.Add(new Item(KieuStore.TuDong, "Tự nhận biết kiểu văn bản"));
            try
            {
                foreach (var k in KieuStore.All()) wordStyleBox.Items.Add(new Item(k.Id, k.Ten + (k.CoSan ? "" : " (tự tạo)")));
            }
            catch (Exception ex) { tips.SetToolTip(wordStyleBox, "Không đọc được kiểu văn bản: " + ex.Message); }
            wordStyleBox.Items.Add(new Item("plain", "Giữ như bản OCR (không căn chỉnh)"));
            wordStyleBox.Items.Add(new Item("excel", "Excel – chữ và bảng như bản Word"));
            SelectValue(wordStyleBox, select);
            Theme.FitDropDown(wordStyleBox);
        }

        void OpenKieu()
        {
            string cur = Value(wordStyleBox);
            KieuWindow.Open(Handle, cur == KieuStore.TuDong || cur == "plain" || cur == "excel" ? KieuStore.FallbackId : cur);
            FillWordStyles(cur);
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
            UpdateFileCount();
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
                pagesOf[p] = pages;
                fileList.Items.Add(Path.GetFileName(p));
            }
            UpdateFileCount();
            if (skipped.Count > 0)
                MessageBox.Show(this, "Bỏ qua (không phải PDF / ảnh, hoặc không đọc được):\n" + string.Join("\n", skipped.Take(15)), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        void RemoveSelected()
        {
            foreach (int i in fileList.SelectedIndices.Cast<int>().OrderByDescending(i => i).ToList()) { doneFiles.Remove(files[i]); files.RemoveAt(i); fileList.Items.RemoveAt(i); }
            UpdateFileCount();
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
            j.Dir = OcrTemp.JobDir(j.Id);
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
            // Ảnh xem trước của lần OCR trước: không còn ai đọc (danh sách trang đổi sang lần mới) hay ghi (luồng OCR cũ đã xong – Busy).
            if (job != null) OcrTemp.Remove(job.Dir);
            job = j;
            pageList.Items.Clear();
            foreach (var p in j.Pages) pageList.Items.Add(PageTitle(p));
            preview.Image = null;
            SetText("", null);
            progress.Maximum = j.Pages.Count;
            progress.Value = 0;
            progress.Done = false;
            emptyCard.Visible = false;
            jobView.Visible = true;
            resultCard.UseHeader("Kết quả", j.Pages.Count + " trang", Theme.IcoPage);
            detailLabel.Text = "";
            detailLabel.ForeColor = Theme.Text2;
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
            pageList.Invalidate();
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
            if (job.Started.HasValue) detailLabel.Text = "Thời gian: " + (DateTime.UtcNow - job.Started.Value).TotalSeconds.ToString("0") + " giây";
            pageList.Invalidate();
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
            pageList.Invalidate();
            progress.Done = j.Status == "done";
            progress.Value = progress.Maximum;
            detailLabel.Text = j.Status == "done" ? "✔ Hoàn tất" : j.Status == "cancelled" ? "Đã dừng" : "Lỗi";
            detailLabel.ForeColor = j.Status == "done" ? Theme.Ok : j.Status == "cancelled" ? Theme.Warn : Theme.Error;
            int nFix = j.Pages.Sum(p => p.Fixes.Count(f => f.Applied)), nReview = j.Pages.Sum(p => p.Fixes.Count(f => !f.Applied));
            resultCard.UseHeader("Kết quả", j.Pages.Count + " trang" + (nFix + nReview > 0 ? " · tự sửa " + nFix + ", cần xem " + nReview : ""), Theme.IcoPage);
            foreach (var g in j.Pages.GroupBy(p => p.Source, StringComparer.OrdinalIgnoreCase))   // file đọc xong mọi trang
                if (g.All(p => p.Status == "done")) doneFiles.Add(g.Key);
            RefreshFileMarks();
            bool any = j.Pages.Any(Usable);
            saveNd30Btn.Enabled = saveWordBtn.Enabled = saveExcelBtn.Enabled = copyBtn.Enabled = any;
            toWordBtn.Enabled = insertBtn.Enabled = any && WordLink.Active;
            if (WordLink.Active) { if (any) statusLabel.Text += " Xem lại chữ tô màu rồi bấm «Đưa vào Word»."; }
            else if (any && j.Status == "done") { if (Value(wordStyleBox) == "excel") SaveExcel(); else SaveWord(Value(wordStyleBox) != "plain"); }
        }

        /// <summary>Đánh dấu file đã OCR xong trong danh sách: biểu tượng ✓ xanh, chữ xám (vẽ trong DrawFileItem).</summary>
        void RefreshFileMarks() { UpdateFileCount(); }

        void SetBusy(bool busy)
        {
            startBtn.Enabled = !busy;
            stopBtn.Enabled = busy;
            fileList.Enabled = !busy;
            if (busy) { saveNd30Btn.Enabled = saveWordBtn.Enabled = saveExcelBtn.Enabled = copyBtn.Enabled = toWordBtn.Enabled = insertBtn.Enabled = false; statusLabel.Text = "Đang bắt đầu…"; }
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
            if (job != null) OcrTemp.Remove(job.Dir);
            OcrTemp.Sweep();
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
            menu.Items.Add("Sao chép cả trang", null, (s, a) => CopyPage());
            menu.Show(textBox, e.Location);
        }

        void CopyPage()
        {
            if (textBox.TextLength == 0) return;
            string error = KieuUI.BoNhoTam.Chep(textBox.Text);
            if (error == null) statusLabel.Text = "Đã sao chép chữ của trang đang xem.";
            else MessageBox.Show(this, error, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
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

        // ================================================================== giao cho Word (mở từ add-in)
        void LinkWord()
        {
            Text = "OCR tiếng Việt — HNA Văn bản cho Word · HNA Soft";
            WordLink.Show += () => Ui(() => { if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal; Activate(); });
            WordLink.Closed += () => Ui(() => { toWordBtn.Enabled = insertBtn.Enabled = false; tips.SetToolTip(toWordBtn, "Word đã đóng – dùng «Lưu ra tệp»"); });
            WordLink.Result += error => Ui(() =>
            {
                statusLabel.Text = error.Length == 0 ? "Đã đưa vào Word." : "Word không nhận được: " + error;
                toWordBtn.Enabled = insertBtn.Enabled = WordLink.Active && !Busy;
            });
        }

        void Ui(Action a) { try { if (IsHandleCreated) BeginInvoke(a); } catch (InvalidOperationException) { } }

        /// <summary>insert: chèn nội dung như bản OCR tại con trỏ; không thì tài liệu mới, căn chỉnh theo ô «File lưu».</summary>
        void GiveToWord(bool insert)
        {
            if (job == null || !job.Pages.Any(Usable)) return;
            string name = Path.GetFileNameWithoutExtension(job.Pages[0].Source), path = WordLink.TempFile(name);
            try
            {
                if (insert || Value(wordStyleBox) == "plain") DocxExport.Build(job.Pages.Where(Usable).Select(OcrPipeline.MarkedText).ToList(), path, job.Options.PageBreak);
                else OcrPipeline.BuildNd30(job, path, KieuChoice());
            }
            catch (Exception ex)
            {
                WordLink.Discard(path);
                MessageBox.Show(this, "Không tạo được nội dung cho Word: " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (!WordLink.Send(insert ? "chen" : "tai_lieu_moi", path, name))
            {
                WordLink.Discard(path);                 // Word không nhận: không để bản Word tạm lại trong %TEMP%
                MessageBox.Show(this, "Word đã đóng. Dùng «Lưu ra tệp» để lưu kết quả.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            toWordBtn.Enabled = insertBtn.Enabled = false;
            statusLabel.Text = "Đang đưa vào Word…";
        }

        // ================================================================== lưu Word, Excel
        void SaveWord(bool nd30)
        {
            SaveResult(nd30 ? "Lưu Word căn chỉnh – " + KieuLabel() : "Lưu Word giữ như bản OCR", "Word", "Tài liệu Word (*.docx)|*.docx", (nd30 ? "" : "_OCR") + ".docx", path =>
            {
                if (nd30) OcrPipeline.BuildNd30(job, path, KieuChoice());
                else DocxExport.Build(job.Pages.Where(Usable).Select(OcrPipeline.MarkedText).ToList(), path, job.Options.PageBreak);
                return "";
            });
        }

        void SaveExcel()
        {
            SaveResult("Lưu Excel – " + KieuLabel(), "Excel", "Sổ tính Excel (*.xlsx)|*.xlsx", "_OCR.xlsx", path =>
            {
                XlsxExport.Build(job, path, KieuChoice());
                return "\n\nChữ màu cam, ô tô vàng là chỗ cần xem lại với bản gốc.";
            });
        }

        /// <summary>build: ghi file, trả về lời nhắc thêm cho hộp thoại «Đã lưu».</summary>
        void SaveResult(string title, string kind, string filter, string suffix, Func<string, string> build)
        {
            if (job == null || !job.Pages.Any(Usable)) return;
            string note;
            string first = job.Pages.Count > 0 ? job.Pages[0].Source : files.Count > 0 ? files[0] : null;
            using (var dlg = new SaveFileDialog
            {
                Title = title,
                Filter = filter,
                FileName = (first != null ? Path.GetFileNameWithoutExtension(first) : "ket_qua") + suffix,
                InitialDirectory = first != null ? Path.GetDirectoryName(first) : "",
                OverwritePrompt = true,
            })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try { note = build(dlg.FileName); }
                catch (IOException ex)
                {
                    MessageBox.Show(this, "Không ghi được file (có thể đang mở trong " + kind + " – đóng lại hoặc chọn tên khác).\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Không tạo được file " + kind + ": " + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                lastSaved = dlg.FileName;
                savedLabel.Text = Path.GetFileName(lastSaved);
                tips.SetToolTip(savedLabel, lastSaved);
                openFileBtn.Enabled = openDirBtn.Enabled = true;
                if (MessageBox.Show(this, "Đã lưu file " + kind + ":\n" + lastSaved + note + "\n\nMở file ngay?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    OpenPath(lastSaved);
            }
        }

        /// <summary>Kiểu văn bản cho «Lưu Word căn chỉnh», Excel: theo ô «File lưu»; ô đang là «Giữ như bản OCR» hay Excel thì tự nhận biết.</summary>
        string KieuChoice() { string v = Value(wordStyleBox); return v == null || v == "plain" || v == "excel" ? KieuStore.TuDong : v; }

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
