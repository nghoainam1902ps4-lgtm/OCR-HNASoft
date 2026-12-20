using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class ViewDictionaryForm : Form
{
	private List<string> _allCorrectWords = new List<string>();

	private List<string> _allWrongWords = new List<string>();

	private IContainer components;

	private Panel panelHeader;

	private Label lblIcon;

	private Label lblTitle;

	private Panel panelSearch;

	private TextBox txtSearch;

	private Label lblSearch;

	private TabControl tabControl;

	private TabPage tabCorrectWords;

	private ListBox lstCorrectWords;

	private TabPage tabWrongWords;

	private ListBox lstWrongWords;

	private Panel panelButtons;

	private Label lblCount;

	private Button btnRefresh;

	private Button btnDelete;

	private Button btnClose;

	public new DialogResult ShowDialog(IWin32Window owner = null)
	{
		if (DictionaryManagerDialog.Show(owner?.Handle ?? IntPtr.Zero) != true)
		{
			return DialogResult.Cancel;
		}
		return DialogResult.OK;
	}

	public new DialogResult ShowDialog()
	{
		return ShowDialog(null);
	}

	public ViewDictionaryForm()
	{
		InitializeComponent();
		base.Load += ViewDictionaryForm_Load;
		btnDelete.Click += btnDelete_Click;
		btnClose.Click += btnClose_Click;
		btnRefresh.Click += btnRefresh_Click;
		tabControl.SelectedIndexChanged += tabControl_SelectedIndexChanged;
		txtSearch.TextChanged += txtSearch_TextChanged;
		lstCorrectWords.DoubleClick += lstWords_DoubleClick;
		lstWrongWords.DoubleClick += lstWords_DoubleClick;
	}

	private void ViewDictionaryForm_Load(object sender, EventArgs e)
	{
		ChinhtaAICustomDictionary.Load();
		ChinhtaAIWrongWordDictionary.Load();
		LoadAllWords();
		UpdateCount();
		txtSearch.Focus();
	}

	private void LoadAllWords()
	{
		_allCorrectWords = ChinhtaAICustomDictionary.GetAllWords();
		lstCorrectWords.DataSource = null;
		lstCorrectWords.DataSource = _allCorrectWords;
		_allWrongWords = ChinhtaAIWrongWordDictionary.GetAllWords();
		lstWrongWords.DataSource = null;
		lstWrongWords.DataSource = _allWrongWords;
	}

	private void FilterWords(string searchText)
	{
		if (string.IsNullOrWhiteSpace(searchText))
		{
			lstCorrectWords.DataSource = _allCorrectWords;
			lstWrongWords.DataSource = _allWrongWords;
		}
		else
		{
			string search = searchText.ToLower().Trim();
			List<string> dataSource = _allCorrectWords.Where((string w) => w.ToLower().Contains(search)).ToList();
			lstCorrectWords.DataSource = dataSource;
			List<string> dataSource2 = _allWrongWords.Where((string w) => w.ToLower().Contains(search)).ToList();
			lstWrongWords.DataSource = dataSource2;
		}
		UpdateCount();
	}

	private void txtSearch_TextChanged(object sender, EventArgs e)
	{
		FilterWords(txtSearch.Text);
	}

	private void UpdateCount()
	{
		int count = _allCorrectWords.Count;
		int count2 = _allWrongWords.Count;
		int count3 = lstCorrectWords.Items.Count;
		int count4 = lstWrongWords.Items.Count;
		if (tabControl.SelectedIndex == 0)
		{
			if (count3 == count)
			{
				lblCount.Text = $"Tổng: {count} từ đúng";
			}
			else
			{
				lblCount.Text = $"Hiển thị {count3}/{count} từ đúng";
			}
		}
		else if (count4 == count2)
		{
			lblCount.Text = $"Tổng: {count2} từ sai";
		}
		else
		{
			lblCount.Text = $"Hiển thị {count4}/{count2} từ sai";
		}
	}

	private void tabControl_SelectedIndexChanged(object sender, EventArgs e)
	{
		UpdateCount();
	}

	private void lstWords_DoubleClick(object sender, EventArgs e)
	{
		if (sender is ListBox { SelectedItem: not null } listBox)
		{
			string text = listBox.SelectedItem.ToString();
			MessageBox.Show(OcrTiengViet.KieuUI.BoNhoTam.Chep(text) ?? ("Đã sao chép \"" + text + "\"."), "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
		}
	}

	private void btnRefresh_Click(object sender, EventArgs e)
	{
		ChinhtaAICustomDictionary.Load();
		ChinhtaAIWrongWordDictionary.Load();
		txtSearch.Clear();
		LoadAllWords();
		UpdateCount();
		MessageBox.Show("Đã làm mới danh sách từ điển!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
	}

	private void btnDelete_Click(object sender, EventArgs e)
	{
		if (tabControl.SelectedIndex == 0)
		{
			if (lstCorrectWords.SelectedItem == null)
			{
				MessageBox.Show("Vui lòng chọn một từ để xóa.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
				return;
			}
			string text = lstCorrectWords.SelectedItem.ToString();
			if (MessageBox.Show("Bạn có chắc chắn muốn xóa từ \"" + text + "\" khỏi danh sách từ đúng?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.Yes)
			{
				ChinhtaAICustomDictionary.Remove(text);
				_allCorrectWords.Remove(text);
				FilterWords(txtSearch.Text);
			}
		}
		else if (lstWrongWords.SelectedItem == null)
		{
			MessageBox.Show("Vui lòng chọn một từ để xóa.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
		}
		else
		{
			string text2 = lstWrongWords.SelectedItem.ToString();
			if (MessageBox.Show("Bạn có chắc chắn muốn xóa từ \"" + text2 + "\" khỏi danh sách từ sai?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.Yes)
			{
				ChinhtaAIWrongWordDictionary.Remove(text2);
				_allWrongWords.Remove(text2);
				FilterWords(txtSearch.Text);
			}
		}
	}

	private void btnClose_Click(object sender, EventArgs e)
	{
		Close();
	}

	protected override void Dispose(bool disposing)
	{
		if (disposing && components != null)
		{
			components.Dispose();
		}
		base.Dispose(disposing);
	}

	private void InitializeComponent()
	{
		this.panelHeader = new System.Windows.Forms.Panel();
		this.lblIcon = new System.Windows.Forms.Label();
		this.lblTitle = new System.Windows.Forms.Label();
		this.panelSearch = new System.Windows.Forms.Panel();
		this.txtSearch = new System.Windows.Forms.TextBox();
		this.lblSearch = new System.Windows.Forms.Label();
		this.tabControl = new System.Windows.Forms.TabControl();
		this.tabCorrectWords = new System.Windows.Forms.TabPage();
		this.lstCorrectWords = new System.Windows.Forms.ListBox();
		this.tabWrongWords = new System.Windows.Forms.TabPage();
		this.lstWrongWords = new System.Windows.Forms.ListBox();
		this.panelButtons = new System.Windows.Forms.Panel();
		this.lblCount = new System.Windows.Forms.Label();
		this.btnRefresh = new System.Windows.Forms.Button();
		this.btnDelete = new System.Windows.Forms.Button();
		this.btnClose = new System.Windows.Forms.Button();
		this.panelHeader.SuspendLayout();
		this.panelSearch.SuspendLayout();
		this.tabControl.SuspendLayout();
		this.tabCorrectWords.SuspendLayout();
		this.tabWrongWords.SuspendLayout();
		this.panelButtons.SuspendLayout();
		base.SuspendLayout();
		this.panelHeader.BackColor = System.Drawing.Color.FromArgb(63, 81, 181);
		this.panelHeader.Controls.Add(this.lblIcon);
		this.panelHeader.Controls.Add(this.lblTitle);
		this.panelHeader.Dock = System.Windows.Forms.DockStyle.Top;
		this.panelHeader.Location = new System.Drawing.Point(0, 0);
		this.panelHeader.Name = "panelHeader";
		this.panelHeader.Size = new System.Drawing.Size(500, 60);
		this.panelHeader.TabIndex = 0;
		this.lblIcon.Font = new System.Drawing.Font("Segoe UI", 20f, System.Drawing.FontStyle.Bold);
		this.lblIcon.ForeColor = System.Drawing.Color.White;
		this.lblIcon.Location = new System.Drawing.Point(12, 10);
		this.lblIcon.Name = "lblIcon";
		this.lblIcon.Size = new System.Drawing.Size(45, 40);
		this.lblIcon.TabIndex = 0;
		this.lblIcon.Text = "\ud83d\udcd6";
		this.lblIcon.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.lblTitle.AutoSize = true;
		this.lblTitle.Font = new System.Drawing.Font("Segoe UI Semibold", 14f, System.Drawing.FontStyle.Bold);
		this.lblTitle.ForeColor = System.Drawing.Color.White;
		this.lblTitle.Location = new System.Drawing.Point(60, 16);
		this.lblTitle.Name = "lblTitle";
		this.lblTitle.Size = new System.Drawing.Size(230, 32);
		this.lblTitle.TabIndex = 1;
		this.lblTitle.Text = "QUẢN LÝ TỪ ĐIỂN AI";
		this.panelSearch.BackColor = System.Drawing.Color.White;
		this.panelSearch.Controls.Add(this.txtSearch);
		this.panelSearch.Controls.Add(this.lblSearch);
		this.panelSearch.Dock = System.Windows.Forms.DockStyle.Top;
		this.panelSearch.Location = new System.Drawing.Point(0, 60);
		this.panelSearch.Name = "panelSearch";
		this.panelSearch.Padding = new System.Windows.Forms.Padding(12, 8, 12, 8);
		this.panelSearch.Size = new System.Drawing.Size(500, 50);
		this.panelSearch.TabIndex = 1;
		this.txtSearch.Anchor = System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right;
		this.txtSearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
		this.txtSearch.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.txtSearch.Location = new System.Drawing.Point(80, 10);
		this.txtSearch.Name = "txtSearch";
		this.txtSearch.Size = new System.Drawing.Size(405, 30);
		this.txtSearch.TabIndex = 1;
		this.lblSearch.AutoSize = true;
		this.lblSearch.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.lblSearch.ForeColor = System.Drawing.Color.FromArgb(64, 64, 64);
		this.lblSearch.Location = new System.Drawing.Point(12, 13);
		this.lblSearch.Name = "lblSearch";
		this.lblSearch.Size = new System.Drawing.Size(62, 23);
		this.lblSearch.TabIndex = 0;
		this.lblSearch.Text = "Tìm kiếm:";
		this.tabControl.Anchor = System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right;
		this.tabControl.Controls.Add(this.tabCorrectWords);
		this.tabControl.Controls.Add(this.tabWrongWords);
		this.tabControl.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.tabControl.Location = new System.Drawing.Point(12, 116);
		this.tabControl.Name = "tabControl";
		this.tabControl.SelectedIndex = 0;
		this.tabControl.Size = new System.Drawing.Size(476, 380);
		this.tabControl.TabIndex = 2;
		this.tabCorrectWords.BackColor = System.Drawing.Color.White;
		this.tabCorrectWords.Controls.Add(this.lstCorrectWords);
		this.tabCorrectWords.Location = new System.Drawing.Point(4, 32);
		this.tabCorrectWords.Name = "tabCorrectWords";
		this.tabCorrectWords.Padding = new System.Windows.Forms.Padding(8);
		this.tabCorrectWords.Size = new System.Drawing.Size(468, 344);
		this.tabCorrectWords.TabIndex = 0;
		this.tabCorrectWords.Text = "Từ đúng (tudung.txt)";
		this.lstCorrectWords.BorderStyle = System.Windows.Forms.BorderStyle.None;
		this.lstCorrectWords.Dock = System.Windows.Forms.DockStyle.Fill;
		this.lstCorrectWords.Font = new System.Drawing.Font("Segoe UI", 11f);
		this.lstCorrectWords.FormattingEnabled = true;
		this.lstCorrectWords.ItemHeight = 25;
		this.lstCorrectWords.Location = new System.Drawing.Point(8, 8);
		this.lstCorrectWords.Name = "lstCorrectWords";
		this.lstCorrectWords.Size = new System.Drawing.Size(452, 328);
		this.lstCorrectWords.TabIndex = 0;
		this.tabWrongWords.BackColor = System.Drawing.Color.White;
		this.tabWrongWords.Controls.Add(this.lstWrongWords);
		this.tabWrongWords.Location = new System.Drawing.Point(4, 32);
		this.tabWrongWords.Name = "tabWrongWords";
		this.tabWrongWords.Padding = new System.Windows.Forms.Padding(8);
		this.tabWrongWords.Size = new System.Drawing.Size(468, 344);
		this.tabWrongWords.TabIndex = 1;
		this.tabWrongWords.Text = "Từ sai (tusai.txt)";
		this.lstWrongWords.BorderStyle = System.Windows.Forms.BorderStyle.None;
		this.lstWrongWords.Dock = System.Windows.Forms.DockStyle.Fill;
		this.lstWrongWords.Font = new System.Drawing.Font("Segoe UI", 11f);
		this.lstWrongWords.FormattingEnabled = true;
		this.lstWrongWords.ItemHeight = 25;
		this.lstWrongWords.Location = new System.Drawing.Point(8, 8);
		this.lstWrongWords.Name = "lstWrongWords";
		this.lstWrongWords.Size = new System.Drawing.Size(452, 328);
		this.lstWrongWords.TabIndex = 0;
		this.panelButtons.BackColor = System.Drawing.Color.FromArgb(250, 250, 250);
		this.panelButtons.Controls.Add(this.lblCount);
		this.panelButtons.Controls.Add(this.btnRefresh);
		this.panelButtons.Controls.Add(this.btnDelete);
		this.panelButtons.Controls.Add(this.btnClose);
		this.panelButtons.Dock = System.Windows.Forms.DockStyle.Bottom;
		this.panelButtons.Location = new System.Drawing.Point(0, 502);
		this.panelButtons.Name = "panelButtons";
		this.panelButtons.Size = new System.Drawing.Size(500, 58);
		this.panelButtons.TabIndex = 3;
		this.lblCount.AutoSize = true;
		this.lblCount.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.lblCount.ForeColor = System.Drawing.Color.FromArgb(100, 100, 100);
		this.lblCount.Location = new System.Drawing.Point(16, 18);
		this.lblCount.Name = "lblCount";
		this.lblCount.Size = new System.Drawing.Size(46, 23);
		this.lblCount.TabIndex = 0;
		this.lblCount.Text = "0 từ";
		this.btnRefresh.Anchor = System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right;
		this.btnRefresh.BackColor = System.Drawing.Color.FromArgb(33, 150, 243);
		this.btnRefresh.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnRefresh.FlatAppearance.BorderSize = 0;
		this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnRefresh.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.btnRefresh.ForeColor = System.Drawing.Color.White;
		this.btnRefresh.Location = new System.Drawing.Point(168, 12);
		this.btnRefresh.Name = "btnRefresh";
		this.btnRefresh.Size = new System.Drawing.Size(100, 35);
		this.btnRefresh.TabIndex = 1;
		this.btnRefresh.Text = "Làm mới";
		this.btnRefresh.UseVisualStyleBackColor = false;
		this.btnDelete.Anchor = System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right;
		this.btnDelete.BackColor = System.Drawing.Color.FromArgb(211, 47, 47);
		this.btnDelete.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnDelete.FlatAppearance.BorderSize = 0;
		this.btnDelete.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnDelete.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.btnDelete.ForeColor = System.Drawing.Color.White;
		this.btnDelete.Location = new System.Drawing.Point(278, 12);
		this.btnDelete.Name = "btnDelete";
		this.btnDelete.Size = new System.Drawing.Size(100, 35);
		this.btnDelete.TabIndex = 2;
		this.btnDelete.Text = "Xóa từ";
		this.btnDelete.UseVisualStyleBackColor = false;
		this.btnClose.Anchor = System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right;
		this.btnClose.BackColor = System.Drawing.Color.FromArgb(108, 117, 125);
		this.btnClose.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnClose.FlatAppearance.BorderSize = 0;
		this.btnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnClose.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.btnClose.ForeColor = System.Drawing.Color.White;
		this.btnClose.Location = new System.Drawing.Point(388, 12);
		this.btnClose.Name = "btnClose";
		this.btnClose.Size = new System.Drawing.Size(100, 35);
		this.btnClose.TabIndex = 3;
		this.btnClose.Text = "Đóng";
		this.btnClose.UseVisualStyleBackColor = false;
		base.AutoScaleDimensions = new System.Drawing.SizeF(8f, 16f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
		this.BackColor = System.Drawing.Color.FromArgb(245, 245, 245);
		base.ClientSize = new System.Drawing.Size(500, 560);
		base.Controls.Add(this.tabControl);
		base.Controls.Add(this.panelButtons);
		base.Controls.Add(this.panelSearch);
		base.Controls.Add(this.panelHeader);
		this.MinimumSize = new System.Drawing.Size(450, 500);
		base.Name = "ViewDictionaryForm";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
		this.Text = "Quản lý từ điển - Chính tả AI";
		this.panelHeader.ResumeLayout(false);
		this.panelHeader.PerformLayout();
		this.panelSearch.ResumeLayout(false);
		this.panelSearch.PerformLayout();
		this.tabControl.ResumeLayout(false);
		this.tabCorrectWords.ResumeLayout(false);
		this.tabWrongWords.ResumeLayout(false);
		this.panelButtons.ResumeLayout(false);
		this.panelButtons.PerformLayout();
		base.ResumeLayout(false);
	}
}
