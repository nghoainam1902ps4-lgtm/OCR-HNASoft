using System;
using System.ComponentModel;
using System.Drawing;
using System.Windows.Forms;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class AddWrongWordForm : Form
{
	private IContainer components;

	private Panel panelHeader;

	private Label lblIcon;

	private Label lblTitle;

	private Panel panelContent;

	private Label lblHint;

	private TextBox txtNewWord;

	private Label label1;

	private Button btnAdd;

	private Button btnCancel;

	public AddWrongWordForm(string initialWord = null)
	{
		InitializeComponent();
		if (!string.IsNullOrEmpty(initialWord))
		{
			txtNewWord.Text = initialWord.Trim();
		}
		btnAdd.Click += btnAdd_Click;
		btnCancel.Click += btnCancel_Click;
		base.AcceptButton = btnAdd;
	}

	public new DialogResult ShowDialog(IWin32Window owner = null)
	{
		IntPtr ownerHwnd = owner?.Handle ?? IntPtr.Zero;
		if (AddWordDialog.Show(txtNewWord?.Text, isWrongWord: true, ownerHwnd) != true)
		{
			return DialogResult.Cancel;
		}
		return DialogResult.OK;
	}

	public new DialogResult ShowDialog()
	{
		return ShowDialog(null);
	}

	private void btnAdd_Click(object sender, EventArgs e)
	{
		string text = txtNewWord.Text;
		if (string.IsNullOrWhiteSpace(text))
		{
			MessageBox.Show("Vui lòng nhập một từ.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			return;
		}
		ChinhtaAIWrongWordDictionary.Add(text);
		MessageBox.Show("Đã thêm từ '" + text.Trim() + "' vào danh sách từ sai.", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
		txtNewWord.Clear();
		txtNewWord.Focus();
	}

	private void btnCancel_Click(object sender, EventArgs e)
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
		this.panelContent = new System.Windows.Forms.Panel();
		this.lblHint = new System.Windows.Forms.Label();
		this.txtNewWord = new System.Windows.Forms.TextBox();
		this.label1 = new System.Windows.Forms.Label();
		this.btnAdd = new System.Windows.Forms.Button();
		this.btnCancel = new System.Windows.Forms.Button();
		this.panelHeader.SuspendLayout();
		this.panelContent.SuspendLayout();
		base.SuspendLayout();
		this.panelHeader.BackColor = System.Drawing.Color.FromArgb(211, 47, 47);
		this.panelHeader.Controls.Add(this.lblIcon);
		this.panelHeader.Controls.Add(this.lblTitle);
		this.panelHeader.Dock = System.Windows.Forms.DockStyle.Top;
		this.panelHeader.Location = new System.Drawing.Point(0, 0);
		this.panelHeader.Name = "panelHeader";
		this.panelHeader.Size = new System.Drawing.Size(400, 50);
		this.panelHeader.TabIndex = 0;
		this.lblIcon.Font = new System.Drawing.Font("Segoe UI", 14f, System.Drawing.FontStyle.Bold);
		this.lblIcon.ForeColor = System.Drawing.Color.White;
		this.lblIcon.Location = new System.Drawing.Point(12, 8);
		this.lblIcon.Name = "lblIcon";
		this.lblIcon.Size = new System.Drawing.Size(40, 36);
		this.lblIcon.TabIndex = 0;
		this.lblIcon.Text = "+";
		this.lblIcon.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.lblTitle.AutoSize = true;
		this.lblTitle.Font = new System.Drawing.Font("Segoe UI Semibold", 12f, System.Drawing.FontStyle.Bold);
		this.lblTitle.ForeColor = System.Drawing.Color.White;
		this.lblTitle.Location = new System.Drawing.Point(55, 12);
		this.lblTitle.Name = "lblTitle";
		this.lblTitle.Size = new System.Drawing.Size(181, 28);
		this.lblTitle.TabIndex = 1;
		this.lblTitle.Text = "Thêm từ sai";
		this.panelContent.BackColor = System.Drawing.Color.White;
		this.panelContent.Controls.Add(this.lblHint);
		this.panelContent.Controls.Add(this.txtNewWord);
		this.panelContent.Controls.Add(this.label1);
		this.panelContent.Location = new System.Drawing.Point(16, 66);
		this.panelContent.Name = "panelContent";
		this.panelContent.Size = new System.Drawing.Size(368, 85);
		this.panelContent.TabIndex = 1;
		this.lblHint.AutoSize = true;
		this.lblHint.Font = new System.Drawing.Font("Segoe UI", 8f, System.Drawing.FontStyle.Italic);
		this.lblHint.ForeColor = System.Drawing.Color.Gray;
		this.lblHint.Location = new System.Drawing.Point(12, 62);
		this.lblHint.Name = "lblHint";
		this.lblHint.Size = new System.Drawing.Size(264, 19);
		this.lblHint.TabIndex = 2;
		this.lblHint.Text = "Từ này sẽ được AI xem là từ sai khi kiểm tra";
		this.txtNewWord.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
		this.txtNewWord.Font = new System.Drawing.Font("Segoe UI", 11f);
		this.txtNewWord.Location = new System.Drawing.Point(15, 30);
		this.txtNewWord.Name = "txtNewWord";
		this.txtNewWord.Size = new System.Drawing.Size(338, 32);
		this.txtNewWord.TabIndex = 1;
		this.label1.AutoSize = true;
		this.label1.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.label1.ForeColor = System.Drawing.Color.FromArgb(64, 64, 64);
		this.label1.Location = new System.Drawing.Point(12, 8);
		this.label1.Name = "label1";
		this.label1.Size = new System.Drawing.Size(127, 20);
		this.label1.TabIndex = 0;
		this.label1.Text = "Nhập từ cần thêm:";
		this.btnAdd.BackColor = System.Drawing.Color.FromArgb(211, 47, 47);
		this.btnAdd.FlatAppearance.BorderSize = 0;
		this.btnAdd.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnAdd.Font = new System.Drawing.Font("Segoe UI", 10f, System.Drawing.FontStyle.Bold);
		this.btnAdd.ForeColor = System.Drawing.Color.White;
		this.btnAdd.Location = new System.Drawing.Point(175, 163);
		this.btnAdd.Name = "btnAdd";
		this.btnAdd.Size = new System.Drawing.Size(100, 35);
		this.btnAdd.TabIndex = 2;
		this.btnAdd.Text = "Thêm";
		this.btnAdd.UseVisualStyleBackColor = false;
		this.btnCancel.BackColor = System.Drawing.Color.FromArgb(108, 117, 125);
		this.btnCancel.FlatAppearance.BorderSize = 0;
		this.btnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnCancel.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.btnCancel.ForeColor = System.Drawing.Color.White;
		this.btnCancel.Location = new System.Drawing.Point(284, 163);
		this.btnCancel.Name = "btnCancel";
		this.btnCancel.Size = new System.Drawing.Size(100, 35);
		this.btnCancel.TabIndex = 3;
		this.btnCancel.Text = "Đóng";
		this.btnCancel.UseVisualStyleBackColor = false;
		base.AcceptButton = this.btnAdd;
		base.AutoScaleDimensions = new System.Drawing.SizeF(8f, 16f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
		this.BackColor = System.Drawing.Color.FromArgb(245, 245, 245);
		base.ClientSize = new System.Drawing.Size(400, 210);
		base.Controls.Add(this.btnCancel);
		base.Controls.Add(this.btnAdd);
		base.Controls.Add(this.panelContent);
		base.Controls.Add(this.panelHeader);
		base.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
		base.MaximizeBox = false;
		base.MinimizeBox = false;
		base.Name = "AddWrongWordForm";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
		this.Text = "Thêm từ sai - Chính tả AI";
		this.panelHeader.ResumeLayout(false);
		this.panelHeader.PerformLayout();
		this.panelContent.ResumeLayout(false);
		this.panelContent.PerformLayout();
		base.ResumeLayout(false);
	}
}
