using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace HnaVB.UI.Common;

public class ReminderForm : Form
{
	public enum ReminderAction
	{
		None,
		Ok,
		Snooze
	}

	private Timer _fadeTimer;

	private GraphicsPath _borderPath;

	private readonly int _workMinutes;

	private readonly int _snoozeMinutes;

	private bool _isClosing;

	private const int WS_EX_NOACTIVATE = 134217728;

	private const int WS_EX_TOOLWINDOW = 128;

	private const int CS_DROPSHADOW = 131072;

	protected override bool ShowWithoutActivation => true;

	protected override CreateParams CreateParams
	{
		get
		{
			CreateParams obj = base.CreateParams;
			obj.ExStyle |= 134217856;
			obj.ClassStyle |= 131072;
			return obj;
		}
	}

	public event Action<ReminderAction> ActionSelected;

	[DllImport("dwmapi.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
	private static extern void DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int pvAttribute, uint cbAttribute);

	public ReminderForm(int workMinutes = 60, int snoozeMinutes = 30)
	{
		_workMinutes = ((workMinutes > 0) ? workMinutes : 60);
		_snoozeMinutes = ((snoozeMinutes > 0) ? snoozeMinutes : 30);
		SetupModernPopup();
	}

	protected override void OnHandleCreated(EventArgs e)
	{
		base.OnHandleCreated(e);
		if (Environment.OSVersion.Version.Major >= 10 && Environment.OSVersion.Version.Build >= 22000)
		{
			try
			{
				int pvAttribute = 2;
				DwmSetWindowAttribute(base.Handle, 33, ref pvAttribute, 4u);
				int pvAttribute2 = 14800331;
				DwmSetWindowAttribute(base.Handle, 34, ref pvAttribute2, 4u);
				return;
			}
			catch
			{
				return;
			}
		}
		_borderPath = CreateRoundedRectangle(new Rectangle(0, 0, base.Width, base.Height), 8);
		base.Region = new Region(_borderPath);
	}

	private void SetupModernPopup()
	{
		SuspendLayout();
		base.AutoScaleMode = AutoScaleMode.Dpi;
		base.FormBorderStyle = FormBorderStyle.None;
		base.StartPosition = FormStartPosition.Manual;
		base.TopMost = true;
		base.ShowInTaskbar = false;
		DoubleBuffered = true;
		base.Size = new Size(440, 232);
		BackColor = Color.White;
		base.Opacity = 0.0;
		Rectangle workingArea = Screen.PrimaryScreen.WorkingArea;
		base.Location = new Point(workingArea.Right - base.Width - 24, workingArea.Bottom - base.Height - 24);
		string text = ((_workMinutes >= 60 && _workMinutes % 60 == 0) ? (_workMinutes / 60 + " giờ") : (_workMinutes + " phút"));
		Label value = new Label
		{
			Text = "Nghỉ ngơi một chút nhé bạn ơi!",
			Font = new Font("Segoe UI", 12f, FontStyle.Bold),
			ForeColor = Color.FromArgb(15, 23, 42),
			Location = new Point(76, 46),
			AutoSize = true
		};
		base.Controls.Add(value);
		Button button = new Button
		{
			Text = "✕",
			Font = new Font("Segoe UI", 9f, FontStyle.Regular),
			ForeColor = Color.FromArgb(148, 163, 184),
			BackColor = Color.Transparent,
			FlatStyle = FlatStyle.Flat,
			Size = new Size(26, 26),
			Location = new Point(404, 14),
			Cursor = Cursors.Hand,
			TabStop = false
		};
		button.FlatAppearance.BorderSize = 0;
		button.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);
		button.Click += delegate
		{
			SelectAndClose(ReminderAction.None);
		};
		base.Controls.Add(button);
		Label value2 = new Label
		{
			Text = "Bạn đã tập trung soạn thảo văn bản liên tục trong " + text + " qua.",
			Font = new Font("Segoe UI", 9f, FontStyle.Regular),
			ForeColor = Color.FromArgb(51, 65, 85),
			Location = new Point(76, 74),
			Size = new Size(355, 20)
		};
		base.Controls.Add(value2);
		Label value3 = new Label
		{
			Text = "Hãy đứng dậy vươn vai, uống ngụm nước ấm và thả lỏng đôi mắt vài phút để nạp lại năng lượng nhé.",
			Font = new Font("Segoe UI", 9f, FontStyle.Regular),
			ForeColor = Color.FromArgb(100, 116, 139),
			Location = new Point(76, 96),
			Size = new Size(355, 36)
		};
		base.Controls.Add(value3);
		ModernRoundedButton modernRoundedButton = new ModernRoundedButton
		{
			Text = "Nghỉ ngơi ngay",
			Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
			NormalBackColor = Color.FromArgb(5, 150, 105),
			HoverBackColor = Color.FromArgb(4, 120, 87),
			PressedBackColor = Color.FromArgb(6, 95, 70),
			NormalForeColor = Color.White,
			BorderRadius = 8,
			Size = new Size(175, 40),
			Location = new Point(24, 176)
		};
		modernRoundedButton.Click += delegate
		{
			SelectAndClose(ReminderAction.Ok);
		};
		base.Controls.Add(modernRoundedButton);
		ModernRoundedButton modernRoundedButton2 = new ModernRoundedButton
		{
			Text = "Báo lại sau " + _snoozeMinutes + " phút",
			Font = new Font("Segoe UI", 9.5f, FontStyle.Regular),
			NormalBackColor = Color.FromArgb(248, 250, 252),
			HoverBackColor = Color.FromArgb(241, 245, 249),
			PressedBackColor = Color.FromArgb(226, 232, 240),
			NormalForeColor = Color.FromArgb(51, 65, 85),
			BorderColor = Color.FromArgb(203, 213, 225),
			BorderThickness = 1,
			BorderRadius = 8,
			Size = new Size(212, 40),
			Location = new Point(208, 176)
		};
		modernRoundedButton2.Click += delegate
		{
			SelectAndClose(ReminderAction.Snooze);
		};
		base.Controls.Add(modernRoundedButton2);
		_fadeTimer = new Timer
		{
			Interval = 20
		};
		_fadeTimer.Tick += delegate
		{
			if (base.Opacity < 0.98)
			{
				base.Opacity += 0.12;
			}
			else
			{
				base.Opacity = 0.98;
				_fadeTimer.Stop();
			}
		};
		ResumeLayout(performLayout: false);
	}

	protected override void OnShown(EventArgs e)
	{
		base.OnShown(e);
		if (_fadeTimer != null && !_fadeTimer.Enabled)
		{
			_fadeTimer.Start();
		}
	}

	protected override void OnPaint(PaintEventArgs e)
	{
		base.OnPaint(e);
		Graphics graphics = e.Graphics;
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
		graphics.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
		using (GraphicsPath path = CreateRoundedRectangle(new Rectangle(0, 0, base.Width - 1, base.Height - 1), 8))
		{
			using Pen pen = new Pen(Color.FromArgb(203, 213, 225), 1f);
			graphics.DrawPath(pen, path);
		}
		Rectangle rect = new Rectangle(20, 20, 44, 44);
		using (LinearGradientBrush brush = new LinearGradientBrush(rect, Color.FromArgb(236, 253, 245), Color.FromArgb(209, 250, 229), LinearGradientMode.ForwardDiagonal))
		{
			graphics.FillEllipse(brush, rect);
		}
		using (Pen pen2 = new Pen(Color.FromArgb(167, 243, 208), 1.2f))
		{
			graphics.DrawEllipse(pen2, rect);
		}
		using (Pen pen3 = new Pen(Color.FromArgb(5, 150, 105), 1.8f))
		{
			pen3.StartCap = LineCap.Round;
			pen3.EndCap = LineCap.Round;
			graphics.DrawArc(pen3, 31, 33, 19, 16, 0, 180);
			graphics.DrawLine(pen3, 31, 33, 50, 33);
			graphics.DrawLine(pen3, 28, 52, 53, 52);
			graphics.DrawArc(pen3, 46, 34, 8, 8, -80, 160);
			graphics.DrawBezier(pen3, 37f, 30f, 36f, 27f, 40f, 25f, 39f, 22f);
			graphics.DrawBezier(pen3, 44f, 30f, 43f, 27f, 47f, 25f, 46f, 22f);
		}
		using (GraphicsPath path2 = CreateRoundedRectangle(new Rectangle(76, 20, 150, 20), 10))
		{
			using (SolidBrush brush2 = new SolidBrush(Color.FromArgb(240, 253, 244)))
			{
				graphics.FillPath(brush2, path2);
			}
			using Pen pen4 = new Pen(Color.FromArgb(187, 247, 208), 1f);
			graphics.DrawPath(pen4, path2);
		}
		using (Pen pen5 = new Pen(Color.FromArgb(4, 120, 87), 1.2f))
		{
			graphics.DrawEllipse(pen5, 84, 24, 10, 10);
			graphics.DrawLine(pen5, 89, 26, 89, 29);
			graphics.DrawLine(pen5, 89, 29, 92, 29);
		}
		using (Font font = new Font("Segoe UI", 8f, FontStyle.Bold))
		{
			Rectangle bounds = new Rectangle(98, 20, 124, 20);
			TextRenderer.DrawText(graphics, "CHĂM SÓC SỨC KHỎE", font, bounds, Color.FromArgb(4, 120, 87), TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter);
		}
		using (GraphicsPath path3 = CreateRoundedRectangle(new Rectangle(76, 136, 344, 26), 6))
		{
			using (SolidBrush brush3 = new SolidBrush(Color.FromArgb(240, 253, 244)))
			{
				graphics.FillPath(brush3, path3);
			}
			using Pen pen6 = new Pen(Color.FromArgb(220, 252, 231), 1f);
			graphics.DrawPath(pen6, path3);
		}
		using (SolidBrush brush4 = new SolidBrush(Color.FromArgb(16, 185, 129)))
		{
			graphics.FillRectangle(brush4, 76, 139, 3, 20);
		}
		using Font font2 = new Font("Segoe UI", 8.5f, FontStyle.Regular);
		Rectangle bounds2 = new Rectangle(86, 136, 330, 26);
		TextRenderer.DrawText(graphics, "Giữ gìn sức khỏe để làm việc thật hiệu quả mỗi ngày!", font2, bounds2, Color.FromArgb(4, 120, 87), TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter);
	}

	private void SelectAndClose(ReminderAction action)
	{
		if (_isClosing)
		{
			return;
		}
		_isClosing = true;
		try
		{
			if (this.ActionSelected != null)
			{
				this.ActionSelected(action);
			}
		}
		catch
		{
		}
		if (_fadeTimer != null)
		{
			_fadeTimer.Stop();
			_fadeTimer.Dispose();
			_fadeTimer = null;
		}
		Timer fadeOut = new Timer
		{
			Interval = 15
		};
		fadeOut.Tick += delegate
		{
			if (base.Opacity > 0.15)
			{
				base.Opacity -= 0.18;
			}
			else
			{
				fadeOut.Stop();
				fadeOut.Dispose();
				Close();
			}
		};
		fadeOut.Start();
	}

	private static GraphicsPath CreateRoundedRectangle(Rectangle bounds, int radius)
	{
		int num = radius * 2;
		Rectangle rect = new Rectangle(size: new Size(num, num), location: bounds.Location);
		GraphicsPath graphicsPath = new GraphicsPath();
		if (radius <= 0)
		{
			graphicsPath.AddRectangle(bounds);
			return graphicsPath;
		}
		graphicsPath.AddArc(rect, 180f, 90f);
		rect.X = bounds.Right - num;
		graphicsPath.AddArc(rect, 270f, 90f);
		rect.Y = bounds.Bottom - num;
		graphicsPath.AddArc(rect, 0f, 90f);
		rect.X = bounds.Left;
		graphicsPath.AddArc(rect, 90f, 90f);
		graphicsPath.CloseFigure();
		return graphicsPath;
	}

	protected override void Dispose(bool disposing)
	{
		if (disposing)
		{
			if (_fadeTimer != null)
			{
				_fadeTimer.Dispose();
				_fadeTimer = null;
			}
			if (_borderPath != null)
			{
				_borderPath.Dispose();
				_borderPath = null;
			}
		}
		base.Dispose(disposing);
	}
}
