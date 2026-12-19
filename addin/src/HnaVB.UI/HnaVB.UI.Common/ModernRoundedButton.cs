using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace HnaVB.UI.Common;

public class ModernRoundedButton : Button
{
	private bool _isHovered;

	private bool _isPressed;

	public int BorderRadius { get; set; }

	public Color NormalBackColor { get; set; }

	public Color HoverBackColor { get; set; }

	public Color PressedBackColor { get; set; }

	public Color NormalForeColor { get; set; }

	public Color BorderColor { get; set; }

	public int BorderThickness { get; set; }

	public ModernRoundedButton()
	{
		SetStyle(ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, value: true);
		Cursor = Cursors.Hand;
		base.TabStop = false;
		BorderRadius = 8;
		NormalBackColor = Color.FromArgb(5, 150, 105);
		HoverBackColor = Color.FromArgb(4, 120, 87);
		PressedBackColor = Color.FromArgb(6, 95, 70);
		NormalForeColor = Color.White;
		BorderColor = Color.Transparent;
		BorderThickness = 0;
		BackColor = Color.Transparent;
	}

	protected override void OnPaintBackground(PaintEventArgs pevent)
	{
		using SolidBrush brush = new SolidBrush((base.Parent != null) ? base.Parent.BackColor : Color.White);
		pevent.Graphics.FillRectangle(brush, base.ClientRectangle);
	}

	protected override void OnMouseEnter(EventArgs e)
	{
		base.OnMouseEnter(e);
		_isHovered = true;
		Invalidate();
	}

	protected override void OnMouseLeave(EventArgs e)
	{
		base.OnMouseLeave(e);
		_isHovered = false;
		_isPressed = false;
		Invalidate();
	}

	protected override void OnMouseDown(MouseEventArgs mevent)
	{
		base.OnMouseDown(mevent);
		if (mevent.Button == MouseButtons.Left)
		{
			_isPressed = true;
			Invalidate();
		}
	}

	protected override void OnMouseUp(MouseEventArgs mevent)
	{
		base.OnMouseUp(mevent);
		_isPressed = false;
		Invalidate();
	}

	protected override void OnPaint(PaintEventArgs pevent)
	{
		Graphics graphics = pevent.Graphics;
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
		graphics.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
		using (SolidBrush brush = new SolidBrush((base.Parent != null) ? base.Parent.BackColor : Color.White))
		{
			graphics.FillRectangle(brush, 0, 0, base.Width, base.Height);
		}
		Rectangle bounds = new Rectangle(0, 0, base.Width - 1, base.Height - 1);
		using GraphicsPath path = CreateRoundedPath(bounds, BorderRadius);
		using (SolidBrush brush2 = new SolidBrush(_isPressed ? PressedBackColor : (_isHovered ? HoverBackColor : NormalBackColor)))
		{
			graphics.FillPath(brush2, path);
		}
		if (BorderThickness > 0 && BorderColor != Color.Transparent)
		{
			using Pen pen = new Pen(BorderColor, BorderThickness);
			graphics.DrawPath(pen, path);
		}
		TextRenderer.DrawText(graphics, Text, Font, bounds, NormalForeColor, TextFormatFlags.HorizontalCenter | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter);
	}

	private static GraphicsPath CreateRoundedPath(Rectangle bounds, int radius)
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
}
