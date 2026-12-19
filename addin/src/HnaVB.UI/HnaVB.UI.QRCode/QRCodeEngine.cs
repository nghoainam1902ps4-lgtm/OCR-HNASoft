using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace HnaVB.UI.QRCode;

public static class QRCodeEngine
{
	public static Bitmap GenerateBitmap(QrCodeOptions options)
	{
		if (options == null)
		{
			options = new QrCodeOptions();
		}
		string text = (string.IsNullOrEmpty(options.Text) ? " " : options.Text);
		QrEccLevel qrEccLevel = options.EccLevel;
		if (options.CenterLogo != null && qrEccLevel < QrEccLevel.Quartile)
		{
			qrEccLevel = QrEccLevel.High;
		}
		QrMatrix qrMatrix = QrMatrix.EncodeText(text, qrEccLevel);
		int size = qrMatrix.Size;
		int num = Math.Max(2, Math.Min(32, options.PixelsPerModule));
		int num2 = Math.Max(1, Math.Min(8, options.MarginModules));
		int num3 = (size + num2 * 2) * num;
		Bitmap bitmap = new Bitmap(num3, num3, PixelFormat.Format32bppArgb);
		using (Graphics graphics = Graphics.FromImage(bitmap))
		{
			graphics.SmoothingMode = SmoothingMode.AntiAlias;
			graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
			graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
			if (options.TransparentBackground)
			{
				graphics.Clear(Color.Transparent);
			}
			else
			{
				using Brush brush = new SolidBrush(options.BackgroundColor);
				graphics.FillRectangle(brush, 0, 0, num3, num3);
			}
			using (Brush brush2 = new SolidBrush(options.ForegroundColor))
			{
				float radius = (float)num * 0.45f;
				for (int i = 0; i < size; i++)
				{
					for (int j = 0; j < size; j++)
					{
						if (IsFinderPattern(j, i, size) || !qrMatrix.GetModule(j, i))
						{
							continue;
						}
						float num4 = (j + num2) * num;
						float num5 = (i + num2) * num;
						switch (options.ModuleShape)
						{
						case QrModuleShape.Circle:
							graphics.FillEllipse(brush2, num4 + 0.5f, num5 + 0.5f, (float)num - 1f, (float)num - 1f);
							break;
						case QrModuleShape.Rounded:
						{
							using (GraphicsPath path = CreateRoundedRectanglePath(num4 + 0.25f, num5 + 0.25f, (float)num - 0.5f, (float)num - 0.5f, radius))
							{
								graphics.FillPath(brush2, path);
							}
							break;
						}
						default:
							graphics.FillRectangle(brush2, num4, num5, num, num);
							break;
						}
					}
				}
				DrawFinderPattern(graphics, brush2, options.BackgroundColor, options.TransparentBackground, num2 * num, num2 * num, num, options.EyeShape);
				DrawFinderPattern(graphics, brush2, options.BackgroundColor, options.TransparentBackground, (num2 + size - 7) * num, num2 * num, num, options.EyeShape);
				DrawFinderPattern(graphics, brush2, options.BackgroundColor, options.TransparentBackground, num2 * num, (num2 + size - 7) * num, num, options.EyeShape);
			}
			if (options.CenterLogo != null)
			{
				int num6 = Math.Max(12, Math.Min(26, options.LogoSizePercent));
				int num7 = (int)((float)num3 * ((float)num6 / 100f));
				int num8 = (num3 - num7) / 2;
				int num9 = (num3 - num7) / 2;
				int num10 = Math.Max(4, num);
				Rectangle rectangle = new Rectangle(num8 - num10, num9 - num10, num7 + num10 * 2, num7 + num10 * 2);
				float radius2 = (float)Math.Min(rectangle.Width, rectangle.Height) * 0.25f;
				using (GraphicsPath path2 = CreateRoundedRectanglePath(rectangle.X, rectangle.Y, rectangle.Width, rectangle.Height, radius2))
				{
					using (Brush brush3 = new SolidBrush(options.TransparentBackground ? Color.White : options.BackgroundColor))
					{
						graphics.FillPath(brush3, path2);
					}
					using Pen pen = new Pen(options.ForegroundColor, 1.5f);
					graphics.DrawPath(pen, path2);
				}
				float num11 = Math.Min((float)num7 / (float)options.CenterLogo.Width, (float)num7 / (float)options.CenterLogo.Height);
				int num12 = (int)((float)options.CenterLogo.Width * num11);
				int num13 = (int)((float)options.CenterLogo.Height * num11);
				int x = num8 + (num7 - num12) / 2;
				int y = num9 + (num7 - num13) / 2;
				graphics.DrawImage(options.CenterLogo, new Rectangle(x, y, num12, num13));
			}
		}
		return bitmap;
	}

	private static bool IsFinderPattern(int x, int y, int size)
	{
		if (x <= 6 && y <= 6)
		{
			return true;
		}
		if (x >= size - 7 && y <= 6)
		{
			return true;
		}
		if (x <= 6 && y >= size - 7)
		{
			return true;
		}
		return false;
	}

	private static void DrawFinderPattern(Graphics g, Brush fgBrush, Color bgColor, bool transparent, int x, int y, int ppm, QrEyeShape shape)
	{
		float num = 7 * ppm;
		float num2 = 5 * ppm;
		float num3 = 3 * ppm;
		float num4 = ppm;
		float num5 = 2 * ppm;
		Brush brush = (transparent ? Brushes.White : new SolidBrush(bgColor));
		try
		{
			switch (shape)
			{
			case QrEyeShape.Circle:
				g.FillEllipse(fgBrush, x, y, num, num);
				g.FillEllipse(brush, (float)x + num4, (float)y + num4, num2, num2);
				g.FillEllipse(fgBrush, (float)x + num5, (float)y + num5, num3, num3);
				break;
			case QrEyeShape.Rounded:
			{
				float radius = num * 0.35f;
				float radius2 = num2 * 0.3f;
				float radius3 = num3 * 0.3f;
				using (GraphicsPath path = CreateRoundedRectanglePath(x, y, num, num, radius))
				{
					g.FillPath(fgBrush, path);
				}
				using (GraphicsPath path2 = CreateRoundedRectanglePath((float)x + num4, (float)y + num4, num2, num2, radius2))
				{
					g.FillPath(brush, path2);
				}
				using GraphicsPath path3 = CreateRoundedRectanglePath((float)x + num5, (float)y + num5, num3, num3, radius3);
				g.FillPath(fgBrush, path3);
				break;
			}
			default:
				g.FillRectangle(fgBrush, x, y, num, num);
				g.FillRectangle(brush, (float)x + num4, (float)y + num4, num2, num2);
				g.FillRectangle(fgBrush, (float)x + num5, (float)y + num5, num3, num3);
				break;
			}
		}
		finally
		{
			if (!transparent)
			{
				brush?.Dispose();
			}
		}
	}

	private static GraphicsPath CreateRoundedRectanglePath(float x, float y, float width, float height, float radius)
	{
		GraphicsPath graphicsPath = new GraphicsPath();
		if (radius <= 0f)
		{
			graphicsPath.AddRectangle(new RectangleF(x, y, width, height));
			return graphicsPath;
		}
		float num = radius * 2f;
		if (num > width)
		{
			num = width;
		}
		if (num > height)
		{
			num = height;
		}
		graphicsPath.AddArc(x, y, num, num, 180f, 90f);
		graphicsPath.AddArc(x + width - num, y, num, num, 270f, 90f);
		graphicsPath.AddArc(x + width - num, y + height - num, num, num, 0f, 90f);
		graphicsPath.AddArc(x, y + height - num, num, num, 90f, 90f);
		graphicsPath.CloseFigure();
		return graphicsPath;
	}
}
