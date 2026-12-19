using System.Drawing;

namespace HnaVB.UI.QRCode;

public class QrCodeOptions
{
	public string Text { get; set; } = "https://9qrcode.com";

	public Color ForegroundColor { get; set; } = Color.FromArgb(0, 51, 102);

	public Color BackgroundColor { get; set; } = Color.White;

	public bool TransparentBackground { get; set; }

	public QrEccLevel EccLevel { get; set; } = QrEccLevel.Medium;

	public QrModuleShape ModuleShape { get; set; }

	public QrEyeShape EyeShape { get; set; }

	public int PixelsPerModule { get; set; } = 8;

	public int MarginModules { get; set; } = 3;

	public Image CenterLogo { get; set; }

	public int LogoSizePercent { get; set; } = 20;
}
