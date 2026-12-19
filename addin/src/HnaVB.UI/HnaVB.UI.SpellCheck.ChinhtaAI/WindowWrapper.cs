using System;
using System.Windows.Forms;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class WindowWrapper : IWin32Window
{
	public IntPtr Handle { get; }

	public WindowWrapper(IntPtr handle)
	{
		Handle = handle;
	}
}
