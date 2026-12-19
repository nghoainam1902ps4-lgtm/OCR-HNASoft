using System;
using Microsoft.Office.Interop.Word;

namespace HnaVB.WordEngine.Interop
{
	public class ScreenFreezeScope : IDisposable
	{
		[ThreadStatic]
		private static int _freezeDepth;

		private readonly Application _app;

		private readonly bool _isOuter;

		private bool _disposed;

		public ScreenFreezeScope(Application app)
		{
			_app = app;
			if (_app == null)
			{
				return;
			}
			if (_freezeDepth <= 0)
			{
				_freezeDepth = 1;
				_isOuter = true;
				try
				{
					_app.ScreenUpdating = false;
					_app.DisplayAlerts = WdAlertLevel.wdAlertsNone;
					return;
				}
				catch
				{
					return;
				}
			}
			_freezeDepth++;
			_isOuter = false;
		}

		public void Dispose()
		{
			if (_disposed)
			{
				return;
			}
			_disposed = true;
			if (_app == null)
			{
				return;
			}
			if (_freezeDepth > 0)
			{
				_freezeDepth--;
			}
			if (!_isOuter && _freezeDepth > 0)
			{
				return;
			}
			_freezeDepth = 0;
			try
			{
				_app.ScreenUpdating = true;
			}
			catch
			{
			}
			try
			{
				_app.DisplayAlerts = WdAlertLevel.wdAlertsAll;
			}
			catch
			{
			}
		}
	}
}
