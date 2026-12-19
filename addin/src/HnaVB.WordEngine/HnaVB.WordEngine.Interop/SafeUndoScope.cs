using System;
using Microsoft.Office.Interop.Word;

namespace HnaVB.WordEngine.Interop
{
	public class SafeUndoScope : IDisposable
	{
		private readonly Application _app;

		private UndoRecord _undoRecord;

		private bool _isStarted;

		private bool _disposed;

		public SafeUndoScope(Application app, string actionName = "HNA Văn bản Chuẩn Hóa Thể Thức")
		{
			_app = app;
			if (_app == null)
			{
				return;
			}
			try
			{
				UndoRecord undoRecord = _app.UndoRecord;
				if (undoRecord != null && !undoRecord.IsRecordingCustomRecord)
				{
					undoRecord.StartCustomRecord(actionName);
					_undoRecord = undoRecord;
					_isStarted = true;
				}
			}
			catch
			{
			}
		}

		public void Dispose()
		{
			if (_disposed)
			{
				return;
			}
			_disposed = true;
			if (!_isStarted || _undoRecord == null)
			{
				return;
			}
			try
			{
				_undoRecord.EndCustomRecord();
			}
			catch
			{
			}
			finally
			{
				_undoRecord = null;
			}
		}
	}
}
