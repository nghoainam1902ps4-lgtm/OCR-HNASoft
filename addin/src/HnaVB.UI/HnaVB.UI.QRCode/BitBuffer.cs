using System.Collections.Generic;

namespace HnaVB.UI.QRCode;

internal sealed class BitBuffer
{
	private readonly List<byte> _bytes = new List<byte>();

	public int Length { get; private set; }

	public void AppendBits(int val, int len)
	{
		for (int num = len - 1; num >= 0; num--)
		{
			int num2 = (val >> num) & 1;
			if (Length % 8 == 0)
			{
				_bytes.Add(0);
			}
			_bytes[_bytes.Count - 1] |= (byte)(num2 << 7 - Length % 8);
			Length++;
		}
	}

	public byte[] ToByteArray()
	{
		return _bytes.ToArray();
	}
}
