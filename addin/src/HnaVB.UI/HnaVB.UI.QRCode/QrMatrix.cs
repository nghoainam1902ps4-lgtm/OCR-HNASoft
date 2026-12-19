using System;
using System.Text;

namespace HnaVB.UI.QRCode;

internal sealed class QrMatrix
{
	private readonly bool[,] _modules;

	public int Size { get; }

	private QrMatrix(int size)
	{
		Size = size;
		_modules = new bool[size, size];
	}

	public bool GetModule(int x, int y)
	{
		if (x >= 0 && x < Size && y >= 0 && y < Size)
		{
			return _modules[y, x];
		}
		return false;
	}

	public static QrMatrix EncodeText(string text, QrEccLevel ecc)
	{
		return EncodeBytes(Encoding.UTF8.GetBytes(text), ecc);
	}

	public static QrMatrix EncodeBytes(byte[] data, QrEccLevel ecc)
	{
		int num = 1;
		int num2 = 4 + GetCountBits(num) + data.Length * 8;
		while (num <= 40)
		{
			int num3 = GetNumDataCodewords(num, ecc) * 8;
			if (num2 <= num3)
			{
				break;
			}
			num++;
			num2 = 4 + GetCountBits(num) + data.Length * 8;
		}
		if (num > 40)
		{
			throw new ArgumentException("Nội dung văn bản quá dài để tạo mã QR Code (tối đa ~2.900 ký tự byte).");
		}
		BitBuffer bitBuffer = new BitBuffer();
		bitBuffer.AppendBits(4, 4);
		bitBuffer.AppendBits(data.Length, GetCountBits(num));
		for (int i = 0; i < data.Length; i++)
		{
			bitBuffer.AppendBits(data[i], 8);
		}
		int numDataCodewords = GetNumDataCodewords(num, ecc);
		int len = Math.Min(4, numDataCodewords * 8 - bitBuffer.Length);
		bitBuffer.AppendBits(0, len);
		while (bitBuffer.Length % 8 != 0)
		{
			bitBuffer.AppendBits(0, 1);
		}
		byte[] array = new byte[2] { 236, 17 };
		int num4 = 0;
		while (bitBuffer.Length < numDataCodewords * 8)
		{
			bitBuffer.AppendBits(array[num4 % 2], 8);
			num4++;
		}
		byte[] codewords = AddEccAndInterleave(bitBuffer.ToByteArray(), num, ecc);
		int num5 = num * 4 + 17;
		QrMatrix qrMatrix = new QrMatrix(num5);
		bool[,] isFunction = new bool[num5, num5];
		qrMatrix.DrawFunctionPatterns(isFunction, num);
		qrMatrix.DrawFormatBits(isFunction, ecc, 0);
		if (num >= 7)
		{
			qrMatrix.DrawVersionBits(isFunction, num);
		}
		int mask = 0;
		int num6 = int.MaxValue;
		for (int j = 0; j < 8; j++)
		{
			QrMatrix qrMatrix2 = qrMatrix.Clone();
			qrMatrix2.DrawCodewords(codewords, isFunction, j);
			qrMatrix2.DrawFormatBits(isFunction, ecc, j);
			int penaltyScore = qrMatrix2.GetPenaltyScore();
			if (penaltyScore < num6)
			{
				num6 = penaltyScore;
				mask = j;
			}
		}
		qrMatrix.DrawCodewords(codewords, isFunction, mask);
		qrMatrix.DrawFormatBits(isFunction, ecc, mask);
		return qrMatrix;
	}

	private QrMatrix Clone()
	{
		QrMatrix qrMatrix = new QrMatrix(Size);
		Array.Copy(_modules, qrMatrix._modules, _modules.Length);
		return qrMatrix;
	}

	private static int GetCountBits(int version)
	{
		if (version >= 10)
		{
			return 16;
		}
		return 8;
	}

	private void DrawFunctionPatterns(bool[,] isFunction, int version)
	{
		DrawFinder(0, 0, isFunction);
		DrawFinder(Size - 7, 0, isFunction);
		DrawFinder(0, Size - 7, isFunction);
		for (int i = 0; i < Size; i++)
		{
			SetFunctionModule(6, i, i % 2 == 0, isFunction);
			SetFunctionModule(i, 6, i % 2 == 0, isFunction);
		}
		int[] alignmentPatternPositions = GetAlignmentPatternPositions(version);
		for (int j = 0; j < alignmentPatternPositions.Length; j++)
		{
			for (int k = 0; k < alignmentPatternPositions.Length; k++)
			{
				if ((j != 0 || k != 0) && (j != 0 || k != alignmentPatternPositions.Length - 1) && (j != alignmentPatternPositions.Length - 1 || k != 0))
				{
					DrawAlignment(alignmentPatternPositions[j], alignmentPatternPositions[k], isFunction);
				}
			}
		}
		for (int l = 0; l <= 8; l++)
		{
			SetFunctionModule(l, 8, val: false, isFunction);
			SetFunctionModule(8, l, val: false, isFunction);
		}
		for (int m = 0; m < 8; m++)
		{
			SetFunctionModule(Size - 1 - m, 8, val: false, isFunction);
			SetFunctionModule(8, Size - 1 - m, val: false, isFunction);
		}
		SetFunctionModule(8, Size - 8, val: true, isFunction);
		if (version < 7)
		{
			return;
		}
		for (int n = 0; n < 6; n++)
		{
			for (int num = 0; num < 3; num++)
			{
				SetFunctionModule(Size - 11 + num, n, val: false, isFunction);
				SetFunctionModule(n, Size - 11 + num, val: false, isFunction);
			}
		}
	}

	private void DrawFinder(int x, int y, bool[,] isFunction)
	{
		for (int i = -1; i <= 7; i++)
		{
			for (int j = -1; j <= 7; j++)
			{
				int num = x + j;
				int num2 = y + i;
				if (num >= 0 && num < Size && num2 >= 0 && num2 < Size)
				{
					bool val = j >= 0 && j <= 6 && i >= 0 && i <= 6 && (j == 0 || j == 6 || i == 0 || i == 6 || (j >= 2 && j <= 4 && i >= 2 && i <= 4));
					SetFunctionModule(num, num2, val, isFunction);
				}
			}
		}
	}

	private void DrawAlignment(int cx, int cy, bool[,] isFunction)
	{
		for (int i = -2; i <= 2; i++)
		{
			for (int j = -2; j <= 2; j++)
			{
				bool val = Math.Max(Math.Abs(j), Math.Abs(i)) != 1;
				SetFunctionModule(cx + j, cy + i, val, isFunction);
			}
		}
	}

	private void SetFunctionModule(int x, int y, bool val, bool[,] isFunction)
	{
		_modules[y, x] = val;
		isFunction[y, x] = true;
	}

	private void DrawFormatBits(bool[,] isFunction, QrEccLevel ecc, int mask)
	{
		int num = (GetEccFormatBits(ecc) << 3) | mask;
		int num2 = num;
		for (int i = 0; i < 10; i++)
		{
			num2 = (num2 << 1) ^ ((num2 >> 9) * 1335);
		}
		int num3 = ((num << 10) | num2) ^ 0x5412;
		for (int j = 0; j <= 5; j++)
		{
			SetModule(8, j, ((num3 >> j) & 1) != 0);
		}
		SetModule(8, 7, ((num3 >> 6) & 1) != 0);
		SetModule(8, 8, ((num3 >> 7) & 1) != 0);
		SetModule(7, 8, ((num3 >> 8) & 1) != 0);
		for (int k = 9; k < 15; k++)
		{
			SetModule(14 - k, 8, ((num3 >> k) & 1) != 0);
		}
		for (int l = 0; l < 8; l++)
		{
			SetModule(Size - 1 - l, 8, ((num3 >> l) & 1) != 0);
		}
		for (int m = 8; m < 15; m++)
		{
			SetModule(8, Size - 15 + m, ((num3 >> m) & 1) != 0);
		}
	}

	private void DrawVersionBits(bool[,] isFunction, int version)
	{
		int num = version;
		for (int i = 0; i < 12; i++)
		{
			num = (num << 1) ^ ((num >> 11) * 7973);
		}
		int num2 = (version << 12) | num;
		for (int j = 0; j < 18; j++)
		{
			bool val = ((num2 >> j) & 1) != 0;
			int num3 = Size - 11 + j % 3;
			int num4 = j / 3;
			SetModule(num3, num4, val);
			SetModule(num4, num3, val);
		}
	}

	private void DrawCodewords(byte[] codewords, bool[,] isFunction, int mask)
	{
		int num = 0;
		int num2 = codewords.Length * 8;
		for (int num3 = Size - 1; num3 > 0; num3 -= 2)
		{
			if (num3 == 6)
			{
				num3--;
			}
			for (int i = 0; i < Size; i++)
			{
				for (int j = 0; j < 2; j++)
				{
					int num4 = num3 - j;
					int num5 = ((((num3 + 1) & 2) == 0) ? (Size - 1 - i) : i);
					if (!isFunction[num5, num4])
					{
						bool flag = false;
						if (num < num2)
						{
							flag = ((codewords[num >> 3] >> 7 - (num & 7)) & 1) != 0;
							num++;
						}
						bool mask2 = GetMask(mask, num4, num5);
						_modules[num5, num4] = flag ^ mask2;
					}
				}
			}
		}
	}

	private void SetModule(int x, int y, bool val)
	{
		_modules[y, x] = val;
	}

	private static bool GetMask(int mask, int x, int y)
	{
		return mask switch
		{
			0 => (x + y) % 2 == 0, 
			1 => y % 2 == 0, 
			2 => x % 3 == 0, 
			3 => (x + y) % 3 == 0, 
			4 => (y / 2 + x / 3) % 2 == 0, 
			5 => x * y % 2 + x * y % 3 == 0, 
			6 => (x * y % 2 + x * y % 3) % 2 == 0, 
			7 => ((x + y) % 2 + x * y % 3) % 2 == 0, 
			_ => false, 
		};
	}

	private int GetPenaltyScore()
	{
		int num = 0;
		for (int i = 0; i < Size; i++)
		{
			int num2 = 0;
			bool flag = false;
			for (int j = 0; j < Size; j++)
			{
				bool flag2 = _modules[i, j];
				if (j == 0 || flag2 != flag)
				{
					flag = flag2;
					num2 = 1;
					continue;
				}
				num2++;
				if (num2 == 5)
				{
					num += 3;
				}
				else if (num2 > 5)
				{
					num++;
				}
			}
		}
		for (int k = 0; k < Size; k++)
		{
			int num3 = 0;
			bool flag3 = false;
			for (int l = 0; l < Size; l++)
			{
				bool flag4 = _modules[l, k];
				if (l == 0 || flag4 != flag3)
				{
					flag3 = flag4;
					num3 = 1;
					continue;
				}
				num3++;
				if (num3 == 5)
				{
					num += 3;
				}
				else if (num3 > 5)
				{
					num++;
				}
			}
		}
		for (int m = 0; m < Size - 1; m++)
		{
			for (int n = 0; n < Size - 1; n++)
			{
				bool flag5 = _modules[m, n];
				if (flag5 == _modules[m, n + 1] && flag5 == _modules[m + 1, n] && flag5 == _modules[m + 1, n + 1])
				{
					num += 3;
				}
			}
		}
		return num;
	}

	private static int GetEccFormatBits(QrEccLevel ecc)
	{
		return ecc switch
		{
			QrEccLevel.Low => 1, 
			QrEccLevel.Medium => 0, 
			QrEccLevel.Quartile => 3, 
			QrEccLevel.High => 2, 
			_ => 0, 
		};
	}

	private static int[] GetAlignmentPatternPositions(int version)
	{
		if (version == 1)
		{
			return new int[0];
		}
		int num = version / 7 + 2;
		int num2 = ((version == 32) ? 26 : ((version * 4 + num * 2 + 1) / (num * 2 - 2) * 2));
		int[] array = new int[num];
		array[0] = 6;
		int num3 = num - 1;
		int num4 = version * 4 + 10;
		while (num3 >= 1)
		{
			array[num3] = num4;
			num3--;
			num4 -= num2;
		}
		return array;
	}

	private static int GetNumDataCodewords(int version, QrEccLevel ecc)
	{
		return GetTotalCodewords(version) - GetEccCodewordsPerBlock(version, ecc) * GetNumBlocks(version, ecc);
	}

	private static int GetTotalCodewords(int version)
	{
		return (new int[41]
		{
			0, 26, 44, 70, 100, 134, 172, 196, 242, 292,
			346, 404, 466, 532, 581, 655, 733, 815, 901, 991,
			1085, 1156, 1258, 1364, 1474, 1588, 1706, 1828, 1921, 2051,
			2185, 2323, 2465, 2611, 2761, 2876, 3034, 3196, 3362, 3532,
			3706
		})[version];
	}

	private static int GetEccCodewordsPerBlock(int version, QrEccLevel ecc)
	{
		return (new int[41, 4]
		{
			{ 0, 0, 0, 0 },
			{ 7, 10, 13, 17 },
			{ 10, 16, 22, 28 },
			{ 15, 26, 18, 22 },
			{ 20, 18, 26, 16 },
			{ 26, 24, 18, 22 },
			{ 18, 16, 24, 28 },
			{ 20, 18, 18, 26 },
			{ 24, 22, 22, 26 },
			{ 30, 22, 20, 24 },
			{ 18, 26, 24, 28 },
			{ 20, 30, 28, 24 },
			{ 24, 22, 26, 28 },
			{ 26, 22, 24, 22 },
			{ 30, 24, 20, 24 },
			{ 22, 24, 30, 24 },
			{ 24, 28, 24, 30 },
			{ 28, 28, 28, 28 },
			{ 30, 26, 28, 28 },
			{ 28, 26, 26, 26 },
			{ 28, 26, 30, 28 },
			{ 28, 26, 28, 30 },
			{ 28, 28, 30, 24 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 26, 28, 30, 30 },
			{ 28, 28, 28, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 },
			{ 30, 28, 30, 30 }
		})[version, (int)ecc];
	}

	private static int GetNumBlocks(int version, QrEccLevel ecc)
	{
		return (new int[41, 4]
		{
			{ 0, 0, 0, 0 },
			{ 1, 1, 1, 1 },
			{ 1, 1, 1, 1 },
			{ 1, 1, 2, 2 },
			{ 1, 2, 2, 4 },
			{ 1, 2, 4, 4 },
			{ 2, 4, 4, 4 },
			{ 2, 4, 6, 5 },
			{ 2, 4, 6, 6 },
			{ 2, 5, 8, 8 },
			{ 4, 5, 8, 8 },
			{ 4, 5, 8, 11 },
			{ 4, 8, 10, 11 },
			{ 4, 9, 12, 16 },
			{ 4, 9, 16, 16 },
			{ 6, 10, 12, 18 },
			{ 6, 10, 17, 16 },
			{ 6, 11, 16, 19 },
			{ 6, 13, 18, 21 },
			{ 7, 14, 21, 25 },
			{ 8, 16, 20, 25 },
			{ 8, 17, 23, 25 },
			{ 9, 17, 23, 34 },
			{ 9, 18, 25, 30 },
			{ 10, 20, 27, 32 },
			{ 12, 21, 29, 35 },
			{ 12, 23, 34, 37 },
			{ 12, 25, 34, 40 },
			{ 13, 26, 35, 42 },
			{ 14, 28, 38, 45 },
			{ 15, 29, 40, 48 },
			{ 16, 31, 43, 51 },
			{ 17, 33, 45, 54 },
			{ 18, 35, 48, 57 },
			{ 19, 37, 51, 60 },
			{ 19, 38, 53, 63 },
			{ 20, 40, 56, 66 },
			{ 21, 43, 59, 70 },
			{ 22, 45, 62, 74 },
			{ 24, 47, 65, 77 },
			{ 25, 49, 68, 81 }
		})[version, (int)ecc];
	}

	private static byte[] AddEccAndInterleave(byte[] data, int version, QrEccLevel ecc)
	{
		int numBlocks = GetNumBlocks(version, ecc);
		int eccCodewordsPerBlock = GetEccCodewordsPerBlock(version, ecc);
		int totalCodewords = GetTotalCodewords(version);
		_ = data.Length;
		int num = numBlocks - totalCodewords % numBlocks;
		int num2 = totalCodewords / numBlocks - eccCodewordsPerBlock;
		byte[][] array = new byte[numBlocks][];
		byte[][] array2 = new byte[numBlocks][];
		byte[] divisor = ReedSolomonComputeDivisor(eccCodewordsPerBlock);
		int num3 = 0;
		for (int i = 0; i < numBlocks; i++)
		{
			int num4 = num2 + ((i >= num) ? 1 : 0);
			array[i] = new byte[num4];
			Array.Copy(data, num3, array[i], 0, num4);
			num3 += num4;
			array2[i] = ReedSolomonComputeRemainder(array[i], divisor);
		}
		byte[] array3 = new byte[totalCodewords];
		int num5 = 0;
		for (int j = 0; j < num2 + 1; j++)
		{
			for (int k = 0; k < numBlocks; k++)
			{
				if (j < array[k].Length)
				{
					array3[num5++] = array[k][j];
				}
			}
		}
		for (int l = 0; l < eccCodewordsPerBlock; l++)
		{
			for (int m = 0; m < numBlocks; m++)
			{
				array3[num5++] = array2[m][l];
			}
		}
		return array3;
	}

	private static byte[] ReedSolomonComputeDivisor(int degree)
	{
		byte[] array = new byte[degree];
		array[degree - 1] = 1;
		int num = 1;
		for (int i = 0; i < degree; i++)
		{
			for (int j = 0; j < degree; j++)
			{
				array[j] = (byte)ReedSolomonMultiply(array[j], num);
				if (j + 1 < degree)
				{
					array[j] ^= array[j + 1];
				}
			}
			num = ReedSolomonMultiply(num, 2);
		}
		return array;
	}

	private static byte[] ReedSolomonComputeRemainder(byte[] data, byte[] divisor)
	{
		byte[] array = new byte[divisor.Length];
		for (int i = 0; i < data.Length; i++)
		{
			byte y = (byte)(data[i] ^ array[0]);
			Array.Copy(array, 1, array, 0, array.Length - 1);
			array[array.Length - 1] = 0;
			for (int j = 0; j < divisor.Length; j++)
			{
				array[j] ^= (byte)ReedSolomonMultiply(divisor[j], y);
			}
		}
		return array;
	}

	private static int ReedSolomonMultiply(int x, int y)
	{
		int num = 0;
		for (int num2 = 7; num2 >= 0; num2--)
		{
			num = (num << 1) ^ ((num >> 7) * 285);
			num ^= ((y >> num2) & 1) * x;
		}
		return num;
	}
}
