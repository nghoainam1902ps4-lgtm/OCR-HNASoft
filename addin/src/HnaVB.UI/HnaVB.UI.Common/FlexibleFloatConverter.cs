using System;
using System.Globalization;
using System.Windows.Data;
using HnaVB.Core.Serialization;

namespace HnaVB.UI.Common;

public sealed class FlexibleFloatConverter : IValueConverter
{
	public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (value is float f)
		{
			if (float.IsNaN(f) || float.IsInfinity(f))
			{
				return "0";
			}
			return f.ToString("0.##", CultureInfo.InvariantCulture);
		}
		if (value is double d)
		{
			if (double.IsNaN(d) || double.IsInfinity(d))
			{
				return "0";
			}
			return d.ToString("0.##", CultureInfo.InvariantCulture);
		}
		return value.ToString();
	}

	public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
	{
		string text = (value as string)?.Trim();
		if (string.IsNullOrEmpty(text))
		{
			return Binding.DoNothing;
		}
		if (text.EndsWith(".", StringComparison.Ordinal) || text.EndsWith(",", StringComparison.Ordinal) || text == "-")
		{
			return Binding.DoNothing;
		}
		if (JsonProfileRepository.TryParseFlexibleFloat(text, out var result) && !float.IsNaN(result) && !float.IsInfinity(result))
		{
			if (targetType == typeof(double) || targetType == typeof(double?))
			{
				return (double)result;
			}
			return result;
		}
		return Binding.DoNothing;
	}
}
