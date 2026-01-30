using System;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts bound string to bool: true when value equals ConverterParameter (string).</summary>
public class StringEqualsConverter : IValueConverter
{
    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var str = value?.ToString();
        var param = parameter?.ToString();
        return string.Equals(str, param, StringComparison.Ordinal);
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is true && parameter != null)
            return parameter.ToString();
        return null;
    }
}
