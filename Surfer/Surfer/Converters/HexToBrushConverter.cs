using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converts a hex color string (e.g. "#5ab86c") to IBrush.</summary>
public class HexToBrushConverter : IValueConverter
{
    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var hex = value?.ToString();
        if (string.IsNullOrWhiteSpace(hex)) return new SolidColorBrush(Colors.Gray);
        try
        {
            return new SolidColorBrush(Color.Parse(hex));
        }
        catch
        {
            return new SolidColorBrush(Colors.Gray);
        }
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
