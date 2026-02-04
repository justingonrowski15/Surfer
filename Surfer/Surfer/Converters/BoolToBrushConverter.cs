using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converts bool to Brush: true = gold/highlight, false = inactive gray.</summary>
public class BoolToBrushConverter : IValueConverter
{
    private static readonly IBrush ActiveBrush = new SolidColorBrush(Color.Parse("#c9a227"));
    private static readonly IBrush InactiveBrush = new SolidColorBrush(Color.Parse("#2f2f35"));

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value is true ? ActiveBrush : InactiveBrush;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
