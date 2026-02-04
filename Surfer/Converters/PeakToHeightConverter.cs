using System;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts a peak value (0-1) to a display height in pixels.</summary>
public class PeakToHeightConverter : IValueConverter
{
    public static readonly double DefaultMaxHeight = 40;

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is not double peak)
            return 1.0;
        var max = parameter is double m ? m : DefaultMaxHeight;
        var height = Math.Max(1, peak * max);
        return height;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        throw new NotImplementedException();
}
