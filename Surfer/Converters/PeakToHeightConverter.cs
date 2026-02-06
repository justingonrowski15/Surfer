using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts a peak value (0-1) to a display height in pixels.</summary>
public class PeakToHeightConverter : IValueConverter, IMultiValueConverter
{
    public static readonly double DefaultMaxHeight = 40;

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is not double peak)
            return 1.0;
        var max = parameter is double m ? m : DefaultMaxHeight;
        return Math.Max(1, ScalePeak(peak) * max);
    }

    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values.Count == 0 || values[0] is not double peak)
            return 1.0;
        var max = DefaultMaxHeight;
        if (values.Count > 1 && values[1] is double h && h > 0)
            max = h;
        if (parameter is double m)
            max = m;
        return Math.Max(1, ScalePeak(peak) * max);
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        throw new NotImplementedException();

    private static double ScalePeak(double peak)
    {
        var clamped = Math.Clamp(peak, 0, 1);
        if (clamped <= 0)
            return 0;
        // Log scale to match legacy waveform analyzer settings (SCALE_LOG).
        return Math.Log10(1 + clamped * 9) / Math.Log10(10);
    }
}
