using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts a peak value (0-1) to half the display height (for stereo top/bottom display).</summary>
public class PeakToHalfHeightConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values.Count == 0 || values[0] is not double peak)
            return 1.0;
        var fullHeight = 40.0;
        if (values.Count > 1 && values[1] is double h && h > 0)
            fullHeight = h;
        var halfHeight = fullHeight / 2.0;
        return Math.Max(1, ScalePeak(peak) * halfHeight);
    }

    private static double ScalePeak(double peak)
    {
        var clamped = Math.Clamp(peak, 0, 1);
        if (clamped <= 0)
            return 0;
        // Log scale to match legacy waveform analyzer settings (SCALE_LOG).
        return Math.Log10(1 + clamped * 9) / Math.Log10(10);
    }
}
