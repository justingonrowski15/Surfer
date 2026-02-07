using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (startRatio, endRatio, width) to pixel width for selection rectangle.</summary>
public class RatioRangeToWidthConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 3 } ||
            values[0] is not double start ||
            values[1] is not double end ||
            values[2] is not double width)
            return 0.0;

        var min = Math.Max(0, Math.Min(start, end));
        var max = Math.Max(0, Math.Max(start, end));
        return Math.Max(0, (max - min) * width);
    }
}
