using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (startRatio, endRatio, width) to left margin for selection rectangle.</summary>
public class RatioRangeToLeftMarginConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 3 } ||
            values[0] is not double start ||
            values[1] is not double end ||
            values[2] is not double width)
            return new Thickness(0);

        var min = Math.Max(0, Math.Min(start, end));
        var left = min * width;
        return new Thickness(left, 0, 0, 0);
    }
}
