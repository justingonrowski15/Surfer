using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (peak 0–1, maxHeight) to display height in pixels. Use with MultiBinding so maxHeight can be bound from VM.</summary>
public class PeakToHeightMultiConverter : IMultiValueConverter
{
    public static readonly double DefaultMaxHeight = 56;

    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 1 } || values[0] is not double peak)
            return 1.0;
        var max = DefaultMaxHeight;
        if (values.Count >= 2 && values[1] is double m && m > 0)
            max = m;
        var height = Math.Max(1, peak * max);
        return height;
    }
}
