using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.Json;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (seconds, totalDurationSeconds, width) to a left offset in pixels.</summary>
public class TimeToLeftConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 3 } ||
            values[0] is not double seconds ||
            values[1] is not double total ||
            values[2] is not double width ||
            total <= 0 || width <= 0)
            return 0.0;

        var ratio = Math.Clamp(seconds / total, 0, 1);
        return ratio * width;
    }
}
