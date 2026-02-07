using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.Json;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (ratio 0–1, width in pixels) to a left offset in pixels.</summary>
public class RatioWidthToLeftConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 2 } || values[0] is not double ratio || values[1] is not double width)
            return 0.0;
        return Math.Max(0, ratio * width);
    }
}
