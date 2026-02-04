using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (playhead ratio 0–1, width in pixels) to a left margin for positioning a vertical playhead bar.</summary>
public class RatioWidthToLeftMarginConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 2 } || values[0] is not double ratio || values[1] is not double width)
            return new Thickness(0);
        var left = Math.Max(0, ratio * width);
        return new Thickness(left, 0, 0, 0);
    }
}
