using System;
using System.Collections.Generic;
using System.Globalization;
using Avalonia.Data.Converters;

namespace Surfer.Converters;

/// <summary>Converts (waveform area width, peak count) to bar width in pixels so bars fill the width. Minimum 1px.</summary>
public class BarWidthConverter : IMultiValueConverter
{
    public object? Convert(IList<object?> values, Type targetType, object? parameter, CultureInfo culture)
    {
        if (values is not { Count: >= 2 }) return 2.0;
        var width = values[0] is double w ? w : 400.0;
        var count = values[1] is int c ? c : (values[1] is long l ? (int)l : 1);
        if (count < 1) count = 1;
        var barWidth = width / count;
        return Math.Max(1.0, barWidth);
    }
}
