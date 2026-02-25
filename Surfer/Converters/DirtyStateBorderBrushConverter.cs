using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converts dirty-state bool to title border brush (dirty = red, clean = default gray).</summary>
public sealed class DirtyStateBorderBrushConverter : IValueConverter
{
    private static readonly IBrush DirtyBrush = new SolidColorBrush(Color.Parse("#e8a8a8"));
    private static readonly IBrush CleanBrush = new SolidColorBrush(Color.Parse("#3d3d44"));

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return value is true ? DirtyBrush : CleanBrush;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
