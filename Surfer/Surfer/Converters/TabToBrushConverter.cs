using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converts SelectedTab (string) to background Brush: active when value equals ConverterParameter.</summary>
public class TabToBrushConverter : IValueConverter
{
    private static readonly IBrush ActiveBrush = new SolidColorBrush(Color.Parse("#5b9bd5"));
    private static readonly IBrush InactiveBrush = new SolidColorBrush(Color.Parse("#2f2f35"));

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var str = value?.ToString();
        var param = parameter?.ToString();
        return string.Equals(str, param, StringComparison.Ordinal) ? ActiveBrush : InactiveBrush;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}

/// <summary>Converts SelectedTab (string) to foreground Brush: active when value equals ConverterParameter.</summary>
public class TabToForegroundConverter : IValueConverter
{
    private static readonly IBrush ActiveBrush = new SolidColorBrush(Color.Parse("#252529"));
    private static readonly IBrush InactiveBrush = new SolidColorBrush(Color.Parse("#a8a8b2"));

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var str = value?.ToString();
        var param = parameter?.ToString();
        return string.Equals(str, param, StringComparison.Ordinal) ? ActiveBrush : InactiveBrush;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
