using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converts SelectedTab (string) to background Brush: active when value equals ConverterParameter.</summary>
public class TabToBrushConverter : IValueConverter
{
    private static readonly IBrush ActiveBrush = new SolidColorBrush(Color.Parse("#d4a017"));
    private static readonly IBrush InactiveBrush = new SolidColorBrush(Color.Parse("#3f3f46"));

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
    private static readonly IBrush ActiveBrush = new SolidColorBrush(Color.Parse("#252526"));
    private static readonly IBrush InactiveBrush = new SolidColorBrush(Color.Parse("#d4d4d4"));

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var str = value?.ToString();
        var param = parameter?.ToString();
        return string.Equals(str, param, StringComparison.Ordinal) ? ActiveBrush : InactiveBrush;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
