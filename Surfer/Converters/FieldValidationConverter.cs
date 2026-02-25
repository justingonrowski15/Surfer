using System;
using System.Globalization;
using Avalonia.Data.Converters;
using Avalonia.Media;

namespace Surfer.Converters;

/// <summary>Converter for field validation: value = MetadataEditorViewModel (or ValidationState), parameter = field key. Returns brush (border) or string (message) or bool (has message).</summary>
public class FieldValidationConverter : IValueConverter
{
    public static readonly FieldValidationConverter Instance = new();

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var vm = value as ViewModels.MetadataEditorViewModel;
        var fieldKey = parameter?.ToString();
        if (vm == null || string.IsNullOrEmpty(fieldKey))
            return targetType == typeof(IBrush) ? new SolidColorBrush(Color.Parse("#3d3d44")) : (targetType == typeof(bool) || targetType == typeof(bool?)) ? false : "";

        if (targetType == typeof(IBrush))
            return vm.GetFieldBorderBrush(fieldKey);
        if (targetType == typeof(string))
            return vm.GetFieldValidationMessage(fieldKey);
        if (targetType == typeof(bool) || targetType == typeof(bool?))
            return vm.HasFieldValidationMessage(fieldKey);
        return null;
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => null;
}
