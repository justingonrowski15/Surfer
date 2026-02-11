using System;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Platform.Storage;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class CartPanelView : UserControl
{
    public const string CartImportFormat = "Surfer.CartImport";
    public const string CartImportDisplayNameFormat = "Surfer.CartImportDisplayName";

    /// <summary>Shared format instances so drag source and drop target use the same format identity.</summary>
    public static readonly DataFormat<string> CartImportDataFormat = DataFormat.CreateStringApplicationFormat(CartImportFormat);
    public static readonly DataFormat<string> CartImportDisplayNameDataFormat = DataFormat.CreateStringApplicationFormat(CartImportDisplayNameFormat);

    private readonly CartPanelViewModel _viewModel;

    public CartPanelView()
    {
        InitializeComponent();
        _viewModel = new CartPanelViewModel();
        DataContext = _viewModel;
        Unloaded += (_, _) => _viewModel.Dispose();
    }

    private void OnCartCellDragOver(object? sender, DragEventArgs e)
    {
        if (HasDropData(e.DataTransfer))
            e.DragEffects = DragDropEffects.Copy;
    }

    private void OnCartCellDrop(object? sender, DragEventArgs e)
    {
        if (sender is not Control dropTarget) return;
        var slot = dropTarget.DataContext as CartItemViewModel;
        if (slot == null) return;

        var path = GetDropPath(e.DataTransfer);
        if (string.IsNullOrWhiteSpace(path)) return;

        var displayName = e.DataTransfer?.TryGetValue(CartImportDisplayNameDataFormat);
        _viewModel.DropImport(path, slot, displayName);
    }

    private static bool HasDropData(IDataTransfer? data)
    {
        if (data == null) return false;
        if (data.Contains(DataFormat.Text)) return true;
        if (data.Contains(CartImportDataFormat)) return true;
        if (data.TryGetFiles() is { Length: > 0 }) return true;
        return false;
    }

    private static string? GetDropPath(IDataTransfer? data)
    {
        if (data == null) return null;
        if (data.TryGetValue(CartImportDataFormat) is { } path && !string.IsNullOrWhiteSpace(path))
            return path;
        if (data.TryGetText() is { } text && !string.IsNullOrWhiteSpace(text) &&
            (text.StartsWith("\\\\", StringComparison.Ordinal) || (text.Length >= 2 && text[1] == ':')))
            return text;
        var files = data.TryGetFiles();
        if (files != null && files.Length > 0 && files[0].TryGetLocalPath() is { } localPath)
            return localPath;
        return null;
    }
}
