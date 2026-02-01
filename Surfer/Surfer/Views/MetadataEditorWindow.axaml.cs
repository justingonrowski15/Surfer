using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;

namespace Surfer.Views;

public partial class MetadataEditorWindow : Window
{
    public MetadataEditorWindow(object? sourceItem)
    {
        InitializeComponent();
        DataContext = new ViewModels.MetadataEditorViewModel(sourceItem);
    }

    private void OkButton_OnClick(object? sender, RoutedEventArgs e)
    {
        Close();
    }

    private async void ImportPath_OnClick(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not ViewModels.MetadataEditorViewModel vm) return;
        var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Import file",
            AllowMultiple = false
        });
        if (files.Count >= 1)
        {
            var path = files[0].Path.LocalPath;
            vm.Path = path;
        }
    }
}
