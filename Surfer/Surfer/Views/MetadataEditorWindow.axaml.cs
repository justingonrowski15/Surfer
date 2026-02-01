using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using Surfer.Services;

namespace Surfer.Views;

public partial class MetadataEditorWindow : Window
{
    /// <param name="sourceItem">SongItem, JingleItem, CLXItem, or VoiceItem.</param>
    /// <param name="cachedSongDetail">When opening MAM for a song, pass preloaded detail from main screen to avoid a second DB call.</param>
    public MetadataEditorWindow(object? sourceItem, SongDetailDto? cachedSongDetail = null)
    {
        InitializeComponent();
        DataContext = new ViewModels.MetadataEditorViewModel(sourceItem, cachedSongDetail);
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
