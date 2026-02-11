using System;
using System.ComponentModel;
using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using Surfer.Services;

namespace Surfer.Views;

public partial class MetadataEditorWindow : Window
{
    public MetadataEditorWindow()
        : this(null, null)
    {
    }

    /// <summary>ViewModel for MAM dialog; exposed so caller can subscribe to SongDetailSaved / SongDeleted.</summary>
    public ViewModels.MetadataEditorViewModel? MAMViewModel => DataContext as ViewModels.MetadataEditorViewModel;

    private bool _mamWaveformScrollSubscribed;

    /// <param name="sourceItem">SongItem, JingleItem, CLXItem, or VoiceItem.</param>
    /// <param name="cachedSongDetail">When opening MAM for a song, pass preloaded detail from main screen to avoid a second DB call.</param>
    public MetadataEditorWindow(object? sourceItem, SongDetailDto? cachedSongDetail = null)
    {
        InitializeComponent();
        var vm = new ViewModels.MetadataEditorViewModel(sourceItem, cachedSongDetail);
        DataContext = vm;
        vm.RequestClose += _ => Close();
        vm.RequestConfirmDelete += (message, callback) =>
        {
            _ = ShowConfirmDialogAsync(message, callback);
        };
        vm.RequestImportFileForNewSong += ShowImportFileDialogForNewSong;
        vm.RequestFocusRequiredField += FocusRequiredFieldAndShowMessage;
        vm.PropertyChanged += OnMamViewModelPropertyChanged;
        Loaded += OnMamWindowLoaded;
    }

    private async Task ShowConfirmDialogAsync(string message, Action<bool> callback)
    {
        try
        {
            var dlg = new ConfirmDialogWindow("Confirm", message);
            await dlg.ShowDialog(this);
            callback(dlg.Result == true);
        }
        catch
        {
            callback(false);
        }
    }

    private void FocusRequiredFieldAndShowMessage(string fieldKey, string message)
    {
        if (DataContext is not ViewModels.MetadataEditorViewModel vm) return;
        vm.ActiveTab = "BasicData";
        Avalonia.Controls.Control? target = fieldKey switch
        {
            "Title" => MamTitleTextBox,
            "Path" => MamPathTextBox,
            _ => null
        };
        if (target != null)
            Dispatcher.UIThread.Post(() => target.Focus());
    }

    private void OnMamViewModelPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(ViewModels.MetadataEditorViewModel.ShowWaveformPanel) ||
            e.PropertyName == nameof(ViewModels.MetadataEditorViewModel.IsLoadingWaveform))
            ScheduleMamWaveformSizeUpdate();
    }

    private void OnMamWindowLoaded(object? sender, RoutedEventArgs e)
    {
        Loaded -= OnMamWindowLoaded;
        ScheduleMamWaveformSizeUpdate();
    }

    private void ScheduleMamWaveformSizeUpdate()
    {
        Dispatcher.UIThread.Post(UpdateMamWaveformViewSize, DispatcherPriority.Loaded);
    }

    private void UpdateMamWaveformViewSize()
    {
        if (DataContext is not ViewModels.MetadataEditorViewModel vm) return;
        var container = this.FindControl<Grid>("MamWaveformContainer");
        var scrollViewer = this.FindControl<ScrollViewer>("MamWaveformScrollViewer");
        if (container == null || scrollViewer == null) return;
        if (!_mamWaveformScrollSubscribed)
        {
            _mamWaveformScrollSubscribed = true;
            scrollViewer.ScrollChanged += (_, _) => ScheduleMamWaveformSizeUpdate();
        }
        double w = container.Bounds.Width;
        double h = container.Bounds.Height;
        if (w <= 0 && scrollViewer.Bounds.Width > 0) w = scrollViewer.Bounds.Width;
        if (h <= 0 && scrollViewer.Bounds.Height > 0) h = scrollViewer.Bounds.Height;
        if (w <= 0 || h <= 0) return;
        var offset = scrollViewer.Offset.X;
        var extent = scrollViewer.Extent.Width;
        var viewport = scrollViewer.Viewport.Width;
        vm.SetWaveformViewState(w, h, offset, extent, viewport);
    }

    /// <summary>Shows open file dialog for audio import (New song); calls callback with selected path or null on cancel.</summary>
    private async void ShowImportFileDialogForNewSong(Action<string?> callback)
    {
        try
        {
            var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Import audio file",
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Audio")
                    {
                        Patterns = new[] { "*.mp3", "*.mp2", "*.wav", "*.flac", "*.m4a", "*.aac" }
                    }
                }
            });
            if (files.Count >= 1)
                callback(files[0].Path.LocalPath);
            else
                callback(null);
        }
        catch
        {
            callback(null);
        }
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
