using System;
using System.Collections.Generic;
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
        vm.RequestShowInputDialog += (title, message, defaultText, callback) =>
        {
            _ = ShowInputDialogAsync(title, message, defaultText, callback);
        };
        vm.RequestImportFileForNewSong += ShowImportFileDialogForNewSong;
        vm.RequestFocusRequiredField += FocusRequiredFieldAndShowMessage;
        vm.RequestShowSaveError += ShowSaveErrorDialog;
        vm.RequestShowSaveSuccessInfo += ShowSaveSuccessInfoDialog;
        vm.RequestShowTempoPicker += ShowTempoPickerDialog;
        vm.PropertyChanged += OnMamViewModelPropertyChanged;
        Loaded += OnMamWindowLoaded;
    }

    private async Task ShowInputDialogAsync(string title, string message, string defaultText, Action<string?> callback)
    {
        try
        {
            var dlg = new InputDialogWindow(title, message, defaultText);
            await dlg.ShowDialog(this);
            callback(dlg.Result);
        }
        catch
        {
            callback(null);
        }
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

    private async void FocusRequiredFieldAndShowMessage(string fieldKey, string message)
    {
        if (DataContext is not ViewModels.MetadataEditorViewModel vm) return;
        vm.ActiveTab = GetTabForField(fieldKey);
        if (!string.IsNullOrWhiteSpace(message))
        {
            try
            {
                var dlg = new ConfirmDialogWindow("Required fields", message);
                await dlg.ShowDialog(this);
            }
            catch
            {
                // Keep focus behavior even if dialog cannot be shown.
            }
        }
        var target = GetControlForField(fieldKey);
        if (target != null)
        {
            Dispatcher.UIThread.Post(() =>
            {
                target.Focus();
                ShakeControl(target);
            });
        }
    }

    private static string GetTabForField(string fieldKey)
    {
        return fieldKey switch
        {
            "Genre" or "ContentText" or "ContentKeywords" or "ContentShortInfo" or "ContentDescription" => "Content",
            "ShortInfo" or "Highlight" or "Fit" or "CueIntro" => "Properties",
            "ScsFeaturing" or "ScsEditor" or "ScsCast" or "ScsFeaturingRole" => "SCS",
            "RecordingTime" or "PlaceOfRecording" or "ModeOfRecording" or "Digitalizer" or "Source" or "Media" => "Production",
            "FirstOnAirDate" or "FirstOnAirTime" or "LastOnAirDate" => "OnAir",
            "ConnectionType" or "Origins" or "Rights" => "Connection",
            "ProvysId" or "ProvysAdditionalInfo" => "Provys",
            "PathExtension" => "BasicData",
            _ => "BasicData"
        };
    }

    private Avalonia.Controls.Control? GetControlForField(string fieldKey)
    {
        return fieldKey switch
        {
            "Title" => MamTitleTextBox,
            "Path" or "PathExtension" => MamPathTextBox,
            "Length" => MamLengthTextBox,
            "Year" => MamYearTextBox,
            "Version" => MamVersionTextBox,
            "RadioStation" => MamRadioStationComboBox,
            "Performer" => MamPerformerComboBox,
            "Publisher" => MamPublisherComboBox,
            "Author1" => MamAuthor1ComboBox,
            "SongCategory" => MamSongCategoryComboBox,
            "Style" => MamStyleComboBox,
            "Language" => MamLanguageComboBox,
            "Origin" => MamOriginComboBox,
            "Ages" => MamAgesComboBox,
            "Mttv" => MamMttvComboBox,
            "OwnProduction" => MamOwnProductionComboBox,
            "Genre" => MamContentGenreTextBox,
            "ContentText" => MamContentTextTextBox,
            "ContentKeywords" => MamContentKeywordsTextBox,
            "ContentShortInfo" => MamContentShortInfoTextBox,
            "ContentDescription" => MamContentDescriptionTextBox,
            "ShortInfo" => MamShortInfoTextBox,
            "Highlight" => MamHighlightComboBox,
            "Fit" => MamFitTextBox,
            "CueIntro" => MamCueIntroTextBox,
            "JingleIntro" => MamJingleIntroTextBox,
            "ScsFeaturing" => MamScsFeaturingTextBox,
            "ScsEditor" => MamScsEditorTextBox,
            "ScsCast" => MamScsCastTextBox,
            "ScsFeaturingRole" => MamScsFeaturingRoleTextBox,
            "RecordingTime" => MamRecordingTimeTextBox,
            "PlaceOfRecording" => MamPlaceOfRecordingTextBox,
            "ModeOfRecording" => MamModeOfRecordingTextBox,
            "Digitalizer" => MamDigitalizerTextBox,
            "Source" => MamSourceTextBox,
            "Media" => MamMediaTextBox,
            "FirstOnAirDate" => MamFirstOnAirDateTextBox,
            "FirstOnAirTime" => MamFirstOnAirTimeTextBox,
            "LastOnAirDate" => MamLastOnAirDateTextBox,
            "ConnectionType" => MamConnectionTypeTextBox,
            "Origins" => MamOriginsTextBox,
            "Rights" => MamRightsTextBox,
            "ProvysId" => MamProvysIdTextBox,
            "ProvysAdditionalInfo" => MamProvysAdditionalInfoTextBox,
            _ => null
        };
    }

    /// <summary>Shake animation for invalid field (sign-in page style).</summary>
    private static async void ShakeControl(Avalonia.Controls.Control control)
    {
        const int stepMs = 40;
        var deltas = new[] { 6, -12, 12, -12, 6, 0 };
        var transform = new Avalonia.Media.TranslateTransform(0, 0);
        control.RenderTransform = transform;
        foreach (var dx in deltas)
        {
            transform.X = dx;
            await Task.Delay(stepMs);
        }
        transform.X = 0;
    }

    private async void ShowSaveErrorDialog(string message)
    {
        try
        {
            var dlg = new ConfirmDialogWindow("Save error", message ?? "An error occurred while saving.");
            await dlg.ShowDialog(this);
        }
        catch { }
    }

    private async void ShowSaveSuccessInfoDialog(string title, string message)
    {
        try
        {
            var dlg = new ConfirmDialogWindow(title, message);
            await dlg.ShowDialog(this);
        }
        catch { }
    }

    private async void ShowTempoPickerDialog(int initialBpm, Action<int?> callback)
    {
        try
        {
            var dlg = new TempoPickerWindow(initialBpm);
            await dlg.ShowDialog(this);
            callback(dlg.Accepted ? dlg.SelectedBpm : null);
        }
        catch
        {
            callback(null);
        }
    }

    private void OnMamViewModelPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(ViewModels.MetadataEditorViewModel.ShowWaveformPanel) ||
            e.PropertyName == nameof(ViewModels.MetadataEditorViewModel.IsLoadingWaveform))
            ScheduleMamWaveformSizeUpdate();
        if (e.PropertyName == nameof(ViewModels.MetadataEditorViewModel.IsLoading) && DataContext is ViewModels.MetadataEditorViewModel vm && !vm.IsLoading)
            Dispatcher.UIThread.Post(SyncPerformerComboBoxFromVm, DispatcherPriority.Loaded);
    }

    /// <summary>Force ComboBox display to match ViewModel after load; Avalonia ComboBox can miss initial SelectedItem binding.</summary>
    private void SyncPerformerComboBoxFromVm()
    {
        if (DataContext is not ViewModels.MetadataEditorViewModel vm) return;
        if (MamPerformerComboBox != null)
            MamPerformerComboBox.SelectedItem = vm.Performer;
        if (MamSongCategoryComboBox != null)
            MamSongCategoryComboBox.SelectedItem = vm.SongCategory;
        if (MamAuthor1ComboBox != null)
            MamAuthor1ComboBox.SelectedItem = vm.Author1;
        if (MamPublisherComboBox != null)
            MamPublisherComboBox.SelectedItem = vm.Publisher;
        if (MamStyleComboBox != null)
            MamStyleComboBox.SelectedItem = vm.Style;
        if (MamLanguageComboBox != null)
            MamLanguageComboBox.SelectedItem = vm.Language;
    }

    private void OnMamWindowLoaded(object? sender, RoutedEventArgs e)
    {
        Loaded -= OnMamWindowLoaded;
        ScheduleMamWaveformSizeUpdate();
        // Fallback: sync ComboBox when window is loaded; VM load may complete before or after Loaded
        Dispatcher.UIThread.Post(() =>
        {
            Dispatcher.UIThread.Post(SyncPerformerComboBoxFromVm, DispatcherPriority.Loaded);
        }, DispatcherPriority.Loaded);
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
