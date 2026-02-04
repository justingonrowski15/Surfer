using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// ViewModel for the Cart panel (Jingle Palette) in the main bottom panel.
/// Displays audio items with bank selection, timer, and playback controls.
/// </summary>
public partial class CartPanelViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _currentTimer = "00:00";

    [ObservableProperty]
    private int _selectedBank = 1;

    [ObservableProperty]
    private bool _isSoloMode;

    [ObservableProperty]
    private bool _isVoiceOverMode;

    [ObservableProperty]
    private bool _isPaused;

    [ObservableProperty]
    private string _presetName = "TesztMusor";

    [ObservableProperty]
    private string _layoutMode = "2x10";

    [ObservableProperty]
    private bool _autoLoad;

    public ObservableCollection<CartItemViewModel> CartItems { get; } = new();

    public CartPanelViewModel()
    {
        // Initialize 10 slots for 2x10 layout (one column visible at a time; bank 1 = slots 1-10)
        for (int i = 1; i <= 10; i++)
        {
            CartItems.Add(new CartItemViewModel
            {
                ShortcutLabel = $"(F{i})",
                Name = string.Empty,
                Duration = "00:00",
                IsEmpty = true
            });
        }

    }

    [RelayCommand]
    private async Task ImportForSlot(CartItemViewModel? item)
    {
        if (item == null) return;
        var provider = (Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)?.MainWindow?.StorageProvider;
        if (provider == null) return;
        try
        {
            var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = I18nService.GetCaption("RecPanel.Import"),
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Audio files")
                    {
                        Patterns = new[] { "*.mp3", "*.mp2", "*.wav" },
                        MimeTypes = new[] { "audio/mpeg", "audio/wav" }
                    },
                    new FilePickerFileType("MP3") { Patterns = new[] { "*.mp3" } },
                    new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } },
                    FilePickerFileTypes.All
                }
            });
            if (files == null || files.Count == 0) return;
            var file = files[0];
            var path = file.Path.LocalPath;
            var name = Path.GetFileNameWithoutExtension(path);
            var sec = AudioPlaybackService.GetFileLengthSeconds(path);
            var duration = FormatDuration(sec);
            item.FilePath = path;
            item.Name = name;
            item.Duration = duration;
            item.IsEmpty = false;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel Import: {ex.Message}");
        }
    }

    private static string FormatDuration(double seconds)
    {
        var m = (int)(seconds / 60);
        var s = (int)(seconds % 60);
        return $"{m:D2}:{s:D2}";
    }

    /// <summary>Import audio from path into the given slot. Used by drag-drop and external calls. When displayName is set (e.g. from song list drag), slot shows that title; otherwise filename.</summary>
    public void DropImport(string filePath, CartItemViewModel slot, string? displayName = null)
    {
        if (string.IsNullOrWhiteSpace(filePath) || slot == null || !System.IO.File.Exists(filePath)) return;
        var name = !string.IsNullOrWhiteSpace(displayName) ? displayName : System.IO.Path.GetFileNameWithoutExtension(filePath);
        var sec = AudioPlaybackService.GetFileLengthSeconds(filePath);
        var duration = FormatDuration(sec);
        slot.FilePath = filePath;
        slot.Name = name;
        slot.Duration = duration;
        slot.IsEmpty = false;
    }

    [RelayCommand]
    private void RemoveItem(CartItemViewModel? item)
    {
        if (item == null) return;
        item.FilePath = null;
        item.Name = string.Empty;
        item.Duration = "00:00";
        item.IsEmpty = true;
    }

    [RelayCommand]
    private void SelectBank(object? parameter)
    {
        if (parameter is int bank)
            SelectedBank = Math.Clamp(bank, 1, 10);
        else if (parameter is string s && int.TryParse(s, out var b))
            SelectedBank = Math.Clamp(b, 1, 10);
    }

    [RelayCommand]
    private void ToggleSolo()
    {
        IsSoloMode = !IsSoloMode;
    }

    [RelayCommand]
    private void ToggleVoiceOver()
    {
        IsVoiceOverMode = !IsVoiceOverMode;
    }

    [RelayCommand]
    private void TogglePause()
    {
        IsPaused = !IsPaused;
    }

    [RelayCommand]
    private void SetLayout(string layout)
    {
        LayoutMode = layout;
    }

    [RelayCommand]
    private void ToggleAutoLoad()
    {
        AutoLoad = !AutoLoad;
    }
}
