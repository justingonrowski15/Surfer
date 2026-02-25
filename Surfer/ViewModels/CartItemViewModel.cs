using System.IO;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// Represents a single slot in the cart panel (jingle/sound clip).
/// </summary>
public partial class CartItemViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _shortcutLabel = string.Empty;

    [ObservableProperty]
    private string _name = string.Empty;

    [ObservableProperty]
    private string _duration = "00:00";

    [ObservableProperty]
    private bool _isEmpty = true;

    /// <summary>Full path to the audio file. Null when empty.</summary>
    [ObservableProperty]
    private string? _filePath;

    [RelayCommand]
    private void Play()
    {
        if (IsEmpty || string.IsNullOrWhiteSpace(FilePath) || !File.Exists(FilePath))
            return;

        // Trigger playback using AudioPlaybackService
        var (ok, message) = AudioPlaybackService.Play(FilePath, fromStart: true);
        if (!ok)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CART", $"Play failed for {Name}: {message}");
        }
    }
}
