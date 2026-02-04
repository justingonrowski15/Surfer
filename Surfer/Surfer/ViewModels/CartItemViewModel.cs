using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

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
        // TODO: Trigger playback
    }
}
