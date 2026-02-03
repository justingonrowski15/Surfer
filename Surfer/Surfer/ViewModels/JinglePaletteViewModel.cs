using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Jingle Palette (Core: 42JinglePalette, DialogJinglePalette).
/// </summary>
public partial class JinglePaletteViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Jingle Palette";

    [ObservableProperty]
    private string _statusMessage = "Jingle Palette – cart banks and jingle selection.";
}
