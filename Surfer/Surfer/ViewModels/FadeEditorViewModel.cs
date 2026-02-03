using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace Surfer.ViewModels;

/// <summary>
/// Fade Editor (Core: FadeEditor_Common_*, PFL, waveforms). Multi-track, PFL, waveform placeholder.
/// </summary>
public partial class FadeEditorViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Fade Editor";

    [ObservableProperty]
    private string _statusMessage = "Multi-track fade editor. PFL and waveform display.";

    [ObservableProperty]
    private bool _isPflActive;

    [ObservableProperty]
    private string _waveformPlaceholder = "[ Waveform display – not yet implemented ]";

    public ObservableCollection<FadeTrackItem> Tracks { get; } = new();

    public FadeEditorViewModel()
    {
        for (int i = 1; i <= 4; i++)
            Tracks.Add(new FadeTrackItem { TrackIndex = i, Name = $"Track {i}", Volume = 100 });
    }
}

public class FadeTrackItem : ViewModelBase
{
    public int TrackIndex { get; set; }
    public string Name { get; set; } = string.Empty;
    public int Volume { get; set; }
}
