using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace Surfer.ViewModels;

/// <summary>
/// Cue Editor (Core: 42NetCueEditor, ComCueEditor_*, Cue points, loop, power intro).
/// </summary>
public partial class CueEditorViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Cue Editor";

    [ObservableProperty]
    private string _statusMessage = "Cue points, loop, and power intro.";

    [ObservableProperty]
    private string _loopInText = "0";

    [ObservableProperty]
    private string _loopOutText = "0";

    public long LoopIn => Surfer.Services.SurferOwnFunctions.CheckLongNumeric(LoopInText);
    public long LoopOut => Surfer.Services.SurferOwnFunctions.CheckLongNumeric(LoopOutText);

    [ObservableProperty]
    private bool _powerIntroEnabled;

    public ObservableCollection<CuePointItem> CuePoints { get; } = new();

    public CueEditorViewModel()
    {
        CuePoints.Add(new CuePointItem { Index = 1, TimeMs = 0, Label = "Start" });
        CuePoints.Add(new CuePointItem { Index = 2, TimeMs = 30000, Label = "Intro end" });
    }
}

public class CuePointItem : ViewModelBase
{
    public int Index { get; set; }
    public long TimeMs { get; set; }
    public string Label { get; set; } = string.Empty;
}
