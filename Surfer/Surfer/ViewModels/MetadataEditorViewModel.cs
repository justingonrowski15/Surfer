using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>ViewModel for the metadata editor dialog opened from MAM (Songs, Jingles, CLX, Voice).</summary>
public partial class MetadataEditorViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _itemTitle = string.Empty;

    [ObservableProperty]
    private string _itemId = string.Empty;

    [ObservableProperty]
    private string _soundType = "Song";

    [ObservableProperty]
    private string _state = "Valid";

    [ObservableProperty]
    private string _createdInfo = string.Empty;

    [ObservableProperty]
    private string _modifiedInfo = string.Empty;

    [ObservableProperty]
    private string _title = string.Empty;

    [ObservableProperty]
    private string _performer = string.Empty;

    [ObservableProperty]
    private string _length = string.Empty;

    [ObservableProperty]
    private string _path = string.Empty;

    private readonly object? _sourceItem;

    public MetadataEditorViewModel(object? sourceItem)
    {
        _sourceItem = sourceItem;
        _ = LoadFromItemAsync();
    }

    private async Task LoadFromItemAsync()
    {
        if (_sourceItem == null) return;

        switch (_sourceItem)
        {
            case SongItem s:
                ItemTitle = s.PerformerTitleLine;
                ItemId = $"D {s.Id}";
                SoundType = "Song";
                Title = s.Title;
                Performer = s.Performer;
                Length = s.Length;
                ModifiedInfo = s.LastModified;
                var detail = await D42DataService.LoadSongDetailAsync(s.Id);
                if (detail != null)
                {
                    Title = detail.Title;
                    Performer = detail.Performer;
                    ModifiedInfo = detail.LastModified;
                }
                break;
            case JingleItem j:
                ItemTitle = j.Title;
                ItemId = $"S {j.Id}";
                SoundType = "Jingles";
                Title = j.Title;
                Length = j.Length;
                ModifiedInfo = j.LastModified;
                break;
            case CLXItem c:
                ItemTitle = c.Title;
                ItemId = $"C {c.Id}";
                SoundType = "CLX";
                Title = c.Title;
                Length = c.Length;
                ModifiedInfo = c.LastModified;
                break;
            case VoiceItem v:
                ItemTitle = v.Title;
                ItemId = $"V {v.Id}";
                SoundType = "Voice";
                Title = v.Title;
                Length = v.Length;
                ModifiedInfo = v.LastModified;
                break;
            default:
                ItemTitle = "Unknown";
                break;
        }
    }
}
