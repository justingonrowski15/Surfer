using System;
using System.Collections.ObjectModel;
using System.Threading.Tasks;
using Avalonia.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>ViewModel for the metadata editor dialog opened from MAM (Songs, Jingles, CLX, Voice).</summary>
public partial class MetadataEditorViewModel : ViewModelBase
{
    [ObservableProperty] private string _itemTitle = string.Empty;
    [ObservableProperty] private string _itemId = string.Empty;
    [ObservableProperty] private string _soundType = "Song";
    [ObservableProperty] private string _state = "Valid";
    [ObservableProperty] private string _createdInfo = string.Empty;
    [ObservableProperty] private string _modifiedInfo = string.Empty;
    [ObservableProperty] private string _title = string.Empty;
    [ObservableProperty] private string _translTitle = string.Empty;
    [ObservableProperty] private string _alternTitle = string.Empty;
    [ObservableProperty] private string _itemTitleField = string.Empty;
    [ObservableProperty] private string _classification = "Original";
    [ObservableProperty] private string _version = string.Empty;
    [ObservableProperty] private string _externalId = string.Empty;
    [ObservableProperty] private string _opusNr = string.Empty;
    [ObservableProperty] private string _radioStation = "All stations";
    [ObservableProperty] private string _songCategory = string.Empty;
    [ObservableProperty] private string _style = string.Empty;
    [ObservableProperty] private string _language = string.Empty;
    [ObservableProperty] private string _origin = string.Empty;
    [ObservableProperty] private string _ages = string.Empty;
    [ObservableProperty] private string _tempo = string.Empty;
    [ObservableProperty] private string _mttv = string.Empty;
    [ObservableProperty] private string _ownProduction = "No";
    [ObservableProperty] private string _publicMedia = "not defined";
    [ObservableProperty] private string _length = string.Empty;
    [ObservableProperty] private string _format = string.Empty;
    [ObservableProperty] private string _path = string.Empty;
    [ObservableProperty] private string _performer = string.Empty;
    [ObservableProperty] private string _performer2Prefix = "&";
    [ObservableProperty] private string _performer2 = string.Empty;
    [ObservableProperty] private string _performer3Prefix = "&";
    [ObservableProperty] private string _performer3 = string.Empty;
    [ObservableProperty] private string _additionalPerformers = string.Empty;
    [ObservableProperty] private string _performMode = string.Empty;
    [ObservableProperty] private string _album = string.Empty;
    [ObservableProperty] private string _trackNr = string.Empty;
    [ObservableProperty] private string _publisher = string.Empty;
    [ObservableProperty] private string _author1 = string.Empty;
    [ObservableProperty] private string _author2 = string.Empty;
    [ObservableProperty] private string _author3 = string.Empty;
    [ObservableProperty] private string _additionalAuthors = string.Empty;
    [ObservableProperty] private string _authorRole = string.Empty;
    [ObservableProperty] private string _shortInfo = string.Empty;
    [ObservableProperty] private string _year = string.Empty;
    [ObservableProperty] private string _firstDay = string.Empty;
    [ObservableProperty] private string _lastDay = string.Empty;
    [ObservableProperty] private string _deletedOn = string.Empty;

    public ObservableCollection<string> ClassificationItems { get; } = new() { "Original", "Version", "Mix" };
    public ObservableCollection<string> RadioStationItems { get; } = new() { "All stations", "Demo 2", "Demo Radio" };
    public ObservableCollection<string> SongCategoryItems { get; } = new();
    public ObservableCollection<string> StyleItems { get; } = new();
    public ObservableCollection<string> LanguageItems { get; } = new();
    public ObservableCollection<string> OriginItems { get; } = new() { "Domestic", "Foreign" };
    public ObservableCollection<string> MttvItems { get; } = new() { "Yes", "No" };
    public ObservableCollection<string> OwnProductionItems { get; } = new() { "Yes", "No" };
    public ObservableCollection<string> AgesItems { get; } = new() { "undefined", "G rated", "6", "12", "16", "18", "prohibited" };
    public ObservableCollection<string> PublicMediaItems { get; } = new() { "not defined", "T", "H", "F" };
    public ObservableCollection<string> PerformerPrefixItems { get; } = new() { "&", "and", "with", "feat.", "vs.", "pres." };
    public ObservableCollection<string> PerformModeItems { get; } = new()
    {
        "Make Voice", "Female Voice", "Duet", "Group", "Instrumental", "Acapella", "Mixed chorus", "Piano"
    };
    public ObservableCollection<string> PerformerItems { get; } = new();
    public ObservableCollection<string> AlbumItems { get; } = new();
    public ObservableCollection<string> PublisherItems { get; } = new();
    public ObservableCollection<string> AuthorItems { get; } = new();

    public IBrush StateBrush => string.Equals(State, "Valid", StringComparison.OrdinalIgnoreCase)
        ? new SolidColorBrush(Color.Parse("#5ab86c"))
        : new SolidColorBrush(Color.Parse("#6c6c74"));

    private readonly object? _sourceItem;

    public MetadataEditorViewModel(object? sourceItem)
    {
        _sourceItem = sourceItem;
        _ = LoadFromItemAsync();
    }

    partial void OnStateChanged(string value) => OnPropertyChanged(nameof(StateBrush));

    [RelayCommand]
    private async Task Export()
    {
        // Placeholder for export logic
        await Task.CompletedTask;
    }

    [RelayCommand]
    private void ImportPath()
    {
        // Handled in code-behind with StorageProvider
    }

    private async Task LoadFromItemAsync()
    {
        if (_sourceItem == null) return;

        var soundType = _sourceItem switch
        {
            SongItem => "Song",
            JingleItem => "Jingles",
            CLXItem => "CLX",
            VoiceItem => "Voice",
            _ => "Song"
        };
        SoundType = soundType;
        await LoadDropdownDataAsync(soundType);

        switch (_sourceItem)
        {
            case SongItem s:
                ItemTitle = s.PerformerTitleLine;
                ItemId = $"D {s.Id}";
                Title = s.Title;
                Performer = s.Performer;
                Length = s.Length;
                ModifiedInfo = s.LastModified;
                var detail = await D42DataService.LoadSongDetailAsync(s.Id);
                if (detail != null)
                {
                    Title = detail.Title;
                    Performer = detail.Performer;
                    Author1 = detail.Author;
                    Publisher = detail.Publisher;
                    SongCategory = detail.Category;
                    Style = detail.Style;
                    Tempo = detail.TempoDisplay;
                    Language = detail.Language;
                    Version = detail.Version;
                    ShortInfo = detail.ShortInfo;
                    Year = detail.Year;
                    Origin = MapOriginFromDb(detail.Origin);
                    Mttv = detail.Mttv;
                    Ages = string.IsNullOrWhiteSpace(detail.AgeRating) ? "undefined" : detail.AgeRating;
                    ModifiedInfo = detail.LastModified;
                    if (string.IsNullOrWhiteSpace(Origin)) Origin = "Domestic";
                    if (string.IsNullOrWhiteSpace(Mttv)) Mttv = "No";
                    if (string.IsNullOrWhiteSpace(OwnProduction)) OwnProduction = "No";
                }
                break;
            case JingleItem j:
                ItemTitle = j.Title;
                ItemId = $"S {j.Id}";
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
                Title = v.Title;
                Length = v.Length;
                ModifiedInfo = v.LastModified;
                break;
            default:
                ItemTitle = "Unknown";
                break;
        }
    }

    private async Task LoadDropdownDataAsync(string soundType)
    {
        SongCategoryItems.Clear();
        StyleItems.Clear();
        LanguageItems.Clear();
        PerformerItems.Clear();
        AlbumItems.Clear();
        PublisherItems.Clear();
        AuthorItems.Clear();

        if (string.Equals(soundType, "Song", StringComparison.OrdinalIgnoreCase))
        {
            foreach (var t in await D42DataService.LoadSongCategoryTitlesAsync())
                SongCategoryItems.Add(t);
        }
        else
        {
            foreach (var t in await D42DataService.LoadSignalGroupTitlesAsync())
                SongCategoryItems.Add(t);
        }

        foreach (var t in await D42DataService.LoadStyleTitlesAsync()) StyleItems.Add(t);
        foreach (var t in await D42DataService.LoadLanguageTitlesAsync()) LanguageItems.Add(t);
        foreach (var t in await D42DataService.LoadPerformerTitlesAsync()) PerformerItems.Add(t);
        foreach (var t in await D42DataService.LoadAlbumTitlesAsync()) AlbumItems.Add(t);
        foreach (var t in await D42DataService.LoadPublisherTitlesAsync()) PublisherItems.Add(t);
        foreach (var t in await D42DataService.LoadAuthorTitlesAsync()) AuthorItems.Add(t);
    }

    private static string MapOriginFromDb(string origin)
    {
        if (string.IsNullOrWhiteSpace(origin)) return "Domestic";
        if (string.Equals(origin, "Foreign", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(origin, "Külföldi", StringComparison.OrdinalIgnoreCase) ||
            origin == "0" || origin == "K") return "Foreign";
        return "Domestic";
    }
}
