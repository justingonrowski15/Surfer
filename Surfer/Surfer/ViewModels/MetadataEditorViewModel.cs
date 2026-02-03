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
    /// <summary>Active tab: BasicData, Properties, Content, SCS, Production, OnAir, Connection, Provys, Categories, Trash.</summary>
    [ObservableProperty] private string _activeTab = "BasicData";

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

    // ----- Properties tab -----
    [ObservableProperty] private string _highlight = "No highlights";
    [ObservableProperty] private string _fit = "10";
    [ObservableProperty] private string _propertiesTempoDisplay = "Nincs adat"; // "No data" - shown next to Tempo "..." button
    [ObservableProperty] private string _propertiesStart = "not defined";
    [ObservableProperty] private string _propertiesStartValue = "0";
    [ObservableProperty] private string _propertiesEnd = "not defined";
    [ObservableProperty] private string _propertiesEndValue = "0";
    [ObservableProperty] private decimal? _propertiesBpm = 0;
    [ObservableProperty] private string _cueStart = "00:00.000";
    [ObservableProperty] private string _cueTotal = "03:46.962";
    [ObservableProperty] private string _cueIntro = "00:15.320";
    [ObservableProperty] private decimal? _cueVolume = 0;
    [ObservableProperty] private string _cueNext = "00:02.967";
    [ObservableProperty] private string _cueFadeout = "00:01.000";
    [ObservableProperty] private string _cueLoopStart = "00:00.000";
    [ObservableProperty] private string _cueLoopEnd = "00:00.000";
    [ObservableProperty] private string _cueEnd = "00:02.595";
    [ObservableProperty] private string _cueTeaserStart = "02:55.230";
    [ObservableProperty] private string _cueTeaserEnd = "03:03.550";
    [ObservableProperty] private bool _visibleOnAir = true;
    [ObservableProperty] private bool _autoEditing = true;

    // ----- Content tab -----
    [ObservableProperty] private string _contentText = string.Empty;
    [ObservableProperty] private string _contentGenre = string.Empty;
    [ObservableProperty] private string _contentKeywords = string.Empty;
    [ObservableProperty] private string _contentShortInfo = string.Empty;
    [ObservableProperty] private string _contentDescription = string.Empty;
    [ObservableProperty] private string _onlinePictureLabel = string.Empty;       // empty or path/caption
    [ObservableProperty] private string _firstPerformerPictureLabel = "no picture";
    [ObservableProperty] private string _songSinglePictureLabel = "no picture"; // or album title when set

    // ----- SCS tab -----
    [ObservableProperty] private string _scsFeaturing = string.Empty;
    [ObservableProperty] private string _scsFeaturingBiographicalData = string.Empty;
    [ObservableProperty] private string _scsFeaturingRole = string.Empty;
    [ObservableProperty] private string _scsEditor = string.Empty;
    [ObservableProperty] private string _scsEditor2 = string.Empty;
    [ObservableProperty] private string _scsCast = string.Empty;

    // ----- Production tab -----
    [ObservableProperty] private string _recordingTime = string.Empty;
    [ObservableProperty] private string _placeOfRecording = string.Empty;
    [ObservableProperty] private string _modeOfRecording = string.Empty;
    [ObservableProperty] private string _digitalizer = string.Empty;
    [ObservableProperty] private string _modTime = string.Empty;
    [ObservableProperty] private string _modPlace = string.Empty;
    [ObservableProperty] private string _modMode = string.Empty;
    [ObservableProperty] private string _modifier = string.Empty;
    [ObservableProperty] private string _source = string.Empty;
    [ObservableProperty] private string _media = string.Empty;
    [ObservableProperty] private string _quality = string.Empty;
    [ObservableProperty] private string _mfnIdentifier = string.Empty;
    [ObservableProperty] private string _archiveRegisteredBy = string.Empty;
    [ObservableProperty] private string _dataEntryTime = string.Empty;
    [ObservableProperty] private string _placeOfDataEntry = string.Empty;
    [ObservableProperty] private string _modeOfDataEntry = string.Empty;
    [ObservableProperty] private string _registeredBy = string.Empty;
    [ObservableProperty] private string _dataEntryModTime = string.Empty;
    [ObservableProperty] private string _dataEntryModPlace = string.Empty;
    [ObservableProperty] private string _dataEntryModMode = string.Empty;
    [ObservableProperty] private string _dataEntryModifier = string.Empty;
    [ObservableProperty] private string _lectoredBy = string.Empty;
    [ObservableProperty] private string _validityDate = string.Empty;
    [ObservableProperty] private string _copyrightsValidThrough = string.Empty;

    // ----- On air tab -----
    [ObservableProperty] private string _firstOnAirDate = string.Empty;
    [ObservableProperty] private string _firstOnAirTime = string.Empty;
    [ObservableProperty] private string _firstOnAirRadio = string.Empty;
    [ObservableProperty] private string _lastOnAirDate = string.Empty;
    [ObservableProperty] private string _lastOnAirTime = string.Empty;
    [ObservableProperty] private string _lastOnAirRadio = string.Empty;
    [ObservableProperty] private string _additionalOnAirDates = string.Empty;
    [ObservableProperty] private string _additionalOnAirTimes = string.Empty;
    [ObservableProperty] private string _additionalOnAirRadios = string.Empty;

    // ----- Connection tab -----
    [ObservableProperty] private string _connectionType = string.Empty;
    [ObservableProperty] private string _origins = string.Empty;
    [ObservableProperty] private string _originsTime = string.Empty;
    [ObservableProperty] private string _rights = string.Empty;
    [ObservableProperty] private string _internalRights = string.Empty;
    [ObservableProperty] private string _externalRights = string.Empty;

    // ----- Provys tab -----
    [ObservableProperty] private string _provysId = string.Empty;
    [ObservableProperty] private string _provysAdditionalInfo = string.Empty;

    // ----- Categories tab -----
    [ObservableProperty] private string _categoriesRadioFilter = "All stations";
    [ObservableProperty] private bool _onlyChannelOwnCategories;
    [ObservableProperty] private bool _categoriesKompaktalas;
    public ObservableCollection<CategoryRowViewModel> CategoryRows { get; } = new();

    // ----- Trash tab -----
    [ObservableProperty] private string _trashRadioFilter = "All stations";
    [ObservableProperty] private bool _trashOnlyOwnCategories;
    public ObservableCollection<TrashRowViewModel> TrashRows { get; } = new();

    public ObservableCollection<string> HighlightItems { get; } = new() { "No highlights" };
    public ObservableCollection<string> FitItems { get; } = new() { "10" };
    public ObservableCollection<string> StartEndItems { get; } = new() { "not defined" };

    /// <summary>Day filter: 24 rows (hours 00–23), each row has 7 day cells (Mo–Su).</summary>
    public ObservableCollection<DayFilterRow> DayFilterRows { get; } = new();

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

    public bool ShowBasicDataContent => ActiveTab == "BasicData";
    public bool ShowPropertiesContent => ActiveTab == "Properties";
    public bool ShowContentContent => ActiveTab == "Content";
    public bool ShowScsContent => ActiveTab == "SCS";
    public bool ShowProductionContent => ActiveTab == "Production";
    public bool ShowOnAirContent => ActiveTab == "OnAir";
    public bool ShowConnectionContent => ActiveTab == "Connection";
    public bool ShowProvysContent => ActiveTab == "Provys";
    public bool ShowCategoriesContent => ActiveTab == "Categories";
    public bool ShowTrashContent => ActiveTab == "Trash";
    public bool ShowPerformersColumn => ActiveTab == "BasicData";

    public IBrush BasicDataTabBrush => ActiveTab == "BasicData" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush PropertiesTabBrush => ActiveTab == "Properties" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush ContentTabBrush => ActiveTab == "Content" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush ScsTabBrush => ActiveTab == "SCS" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush ProductionTabBrush => ActiveTab == "Production" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush OnAirTabBrush => ActiveTab == "OnAir" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush ConnectionTabBrush => ActiveTab == "Connection" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush ProvysTabBrush => ActiveTab == "Provys" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush CategoriesTabBrush => ActiveTab == "Categories" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush TrashTabBrush => ActiveTab == "Trash" ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));

    partial void OnActiveTabChanged(string value)
    {
        OnPropertyChanged(nameof(ShowBasicDataContent));
        OnPropertyChanged(nameof(ShowPropertiesContent));
        OnPropertyChanged(nameof(ShowContentContent));
        OnPropertyChanged(nameof(ShowScsContent));
        OnPropertyChanged(nameof(ShowProductionContent));
        OnPropertyChanged(nameof(ShowOnAirContent));
        OnPropertyChanged(nameof(ShowConnectionContent));
        OnPropertyChanged(nameof(ShowProvysContent));
        OnPropertyChanged(nameof(ShowCategoriesContent));
        OnPropertyChanged(nameof(ShowTrashContent));
        OnPropertyChanged(nameof(ShowPerformersColumn));
        OnPropertyChanged(nameof(BasicDataTabBrush));
        OnPropertyChanged(nameof(PropertiesTabBrush));
        OnPropertyChanged(nameof(ContentTabBrush));
        OnPropertyChanged(nameof(ScsTabBrush));
        OnPropertyChanged(nameof(ProductionTabBrush));
        OnPropertyChanged(nameof(OnAirTabBrush));
        OnPropertyChanged(nameof(ConnectionTabBrush));
        OnPropertyChanged(nameof(ProvysTabBrush));
        OnPropertyChanged(nameof(CategoriesTabBrush));
        OnPropertyChanged(nameof(TrashTabBrush));
    }

    /// <summary>True while dropdowns and song detail are loading; show spinner.</summary>
    [ObservableProperty]
    private bool _isLoading = true;

    /// <summary>True when form is in edit mode (fields editable); false = read-only.</summary>
    [ObservableProperty]
    private bool _isEditMode;

    /// <summary>True when editing a new entry (New song) with no source item.</summary>
    [ObservableProperty]
    private bool _isNewEntry;

    /// <summary>Short status message (e.g. "Saved.", "Delete not implemented.").</summary>
    [ObservableProperty]
    private string _statusMessage = string.Empty;

    /// <summary>Raised when user chooses OK (true) or Cancel (false); window should close.</summary>
    public event Action<bool>? RequestClose;

    /// <summary>Raised when Delete needs confirmation; callback(confirmed) after user chooses.</summary>
    public event Action<string, Action<bool>>? RequestConfirmDelete;

    private readonly object? _sourceItem;
    private readonly SongDetailDto? _cachedSongDetail;

    /// <param name="sourceItem">SongItem, JingleItem, CLXItem, or VoiceItem.</param>
    /// <param name="cachedSongDetail">When opening MAM for a song, pass preloaded detail from main screen to avoid a second DB call.</param>
    public MetadataEditorViewModel(object? sourceItem, SongDetailDto? cachedSongDetail = null)
    {
        _sourceItem = sourceItem;
        _cachedSongDetail = cachedSongDetail;
        InitializeDayFilter();
        InitializeCategorySampleRows();
        InitializeTrashSampleRows();
        _ = LoadFromItemAsync();
    }

    private void InitializeCategorySampleRows()
    {
        CategoryRows.Clear();
        var colors = new[] { "#5ab86c", "#d95450", "#e89b4d", "#5b9bd5", "#e8c547" };
        for (int i = 1; i <= 5; i++)
            CategoryRows.Add(new CategoryRowViewModel
            {
                ColorHex = colors[i - 1],
                SongCategory = $"Category {i:D2}",
                Abbreviation = $"CAT{i}",
                ShortInfo = "Yes",
                SongMaxFreq = "00. 02:00:00",
                PerformerMaxFreq = "00. 01:00:00",
                Deviation = "00. 01:00:00",
                RadioStation = "minden állomás"
            });
        CategoryRows.Add(new CategoryRowViewModel
        {
            SongCategory = "Nincs adat",
            Abbreviation = "N/A",
            ShortInfo = "Yes",
            SongMaxFreq = "00. 02:00:00",
            PerformerMaxFreq = "00. 01:00:00",
            Deviation = "00. 01:00:00",
            RadioStation = "Nincs adat"
        });
    }

    private void InitializeTrashSampleRows()
    {
        TrashRows.Clear();
        // Real data would come from server; leave empty or add sample in LoadFromItemAsync
    }

    private void InitializeDayFilter()
    {
        DayFilterRows.Clear();
        for (int hour = 0; hour < 24; hour++)
        {
            var row = new DayFilterRow(hour);
            for (int d = 0; d < 7; d++) row.SetDay(d, true);
            DayFilterRows.Add(row);
        }
    }

    partial void OnStateChanged(string value) => OnPropertyChanged(nameof(StateBrush));

    /// <summary>Core: PerformMetaDataAction("new") – add-new mode, form clear, edit on.</summary>
    [RelayCommand]
    private void NewSong()
    {
        IsNewEntry = true;
        IsEditMode = true;
        ItemTitle = string.Empty;
        ItemId = string.Empty;
        Title = string.Empty;
        Performer = string.Empty;
        Length = string.Empty;
        ModifiedInfo = string.Empty;
        ShortInfo = string.Empty;
        Year = string.Empty;
        SongCategory = string.Empty;
        Style = string.Empty;
        Language = string.Empty;
        Author1 = string.Empty;
        Publisher = string.Empty;
        StatusMessage = string.Empty;
    }

    /// <summary>Core: PerformMetaDataAction("change") – reload from source, edit on, change-sound.</summary>
    [RelayCommand]
    private async Task Change()
    {
        if (_sourceItem == null) return;
        IsNewEntry = false;
        await LoadFromItemAsync().ConfigureAwait(false);
        StatusMessage = string.Empty;
    }

    /// <summary>Core: PerformMetaDataAction("cancel") – close without saving.</summary>
    [RelayCommand]
    private void Cancel()
    {
        RequestClose?.Invoke(false);
    }

    /// <summary>Core: PerformMetaDataAction("edit") – switch to edit mode (no reload).</summary>
    [RelayCommand]
    private void Edit()
    {
        IsEditMode = true;
        StatusMessage = string.Empty;
    }

    /// <summary>Core: PerformMetaDataAction("save") – persist metadata to DB (Song, Jingle, CLX, Voice) or INSERT new song.</summary>
    [RelayCommand]
    private async Task Save()
    {
        if (IsNewEntry && SoundType == "Song")
        {
            var (newId, insertError) = await MAMDataGet.InsertSongForMAMAsync(Title, ShortInfo, Year, Version).ConfigureAwait(false);
            if (newId > 0)
            {
                IsNewEntry = false;
                IsEditMode = false;
                ItemId = $"D {newId}";
                StatusMessage = "Saved (new song).";
                ModifiedInfo = DateTime.Now.ToString("yyyy.MM.dd HH:mm:ss");
            }
            else
                StatusMessage = insertError ?? "Insert failed.";
            return;
        }
        if (_sourceItem == null)
        {
            StatusMessage = "No item to save.";
            return;
        }
        bool success = false;
        string? error = null;
        switch (_sourceItem)
        {
            case SongItem song:
                (success, error) = await MAMDataGet.SaveSongForMAMAsync(song.Id, Title, ShortInfo, Year, Version).ConfigureAwait(false);
                break;
            case JingleItem jingle:
                (success, error) = await MAMDataGet.SaveJingleOrCLXForMAMAsync(jingle.Id, Title).ConfigureAwait(false);
                break;
            case CLXItem clx:
                (success, error) = await MAMDataGet.SaveJingleOrCLXForMAMAsync(clx.Id, Title).ConfigureAwait(false);
                break;
            case VoiceItem voice:
                (success, error) = await MAMDataGet.SaveVoiceForMAMAsync(voice.Id, Title).ConfigureAwait(false);
                break;
            default:
                StatusMessage = "Save not supported for this item type.";
                return;
        }
        if (success)
        {
            IsEditMode = false;
            StatusMessage = "Saved.";
            ModifiedInfo = DateTime.Now.ToString("yyyy.MM.dd HH:mm:ss");
        }
        else
            StatusMessage = error ?? "Save failed.";
    }

    /// <summary>Core: PerformMetaDataAction("delete") – confirm then hard-delete (Song, Jingle, CLX, Voice).</summary>
    [RelayCommand]
    private void Delete()
    {
        if (_sourceItem == null)
        {
            StatusMessage = "No item to delete.";
            return;
        }
        switch (_sourceItem)
        {
            case SongItem song:
                RequestConfirmDelete?.Invoke("Delete this song?", confirmed => { if (confirmed) _ = DeleteSongConfirmedAsync(song.Id); });
                break;
            case JingleItem jingle:
                RequestConfirmDelete?.Invoke("Delete this jingle?", confirmed => { if (confirmed) _ = DeleteJingleOrCLXConfirmedAsync(jingle.Id); });
                break;
            case CLXItem clx:
                RequestConfirmDelete?.Invoke("Delete this CLX item?", confirmed => { if (confirmed) _ = DeleteJingleOrCLXConfirmedAsync(clx.Id); });
                break;
            case VoiceItem voice:
                RequestConfirmDelete?.Invoke("Delete this voice item?", confirmed => { if (confirmed) _ = DeleteVoiceConfirmedAsync(voice.Id); });
                break;
            default:
                StatusMessage = "Delete not supported for this item type.";
                break;
        }
    }

    private async Task DeleteSongConfirmedAsync(long songId)
    {
        var (success, error) = await MAMDataGet.DeleteSongForMAMAsync(songId).ConfigureAwait(false);
        if (success)
            RequestClose?.Invoke(true);
        else
            StatusMessage = error ?? "Delete failed.";
    }

    private async Task DeleteJingleOrCLXConfirmedAsync(long id)
    {
        var (success, error) = await MAMDataGet.DeleteJingleOrCLXForMAMAsync(id).ConfigureAwait(false);
        if (success)
            RequestClose?.Invoke(true);
        else
            StatusMessage = error ?? "Delete failed.";
    }

    private async Task DeleteVoiceConfirmedAsync(long id)
    {
        var (success, error) = await MAMDataGet.DeleteVoiceForMAMAsync(id).ConfigureAwait(false);
        if (success)
            RequestClose?.Invoke(true);
        else
            StatusMessage = error ?? "Delete failed.";
    }

    [RelayCommand]
    private void Ok()
    {
        RequestClose?.Invoke(true);
    }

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
        if (_sourceItem == null)
        {
            IsLoading = false;
            return;
        }
        IsNewEntry = false;

        var soundType = _sourceItem switch
        {
            SongItem => "Song",
            JingleItem => "Jingles",
            CLXItem => "CLX",
            VoiceItem => "Voice",
            WavItem => "Wav",
            _ => "Song"
        };
        SoundType = soundType;

        // Show row data immediately so window feels responsive
        switch (_sourceItem)
        {
            case SongItem s:
                ItemTitle = s.PerformerTitleLine;
                ItemId = $"D {s.Id}";
                Title = s.Title;
                Performer = s.Performer;
                Length = s.Length;
                ModifiedInfo = s.LastModified;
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
            case WavItem w:
                ItemTitle = w.FileName;
                ItemId = "Wav";
                Title = w.FileName;
                Path = w.FullPath;
                Length = w.Length;
                ModifiedInfo = w.LastModified;
                break;
            default:
                ItemTitle = "Unknown";
                break;
        }

        try
        {
            // MAM dialog: Core-style LoadAllDropdownDataForMAM (MAMDataGet)
            var (dropdownData, dropdownError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync(soundType).ConfigureAwait(false);
            if (dropdownError == null && dropdownData != null)
            {
                SongCategoryItems.Clear();
                StyleItems.Clear();
                LanguageItems.Clear();
                PerformerItems.Clear();
                AlbumItems.Clear();
                PublisherItems.Clear();
                AuthorItems.Clear();
                foreach (var t in dropdownData.SongCategoryOrSignalGroupTitles) SongCategoryItems.Add(t);
                foreach (var t in dropdownData.StyleTitles) StyleItems.Add(t);
                foreach (var t in dropdownData.LanguageTitles) LanguageItems.Add(t);
                foreach (var t in dropdownData.PerformerTitles) PerformerItems.Add(t);
                foreach (var t in dropdownData.AlbumTitles) AlbumItems.Add(t);
                foreach (var t in dropdownData.PublisherTitles) PublisherItems.Add(t);
                foreach (var t in dropdownData.AuthorTitles) AuthorItems.Add(t);
            }

            // Song detail: use cached if provided, else Core-style LoadSongDetailForMAM (MAMDataGet)
            if (_sourceItem is SongItem song)
            {
                SongDetailDto? detail = _cachedSongDetail;
                if (detail == null)
                {
                    var (loadedDetail, detailError) = await MAMDataGet.LoadSongDetailForMAMAsync(song.Id).ConfigureAwait(false);
                    detail = loadedDetail;
                }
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
            }
        }
        finally
        {
            IsLoading = false;
        }
    }

    private static string MapOriginFromDb(string origin)
    {
        if (string.IsNullOrWhiteSpace(origin)) return "Domestic";
        if (string.Equals(origin, "Foreign", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(origin, "Külföldi", StringComparison.OrdinalIgnoreCase) ||
            origin == "0" || origin == "K") return "Foreign";
        return "Domestic";
    }

    [RelayCommand]
    private void SelectTab(string? tab)
    {
        if (!string.IsNullOrEmpty(tab)) ActiveTab = tab;
    }

    [RelayCommand]
    private void OpenTempoPicker()
    {
        // Placeholder: open tempo picker dialog (e.g. "..." button next to Tempo)
    }

    [RelayCommand]
    private void OpenOnlinePicture()
    {
        // Placeholder: open file picker for online picture
    }

    [RelayCommand]
    private void OpenFirstPerformerPicture()
    {
        // Placeholder: open file picker for first performer picture
    }

    [RelayCommand]
    private void OpenSongSinglePicture()
    {
        // Placeholder: open file picker for song/single cover
    }

    [RelayCommand]
    private void NewCategory() { /* Placeholder */ }

    [RelayCommand]
    private void DeleteCategory() { /* Placeholder */ }

    [RelayCommand]
    private void RestoreTrash() { /* Placeholder */ }

    [RelayCommand]
    private void PermanentDeleteTrash() { /* Placeholder */ }

    [RelayCommand]
    private void SendExpiredToTrash() { /* Placeholder */ }
}

/// <summary>One row in the Categories tab table.</summary>
public class CategoryRowViewModel : ViewModelBase
{
    public string ColorHex { get; set; } = "#5ab86c";
    public string SongCategory { get; set; } = string.Empty;
    public string Abbreviation { get; set; } = string.Empty;
    public string ShortInfo { get; set; } = "Yes";
    public string SongMaxFreq { get; set; } = "00. 02:00:00";
    public string PerformerMaxFreq { get; set; } = "00. 01:00:00";
    public string Deviation { get; set; } = "00. 01:00:00";
    public string RadioStation { get; set; } = "minden állomás";
}

/// <summary>One row in the Trash tab table.</summary>
public class TrashRowViewModel : ViewModelBase
{
    public string IdSong { get; set; } = string.Empty;
    public string Length { get; set; } = string.Empty;
    public string Deleted { get; set; } = string.Empty;
    public string DeletionPlace { get; set; } = string.Empty;
    public string ModeOfDelete { get; set; } = string.Empty;
    public string User { get; set; } = string.Empty;
}

/// <summary>One row in the Day filter grid: hour label (00–23) and 7 day cells (Mo–Su).</summary>
public class DayFilterRow : ViewModelBase
{
    private bool _mo;
    private bool _tu;
    private bool _we;
    private bool _th;
    private bool _fr;
    private bool _sa;
    private bool _su;

    public int Hour { get; }
    public string HourLabel { get; }

    public bool Mo { get => _mo; set => SetProperty(ref _mo, value); }
    public bool Tu { get => _tu; set => SetProperty(ref _tu, value); }
    public bool We { get => _we; set => SetProperty(ref _we, value); }
    public bool Th { get => _th; set => SetProperty(ref _th, value); }
    public bool Fr { get => _fr; set => SetProperty(ref _fr, value); }
    public bool Sa { get => _sa; set => SetProperty(ref _sa, value); }
    public bool Su { get => _su; set => SetProperty(ref _su, value); }

    public DayFilterRow(int hour)
    {
        Hour = hour;
        HourLabel = hour.ToString("D2");
    }

    public void SetDay(int dayIndex, bool value)
    {
        switch (dayIndex)
        {
            case 0: Mo = value; break;
            case 1: Tu = value; break;
            case 2: We = value; break;
            case 3: Th = value; break;
            case 4: Fr = value; break;
            case 5: Sa = value; break;
            case 6: Su = value; break;
        }
    }
}
