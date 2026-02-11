using System;
using System.Collections.Generic;
using System.Linq;
using System.Collections.ObjectModel;
using System.Threading.Tasks;
using Avalonia.Media;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Models;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>ViewModel for the metadata editor dialog opened from MAM (Songs, Jingles, CLX, Voice).</summary>
public partial class MetadataEditorViewModel : ViewModelBase
{
    // #region agent log
    private static void Dbg(string location, string message, object? data, string hypothesisId)
    {
        try
        {
            var payload = new Dictionary<string, object?>
            {
                ["location"] = location,
                ["message"] = message,
                ["data"] = data,
                ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),
                ["hypothesisId"] = hypothesisId
            };
            var line = System.Text.Json.JsonSerializer.Serialize(payload) + "\n";
            System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", line);
        }
        catch { }
    }
    // #endregion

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

    // ----- Waveform (for imported audio in MAM) -----
    public ObservableCollection<double> WaveformPeaks { get; } = new();
    public ObservableCollection<double> WaveformPeaksLeft { get; } = new();
    public ObservableCollection<double> WaveformPeaksRight { get; } = new();
    public ObservableCollection<MamWaveformTimelineTick> WaveformTimelineTicks { get; } = new();
    [ObservableProperty] private bool _isStereoWaveform;
    [ObservableProperty] private double _waveformViewHeight = 120;
    [ObservableProperty] private double _zoomLevel = 1.0;
    [ObservableProperty] private double _playheadPositionRatio;
    [ObservableProperty] private bool _isLoadingWaveform;
    private WaveformPyramid? _waveformPyramid;
    private double _waveformViewWidth = 800;
    private double _waveformViewOffsetPx;
    private double _waveformViewExtentPx;
    private double _waveformViewViewportPx;
    private double _totalDurationSeconds;
    public double TotalDurationSeconds => _totalDurationSeconds;
    public bool IsWaveformEmpty => (_waveformPyramid == null || _waveformPyramid.Levels.Count == 0) && WaveformPeaks.Count == 0 && WaveformPeaksLeft.Count == 0;
    public bool ShowWaveformPanel => !string.IsNullOrEmpty(Path);
    public bool ShowMonoWaveform => !IsStereoWaveform;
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

    /// <summary>Empty option shown first in all dropdowns so user can clear selection.</summary>
    public const string EmptyOption = "";

    public ObservableCollection<string> HighlightItems { get; } = new() { "", "No highlights" };
    public ObservableCollection<string> FitItems { get; } = new() { "", "10" };
    public ObservableCollection<string> StartEndItems { get; } = new() { "", "not defined" };

    /// <summary>Day filter: 24 rows (hours 00–23), each row has 7 day cells (Mo–Su).</summary>
    public ObservableCollection<DayFilterRow> DayFilterRows { get; } = new();

    public ObservableCollection<string> ClassificationItems { get; } = new() { "", "Original", "Version", "Mix" };
    public ObservableCollection<string> RadioStationItems { get; } = new() { "", "All stations", "Demo 2", "Demo Radio" };
    public ObservableCollection<string> SongCategoryItems { get; } = new();
    public ObservableCollection<string> StyleItems { get; } = new();
    public ObservableCollection<string> LanguageItems { get; } = new();
    public ObservableCollection<string> OriginItems { get; } = new() { "", "Domestic", "Foreign" };
    public ObservableCollection<string> MttvItems { get; } = new() { "", "Yes", "No" };
    public ObservableCollection<string> OwnProductionItems { get; } = new() { "", "Yes", "No" };
    public ObservableCollection<string> AgesItems { get; } = new() { "", "undefined", "G rated", "6", "12", "16", "18", "prohibited" };
    public ObservableCollection<string> PublicMediaItems { get; } = new() { "", "not defined", "T", "H", "F" };
    public ObservableCollection<string> PerformerPrefixItems { get; } = new() { "", "&", "and", "with", "feat.", "vs.", "pres." };
    public ObservableCollection<string> PerformModeItems { get; } = new()
    {
        "", "Make Voice", "Female Voice", "Duet", "Group", "Instrumental", "Acapella", "Mixed chorus", "Piano"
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

    /// <summary>Raised when New song is clicked; view shows import file dialog and calls callback(selectedPath) or callback(null) on cancel.</summary>
    public event Action<Action<string?>>? RequestImportFileForNewSong;

    /// <summary>Raised when Save validation fails; view focuses the named control and shows the message.</summary>
    public event Action<string, string>? RequestFocusRequiredField;

    /// <summary>Raised after song metadata is saved so main window can update in-memory cache.</summary>
    public event Action<long, SongDetailDto>? SongDetailSaved;

    /// <summary>Raised after a song is deleted so main window can update cache and list.</summary>
    public event Action<long>? SongDeleted;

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

    /// <summary>Core: PerformMetaDataAction("new") – request import file, then add-new mode with form filled from file (title from filename, path set, cue defaults).</summary>
    [RelayCommand]
    private void NewSong()
    {
        RequestImportFileForNewSong?.Invoke(ApplyImportedFileAndSwitchToNewSong);
    }

    /// <summary>Called by the view with the selected import file path (or null if cancelled). Sets Path, Title from filename, and switches to new-song edit mode like the screenshot.</summary>
    public void ApplyImportedFileAndSwitchToNewSong(string? path)
    {
        if (string.IsNullOrEmpty(path)) return;
        Path = path;
        string fileName = System.IO.Path.GetFileNameWithoutExtension(path);
        Title = fileName;
        ItemTitle = fileName;
        ItemId = string.Empty;
        SoundType = "Song";
        IsNewEntry = true;
        IsEditMode = true;
        Performer = string.Empty;
        Length = string.Empty;
        ModifiedInfo = string.Empty;
        CreatedInfo = string.Empty;
        ShortInfo = string.Empty;
        Year = string.Empty;
        SongCategory = string.Empty;
        Style = string.Empty;
        Language = string.Empty;
        Author1 = string.Empty;
        Publisher = string.Empty;
        StatusMessage = string.Empty;
        TranslTitle = string.Empty;
        AlternTitle = string.Empty;
        ItemTitleField = string.Empty;
        Version = string.Empty;
        ExternalId = string.Empty;
        OpusNr = string.Empty;
        // Cue points: reset to defaults for new import (like Core 42RecEditor / screenshot)
        CueStart = "00:00.000";
        CueTotal = "00:00.000";
        CueIntro = "00:00.000";
        CueVolume = 0;
        CueNext = "00:00.000";
        CueFadeout = "00:00.000";
        CueLoopStart = "00:00.000";
        CueLoopEnd = "00:00.000";
        CueEnd = "00:00.000";
        CueTeaserStart = "00:00.000";
        CueTeaserEnd = "00:00.000";
        OnPropertyChanged(nameof(CueVolume));
        _ = LoadWaveformFromFileAsync(path);
        OnPropertyChanged(nameof(ShowWaveformPanel));
    }

    partial void OnPathChanged(string value)
    {
        OnPropertyChanged(nameof(ShowWaveformPanel));
        if (!string.IsNullOrEmpty(value) && System.IO.File.Exists(value))
            _ = LoadWaveformFromFileAsync(value);
    }

    private const double BarWidthPx = 2.0;

    public void SetWaveformViewState(double width, double height, double offsetPx, double extentPx, double viewportPx)
    {
        var w = width > 0 ? width : 800;
        var widthChanged = Math.Abs(_waveformViewWidth - w) >= 1;
        if (widthChanged)
        {
            _waveformViewWidth = w;
            ApplyWaveformLevel();
            UpdateTimelineTicks();
        }
        if (height > 0 && Math.Abs(_waveformViewHeight - height) >= 1)
            WaveformViewHeight = height;
        _waveformViewOffsetPx = Math.Max(0, offsetPx);
        _waveformViewExtentPx = Math.Max(0, extentPx);
        _waveformViewViewportPx = Math.Max(0, viewportPx);
        UpdateTimelineTicks();
    }

    partial void OnZoomLevelChanged(double value)
    {
        ApplyWaveformLevel();
        UpdateTimelineTicks();
    }

    partial void OnIsStereoWaveformChanged(bool value) => OnPropertyChanged(nameof(ShowMonoWaveform));

    private void ApplyWaveformLevel()
    {
        if (_waveformPyramid == null || _waveformPyramid.Levels.Count == 0) return;
        var viewWidth = _waveformViewWidth > 0 ? _waveformViewWidth : 800;
        var zoom = Math.Max(0.25, ZoomLevel);
        var maxBarsToFit = viewWidth / (BarWidthPx * zoom);
        var desiredBars = (int)Math.Max(1, maxBarsToFit);
        var levelIndex = _waveformPyramid.GetLevelForBarCount(desiredBars);
        IsStereoWaveform = _waveformPyramid.IsStereo;
        if (_waveformPyramid.IsStereo)
        {
            var leftLevel = _waveformPyramid.GetLeftLevel(levelIndex);
            var rightLevel = _waveformPyramid.GetRightLevel(levelIndex);
            var leftPeaks = leftLevel.Count < desiredBars ? UpsampleToBarCount(leftLevel, desiredBars) : DownsampleToBarCount(leftLevel, desiredBars);
            var rightPeaks = rightLevel.Count < desiredBars ? UpsampleToBarCount(rightLevel, desiredBars) : DownsampleToBarCount(rightLevel, desiredBars);
            WaveformPeaksLeft.Clear();
            WaveformPeaksRight.Clear();
            foreach (var p in leftPeaks) WaveformPeaksLeft.Add(p);
            foreach (var p in rightPeaks) WaveformPeaksRight.Add(p);
            WaveformPeaks.Clear();
        }
        else
        {
            var level = _waveformPyramid.GetLevel(levelIndex);
            var peaksToShow = level.Count < desiredBars ? UpsampleToBarCount(level, desiredBars) : DownsampleToBarCount(level, desiredBars);
            WaveformPeaks.Clear();
            foreach (var p in peaksToShow) WaveformPeaks.Add(p);
            WaveformPeaksLeft.Clear();
            WaveformPeaksRight.Clear();
        }
        OnPropertyChanged(nameof(IsWaveformEmpty));
        OnPropertyChanged(nameof(ShowMonoWaveform));
        UpdateTimelineTicks();
    }

    private void UpdateTimelineTicks()
    {
        WaveformTimelineTicks.Clear();
        var durationSeconds = _totalDurationSeconds;
        if (durationSeconds <= 0) return;
        var viewWidth = _waveformViewWidth > 0 ? _waveformViewWidth : 800;
        var zoom = Math.Max(1.0, ZoomLevel);
        var contentWidth = viewWidth * zoom;
        var viewport = _waveformViewViewportPx > 0 ? _waveformViewViewportPx : viewWidth;
        var extent = _waveformViewExtentPx > 0 ? _waveformViewExtentPx : contentWidth;
        var offset = Math.Clamp(_waveformViewOffsetPx, 0, Math.Max(0, extent - viewport));
        var visibleStartRatio = extent > 0 ? offset / extent : 0;
        var visibleDurationRatio = extent > 0 ? viewport / extent : 1;
        var visibleStartSec = visibleStartRatio * durationSeconds;
        var visibleDurationSec = Math.Max(0.001, visibleDurationRatio * durationSeconds);
        var tickCount = 10;
        var step = visibleDurationSec / (tickCount - 1);
        for (var i = 0; i < tickCount; i++)
        {
            var seconds = visibleStartSec + step * i;
            var positionRatio = visibleDurationSec > 0 ? Math.Clamp((seconds - visibleStartSec) / visibleDurationSec, 0, 1) : 0;
            WaveformTimelineTicks.Add(new MamWaveformTimelineTick(positionRatio, seconds, FormatTimelineLabel(seconds)));
        }
    }

    private static string FormatTimelineLabel(double seconds)
    {
        if (seconds < 0) seconds = 0;
        var ts = TimeSpan.FromSeconds(seconds);
        if (ts.TotalHours >= 1)
            return $"{(int)ts.TotalHours:D2}:{ts.Minutes:D2}:{ts.Seconds:D2}.{ts.Milliseconds / 100:D1}";
        return $"{ts.Minutes:D2}:{ts.Seconds:D2}.{ts.Milliseconds / 100:D1}";
    }

    private static List<double> DownsampleToBarCount(IReadOnlyList<double> level, int targetBarCount)
    {
        if (targetBarCount <= 0) return new List<double>();
        if (level.Count <= targetBarCount) return level.ToList();
        var result = new List<double>(targetBarCount);
        var step = (double)level.Count / targetBarCount;
        for (var j = 0; j < targetBarCount; j++)
        {
            var start = (int)(j * step);
            var end = (int)Math.Min(level.Count, (j + 1) * step);
            if (start >= end) { result.Add(level[Math.Min(start, level.Count - 1)]); continue; }
            var max = 0.0;
            for (var i = start; i < end; i++) if (level[i] > max) max = level[i];
            result.Add(max);
        }
        return result;
    }

    private static List<double> UpsampleToBarCount(IReadOnlyList<double> level, int targetBarCount)
    {
        if (targetBarCount <= 0) return new List<double>();
        if (level.Count == 0) return new List<double>();
        if (level.Count == 1) return Enumerable.Range(0, targetBarCount).Select(_ => level[0]).ToList();
        var result = new List<double>(targetBarCount);
        var maxIndex = level.Count - 1;
        for (var j = 0; j < targetBarCount; j++)
        {
            var pos = (double)j * maxIndex / (targetBarCount - 1);
            var i0 = (int)Math.Floor(pos);
            var i1 = Math.Min(i0 + 1, maxIndex);
            var t = pos - i0;
            result.Add(level[i0] + (level[i1] - level[i0]) * t);
        }
        return result;
    }

    private async Task LoadWaveformFromFileAsync(string path)
    {
        if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return;
        IsLoadingWaveform = true;
        _waveformPyramid = null;
        try
        {
            var pyramid = await Task.Run(() =>
            {
                var cached = WaveformCacheService.Get(path);
                if (cached != null) return cached;
                var computed = WaveformPeakService.ComputePyramid(path);
                if (computed != null)
                    WaveformCacheService.Set(path, computed, persistToDisk: true);
                return computed;
            }).ConfigureAwait(true);

            await Dispatcher.UIThread.InvokeAsync(() =>
            {
                try
                {
                    _waveformPyramid = pyramid;
                    if (pyramid != null)
                        _totalDurationSeconds = pyramid.DurationSeconds;
                    else
                        _totalDurationSeconds = 0;
                    OnPropertyChanged(nameof(TotalDurationSeconds));
                    if (pyramid == null || pyramid.Levels.Count == 0)
                    {
                        WaveformPeaks.Clear();
                        WaveformPeaksLeft.Clear();
                        WaveformPeaksRight.Clear();
                        IsStereoWaveform = false;
                        OnPropertyChanged(nameof(IsWaveformEmpty));
                    }
                    else
                        ApplyWaveformLevel();
                }
                finally
                {
                    IsLoadingWaveform = false;
                }
            });
        }
        catch
        {
            IsLoadingWaveform = false;
        }
    }

    [RelayCommand]
    private void WaveformZoomIn()
    {
        ZoomLevel = Math.Min(8, ZoomLevel * 1.5);
    }

    [RelayCommand]
    private void WaveformZoomOut()
    {
        ZoomLevel = Math.Max(0.25, ZoomLevel / 1.5);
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
        // #region agent log
        Dbg("MetadataEditorViewModel.Save", "Save entered", new Dictionary<string, object?>
        {
            ["IsNewEntry"] = IsNewEntry,
            ["SoundType"] = SoundType,
            ["PathNullOrEmpty"] = string.IsNullOrEmpty(Path),
            ["PathFileExists"] = !string.IsNullOrEmpty(Path) && System.IO.File.Exists(Path),
            ["_sourceItemNull"] = _sourceItem == null
        }, "H1_H2");
        // #endregion
        if (IsNewEntry && SoundType == "Song")
        {
            if (string.IsNullOrEmpty(Path) || !System.IO.File.Exists(Path))
            {
                StatusMessage = "Import an audio file first.";
                RequestFocusRequiredField?.Invoke("Path", StatusMessage);
                return;
            }
            if (string.IsNullOrWhiteSpace(Title))
            {
                StatusMessage = "Please set Title before saving.";
                RequestFocusRequiredField?.Invoke("Title", StatusMessage);
                return;
            }
            long newId;
            string? insertError;
            // #region agent log
            Dbg("MetadataEditorViewModel.Save", "About to call InsertSongForMAMAsync", new Dictionary<string, object?> { ["Title"] = Title }, "H4");
            // #endregion
            try
            {
                var form = BuildInsertSongFormData();
                var result = await MAMDataGet.InsertSongForMAMAsync(form).ConfigureAwait(false);
                newId = result.NewId;
                insertError = result.ErrorMessage;
            }
            catch (Exception ex)
            {
                // #region agent log
                Dbg("MetadataEditorViewModel.Save", "InsertSongForMAMAsync threw", new Dictionary<string, object?> { ["message"] = ex.Message, ["type"] = ex.GetType().Name }, "H4");
                // #endregion
                newId = 0;
                insertError = ex.Message;
            }
            // #region agent log
            Dbg("MetadataEditorViewModel.Save", "After InsertSongForMAMAsync", new Dictionary<string, object?> { ["newId"] = newId, ["insertError"] = insertError }, "H4");
            // #endregion
            if (newId > 0)
            {
                // Copy imported audio file to the proper location based on newId
                var (copySuccess, copyError) = await CopyImportedFileToSongLocationAsync(newId, Path).ConfigureAwait(false);
                // #region agent log
                Dbg("MetadataEditorViewModel.Save", "After CopyImportedFileToSongLocationAsync", new Dictionary<string, object?> { ["copySuccess"] = copySuccess, ["copyError"] = copyError }, "H5");
                // #endregion
                if (!copySuccess)
                {
                    StatusMessage = $"Song inserted but file copy failed: {copyError}";
                    return;
                }
                // Save cue points as .mrk file
                await SaveCuePointsToMarkerFileAsync(newId).ConfigureAwait(false);
                // Update caches
                IsNewEntry = false;
                IsEditMode = false;
                ItemId = $"D {newId}";
                StatusMessage = "Saved (new song).";
                ModifiedInfo = DateTime.Now.ToString("yyyy.MM.dd HH:mm:ss");
                var dto = BuildSongDetailDtoFromForm();
                var dict = CacheService.CacheExists(CacheService.CacheType.SongDetails)
                    ? await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails).ConfigureAwait(false) ?? new Dictionary<long, SongDetailDto>()
                    : new Dictionary<long, SongDetailDto>();
                dict[newId] = dto;
                await CacheService.SaveCacheAsync(CacheService.CacheType.SongDetails, dict).ConfigureAwait(false);
                // Add to Songs list cache so it appears in main window
                await AddNewSongToSongsCacheAsync(newId, dto).ConfigureAwait(false);
                // Notify main window to refresh
                SongDetailSaved?.Invoke(newId, dto);
                // #region agent log
                Dbg("MetadataEditorViewModel.Save", "New song saved successfully", new Dictionary<string, object?> { ["newId"] = newId }, "success");
                // #endregion
            }
            else
                StatusMessage = insertError ?? "Insert failed.";
            return;
        }
        if (_sourceItem == null)
        {
            // #region agent log
            Dbg("MetadataEditorViewModel.Save", "No item to save branch", new Dictionary<string, object?> { ["IsNewEntry"] = IsNewEntry, ["SoundType"] = SoundType }, "H2");
            // #endregion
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
            await UpdateCacheAfterSaveAsync().ConfigureAwait(false);
        }
        else
            StatusMessage = error ?? "Save failed.";
    }

    /// <summary>Update disk cache and notify main window after a successful Save.</summary>
    private async Task UpdateCacheAfterSaveAsync()
    {
        if (_sourceItem is SongItem song)
        {
            var dto = BuildSongDetailDtoFromForm();
            SongDetailSaved?.Invoke(song.Id, dto);
            _ = PersistSongCacheToDiskAsync(song, dto);
        }
        else if (_sourceItem is JingleItem jingle)
        {
            if (CacheService.CacheExists(CacheService.CacheType.Jingles))
            {
                var list = await CacheService.LoadCacheAsync<List<JingleItem>>(CacheService.CacheType.Jingles).ConfigureAwait(false);
                if (list != null)
                {
                    var idx = list.FindIndex(j => j.Id == jingle.Id);
                    if (idx >= 0) { list[idx] = new JingleItem(jingle.Id, Title, jingle.Length, jingle.LengthMs, jingle.LastModified, jingle.Intro); await CacheService.SaveCacheAsync(CacheService.CacheType.Jingles, list).ConfigureAwait(false); }
                }
            }
        }
        else if (_sourceItem is CLXItem clx)
        {
            if (CacheService.CacheExists(CacheService.CacheType.CLXItems))
            {
                var list = await CacheService.LoadCacheAsync<List<CLXItem>>(CacheService.CacheType.CLXItems).ConfigureAwait(false);
                if (list != null)
                {
                    var idx = list.FindIndex(c => c.Id == clx.Id);
                    if (idx >= 0) { list[idx] = new CLXItem(clx.Id, Title, clx.Length, clx.LengthMs, clx.LastModified); await CacheService.SaveCacheAsync(CacheService.CacheType.CLXItems, list).ConfigureAwait(false); }
                }
            }
        }
        else if (_sourceItem is VoiceItem voice)
        {
            if (CacheService.CacheExists(CacheService.CacheType.VoiceItems))
            {
                var list = await CacheService.LoadCacheAsync<List<VoiceItem>>(CacheService.CacheType.VoiceItems).ConfigureAwait(false);
                if (list != null)
                {
                    var idx = list.FindIndex(v => v.Id == voice.Id);
                    if (idx >= 0) { list[idx] = new VoiceItem(voice.Id, Title, voice.Length, voice.LengthMs, voice.LastModified, voice.AudioFormat, voice.State); await CacheService.SaveCacheAsync(CacheService.CacheType.VoiceItems, list).ConfigureAwait(false); }
                }
            }
        }
    }

    private async Task PersistSongCacheToDiskAsync(SongItem song, SongDetailDto dto)
    {
        try
        {
            var dict = CacheService.CacheExists(CacheService.CacheType.SongDetails)
                ? await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails).ConfigureAwait(false) ?? new Dictionary<long, SongDetailDto>()
                : new Dictionary<long, SongDetailDto>();
            dict[song.Id] = dto;
            await CacheService.SaveCacheAsync(CacheService.CacheType.SongDetails, dict).ConfigureAwait(false);
            if (CacheService.CacheExists(CacheService.CacheType.Songs))
            {
                var list = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs).ConfigureAwait(false);
                if (list != null)
                {
                    var idx = list.FindIndex(s => s != null && s.Id == song.Id);
                    if (idx >= 0)
                    {
                        var updated = new SongItem(song.Id, dto.Performer, dto.Title, song.Length, song.LengthMs, dto.LastModified, song.Intro, song.Loop, song.Teaser, song.Bpm);
                        list[idx] = updated;
                        await CacheService.SaveCacheAsync(CacheService.CacheType.Songs, list).ConfigureAwait(false);
                    }
                }
            }
        }
        catch
        {
            // Background persist; avoid surfacing to UI
        }
    }

    private MAMDataGet.InsertSongFormData BuildInsertSongFormData()
    {
        TryParseTimeToSeconds(CueIntro, out var introSec);
        TryParseTimeToSeconds(CueStart, out var startSec);
        TryParseTimeToSeconds(CueEnd, out var endSec);
        TryParseTimeToSeconds(CueNext, out var nextSec);
        TryParseTimeToSeconds(CueFadeout, out var fadeSec);
        TryParseTimeToSeconds(CueLoopStart, out var loopStartSec);
        TryParseTimeToSeconds(CueLoopEnd, out var loopEndSec);
        var msLength = _totalDurationSeconds > 0 ? (long)(_totalDurationSeconds * 1000) : 0L;
        return new MAMDataGet.InsertSongFormData(
            Title ?? "",
            ShortInfo ?? "",
            Year ?? "",
            Version ?? "",
            Performer ?? "",
            Publisher ?? "",
            Author1 ?? "",
            Author2 ?? "",
            Author3 ?? "",
            SongCategory ?? "",
            Language ?? "",
            Origin ?? "",
            msLength,
            (int)(CueVolume ?? 0),
            (long)(introSec * 1000),
            (long)(startSec * 1000),
            (long)(endSec * 1000),
            (long)(nextSec * 1000),
            (long)(fadeSec * 1000),
            (long)(loopStartSec * 1000),
            (long)(loopEndSec * 1000));
    }

    private SongDetailDto BuildSongDetailDtoFromForm()
    {
        return new SongDetailDto(
            Performer ?? "", Title ?? "", Year ?? "", Version ?? "", ShortInfo ?? "",
            Author1 ?? "", Publisher ?? "", SongCategory ?? "", Style ?? "", Tempo ?? "", Language ?? "",
            ModifiedInfo ?? "", CueIntro ?? "--", Ages ?? "", Mttv ?? "", Origin ?? "");
    }

    /// <summary>Copy imported audio file to the proper song location based on dataID. Returns (success, error).</summary>
    private async Task<(bool Success, string? Error)> CopyImportedFileToSongLocationAsync(long dataId, string sourcePath)
    {
        try
        {
            if (string.IsNullOrEmpty(sourcePath) || !System.IO.File.Exists(sourcePath))
                return (false, "Source file does not exist.");
            var basePath = ConfigService.ReadIni(ConfigService.CommonIniPath, "Songs", "SoundPath", "");
            if (string.IsNullOrWhiteSpace(basePath))
            {
                var appPath = !string.IsNullOrWhiteSpace(ConfigGlobals.DefApplicationPath)
                    ? ConfigGlobals.DefApplicationPath
                    : ConfigService.ReadIni(ConfigService.CommonIniPath, "App", "Path", "");
                basePath = System.IO.Path.Combine(appPath, "data-songs");
            }
            var subPath = Get42SoundPath("D", dataId);
            if (string.IsNullOrEmpty(subPath))
                return (false, "Could not build song path from ID.");
            var parts = subPath.Replace('/', System.IO.Path.DirectorySeparatorChar).Replace('\\', System.IO.Path.DirectorySeparatorChar)
                .Split(System.IO.Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
            basePath = basePath.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar);
            // SoundPathService expects file at basePath\D0000000\D0000001.mp3 (not a D0000001 subfolder)
            var targetDir = parts.Length > 0 ? System.IO.Path.Combine(basePath, parts[0]) : basePath;
            var targetFileName = parts.Length > 1 ? parts[1] + "." + System.IO.Path.GetExtension(sourcePath).TrimStart('.') : System.IO.Path.GetFileName(sourcePath);
            System.IO.Directory.CreateDirectory(targetDir);
            var targetPath = System.IO.Path.Combine(targetDir, targetFileName);
            // #region agent log
            Dbg("CopyImportedFileToSongLocationAsync", "Before copy", new Dictionary<string, object?> { ["dataId"] = dataId, ["targetPath"] = targetPath, ["subPath"] = subPath, ["partsLength"] = parts.Length }, "H5");
            // #endregion
            await Task.Run(() => System.IO.File.Copy(sourcePath, targetPath, overwrite: true)).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CopyImportedFileToSongLocation: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: get42SoundPath – builds subpath from flag and id.</summary>
    private static string Get42SoundPath(string flag, long playId)
    {
        var id = playId.ToString().Trim();
        return id.Length switch
        {
            1 => $"{flag}0000000\\{flag}000000{id}",
            2 => $"{flag}0000000\\{flag}00000{id}",
            3 => $"{flag}0000{id[0]}00\\{flag}0000{id}",
            4 => $"{flag}000{id.Substring(0, 2)}00\\{flag}000{id}",
            5 => $"{flag}00{id.Substring(0, 3)}00\\{flag}00{id}",
            6 => $"{flag}0{id.Substring(0, 4)}00\\{flag}0{id}",
            7 => $"{flag}{id.Substring(0, 5)}0\\{flag}{id}",
            _ => string.Empty
        };
    }

    /// <summary>Save cue points as .mrk marker file next to the audio file.</summary>
    private async Task SaveCuePointsToMarkerFileAsync(long dataId)
    {
        try
        {
            var basePath = ConfigService.ReadIni(ConfigService.CommonIniPath, "Songs", "SoundPath", "");
            if (string.IsNullOrWhiteSpace(basePath))
            {
                var appPath = !string.IsNullOrWhiteSpace(ConfigGlobals.DefApplicationPath)
                    ? ConfigGlobals.DefApplicationPath
                    : ConfigService.ReadIni(ConfigService.CommonIniPath, "App", "Path", "");
                basePath = System.IO.Path.Combine(appPath, "data-songs");
            }
            var subPath = Get42SoundPath("D", dataId);
            if (string.IsNullOrEmpty(subPath)) return;
            basePath = basePath.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar);
            var parts = subPath.Replace('/', System.IO.Path.DirectorySeparatorChar).Replace('\\', System.IO.Path.DirectorySeparatorChar)
                .Split(System.IO.Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
            // Same layout as SoundPathService: file at basePath\D0000000\D0000001.<ext>
            var targetDir = parts.Length > 0 ? System.IO.Path.Combine(basePath, parts[0]) : basePath;
            var fileStem = parts.Length > 1 ? parts[1] : "";
            if (string.IsNullOrEmpty(fileStem)) return;
            string? audioPath = null;
            foreach (var ext in new[] { "mp3", "wav", "mp2" })
            {
                var candidate = System.IO.Path.Combine(targetDir, fileStem + "." + ext);
                if (System.IO.File.Exists(candidate))
                {
                    audioPath = candidate;
                    break;
                }
            }
            if (audioPath == null) return; // Audio file not found, skip marker file
            var mrkPath = System.IO.Path.ChangeExtension(audioPath, ".mrk");
            var markers = new List<string>();
            // Convert cue point strings to seconds (format: "MM:SS.mmm" -> seconds as double)
            if (TryParseTimeToSeconds(CueStart, out var startSec)) markers.Add(startSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueIntro, out var introSec)) markers.Add(introSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueLoopStart, out var loopStartSec)) markers.Add(loopStartSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueLoopEnd, out var loopEndSec)) markers.Add(loopEndSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueTeaserStart, out var teaserStartSec)) markers.Add(teaserStartSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueTeaserEnd, out var teaserEndSec)) markers.Add(teaserEndSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueNext, out var nextSec)) markers.Add(nextSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (TryParseTimeToSeconds(CueEnd, out var endSec)) markers.Add(endSec.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (markers.Count > 0)
            {
                markers.Sort();
                await System.IO.File.WriteAllLinesAsync(mrkPath, markers).ConfigureAwait(false);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SaveCuePointsToMarkerFile: {ex.Message}");
        }
    }

    /// <summary>Format milliseconds as MM:SS for SongItem Length.</summary>
    private static string FormatMsForSong(long ms)
    {
        if (ms <= 0) return "--:--";
        var totalSec = ms / 1000;
        var min = totalSec / 60;
        var sec = totalSec % 60;
        return $"{min:D2}:{sec:D2}";
    }

    /// <summary>Parse time string "MM:SS.mmm" or "HH:MM:SS.mmm" to seconds.</summary>
    private static bool TryParseTimeToSeconds(string timeStr, out double seconds)
    {
        seconds = 0;
        if (string.IsNullOrWhiteSpace(timeStr)) return false;
        var parts = timeStr.Trim().Split(':');
        if (parts.Length < 2) return false;
        try
        {
            if (parts.Length == 2)
            {
                // MM:SS.mmm
                if (int.TryParse(parts[0], out var min) && double.TryParse(parts[1], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sec))
                {
                    seconds = min * 60 + sec;
                    return true;
                }
            }
            else if (parts.Length == 3)
            {
                // HH:MM:SS.mmm
                if (int.TryParse(parts[0], out var hour) && int.TryParse(parts[1], out var min) && double.TryParse(parts[2], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sec))
                {
                    seconds = hour * 3600 + min * 60 + sec;
                    return true;
                }
            }
        }
        catch { }
        return false;
    }

    /// <summary>Add newly created song to Songs list cache so it appears in the main window.</summary>
    private async Task AddNewSongToSongsCacheAsync(long newId, SongDetailDto dto)
    {
        try
        {
            if (!CacheService.CacheExists(CacheService.CacheType.Songs))
                return; // Cache doesn't exist, main window will reload from DB
            var list = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs).ConfigureAwait(false);
            if (list == null) return;
            // Get length from waveform if available, otherwise use default
            var lengthStr = "--:--";
            var lengthMs = 0L;
            if (_totalDurationSeconds > 0)
            {
                lengthMs = (long)(_totalDurationSeconds * 1000);
                lengthStr = FormatMsForSong(lengthMs);
            }
            // Get intro from cue points if set
            var introStr = "--";
            if (TryParseTimeToSeconds(CueIntro, out var introSec) && introSec > 0)
                introStr = CueIntro;
            // Create SongItem from dto
            var newSong = new SongItem(newId, dto.Performer, dto.Title, lengthStr, lengthMs, dto.LastModified, introStr, "--", "--", "");
            list.Add(newSong);
            await CacheService.SaveCacheAsync(CacheService.CacheType.Songs, list).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AddNewSongToSongsCache: {ex.Message}");
        }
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
                RequestConfirmDelete?.Invoke("Delete this jingle?", confirmed => { if (confirmed) _ = DeleteJingleOrCLXConfirmedAsync(jingle.Id, isJingle: true); });
                break;
            case CLXItem clx:
                RequestConfirmDelete?.Invoke("Delete this CLX item?", confirmed => { if (confirmed) _ = DeleteJingleOrCLXConfirmedAsync(clx.Id, isJingle: false); });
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
        {
            await RemoveSongFromCacheAsync(songId).ConfigureAwait(false);
            SongDeleted?.Invoke(songId);
            RequestClose?.Invoke(true);
        }
        else
            StatusMessage = error ?? "Delete failed.";
    }

    private async Task RemoveSongFromCacheAsync(long songId)
    {
        if (CacheService.CacheExists(CacheService.CacheType.SongDetails))
        {
            var dict = await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails).ConfigureAwait(false);
            if (dict != null && dict.Remove(songId))
                await CacheService.SaveCacheAsync(CacheService.CacheType.SongDetails, dict).ConfigureAwait(false);
        }
        if (CacheService.CacheExists(CacheService.CacheType.Songs))
        {
            var list = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs).ConfigureAwait(false);
            if (list != null)
            {
                var removed = list.RemoveAll(s => s != null && s.Id == songId);
                if (removed > 0)
                    await CacheService.SaveCacheAsync(CacheService.CacheType.Songs, list).ConfigureAwait(false);
            }
        }
    }

    private async Task DeleteJingleOrCLXConfirmedAsync(long id, bool isJingle)
    {
        var (success, error) = await MAMDataGet.DeleteJingleOrCLXForMAMAsync(id).ConfigureAwait(false);
        if (success)
        {
            if (isJingle && CacheService.CacheExists(CacheService.CacheType.Jingles))
            {
                var list = await CacheService.LoadCacheAsync<List<JingleItem>>(CacheService.CacheType.Jingles).ConfigureAwait(false);
                if (list != null && list.RemoveAll(j => j.Id == id) > 0)
                    await CacheService.SaveCacheAsync(CacheService.CacheType.Jingles, list).ConfigureAwait(false);
            }
            if (!isJingle && CacheService.CacheExists(CacheService.CacheType.CLXItems))
            {
                var list = await CacheService.LoadCacheAsync<List<CLXItem>>(CacheService.CacheType.CLXItems).ConfigureAwait(false);
                if (list != null && list.RemoveAll(c => c.Id == id) > 0)
                    await CacheService.SaveCacheAsync(CacheService.CacheType.CLXItems, list).ConfigureAwait(false);
            }
            RequestClose?.Invoke(true);
        }
        else
            StatusMessage = error ?? "Delete failed.";
    }

    private async Task DeleteVoiceConfirmedAsync(long id)
    {
        var (success, error) = await MAMDataGet.DeleteVoiceForMAMAsync(id).ConfigureAwait(false);
        if (success)
        {
            if (CacheService.CacheExists(CacheService.CacheType.VoiceItems))
            {
                var list = await CacheService.LoadCacheAsync<List<VoiceItem>>(CacheService.CacheType.VoiceItems).ConfigureAwait(false);
                if (list != null && list.RemoveAll(v => v.Id == id) > 0)
                    await CacheService.SaveCacheAsync(CacheService.CacheType.VoiceItems, list).ConfigureAwait(false);
            }
            RequestClose?.Invoke(true);
        }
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
            // MAM dropdowns: try cache first, then load from DB and save to cache
            const string mamDropdownPrefix = "MAMDropdown_";
            var mamDropdownKey = mamDropdownPrefix + soundType;
            var dropdownFilled = false;
            if (CacheService.CacheExists(mamDropdownKey))
            {
                var cached = await CacheService.LoadCacheAsync<MAMDropdownCacheDto>(mamDropdownKey).ConfigureAwait(false);
                if (cached != null)
                {
                    FillDropdownsFromCache(cached);
                    dropdownFilled = true;
                }
            }
            if (!dropdownFilled)
            {
                var (dropdownData, dropdownError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync(soundType).ConfigureAwait(false);
                if (dropdownError == null && dropdownData != null)
                {
                    FillDropdownsFromData(dropdownData);
                    await CacheService.SaveCacheAsync(mamDropdownKey, new MAMDropdownCacheDto
                    {
                        SongCategoryOrSignalGroupTitles = dropdownData.SongCategoryOrSignalGroupTitles.ToList(),
                        StyleTitles = dropdownData.StyleTitles.ToList(),
                        LanguageTitles = dropdownData.LanguageTitles.ToList(),
                        PerformerTitles = dropdownData.PerformerTitles.ToList(),
                        AlbumTitles = dropdownData.AlbumTitles.ToList(),
                        PublisherTitles = dropdownData.PublisherTitles.ToList(),
                        AuthorTitles = dropdownData.AuthorTitles.ToList()
                    }).ConfigureAwait(false);
                }
            }

            // Song detail: use in-memory cached if provided, then disk cache, then DB
            if (_sourceItem is SongItem song)
            {
                SongDetailDto? detail = _cachedSongDetail;
                if (detail == null && CacheService.CacheExists(CacheService.CacheType.SongDetails))
                {
                    var diskDetails = await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails).ConfigureAwait(false);
                    if (diskDetails != null && diskDetails.TryGetValue(song.Id, out var fromDisk))
                        detail = fromDisk;
                }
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

    private void FillDropdownsFromCache(MAMDropdownCacheDto cached)
    {
        SongCategoryItems.Clear();
        StyleItems.Clear();
        LanguageItems.Clear();
        PerformerItems.Clear();
        AlbumItems.Clear();
        PublisherItems.Clear();
        AuthorItems.Clear();
        SongCategoryItems.Add(EmptyOption);
        StyleItems.Add(EmptyOption);
        LanguageItems.Add(EmptyOption);
        PerformerItems.Add(EmptyOption);
        AlbumItems.Add(EmptyOption);
        PublisherItems.Add(EmptyOption);
        AuthorItems.Add(EmptyOption);
        if (cached.SongCategoryOrSignalGroupTitles != null) foreach (var t in cached.SongCategoryOrSignalGroupTitles) SongCategoryItems.Add(t);
        if (cached.StyleTitles != null) foreach (var t in cached.StyleTitles) StyleItems.Add(t);
        if (cached.LanguageTitles != null) foreach (var t in cached.LanguageTitles) LanguageItems.Add(t);
        if (cached.PerformerTitles != null) foreach (var t in cached.PerformerTitles) PerformerItems.Add(t);
        if (cached.AlbumTitles != null) foreach (var t in cached.AlbumTitles) AlbumItems.Add(t);
        if (cached.PublisherTitles != null) foreach (var t in cached.PublisherTitles) PublisherItems.Add(t);
        if (cached.AuthorTitles != null) foreach (var t in cached.AuthorTitles) AuthorItems.Add(t);
    }

    private void FillDropdownsFromData(D42DataService.MAMDropdownData data)
    {
        SongCategoryItems.Clear();
        StyleItems.Clear();
        LanguageItems.Clear();
        PerformerItems.Clear();
        AlbumItems.Clear();
        PublisherItems.Clear();
        AuthorItems.Clear();
        SongCategoryItems.Add(EmptyOption);
        StyleItems.Add(EmptyOption);
        LanguageItems.Add(EmptyOption);
        PerformerItems.Add(EmptyOption);
        AlbumItems.Add(EmptyOption);
        PublisherItems.Add(EmptyOption);
        AuthorItems.Add(EmptyOption);
        foreach (var t in data.SongCategoryOrSignalGroupTitles) SongCategoryItems.Add(t);
        foreach (var t in data.StyleTitles) StyleItems.Add(t);
        foreach (var t in data.LanguageTitles) LanguageItems.Add(t);
        foreach (var t in data.PerformerTitles) PerformerItems.Add(t);
        foreach (var t in data.AlbumTitles) AlbumItems.Add(t);
        foreach (var t in data.PublisherTitles) PublisherItems.Add(t);
        foreach (var t in data.AuthorTitles) AuthorItems.Add(t);
    }
}

/// <summary>Serializable cache for MAM dropdown data (categories, style, language, performer, album, publisher, author).</summary>
public class MAMDropdownCacheDto
{
    public List<string> SongCategoryOrSignalGroupTitles { get; set; } = new();
    public List<string> StyleTitles { get; set; } = new();
    public List<string> LanguageTitles { get; set; } = new();
    public List<string> PerformerTitles { get; set; } = new();
    public List<string> AlbumTitles { get; set; } = new();
    public List<string> PublisherTitles { get; set; } = new();
    public List<string> AuthorTitles { get; set; } = new();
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

public sealed record MamWaveformTimelineTick(double PositionRatio, double Seconds, string Label);
