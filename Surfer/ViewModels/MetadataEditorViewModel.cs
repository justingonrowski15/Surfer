using System;
using System.Collections.Generic;
using System.Linq;
using System.Collections.ObjectModel;
using System.Threading.Tasks;
using System.Text.RegularExpressions;
using System.IO;
using Avalonia;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ManagedBass;
using Surfer.Helpers;
using Surfer.Models;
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

    // ----- CLX composition (MAM dialog only, when editing CLX) -----
    [ObservableProperty] private string _clxOpener = string.Empty;
    [ObservableProperty] private string _clxBedLoop = string.Empty;
    [ObservableProperty] private string _clxVish = string.Empty;
    [ObservableProperty] private string _clxCloser = string.Empty;

    // ----- Jingle Intro (MAM dialog only, when editing Jingle) -----
    [ObservableProperty] private string _jingleIntro = "00:00.000";

    // ----- Categories tab -----
    [ObservableProperty] private string _categoriesRadioFilter = "All stations";
    [ObservableProperty] private bool _onlyChannelOwnCategories;
    [ObservableProperty] private bool _categoriesKompaktalas;
    [ObservableProperty] private CategoryRowViewModel? _selectedCategoryRow;
    public ObservableCollection<CategoryRowViewModel> CategoryRows { get; } = new();

    // ----- Trash tab -----
    [ObservableProperty] private string _trashRadioFilter = "All stations";
    [ObservableProperty] private bool _trashOnlyOwnCategories;
    [ObservableProperty] private TrashRowViewModel? _selectedTrashRow;
    public ObservableCollection<TrashRowViewModel> TrashRows { get; } = new();

    /// <summary>Empty option shown first in all dropdowns so user can clear selection.</summary>
    public const string EmptyOption = "";

    public ObservableCollection<string> HighlightItems { get; } = new() { "", "No highlights" };
    public ObservableCollection<string> FitItems { get; } = new() { "", "10" };
    public ObservableCollection<string> StartEndItems { get; } = new() { "", "not defined" };

    /// <summary>Day filter: 24 rows (hours 00–23), each row has 7 day cells (Mo–Su).</summary>
    public ObservableCollection<DayFilterRow> DayFilterRows { get; } = new();

    public ObservableCollection<string> ClassificationItems { get; } = new() { "", "Original", "Version", "Mix" };
    public ObservableCollection<string> RadioStationItems { get; } = new();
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

    // MAM flag buttons (D/S/R/C/V) – permission-based visibility and active-state highlight
    public bool IsFlagDVisible { get; private set; } = true;
    public bool IsFlagSVisible { get; private set; } = true;
    public bool IsFlagRVisible { get; private set; } = true;
    public bool IsFlagCVisible { get; private set; } = true;
    public bool IsFlagVVisible { get; private set; } = true;

    public IBrush FlagDBrush => IsFlagActive("D") ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush FlagSBrush => IsFlagActive("S") ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush FlagRBrush => IsFlagActive("R") ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush FlagCBrush => IsFlagActive("C") ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));
    public IBrush FlagVBrush => IsFlagActive("V") ? new SolidColorBrush(Color.Parse("#5b9bd5")) : new SolidColorBrush(Color.Parse("#2f2f35"));

    private bool IsFlagActive(string flag)
    {
        return (flag, SoundType) switch
        {
            ("D", "Song") => true,
            ("S", "Jingles") => true,
            ("C", "CLX") => true,
            ("V", "Voice") => true,
            ("R", "Commercials") => true,
            _ => false
        };
    }

    /// <summary>True when the tab is enabled by permission. BasicData uses SoundType-specific code; advanced tabs use mam_XX_D for Song.</summary>
    private bool IsTabPermitted(string tabName)
    {
        var code = PermissionsService.GetMamTabPermissionCode(SoundType, tabName);
        return PermissionsService.HasMamTabPermission(code);
    }

    public bool IsBasicDataTabEnabled => IsTabPermitted("BasicData");
    public bool IsPropertiesTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Properties");
    public bool IsContentTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Content");
    public bool IsScsTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("SCS");
    public bool IsProductionTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Production");
    public bool IsOnAirTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("OnAir");
    public bool IsConnectionTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Connection");
    public bool IsProvysTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Provys");
    public bool IsCategoriesTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Categories");
    public bool IsTrashTabEnabled => AreAdvancedTabsEnabled && IsTabPermitted("Trash");

    private void RefreshMamFlagPermissions()
    {
        var perms = PermissionsService.GetMamFlagPermissions();
        var anySet = perms.Values.Any(v => v);
        // If no granular permissions, show all (e.g. admin bypass or DB schema without Command)
        var fallback = !anySet;
        IsFlagDVisible = fallback || (perms.TryGetValue("D", out var d) ? d : false);
        IsFlagSVisible = fallback || (perms.TryGetValue("S", out var s) ? s : false);
        IsFlagRVisible = fallback || (perms.TryGetValue("R", out var r) ? r : false);
        IsFlagCVisible = fallback || (perms.TryGetValue("C", out var c) ? c : false);
        IsFlagVVisible = fallback || (perms.TryGetValue("V", out var v) ? v : false);
        OnPropertyChanged(nameof(IsFlagDVisible));
        OnPropertyChanged(nameof(IsFlagSVisible));
        OnPropertyChanged(nameof(IsFlagRVisible));
        OnPropertyChanged(nameof(IsFlagCVisible));
        OnPropertyChanged(nameof(IsFlagVVisible));
        OnPropertyChanged(nameof(FlagDBrush));
        OnPropertyChanged(nameof(FlagSBrush));
        OnPropertyChanged(nameof(FlagRBrush));
        OnPropertyChanged(nameof(FlagCBrush));
        OnPropertyChanged(nameof(FlagVBrush));
        OnPropertyChanged(nameof(IsBasicDataTabEnabled));
        OnPropertyChanged(nameof(IsPropertiesTabEnabled));
        OnPropertyChanged(nameof(IsContentTabEnabled));
        OnPropertyChanged(nameof(IsScsTabEnabled));
        OnPropertyChanged(nameof(IsProductionTabEnabled));
        OnPropertyChanged(nameof(IsOnAirTabEnabled));
        OnPropertyChanged(nameof(IsConnectionTabEnabled));
        OnPropertyChanged(nameof(IsProvysTabEnabled));
        OnPropertyChanged(nameof(IsCategoriesTabEnabled));
        OnPropertyChanged(nameof(IsTrashTabEnabled));
    }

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
        if (value == "Trash") _ = LoadTrashRowsFromDbAsync();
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

    partial void OnIsEditModeChanged(bool value)
    {
        // Notify that read-only state changed (for bindings)
        OnPropertyChanged(nameof(AreFieldsReadOnly));
        OnPropertyChanged(nameof(AreAllInputControlsEnabled));
        OnPropertyChanged(nameof(IsOnlyTitleEditableMode));
        OnPropertyChanged(nameof(AreExtendedSongFieldsEnabled));
        OnPropertyChanged(nameof(AreAdvancedTabsEnabled));
        OnPropertyChanged(nameof(ShowCLXCompositionFields));
        OnPropertyChanged(nameof(ShowJingleIntroField));
    }

    /// <summary>Returns true when fields should be read-only (when not in edit mode and not a new entry).</summary>
    public bool AreFieldsReadOnly => !IsEditMode && !IsNewEntry;
    public bool AreAllInputControlsEnabled => !AreFieldsReadOnly;

    /// <summary>For existing non-song items only the title is editable/savable; other inputs should be blocked.</summary>
    public bool IsOnlyTitleEditableMode =>
        !IsNewEntry && (string.Equals(SoundType, "Jingles", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(SoundType, "CLX", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(SoundType, "Voice", StringComparison.OrdinalIgnoreCase));

    /// <summary>True when non-title metadata controls should accept input.</summary>
    public bool AreExtendedSongFieldsEnabled => !AreFieldsReadOnly && !IsOnlyTitleEditableMode;

    /// <summary>True when advanced tabs are relevant (song workflow).</summary>
    public bool AreAdvancedTabsEnabled => !IsOnlyTitleEditableMode;

    /// <summary>True when CLX composition fields (Opener, Bed/Loop, Vish, Closer) should be shown.</summary>
    public bool ShowCLXCompositionFields => string.Equals(SoundType, "CLX", StringComparison.OrdinalIgnoreCase);

    /// <summary>True when Jingle Intro field should be shown.</summary>
    public bool ShowJingleIntroField => string.Equals(SoundType, "Jingles", StringComparison.OrdinalIgnoreCase);

    /// <summary>True when editing a new entry (New song) with no source item.</summary>
    [ObservableProperty]
    private bool _isNewEntry;

    /// <summary>Short status message (e.g. "Saved.", "Delete not implemented.").</summary>
    [ObservableProperty]
    private string _statusMessage = string.Empty;

    // Validation state for UI feedback (red borders)
    private readonly HashSet<string> _invalidFields = new();
    public bool IsTitleInvalid => _invalidFields.Contains("Title");
    public bool IsPathInvalid => _invalidFields.Contains("Path");
    public bool IsLengthInvalid => _invalidFields.Contains("Length");
    public bool IsRadioStationInvalid => _invalidFields.Contains("RadioStation");
    public bool IsGenreInvalid => _invalidFields.Contains("Genre");
    
    // Border brush colors for validation feedback
    public IBrush TitleBorderBrush => IsTitleInvalid ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    public IBrush PathBorderBrush => IsPathInvalid ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    public IBrush LengthBorderBrush => IsLengthInvalid ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    public IBrush RadioStationBorderBrush => IsRadioStationInvalid ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    public IBrush GenreBorderBrush => IsGenreInvalid ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    
    // Per-field validation messages (inline, above field)
    private readonly Dictionary<string, string> _validationMessages = new();
    public string TitleValidationMessage => _validationMessages.GetValueOrDefault("Title", "");
    public string PathValidationMessage => _validationMessages.GetValueOrDefault("Path", "");
    public string LengthValidationMessage => _validationMessages.GetValueOrDefault("Length", "");
    public string RadioStationValidationMessage => _validationMessages.GetValueOrDefault("RadioStation", "");
    public string GenreValidationMessage => _validationMessages.GetValueOrDefault("Genre", "");
    public bool HasTitleValidationMessage => !string.IsNullOrEmpty(TitleValidationMessage);
    public bool HasPathValidationMessage => !string.IsNullOrEmpty(PathValidationMessage);
    public bool HasLengthValidationMessage => !string.IsNullOrEmpty(LengthValidationMessage);
    public bool HasRadioStationValidationMessage => !string.IsNullOrEmpty(RadioStationValidationMessage);
    public bool HasGenreValidationMessage => !string.IsNullOrEmpty(GenreValidationMessage);

    /// <summary>Bind to this and notify on validation change so converters refresh. ValidationState returns this VM.</summary>
    public object ValidationState => this;
    
    /// <summary>Generic API for field validation (used by FieldValidationConverter).</summary>
    public IBrush GetFieldBorderBrush(string fieldKey) =>
        _invalidFields.Contains(fieldKey) ? new SolidColorBrush(Colors.Red) : new SolidColorBrush(Color.Parse("#3d3d44"));
    public string GetFieldValidationMessage(string fieldKey) => _validationMessages.GetValueOrDefault(fieldKey, "");
    public bool HasFieldValidationMessage(string fieldKey) => !string.IsNullOrEmpty(GetFieldValidationMessage(fieldKey));

    /// <summary>Raised when user chooses OK (true) or Cancel (false); window should close.</summary>
    public event Action<bool>? RequestClose;

    /// <summary>Raised when Delete needs confirmation; callback(confirmed) after user chooses.</summary>
    public event Action<string, Action<bool>>? RequestConfirmDelete;

    /// <summary>Raised when New song is clicked; view shows import file dialog and calls callback(selectedPath) or callback(null) on cancel.</summary>
    public event Action<Action<string?>>? RequestImportFileForNewSong;

    /// <summary>Raised when Save validation fails; view focuses the named control and shows the message.</summary>
    public event Action<string, string>? RequestFocusRequiredField;

    /// <summary>Raised when Save fails (DB or file copy); view should show an error dialog with the message.</summary>
    public event Action<string>? RequestShowSaveError;

    /// <summary>Raised when new song is saved successfully; view should show an info dialog.</summary>
    public event Action<string, string>? RequestShowSaveSuccessInfo;

    /// <summary>Raised after song metadata is saved so main window can update in-memory cache.</summary>
    public event Action<long, SongDetailDto>? SongDetailSaved;
    /// <summary>Fired when a new song is created so MainViewModel can add it to the Songs list.</summary>
    public event Action<SongItem>? NewSongAdded;
    /// <summary>Fired to show tempo picker dialog; callback receives selected BPM or null if cancelled.</summary>
    public event Action<int, Action<int?>>? RequestShowTempoPicker;

    /// <summary>Fired to show input dialog for new category name; callback(title) with entered text or null if cancelled.</summary>
    public event Action<string, string, string, Action<string?>>? RequestShowInputDialog;

    /// <summary>Raised after a song is deleted so main window can update cache and list.</summary>
    public event Action<long>? SongDeleted;

    private readonly object? _sourceItem;
    private readonly SongDetailDto? _cachedSongDetail;
    private IReadOnlyList<(int Id, string Title)> _radioStations = Array.Empty<(int, string)>();

    /// <param name="sourceItem">SongItem, JingleItem, CLXItem, or VoiceItem.</param>
    /// <param name="cachedSongDetail">When opening MAM for a song, pass preloaded detail from main screen to avoid a second DB call.</param>
    public MetadataEditorViewModel(object? sourceItem, SongDetailDto? cachedSongDetail = null)
    {
        _sourceItem = sourceItem;
        _cachedSongDetail = cachedSongDetail;
        InitializeDayFilter();
        _ = LoadCategoryRowsFromDbAsync();
        _ = LoadTrashRowsFromDbAsync();
        RefreshMamFlagPermissions();
        _ = LoadFromItemAsync();
    }

    private static string IntColorToHex(int? color)
    {
        if (color == null || color == 0) return "#5ab86c";
        var colors = new[] { "#5ab86c", "#d95450", "#e89b4d", "#5b9bd5", "#e8c547", "#9b59b6", "#1abc9c" };
        var idx = Math.Abs(color.Value) % colors.Length;
        return colors[idx];
    }

    private static string FormatMaxFreq(long? seconds)
    {
        if (seconds == null || seconds <= 0) return "00. 02:00:00";
        var h = (int)(seconds.Value / 3600);
        var m = (int)((seconds.Value % 3600) / 60);
        var s = (int)(seconds.Value % 60);
        return $"{h:D2}. {m:D2}:{s:D2}:00";
    }

    private async Task LoadCategoryRowsFromDbAsync()
    {
        CategoryRows.Clear();
        var (rows, error) = await D42DataService.LoadSongCategoryRowsAsync();
        if (error != null)
        {
            StatusMessage = $"Categories: {error}";
            return;
        }
        foreach (var r in rows)
        {
            CategoryRows.Add(new CategoryRowViewModel
            {
                Id = r.Id,
                ColorHex = IntColorToHex(r.Color),
                SongCategory = r.Title ?? "",
                Abbreviation = r.ShortTitle ?? "",
                ShortInfo = "Yes",
                SongMaxFreq = FormatMaxFreq(r.MaxFreq),
                PerformerMaxFreq = FormatMaxFreq(r.MaxFreqPerf),
                Deviation = "00. 01:00:00",
                RadioStation = "minden állomás"
            });
        }
    }

    private async Task RefreshSongCategoryDropdownAsync()
    {
        var titles = await D42DataService.LoadSongCategoryTitlesAsync();
        SongCategoryItems.Clear();
        SongCategoryItems.Add(EmptyOption);
        foreach (var t in titles) SongCategoryItems.Add(t);
    }

    private string GetTrashSoundFlag() => SoundType switch { "Song" => "D", "Jingles" => "S", "CLX" => "S", "Voice" => "V", _ => "D" };

    private async Task LoadTrashRowsFromDbAsync()
    {
        TrashRows.Clear();
        var flag = GetTrashSoundFlag();
        var (rows, error) = await D42DataService.LoadTrashRowsAsync(flag, TrashRadioFilter, TrashOnlyOwnCategories);
        if (error != null)
        {
            StatusMessage = $"Trash: {error}";
            return;
        }
        foreach (var r in rows)
        {
            TrashRows.Add(new TrashRowViewModel
            {
                Id = r.Id,
                SoundFlag = r.SoundFlag,
                IdSong = r.IdSong,
                Length = r.Length,
                Deleted = r.Deleted,
                DeletionPlace = r.DeletionPlace,
                ModeOfDelete = r.ModeOfDelete,
                User = r.User
            });
        }
    }

    partial void OnCategoriesRadioFilterChanged(string value)
    {
        if (ActiveTab == "Categories")
            _ = LoadCategoryRowsFromDbAsync();
    }

    partial void OnOnlyChannelOwnCategoriesChanged(bool value)
    {
        if (ActiveTab == "Categories")
            _ = LoadCategoryRowsFromDbAsync();
    }

    partial void OnTrashRadioFilterChanged(string value)
    {
        if (ActiveTab == "Trash")
            _ = LoadTrashRowsFromDbAsync();
    }

    partial void OnTrashOnlyOwnCategoriesChanged(bool value)
    {
        if (ActiveTab == "Trash")
            _ = LoadTrashRowsFromDbAsync();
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

    /// <summary>Apply day filter from DB string (168 chars: 24h×7d, "1"=allowed "0"=blocked). Empty/" " = all allowed.</summary>
    private void ApplyDayFilterFromString(string? filterCommand)
    {
        if (string.IsNullOrWhiteSpace(filterCommand) || filterCommand.Trim().Length < 168)
        {
            for (int h = 0; h < 24 && h < DayFilterRows.Count; h++)
                for (int d = 0; d < 7; d++)
                    DayFilterRows[h].SetDay(d, true);
            return;
        }
        var s = filterCommand.Trim();
        for (int h = 0; h < 24 && h < DayFilterRows.Count; h++)
        {
            for (int d = 0; d < 7; d++)
            {
                var idx = h * 7 + d;
                var ch = idx < s.Length ? s[idx] : '1';
                DayFilterRows[h].SetDay(d, ch == '1');
            }
        }
    }

    /// <summary>Serialize day filter to DB string (168 chars). All allowed → " " (space).</summary>
    private string CreateDayFilterString()
    {
        var sb = new System.Text.StringBuilder(168);
        bool anyBlocked = false;
        for (int h = 0; h < 24 && h < DayFilterRows.Count; h++)
        {
            for (int d = 0; d < 7; d++)
            {
                var v = DayFilterRows[h].GetDay(d);
                sb.Append(v ? '1' : '0');
                if (!v) anyBlocked = true;
            }
        }
        return anyBlocked ? sb.ToString() : " ";
    }

    partial void OnStateChanged(string value) => OnPropertyChanged(nameof(StateBrush));

    partial void OnSoundTypeChanged(string value)
    {
        OnPropertyChanged(nameof(FlagDBrush));
        OnPropertyChanged(nameof(FlagSBrush));
        OnPropertyChanged(nameof(FlagRBrush));
        OnPropertyChanged(nameof(FlagCBrush));
        OnPropertyChanged(nameof(FlagVBrush));
        OnPropertyChanged(nameof(IsOnlyTitleEditableMode));
        OnPropertyChanged(nameof(AreExtendedSongFieldsEnabled));
        OnPropertyChanged(nameof(AreAdvancedTabsEnabled));
        OnPropertyChanged(nameof(ShowCLXCompositionFields));
        OnPropertyChanged(nameof(ShowJingleIntroField));
        if (IsOnlyTitleEditableMode && ActiveTab != "BasicData")
            ActiveTab = "BasicData";
    }

    partial void OnIsNewEntryChanged(bool value)
    {
        OnPropertyChanged(nameof(AreFieldsReadOnly));
        OnPropertyChanged(nameof(AreAllInputControlsEnabled));
        OnPropertyChanged(nameof(IsOnlyTitleEditableMode));
        OnPropertyChanged(nameof(AreExtendedSongFieldsEnabled));
        OnPropertyChanged(nameof(AreAdvancedTabsEnabled));
        OnPropertyChanged(nameof(ShowCLXCompositionFields));
        OnPropertyChanged(nameof(ShowJingleIntroField));
    }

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
        Format = string.Empty; // Will be set when waveform loads
        // Clear validation state when starting a new song
        _invalidFields.Clear();
        _validationMessages.Clear();
        OnPropertyChanged(nameof(IsTitleInvalid));
        OnPropertyChanged(nameof(IsPathInvalid));
        OnPropertyChanged(nameof(IsLengthInvalid));
        OnPropertyChanged(nameof(IsRadioStationInvalid));
        OnPropertyChanged(nameof(IsGenreInvalid));
        OnPropertyChanged(nameof(TitleBorderBrush));
        OnPropertyChanged(nameof(PathBorderBrush));
        OnPropertyChanged(nameof(LengthBorderBrush));
        OnPropertyChanged(nameof(RadioStationBorderBrush));
        OnPropertyChanged(nameof(GenreBorderBrush));
        OnPropertyChanged(nameof(TitleValidationMessage));
        OnPropertyChanged(nameof(PathValidationMessage));
        OnPropertyChanged(nameof(LengthValidationMessage));
        OnPropertyChanged(nameof(RadioStationValidationMessage));
        OnPropertyChanged(nameof(GenreValidationMessage));
        OnPropertyChanged(nameof(HasTitleValidationMessage));
        OnPropertyChanged(nameof(HasPathValidationMessage));
        OnPropertyChanged(nameof(HasLengthValidationMessage));
        OnPropertyChanged(nameof(HasRadioStationValidationMessage));
        OnPropertyChanged(nameof(HasGenreValidationMessage));
        _ = LoadWaveformFromFileAsync(path);
        OnPropertyChanged(nameof(ShowWaveformPanel));
    }

    partial void OnPathChanged(string value)
    {
        OnPropertyChanged(nameof(ShowWaveformPanel));
        if (!string.IsNullOrEmpty(value) && System.IO.File.Exists(value))
        {
            ClearFieldValidation("Path");
            _ = LoadWaveformFromFileAsync(value);
        }
        if (!string.IsNullOrEmpty(value))
        {
            var ext = System.IO.Path.GetExtension(value).ToLowerInvariant();
            if (AllowedAudioExtensions.Contains(ext))
                ClearFieldValidation("PathExtension");
        }
    }

    partial void OnTitleChanged(string value)
    {
        if (!string.IsNullOrWhiteSpace(value))
            ClearFieldValidation("Title");
    }

    partial void OnLengthChanged(string value)
    {
        if (!string.IsNullOrWhiteSpace(value) && value != "--:--" && _totalDurationSeconds > 0)
            ClearFieldValidation("Length");
    }

    partial void OnContentGenreChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Genre"); }
    partial void OnPerformerChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Performer"); }
    partial void OnPublisherChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Publisher"); }
    partial void OnAuthor1Changed(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Author1"); }
    partial void OnSongCategoryChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("SongCategory"); }
    partial void OnStyleChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Style"); }
    partial void OnLanguageChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Language"); }
    partial void OnOriginChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Origin"); }
    partial void OnAgesChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Ages"); }
    partial void OnMttvChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Mttv"); }
    partial void OnOwnProductionChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("OwnProduction"); }
    partial void OnRadioStationChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("RadioStation"); }
    partial void OnContentTextChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ContentText"); }
    partial void OnContentKeywordsChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ContentKeywords"); }
    partial void OnContentShortInfoChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ContentShortInfo"); }
    partial void OnHighlightChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Highlight"); }
    partial void OnFitChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Fit"); }
    partial void OnScsFeaturingChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ScsFeaturing"); }
    partial void OnScsEditorChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ScsEditor"); }
    partial void OnScsCastChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ScsCast"); }
    partial void OnRecordingTimeChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("RecordingTime"); }
    partial void OnPlaceOfRecordingChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("PlaceOfRecording"); }
    partial void OnFirstOnAirDateChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("FirstOnAirDate"); }
    partial void OnConnectionTypeChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ConnectionType"); }
    partial void OnProvysIdChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ProvysId"); }
    partial void OnYearChanged(string value) { if (int.TryParse(value?.Trim(), out var y) && y >= 1900 && y <= 2100) ClearFieldValidation("Year"); }
    partial void OnVersionChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Version"); }
    partial void OnContentDescriptionChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ContentDescription"); }
    partial void OnShortInfoChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ShortInfo"); }
    partial void OnCueIntroChanged(string value) { if (TimeFormatHelper.TryParseTimeToSeconds(value ?? "", out _)) ClearFieldValidation("CueIntro"); }
    partial void OnJingleIntroChanged(string value) { if (TimeFormatHelper.TryParseTimeToSeconds(value ?? "", out _)) ClearFieldValidation("JingleIntro"); }
    partial void OnScsFeaturingRoleChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ScsFeaturingRole"); }
    partial void OnModeOfRecordingChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ModeOfRecording"); }
    partial void OnDigitalizerChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Digitalizer"); }
    partial void OnSourceChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Source"); }
    partial void OnMediaChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Media"); }
    partial void OnFirstOnAirTimeChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("FirstOnAirTime"); }
    partial void OnLastOnAirDateChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("LastOnAirDate"); }
    partial void OnOriginsChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Origins"); }
    partial void OnRightsChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("Rights"); }
    partial void OnProvysAdditionalInfoChanged(string value) { if (!string.IsNullOrWhiteSpace(value)) ClearFieldValidation("ProvysAdditionalInfo"); }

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
        if (height > 0 && Math.Abs(WaveformViewHeight - height) >= 1)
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
                    if (_totalDurationSeconds > 0)
                    {
                        Length = FormatMsForSong((long)(_totalDurationSeconds * 1000));
                        OnPropertyChanged(nameof(Length));
                        // Clear Length validation when waveform loads successfully
                        ClearFieldValidation("Length");
                    }
                    // Detect format from file using BASS
                    _ = Task.Run(() => DetectFormatFromFile(path)).ContinueWith(t =>
                    {
                        if (t.Result != null)
                        {
                            Dispatcher.UIThread.Post(() =>
                            {
                                Format = t.Result;
                                OnPropertyChanged(nameof(Format));
                            });
                        }
                    });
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
        if (IsNewEntry && SoundType == "Song")
        {
            // Validate all required fields before attempting INSERT
            var validationErrors = ValidateRequiredFieldsForNewSong();
            if (validationErrors.Count > 0)
            {
                var errorMsg = string.Join(" ", validationErrors.Select(e => e.Message));
                StatusMessage = errorMsg;
                // Show warning dialog and focus first invalid field
                RequestFocusRequiredField?.Invoke(validationErrors[0].FieldKey, errorMsg);
                return;
            }
            long newId;
            string? insertError;
            try
            {
                var form = BuildInsertSongFormData();
                var result = await MAMDataGet.InsertSongForMAMAsync(form).ConfigureAwait(false);
                newId = result.NewId;
                insertError = result.ErrorMessage;
            }
            catch (Exception ex)
            {
                newId = 0;
                insertError = ex.Message;
            }
            if (newId > 0)
            {
                // Copy imported audio file to the proper location based on newId
                var (copySuccess, copyError) = await CopyImportedFileToSongLocationAsync(newId, Path).ConfigureAwait(false);
                if (!copySuccess)
                {
                    var msg = $"Song inserted but file copy failed: {copyError}";
                    Dispatcher.UIThread.Post(() => { StatusMessage = msg; RequestShowSaveError?.Invoke(msg); });
                    return;
                }
                // Save cue points as .mrk file
                await SaveCuePointsToMarkerFileAsync(newId).ConfigureAwait(false);
                // Update caches
                IsNewEntry = false;
                IsEditMode = false;
                ItemId = $"D {newId}";
                StatusMessage = "Saved (new song).";
                // Clear validation state on successful save
                _invalidFields.Clear();
                _validationMessages.Clear();
                OnPropertyChanged(nameof(IsTitleInvalid));
                OnPropertyChanged(nameof(IsPathInvalid));
                OnPropertyChanged(nameof(IsLengthInvalid));
                OnPropertyChanged(nameof(IsRadioStationInvalid));
                OnPropertyChanged(nameof(IsGenreInvalid));
                OnPropertyChanged(nameof(TitleBorderBrush));
                OnPropertyChanged(nameof(PathBorderBrush));
                OnPropertyChanged(nameof(LengthBorderBrush));
                OnPropertyChanged(nameof(RadioStationBorderBrush));
                OnPropertyChanged(nameof(GenreBorderBrush));
                OnPropertyChanged(nameof(TitleValidationMessage));
                OnPropertyChanged(nameof(PathValidationMessage));
                OnPropertyChanged(nameof(LengthValidationMessage));
                OnPropertyChanged(nameof(RadioStationValidationMessage));
                OnPropertyChanged(nameof(GenreValidationMessage));
                OnPropertyChanged(nameof(HasTitleValidationMessage));
                OnPropertyChanged(nameof(HasPathValidationMessage));
                OnPropertyChanged(nameof(HasLengthValidationMessage));
                OnPropertyChanged(nameof(HasRadioStationValidationMessage));
                OnPropertyChanged(nameof(HasGenreValidationMessage));
                ModifiedInfo = DateTime.Now.ToString("yyyy.MM.dd HH:mm:ss");
                var dto = BuildSongDetailDtoFromForm();
                var newSong = CreateSongItemForNewSong(newId, dto);
                NewSongAdded?.Invoke(newSong);
                SongDetailSaved?.Invoke(newId, dto);
                _ = SavePicturesToStorageAsync(newId).ConfigureAwait(false);
                // Show success info dialog
                Dispatcher.UIThread.Post(() =>
                    RequestShowSaveSuccessInfo?.Invoke("Saved", $"New song saved successfully. (ID: D {newId})"));
            }
            else
            {
                var msg = insertError ?? "Insert failed.";
                // Try to extract field name from NULL constraint error and highlight it
                var fieldToFocus = ExtractFieldNameFromNullConstraintError(insertError);
                if (!string.IsNullOrEmpty(fieldToFocus))
                {
                    var userFriendlyMsg = $"Required field '{GetFieldDisplayName(fieldToFocus)}' is missing. Please fill it before saving.";
                    var invalidSet = new HashSet<string> { fieldToFocus };
                    UpdateValidationState(invalidSet, new List<ValidationError> { new ValidationError(fieldToFocus, userFriendlyMsg) });
                    Dispatcher.UIThread.Post(() => 
                    { 
                        StatusMessage = userFriendlyMsg;
                        RequestFocusRequiredField?.Invoke(fieldToFocus, userFriendlyMsg);
                        // No modal – inline validation (red outline, message, focus, shake)
                    });
                }
                else
                {
                    Dispatcher.UIThread.Post(() => { StatusMessage = msg; RequestShowSaveError?.Invoke(msg); });
                }
            }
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
                var radioId = GetRadioIdFromTitle(RadioStation);
                var updateForm = BuildUpdateSongFormData(radioId);
                (success, error) = await MAMDataGet.SaveSongForMAMAsync(song.Id, updateForm).ConfigureAwait(false);
                break;
            case JingleItem jingle:
                if (ShowJingleIntroField && !IsFieldValid("JingleIntro"))
                {
                    var err = new ValidationError("JingleIntro", "Intro must be in MM:SS.mmm format (e.g. 00:30.000).");
                    UpdateValidationState(new HashSet<string> { "JingleIntro" }, new List<ValidationError> { err });
                    StatusMessage = err.Message;
                    RequestFocusRequiredField?.Invoke("JingleIntro", err.Message);
                    return;
                }
                (success, error) = await MAMDataGet.SaveJingleOrCLXForMAMAsync(jingle.Id, Title, isJingle: true, jingleIntroMs: TimeFormatHelper.TryParseTimeToSeconds(JingleIntro, out var jiSec) ? (long)(jiSec * 1000) : 0).ConfigureAwait(false);
                break;
            case CLXItem clx:
                (success, error) = await MAMDataGet.SaveJingleOrCLXForMAMAsync(clx.Id, Title, isJingle: false, clxOpener: ClxOpener, clxBedLoop: ClxBedLoop, clxVish: ClxVish, clxCloser: ClxCloser).ConfigureAwait(false);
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
            UpdateMainWindowAfterSave();
            if (_sourceItem is SongItem song)
            {
                _ = SavePicturesToStorageAsync(song.Id).ConfigureAwait(false);
                _ = SaveCuePointsToMarkerFileAsync(song.Id).ConfigureAwait(false);
            }
        }
        else
        {
            var errMsg = error ?? "Save failed.";
            Dispatcher.UIThread.Post(() => { StatusMessage = errMsg; RequestShowSaveError?.Invoke(errMsg); });
        }
    }

    /// <summary>Load picture paths from standard storage when opening a song. Sets labels if files exist.</summary>
    private async void LoadPicturePathsForSong(long songId, string performerName)
    {
        try
        {
            var commonPath = (ConfigGlobals.DefCommonPath ?? "").TrimEnd(System.IO.Path.DirectorySeparatorChar, '/', '\\');
            if (string.IsNullOrEmpty(commonPath))
                commonPath = ConfigGlobals.DefApplicationPath ?? AppContext.BaseDirectory ?? ".";
            var songPicturePath = System.IO.Path.Combine(commonPath, "resources", "imagessong");
            var artistPicturePath = System.IO.Path.Combine(commonPath, "resources", "imagesartist");

            var songSub = Get42SoundPath("S", songId);
            if (!string.IsNullOrEmpty(songSub))
            {
                var parts = songSub.Replace('/', System.IO.Path.DirectorySeparatorChar).Split(System.IO.Path.DirectorySeparatorChar);
                var songDir = parts.Length > 0 ? System.IO.Path.Combine(songPicturePath, parts[0]) : songPicturePath;
                var songStem = parts.Length > 1 ? parts[1] : "";
                string? songPic = null;
                string? onlinePic = null;
                foreach (var e in new[] { ".jpg", ".jpeg", ".png", ".gif" })
                {
                    var p = System.IO.Path.Combine(songDir, songStem + e);
                    if (System.IO.File.Exists(p)) { songPic = p; break; }
                }
                foreach (var e in new[] { ".jpg", ".jpeg", ".png", ".gif" })
                {
                    var p = System.IO.Path.Combine(songDir, songStem + "_online" + e);
                    if (System.IO.File.Exists(p)) { onlinePic = p; break; }
                }
                if (songPic != null || onlinePic != null)
                    Dispatcher.UIThread.Post(() =>
                    {
                        if (songPic != null) SongSinglePictureLabel = songPic;
                        if (onlinePic != null) OnlinePictureLabel = onlinePic;
                    });
            }

            var performerId = await D42DataService.GetPerformerIdFromTitleAsync(performerName).ConfigureAwait(false);
            if (performerId > 0)
            {
                var perfSub = Get42SoundPath("P", performerId);
                if (!string.IsNullOrEmpty(perfSub))
                {
                    var perfParts = perfSub.Replace('/', System.IO.Path.DirectorySeparatorChar).Split(System.IO.Path.DirectorySeparatorChar);
                    var perfDir = perfParts.Length > 0 ? System.IO.Path.Combine(artistPicturePath, perfParts[0]) : artistPicturePath;
                    var perfStem = perfParts.Length > 1 ? perfParts[1] : "";
                    foreach (var e in new[] { ".jpg", ".jpeg", ".png", ".gif" })
                    {
                        var p = System.IO.Path.Combine(perfDir, perfStem + e);
                        if (System.IO.File.Exists(p))
                        {
                            Dispatcher.UIThread.Post(() => FirstPerformerPictureLabel = p);
                            break;
                        }
                    }
                }
            }
        }
        catch { }
    }

    /// <summary>Copy selected picture files to standard storage paths (imagessong, imagesartist).</summary>
    private async Task SavePicturesToStorageAsync(long songId)
    {
        try
        {
            var commonPath = (ConfigGlobals.DefCommonPath ?? "").TrimEnd(System.IO.Path.DirectorySeparatorChar, '/', '\\');
            if (string.IsNullOrEmpty(commonPath))
                commonPath = ConfigGlobals.DefApplicationPath ?? AppContext.BaseDirectory ?? ".";
            var songPicturePath = System.IO.Path.Combine(commonPath, "resources", "imagessong");
            var artistPicturePath = System.IO.Path.Combine(commonPath, "resources", "imagesartist");

            if (!string.IsNullOrEmpty(SongSinglePictureLabel) && System.IO.File.Exists(SongSinglePictureLabel))
            {
                var subPath = Get42SoundPath("S", songId);
                if (!string.IsNullOrEmpty(subPath))
                {
                    var targetDir = System.IO.Path.Combine(songPicturePath, subPath.Split('\\', '/')[0]);
                    System.IO.Directory.CreateDirectory(targetDir);
                    var ext = System.IO.Path.GetExtension(SongSinglePictureLabel).ToLowerInvariant();
                    if (string.IsNullOrEmpty(ext) || ext != ".jpg" && ext != ".jpeg" && ext != ".png" && ext != ".gif") ext = ".jpg";
                    var targetFile = System.IO.Path.Combine(targetDir, subPath.Split('\\', '/').LastOrDefault() ?? "") + ext;
                    await Task.Run(() => System.IO.File.Copy(SongSinglePictureLabel, targetFile, overwrite: true)).ConfigureAwait(false);
                }
            }

            if (!string.IsNullOrEmpty(OnlinePictureLabel) && System.IO.File.Exists(OnlinePictureLabel))
            {
                var subPath = Get42SoundPath("S", songId);
                if (!string.IsNullOrEmpty(subPath))
                {
                    var targetDir = System.IO.Path.Combine(songPicturePath, subPath.Split('\\', '/')[0]);
                    System.IO.Directory.CreateDirectory(targetDir);
                    var ext = System.IO.Path.GetExtension(OnlinePictureLabel).ToLowerInvariant();
                    if (string.IsNullOrEmpty(ext) || ext != ".jpg" && ext != ".jpeg" && ext != ".png" && ext != ".gif") ext = ".jpg";
                    var stem = (subPath.Split('\\', '/').LastOrDefault() ?? "") + "_online";
                    var targetFile = System.IO.Path.Combine(targetDir, stem) + ext;
                    await Task.Run(() => System.IO.File.Copy(OnlinePictureLabel, targetFile, overwrite: true)).ConfigureAwait(false);
                }
            }

            var performerId = await D42DataService.GetPerformerIdFromTitleAsync(Performer).ConfigureAwait(false);
            if (performerId > 0 && !string.IsNullOrEmpty(FirstPerformerPictureLabel) && System.IO.File.Exists(FirstPerformerPictureLabel))
            {
                var subPath = Get42SoundPath("P", performerId);
                if (!string.IsNullOrEmpty(subPath))
                {
                    var targetDir = System.IO.Path.Combine(artistPicturePath, subPath.Split('\\', '/')[0]);
                    System.IO.Directory.CreateDirectory(targetDir);
                    var ext = System.IO.Path.GetExtension(FirstPerformerPictureLabel).ToLowerInvariant();
                    if (string.IsNullOrEmpty(ext) || ext != ".jpg" && ext != ".jpeg" && ext != ".png" && ext != ".gif") ext = ".jpg";
                    var targetFile = System.IO.Path.Combine(targetDir, subPath.Split('\\', '/').LastOrDefault() ?? "") + ext;
                    await Task.Run(() => System.IO.File.Copy(FirstPerformerPictureLabel, targetFile, overwrite: true)).ConfigureAwait(false);
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SavePicturesToStorage: {ex.Message}");
        }
    }

    /// <summary>Notify main window after a successful Save.</summary>
    private void UpdateMainWindowAfterSave()
    {
        if (_sourceItem is SongItem song)
        {
            var dto = BuildSongDetailDtoFromForm();
            SongDetailSaved?.Invoke(song.Id, dto);
        }
    }

    private sealed class ValidationError
    {
        public string FieldKey { get; }
        public string Message { get; }
        public ValidationError(string fieldKey, string message) { FieldKey = fieldKey; Message = message; }
    }

    private static readonly string[] AllowedAudioExtensions = { ".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac", ".wma" };

    /// <summary>Limited required fields for new song save. Order determines first-focus behavior.</summary>
    private static readonly (string Key, string Tab, string Message)[] NewSongRequiredFieldsConfig =
    {
        ("Title", "BasicData", "Please set Title before saving."),
        ("Path", "BasicData", "Import an audio file first."),
        ("PathExtension", "BasicData", "Audio file must be MP3, WAV, OGG, FLAC, M4A, AAC or WMA."),
        ("Length", "BasicData", "Audio file length could not be determined. Please wait for the file to load or check the file format."),
    };

    /// <summary>Validate required fields for new song before INSERT. Returns list of validation errors (empty if valid).</summary>
    private List<ValidationError> ValidateRequiredFieldsForNewSong()
    {
        var errors = new List<ValidationError>();
        var newInvalidFields = new HashSet<string>();
        
        foreach (var (key, _, msg) in NewSongRequiredFieldsConfig)
        {
            // Skip PathExtension if Path is empty (Path validation will catch it)
            if (key == "PathExtension" && string.IsNullOrEmpty(Path)) continue;
            if (!IsFieldValid(key)) { errors.Add(new ValidationError(key, msg)); newInvalidFields.Add(key); }
        }
        // Length special case: only invalid if waveform failed to load
        if (newInvalidFields.Contains("Length") && !string.IsNullOrWhiteSpace(Length) && Length != "--:--" && _totalDurationSeconds > 0)
        {
            errors.RemoveAll(e => e.FieldKey == "Length");
            newInvalidFields.Remove("Length");
        }
        // Path: must also exist as file
        if (newInvalidFields.Contains("Path") && !string.IsNullOrEmpty(Path) && System.IO.File.Exists(Path))
        {
            errors.RemoveAll(e => e.FieldKey == "Path");
            newInvalidFields.Remove("Path");
        }
        // PathExtension: if Path is invalid, remove PathExtension error (Path covers it)
        if (newInvalidFields.Contains("PathExtension") && newInvalidFields.Contains("Path"))
        {
            errors.RemoveAll(e => e.FieldKey == "PathExtension");
            newInvalidFields.Remove("PathExtension");
        }
        
        UpdateValidationState(newInvalidFields, errors);
        return errors;
    }

    private bool IsFieldValid(string fieldKey)
    {
        switch (fieldKey)
        {
            case "PathExtension":
                if (string.IsNullOrEmpty(Path)) return true;
                var ext = System.IO.Path.GetExtension(Path).ToLowerInvariant();
                return AllowedAudioExtensions.Contains(ext);
            case "Year":
                if (string.IsNullOrWhiteSpace(Year)) return false;
                return int.TryParse(Year.Trim(), out var y) && y >= 1900 && y <= 2100;
            case "CueIntro":
                return TimeFormatHelper.TryParseTimeToSeconds(CueIntro, out _);
            case "JingleIntro":
                return !ShowJingleIntroField || TimeFormatHelper.TryParseTimeToSeconds(JingleIntro, out _);
            default:
                break;
        }
        var v = fieldKey switch
        {
            "Title" => Title,
            "Path" => string.IsNullOrEmpty(Path) || !System.IO.File.Exists(Path) ? "" : Path,
            "Length" => (_totalDurationSeconds <= 0 || string.IsNullOrWhiteSpace(Length) || Length == "--:--") ? "" : Length,
            "Year" => Year,
            "Version" => Version,
            "Performer" => Performer,
            "Publisher" => Publisher,
            "Author1" => Author1,
            "SongCategory" => SongCategory,
            "Style" => Style,
            "Language" => Language,
            "Origin" => Origin,
            "Ages" => Ages,
            "Mttv" => Mttv,
            "OwnProduction" => OwnProduction,
            "RadioStation" => RadioStation,
            "Genre" => ContentGenre,
            "ContentText" => ContentText,
            "ContentKeywords" => ContentKeywords,
            "ContentShortInfo" => ContentShortInfo,
            "ContentDescription" => ContentDescription,
            "ShortInfo" => ShortInfo,
            "Highlight" => Highlight,
            "Fit" => Fit,
            "CueIntro" => CueIntro,
            "JingleIntro" => JingleIntro,
            "ScsFeaturing" => ScsFeaturing,
            "ScsEditor" => ScsEditor,
            "ScsCast" => ScsCast,
            "ScsFeaturingRole" => ScsFeaturingRole,
            "RecordingTime" => RecordingTime,
            "PlaceOfRecording" => PlaceOfRecording,
            "ModeOfRecording" => ModeOfRecording,
            "Digitalizer" => Digitalizer,
            "Source" => Source,
            "Media" => Media,
            "FirstOnAirDate" => FirstOnAirDate,
            "FirstOnAirTime" => FirstOnAirTime,
            "LastOnAirDate" => LastOnAirDate,
            "ConnectionType" => ConnectionType,
            "Origins" => Origins,
            "Rights" => Rights,
            "ProvysId" => ProvysId,
            "ProvysAdditionalInfo" => ProvysAdditionalInfo,
            _ => ""
        };
        return !string.IsNullOrWhiteSpace(v?.ToString());
    }

    /// <summary>Update validation state and notify UI of changes.</summary>
    private void UpdateValidationState(HashSet<string> newInvalidFields, List<ValidationError>? errors = null)
    {
        if (errors != null)
        {
            _validationMessages.Clear();
            foreach (var e in errors)
                _validationMessages[e.FieldKey] = e.Message;
        }
        var keysToProcess = new HashSet<string>(_invalidFields, StringComparer.Ordinal);
        foreach (var (key, _, _) in NewSongRequiredFieldsConfig)
            keysToProcess.Add(key);
        foreach (var key in newInvalidFields)
            keysToProcess.Add(key);

        foreach (var key in keysToProcess)
        {
            var wasInvalid = _invalidFields.Contains(key);
            var isInvalid = newInvalidFields.Contains(key);
            if (wasInvalid != isInvalid)
            {
                if (isInvalid) _invalidFields.Add(key);
                else _invalidFields.Remove(key);
            }
        }
        // Notify all validation-related properties (legacy + generic)
        OnPropertyChanged(nameof(ValidationState));
        OnPropertyChanged(nameof(IsTitleInvalid));
        OnPropertyChanged(nameof(IsPathInvalid));
        OnPropertyChanged(nameof(IsLengthInvalid));
        OnPropertyChanged(nameof(IsRadioStationInvalid));
        OnPropertyChanged(nameof(IsGenreInvalid));
        OnPropertyChanged(nameof(TitleBorderBrush));
        OnPropertyChanged(nameof(PathBorderBrush));
        OnPropertyChanged(nameof(LengthBorderBrush));
        OnPropertyChanged(nameof(RadioStationBorderBrush));
        OnPropertyChanged(nameof(GenreBorderBrush));
        OnPropertyChanged(nameof(TitleValidationMessage));
        OnPropertyChanged(nameof(PathValidationMessage));
        OnPropertyChanged(nameof(LengthValidationMessage));
        OnPropertyChanged(nameof(RadioStationValidationMessage));
        OnPropertyChanged(nameof(GenreValidationMessage));
        OnPropertyChanged(nameof(HasTitleValidationMessage));
        OnPropertyChanged(nameof(HasPathValidationMessage));
        OnPropertyChanged(nameof(HasLengthValidationMessage));
        OnPropertyChanged(nameof(HasRadioStationValidationMessage));
        OnPropertyChanged(nameof(HasGenreValidationMessage));
    }

    /// <summary>Clear validation state for a specific field when it becomes valid.</summary>
    private void ClearFieldValidation(string fieldKey)
    {
        if (_invalidFields.Remove(fieldKey))
        {
            _validationMessages.Remove(fieldKey);
            OnPropertyChanged(nameof(ValidationState));
            OnPropertyChanged(nameof(IsTitleInvalid));
            OnPropertyChanged(nameof(IsPathInvalid));
            OnPropertyChanged(nameof(IsLengthInvalid));
            OnPropertyChanged(nameof(IsRadioStationInvalid));
            OnPropertyChanged(nameof(IsGenreInvalid));
            OnPropertyChanged(nameof(TitleBorderBrush));
            OnPropertyChanged(nameof(PathBorderBrush));
            OnPropertyChanged(nameof(LengthBorderBrush));
            OnPropertyChanged(nameof(RadioStationBorderBrush));
            OnPropertyChanged(nameof(GenreBorderBrush));
            OnPropertyChanged(nameof(TitleValidationMessage));
            OnPropertyChanged(nameof(PathValidationMessage));
            OnPropertyChanged(nameof(LengthValidationMessage));
            OnPropertyChanged(nameof(RadioStationValidationMessage));
            OnPropertyChanged(nameof(GenreValidationMessage));
            OnPropertyChanged(nameof(HasTitleValidationMessage));
            OnPropertyChanged(nameof(HasPathValidationMessage));
            OnPropertyChanged(nameof(HasLengthValidationMessage));
            OnPropertyChanged(nameof(HasRadioStationValidationMessage));
            OnPropertyChanged(nameof(HasGenreValidationMessage));
        }
    }

    private MAMDataGet.InsertSongFormData BuildInsertSongFormData()
    {
        TimeFormatHelper.TryParseTimeToSeconds(CueIntro, out var introSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueStart, out var startSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueEnd, out var endSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueNext, out var nextSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueFadeout, out var fadeSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueLoopStart, out var loopStartSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueLoopEnd, out var loopEndSec);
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
            ContentGenre ?? "",
            msLength,
            (int)(CueVolume ?? 0),
            (long)(introSec * 1000),
            (long)(startSec * 1000),
            (long)(endSec * 1000),
            (long)(nextSec * 1000),
            (long)(fadeSec * 1000),
            (long)(loopStartSec * 1000),
            (long)(loopEndSec * 1000),
            CreateDayFilterString(),
            GetRadioIdFromTitle(RadioStation));
    }

    private MAMDataGet.UpdateSongFormData BuildUpdateSongFormData(int radioId)
    {
        TimeFormatHelper.TryParseTimeToSeconds(CueIntro, out var introSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueStart, out var startSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueEnd, out var endSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueNext, out var nextSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueFadeout, out var fadeSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueLoopStart, out var loopStartSec);
        TimeFormatHelper.TryParseTimeToSeconds(CueLoopEnd, out var loopEndSec);
        long msLength = 0;
        if (_totalDurationSeconds > 0)
            msLength = (long)(_totalDurationSeconds * 1000);
        else if (TimeFormatHelper.TryParseTimeToSeconds(Length, out var lenSec) && lenSec > 0)
            msLength = (long)(lenSec * 1000);
        var volume = (int)(CueVolume ?? 0);
        var bpm = (int)(PropertiesBpm ?? 0);

        return new MAMDataGet.UpdateSongFormData(
            Title ?? "",
            ShortInfo ?? "",
            Year ?? "",
            Version ?? "",
            Performer ?? "",
            Publisher ?? "",
            Author1 ?? "",
            SongCategory ?? "",
            Style ?? "",
            Language ?? "",
            Origin ?? "",
            Ages ?? "",
            Mttv ?? "",
            ContentGenre ?? "",
            (long)(introSec * 1000),
            (long)(startSec * 1000),
            (long)(endSec * 1000),
            (long)(nextSec * 1000),
            (long)(fadeSec * 1000),
            (long)(loopStartSec * 1000),
            (long)(loopEndSec * 1000),
            volume,
            bpm,
            msLength,
            CreateDayFilterString(),
            radioId,
            ContentText ?? "",
            ContentDescription ?? "",
            ContentKeywords ?? "",
            ScsFeaturing ?? "",
            ScsFeaturingBiographicalData ?? "",
            ScsFeaturingRole ?? "",
            ScsEditor ?? "",
            ScsEditor2 ?? "",
            ScsCast ?? "",
            RecordingTime ?? "",
            PlaceOfRecording ?? "",
            ModeOfRecording ?? "",
            Digitalizer ?? "",
            ModTime ?? "",
            ModPlace ?? "",
            ModMode ?? "",
            Modifier ?? "",
            Source ?? "",
            Quality ?? "",
            MfnIdentifier ?? "",
            ArchiveRegisteredBy ?? "",
            DataEntryTime ?? "",
            PlaceOfDataEntry ?? "",
            ModeOfDataEntry ?? "",
            RegisteredBy ?? "",
            DataEntryModTime ?? "",
            DataEntryModPlace ?? "",
            DataEntryModMode ?? "",
            DataEntryModifier ?? "",
            LectoredBy ?? "",
            ValidityDate ?? "",
            CopyrightsValidThrough ?? "",
            FirstOnAirDate ?? "",
            FirstOnAirTime ?? "",
            FirstOnAirRadio ?? "",
            LastOnAirDate ?? "",
            LastOnAirTime ?? "",
            LastOnAirRadio ?? "",
            AdditionalOnAirDates ?? "",
            AdditionalOnAirTimes ?? "",
            AdditionalOnAirRadios ?? "",
            ConnectionType ?? "",
            Origins ?? "",
            OriginsTime ?? "",
            Rights ?? "",
            InternalRights ?? "",
            ExternalRights ?? "",
            ProvysId ?? "",
            ProvysAdditionalInfo ?? "");
    }

    private int GetRadioIdFromTitle(string? title)
    {
        if (string.IsNullOrWhiteSpace(title) || string.Equals(title, "All stations", StringComparison.OrdinalIgnoreCase)) return 0;
        return _radioStations.FirstOrDefault(r => string.Equals(r.Title, title, StringComparison.OrdinalIgnoreCase)).Id;
    }

    private SongDetailDto BuildSongDetailDtoFromForm()
    {
        return new SongDetailDto(
            Performer ?? "", Title ?? "", Year ?? "", Version ?? "", ShortInfo ?? "",
            Author1 ?? "", Publisher ?? "", SongCategory ?? "", Style ?? "", Tempo ?? "", Language ?? "",
            ModifiedInfo ?? "", CueIntro ?? "--", Ages ?? "", Mttv ?? "", Origin ?? "", CreateDayFilterString(), GetRadioIdFromTitle(RadioStation),
            ContentText ?? "", ContentDescription ?? "", ContentKeywords ?? "",
            ScsFeaturing ?? "", ScsFeaturingBiographicalData ?? "", ScsFeaturingRole ?? "", ScsEditor ?? "", ScsEditor2 ?? "", ScsCast ?? "",
            RecordingTime ?? "", PlaceOfRecording ?? "", ModeOfRecording ?? "", Digitalizer ?? "",
            ModTime ?? "", ModPlace ?? "", ModMode ?? "", Modifier ?? "",
            Source ?? "", Quality ?? "", MfnIdentifier ?? "", ArchiveRegisteredBy ?? "",
            DataEntryTime ?? "", PlaceOfDataEntry ?? "", ModeOfDataEntry ?? "", RegisteredBy ?? "",
            DataEntryModTime ?? "", DataEntryModPlace ?? "", DataEntryModMode ?? "", DataEntryModifier ?? "",
            LectoredBy ?? "", ValidityDate ?? "", CopyrightsValidThrough ?? "",
            FirstOnAirDate ?? "", FirstOnAirTime ?? "", FirstOnAirRadio ?? "", LastOnAirDate ?? "", LastOnAirTime ?? "", LastOnAirRadio ?? "",
            AdditionalOnAirDates ?? "", AdditionalOnAirTimes ?? "", AdditionalOnAirRadios ?? "",
            ConnectionType ?? "", Origins ?? "", OriginsTime ?? "", Rights ?? "", InternalRights ?? "", ExternalRights ?? "",
            ProvysId ?? "", ProvysAdditionalInfo ?? "");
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
            // Fixed-order format (one value per line in seconds): Start, Intro, LoopStart, LoopEnd, TeaserStart, TeaserEnd, Next, End
            static double ToSec(string? s)
            {
                if (string.IsNullOrWhiteSpace(s)) return 0;
                return TimeFormatHelper.TryParseTimeToSeconds(s, out var sec) ? sec : 0;
            }
            var lines = new[]
            {
                ToSec(CueStart).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueIntro).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueLoopStart).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueLoopEnd).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueTeaserStart).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueTeaserEnd).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueNext).ToString(System.Globalization.CultureInfo.InvariantCulture),
                ToSec(CueEnd).ToString(System.Globalization.CultureInfo.InvariantCulture)
            };
            await System.IO.File.WriteAllLinesAsync(mrkPath, lines).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SaveCuePointsToMarkerFile: {ex.Message}");
        }
    }

    /// <summary>Load cue points from .mrk file next to the audio file. Format: 8 lines (Start, Intro, LoopStart, LoopEnd, TeaserStart, TeaserEnd, Next, End) in seconds.</summary>
    private async Task LoadCuePointsFromMarkerFileAsync(long dataId)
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
            if (audioPath == null) return;
            var mrkPath = System.IO.Path.ChangeExtension(audioPath, ".mrk");
            if (!System.IO.File.Exists(mrkPath)) return;
            var lines = await System.IO.File.ReadAllLinesAsync(mrkPath).ConfigureAwait(false);
            static string FromSec(string? line)
            {
                if (string.IsNullOrWhiteSpace(line)) return "";
                if (double.TryParse(line.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sec) && sec >= 0)
                    return TimeFormatHelper.FormatSecondsToTime(sec);
                return "";
            }
            if (lines.Length >= 1 && !string.IsNullOrWhiteSpace(lines[0])) CueStart = FromSec(lines[0]);
            if (lines.Length >= 2 && !string.IsNullOrWhiteSpace(lines[1])) CueIntro = FromSec(lines[1]);
            if (lines.Length >= 3 && !string.IsNullOrWhiteSpace(lines[2])) CueLoopStart = FromSec(lines[2]);
            if (lines.Length >= 4 && !string.IsNullOrWhiteSpace(lines[3])) CueLoopEnd = FromSec(lines[3]);
            if (lines.Length >= 5 && !string.IsNullOrWhiteSpace(lines[4])) CueTeaserStart = FromSec(lines[4]);
            if (lines.Length >= 6 && !string.IsNullOrWhiteSpace(lines[5])) CueTeaserEnd = FromSec(lines[5]);
            if (lines.Length >= 7 && !string.IsNullOrWhiteSpace(lines[6])) CueNext = FromSec(lines[6]);
            if (lines.Length >= 8 && !string.IsNullOrWhiteSpace(lines[7])) CueEnd = FromSec(lines[7]);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"LoadCuePointsFromMarkerFile: {ex.Message}");
        }
    }

    /// <summary>Extract field name from SQL NULL constraint error message. Returns field key for UI focus or null.</summary>
    private static string? ExtractFieldNameFromNullConstraintError(string? errorMessage)
    {
        if (string.IsNullOrEmpty(errorMessage)) return null;
        // Pattern: "Cannot insert the value NULL into column 'md_00_FieldName', table..."
        var match = System.Text.RegularExpressions.Regex.Match(errorMessage, @"column\s+'([^']+)'", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (!match.Success || match.Groups.Count < 2) return null;
        var columnName = match.Groups[1].Value;
        // Map database column names to UI field keys
        return columnName switch
        {
            "md_00_Title" => "Title",
            "md_00_MSLength" or "md_00_FileLength" => "Length",
            "md_00_RadioID" => "RadioStation",
            "md_01_Genre" => "Genre",
            _ => null // Unknown column - can't map to UI field
        };
    }

    /// <summary>Get user-friendly display name for a field key.</summary>
    private static string GetFieldDisplayName(string fieldKey)
    {
        return fieldKey switch
        {
            "Title" => "Title",
            "Path" => "Audio File Path",
            "Length" => "Length",
            "Performer" => "Performer",
            "Publisher" => "Publisher",
            "Author1" => "Author",
            "SongCategory" => "Song category",
            "Style" => "Style",
            "Language" => "Language",
            "Origin" => "Origin",
            "Ages" => "Ages",
            "Mttv" => "Mttv 83. §",
            "OwnProduction" => "Own production",
            "RadioStation" => "Radio station",
            "Genre" => "Genre",
            "ContentText" => "Text (Content)",
            "ContentKeywords" => "Keywords",
            "ContentShortInfo" => "Short info",
            "Highlight" => "Highlight",
            "Fit" => "Fit",
            "ScsFeaturing" => "Featuring",
            "ScsEditor" => "Editor",
            "ScsCast" => "Cast",
            "RecordingTime" => "Recording time",
            "PlaceOfRecording" => "Place of recording",
            "FirstOnAirDate" => "First OnAir date",
            "ConnectionType" => "Connection type",
            "ProvysId" => "Provys ID",
            "PathExtension" => "Audio file type",
            "Year" => "Year",
            "Version" => "Version",
            "ContentDescription" => "Description",
            "ShortInfo" => "Short info",
            "CueIntro" => "Intro cue",
            "JingleIntro" => "Intro",
            "ScsFeaturingRole" => "Featuring role",
            "ModeOfRecording" => "Mode of recording",
            "Digitalizer" => "Digitalizer",
            "Source" => "Source",
            "Media" => "Media",
            "FirstOnAirTime" => "First OnAir time",
            "LastOnAirDate" => "Last OnAir date",
            "Origins" => "Origins",
            "Rights" => "Rights",
            "ProvysAdditionalInfo" => "Provys additional information",
            _ => fieldKey
        };
    }

    /// <summary>Detect audio format (sample rate, bit depth) from file using BASS. Returns format string or null on error.</summary>
    private static string? DetectFormatFromFile(string filePath)
    {
        try
        {
            if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
                return null;
            var handle = Bass.CreateStream(filePath, 0, 0, BassFlags.Decode);
            if (handle == 0) return null;
            try
            {
                if (!Bass.ChannelGetInfo(handle, out var info))
                    return null;
                var sampleRate = (int)info.Frequency;
                var bitsPerSample = 16; // BASS typically uses 16-bit for decoded streams
                var channels = info.Channels;
                var mode = channels >= 2 ? "Stereo" : "Mono";
                // Format similar to VB6: "44100Hz 16 bit Stereo" or simpler "44100Hz 16 bit"
                return $"{sampleRate}Hz {bitsPerSample} bit {mode}";
            }
            finally
            {
                Bass.StreamFree(handle);
            }
        }
        catch
        {
            return null;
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

    /// <summary>Create SongItem for a newly saved song (used by NewSongAdded event).</summary>
    private SongItem CreateSongItemForNewSong(long newId, SongDetailDto dto)
    {
        var lengthStr = "--:--";
        var lengthMs = 0L;
        if (_totalDurationSeconds > 0)
        {
            lengthMs = (long)(_totalDurationSeconds * 1000);
            lengthStr = FormatMsForSong(lengthMs);
        }
        var introStr = "--";
        if (TimeFormatHelper.TryParseTimeToSeconds(CueIntro, out var introSec) && introSec > 0)
            introStr = CueIntro;
        return new SongItem(newId, dto.Performer, dto.Title, lengthStr, lengthMs, dto.LastModified, introStr, "--", "--", "");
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
            SongDeleted?.Invoke(songId);
            RequestClose?.Invoke(true);
        }
        else
            StatusMessage = error ?? "Delete failed.";
    }

    private async Task DeleteJingleOrCLXConfirmedAsync(long id, bool isJingle)
    {
        var (success, error) = await MAMDataGet.DeleteJingleOrCLXForMAMAsync(id, isJingle).ConfigureAwait(false);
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
        try
        {
            var provider = GetStorageProvider();
            if (provider == null)
            {
                StatusMessage = "No window available for file dialog.";
                return;
            }

            var defaultFileName = !string.IsNullOrEmpty(Title) ? Title : "metadata_export";
            var storageFile = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
            {
                Title = "Export Metadata",
                SuggestedFileName = defaultFileName + ".csv",
                DefaultExtension = "csv",
                FileTypeChoices = new[]
                {
                    new FilePickerFileType("CSV") { Patterns = new[] { "*.csv" } },
                    new FilePickerFileType("Text") { Patterns = new[] { "*.txt" } }
                }
            });

            if (storageFile == null)
            {
                StatusMessage = "Export cancelled.";
                return;
            }

            var path = storageFile.Path.LocalPath;
            var lines = new List<string> { "Field,Value" };
            void Add(string field, string value)
            {
                var v = value ?? "";
                if (v.Contains(',') || v.Contains('"') || v.Contains('\n') || v.Contains('\r'))
                    v = "\"" + v.Replace("\"", "\"\"") + "\"";
                lines.Add($"{field},{v}");
            }
            Add("Item ID", ItemId);
            Add("Sound Type", SoundType);
            Add("Title", Title);
            Add("Transl. title", TranslTitle);
            Add("Altern. title", AlternTitle);
            Add("Item title", ItemTitleField);
            Add("Performer", Performer);
            Add("Album", Album);
            Add("Publisher", Publisher);
            Add("Author1", Author1);
            Add("Classification", Classification);
            Add("Language", Language);
            Add("Style", Style);
            Add("Song Category", SongCategory);
            Add("Tempo", Tempo);
            Add("Year", Year);
            Add("Length", Length);
            Add("Path", Path);
            Add("Format", Format);
            Add("Origin", Origin);
            Add("Ages", Ages);
            Add("Mttv", Mttv);
            Add("Own Production", OwnProduction);
            Add("Public Media", PublicMedia);
            Add("Version", Version);
            Add("Short Info", ShortInfo);
            Add("Radio Station", RadioStation);
            Add("External ID", ExternalId);
            Add("Genre", ContentGenre);
            // Properties
            Add("Highlight", Highlight);
            Add("Fit", Fit);
            Add("Properties Tempo", PropertiesTempoDisplay);
            Add("Cue Intro", CueIntro);
            Add("Cue Start", CueStart);
            Add("Cue End", CueEnd);
            Add("Cue Next", CueNext);
            Add("Cue Fade", CueFadeout);
            Add("Day Filter", CreateDayFilterString());
            // Content
            Add("Content Text", ContentText);
            Add("Content Description", ContentDescription);
            Add("Content Keywords", ContentKeywords);
            // SCS
            Add("SCS Featuring", ScsFeaturing);
            Add("SCS Featuring Role", ScsFeaturingRole);
            Add("SCS Cast", ScsCast);
            Add("SCS Editor", ScsEditor);
            Add("SCS Editor2", ScsEditor2);
            Add("SCS Featuring Biographical Data", ScsFeaturingBiographicalData);
            // Production
            Add("Recording Time", RecordingTime);
            Add("Place Of Recording", PlaceOfRecording);
            Add("Mode Of Recording", ModeOfRecording);
            Add("Digitalizer", Digitalizer);
            Add("Mod Time", ModTime);
            Add("Mod Place", ModPlace);
            Add("Mod Mode", ModMode);
            Add("Modifier", Modifier);
            Add("Source", Source);
            Add("Quality", Quality);
            Add("MFN Identifier", MfnIdentifier);
            Add("Archive Registered By", ArchiveRegisteredBy);
            Add("Data Entry Time", DataEntryTime);
            Add("Place Of Data Entry", PlaceOfDataEntry);
            Add("Registered By", RegisteredBy);
            Add("Data Entry Modifier", DataEntryModifier);
            Add("Lectored By", LectoredBy);
            Add("Validity Date", ValidityDate);
            Add("Copyrights Valid Through", CopyrightsValidThrough);
            // On Air
            Add("First On Air Date", FirstOnAirDate);
            Add("First On Air Time", FirstOnAirTime);
            Add("First On Air Radio", FirstOnAirRadio);
            Add("Last On Air Date", LastOnAirDate);
            Add("Last On Air Time", LastOnAirTime);
            Add("Last On Air Radio", LastOnAirRadio);
            Add("Additional On Air Dates", AdditionalOnAirDates);
            Add("Additional On Air Times", AdditionalOnAirTimes);
            Add("Additional On Air Radios", AdditionalOnAirRadios);
            // Connection
            Add("Connection Type", ConnectionType);
            Add("Origins", Origins);
            Add("Origins Time", OriginsTime);
            Add("Rights", Rights);
            Add("Internal Rights", InternalRights);
            Add("External Rights", ExternalRights);
            // Provys
            Add("Provys ID", ProvysId);
            Add("Provys Additional Info", ProvysAdditionalInfo);
            // Jingle Intro (when applicable)
            if (ShowJingleIntroField) Add("Jingle Intro", JingleIntro);
            // CLX composition (when applicable)
            if (ShowCLXCompositionFields)
            {
                Add("CLX Opener", ClxOpener);
                Add("CLX Bed/Loop", ClxBedLoop);
                Add("CLX Vish", ClxVish);
                Add("CLX Closer", ClxCloser);
            }
            Add("Created", CreatedInfo);
            Add("Modified", ModifiedInfo);

            await File.WriteAllLinesAsync(path, lines);
            StatusMessage = $"Metadata exported to {System.IO.Path.GetFileName(path)}";
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetadataEditor Export: {ex.Message}");
            StatusMessage = $"Export failed: {ex.Message}";
        }
    }

    /// <summary>Get StorageProvider from current application window.</summary>
    private static IStorageProvider? GetStorageProvider()
    {
        if (Application.Current?.ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            return desktop.MainWindow?.StorageProvider;
        }
        return null;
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
                JingleIntro = string.IsNullOrWhiteSpace(j.Intro) || j.Intro == "--" ? "00:00.000" : (TimeFormatHelper.TryParseTimeToSeconds(j.Intro, out var jIntroSec) ? TimeFormatHelper.FormatSecondsToTime(jIntroSec) : j.Intro);
                break;
            case CLXItem c:
                ItemTitle = c.Title;
                ItemId = $"C {c.Id}";
                SoundType = "CLX";
                Title = c.Title;
                Length = c.Length;
                ModifiedInfo = c.LastModified;
                var (opener, bedLoop, vish, closer) = await D42DataService.LoadCLXDetailAsync(c.Id).ConfigureAwait(false);
                ClxOpener = opener;
                ClxBedLoop = bedLoop;
                ClxVish = vish;
                ClxCloser = closer;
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
            var (dropdownData, dropdownError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync(soundType).ConfigureAwait(false);
            if (dropdownError == null && dropdownData != null)
                FillDropdownsFromData(dropdownData);
            else if (RadioStationItems.Count == 0)
            {
                RadioStationItems.Add("");
                RadioStationItems.Add("All stations");
            }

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
                    EnsureValueInDropdown(PerformerItems, detail.Performer);
                    EnsureValueInDropdown(AuthorItems, detail.Author);
                    EnsureValueInDropdown(PublisherItems, detail.Publisher);
                    EnsureValueInDropdown(SongCategoryItems, detail.Category);
                    EnsureValueInDropdown(StyleItems, detail.Style);
                    EnsureValueInDropdown(LanguageItems, detail.Language);
                    Tempo = detail.TempoDisplay;
                    LoadPicturePathsForSong(song.Id, detail.Performer);
                    PropertiesTempoDisplay = string.IsNullOrEmpty(detail.TempoDisplay) ? "Nincs adat" : detail.TempoDisplay;
                    if (int.TryParse(detail.TempoDisplay, out var bpm) || TryParseBpmFromDisplay(detail.TempoDisplay, out bpm))
                        PropertiesBpm = bpm;
                    Language = detail.Language;
                    Version = detail.Version;
                    ShortInfo = detail.ShortInfo;
                    ContentShortInfo = detail.ShortInfo;
                    Year = detail.Year;
                    ContentText = detail.ContentText;
                    ContentDescription = detail.ContentDescription;
                    ContentKeywords = detail.ContentKeywords;
                    ScsFeaturing = detail.ScsFeaturing;
                    ScsFeaturingBiographicalData = detail.ScsFeaturingBiographicalData;
                    ScsFeaturingRole = detail.ScsFeaturingRole;
                    ScsEditor = detail.ScsEditor;
                    ScsEditor2 = detail.ScsEditor2;
                    ScsCast = detail.ScsCast;
                    RecordingTime = detail.RecordingTime;
                    PlaceOfRecording = detail.PlaceOfRecording;
                    ModeOfRecording = detail.ModeOfRecording;
                    Digitalizer = detail.Digitalizer;
                    ModTime = detail.ModTime;
                    ModPlace = detail.ModPlace;
                    ModMode = detail.ModMode;
                    Modifier = detail.Modifier;
                    Source = detail.Source;
                    Quality = detail.Quality;
                    MfnIdentifier = detail.MfnIdentifier;
                    ArchiveRegisteredBy = detail.ArchiveRegisteredBy;
                    DataEntryTime = detail.DataEntryTime;
                    PlaceOfDataEntry = detail.PlaceOfDataEntry;
                    ModeOfDataEntry = detail.ModeOfDataEntry;
                    RegisteredBy = detail.RegisteredBy;
                    DataEntryModTime = detail.DataEntryModTime;
                    DataEntryModPlace = detail.DataEntryModPlace;
                    DataEntryModMode = detail.DataEntryModMode;
                    DataEntryModifier = detail.DataEntryModifier;
                    LectoredBy = detail.LectoredBy;
                    ValidityDate = detail.ValidityDate;
                    CopyrightsValidThrough = detail.CopyrightsValidThrough;
                    FirstOnAirDate = detail.FirstOnAirDate;
                    FirstOnAirTime = detail.FirstOnAirTime;
                    FirstOnAirRadio = detail.FirstOnAirRadio;
                    LastOnAirDate = detail.LastOnAirDate;
                    LastOnAirTime = detail.LastOnAirTime;
                    LastOnAirRadio = detail.LastOnAirRadio;
                    AdditionalOnAirDates = detail.AdditionalOnAirDates;
                    AdditionalOnAirTimes = detail.AdditionalOnAirTimes;
                    AdditionalOnAirRadios = detail.AdditionalOnAirRadios;
                    ConnectionType = detail.ConnectionType;
                    Origins = detail.Origins;
                    OriginsTime = detail.OriginsTime;
                    Rights = detail.Rights;
                    InternalRights = detail.InternalRights;
                    ExternalRights = detail.ExternalRights;
                    ProvysId = detail.ProvysId;
                    ProvysAdditionalInfo = detail.ProvysAdditionalInfo;
                    Origin = MapOriginFromDb(detail.Origin);
                    Mttv = detail.Mttv;
                    Ages = string.IsNullOrWhiteSpace(detail.AgeRating) ? "undefined" : detail.AgeRating;
                    ModifiedInfo = detail.LastModified;
                    if (string.IsNullOrWhiteSpace(Origin)) Origin = "Domestic";
                    if (string.IsNullOrWhiteSpace(Mttv)) Mttv = "No";
                    if (string.IsNullOrWhiteSpace(OwnProduction)) OwnProduction = "No";
                    ApplyDayFilterFromString(detail.FilterCommand);
                    RadioStation = detail.RadioId == 0 ? "All stations" : _radioStations.FirstOrDefault(r => r.Id == detail.RadioId).Title ?? "All stations";
                    await LoadCuePointsFromMarkerFileAsync(song.Id).ConfigureAwait(false);
                }
            }
        }
        finally
        {
            IsLoading = false;
            Dispatcher.UIThread.Post(() =>
            {
                RefreshMamFlagPermissions();
                EnsureActiveTabIsPermitted();
            });
        }
    }

    private void EnsureActiveTabIsPermitted()
    {
        if (IsTabPermitted(ActiveTab)) return;
        var tabs = new[] { "BasicData", "Properties", "Content", "SCS", "Production", "OnAir", "Connection", "Provys", "Categories", "Trash" };
        foreach (var tab in tabs)
        {
            if ((tab == "BasicData" && IsBasicDataTabEnabled) ||
                (tab == "Properties" && IsPropertiesTabEnabled) || (tab == "Content" && IsContentTabEnabled) ||
                (tab == "SCS" && IsScsTabEnabled) || (tab == "Production" && IsProductionTabEnabled) ||
                (tab == "OnAir" && IsOnAirTabEnabled) || (tab == "Connection" && IsConnectionTabEnabled) ||
                (tab == "Provys" && IsProvysTabEnabled) || (tab == "Categories" && IsCategoriesTabEnabled) ||
                (tab == "Trash" && IsTrashTabEnabled))
            {
                ActiveTab = tab;
                return;
            }
        }
    }

    private static bool TryParseBpmFromDisplay(string display, out int bpm)
    {
        bpm = 0;
        if (string.IsNullOrWhiteSpace(display)) return false;
        var m = System.Text.RegularExpressions.Regex.Match(display.Trim(), @"(\d+)\s*BPM", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        return m.Success && int.TryParse(m.Groups[1].Value, out bpm);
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
        var initialBpm = (int)(PropertiesBpm ?? 0);
        RequestShowTempoPicker?.Invoke(initialBpm, bpm =>
        {
            if (bpm.HasValue && bpm.Value >= 0)
            {
                PropertiesBpm = bpm.Value;
                var display = bpm.Value > 0 ? $"{bpm.Value} BPM" : "Nincs adat";
                PropertiesTempoDisplay = display;
                Tempo = display;
                StatusMessage = $"Tempo set to {display}.";
                OnPropertyChanged(nameof(PropertiesBpm));
                OnPropertyChanged(nameof(PropertiesTempoDisplay));
                OnPropertyChanged(nameof(Tempo));
            }
        });
    }

    [RelayCommand]
    private async Task OpenOnlinePicture()
    {
        try
        {
            var provider = GetStorageProvider();
            if (provider == null)
            {
                StatusMessage = "No window available for file dialog.";
                return;
            }

            var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Select Online Picture",
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Images")
                    {
                        Patterns = new[] { "*.jpg", "*.jpeg", "*.png", "*.gif", "*.bmp" }
                    }
                }
            });

            if (files.Count >= 1)
            {
                var path = files[0].Path.LocalPath;
                OnlinePictureLabel = path;
                StatusMessage = $"Selected: {System.IO.Path.GetFileName(path)}";
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"OpenOnlinePicture: {ex.Message}");
            StatusMessage = $"Failed to open picture: {ex.Message}";
        }
    }

    [RelayCommand]
    private async Task OpenFirstPerformerPicture()
    {
        try
        {
            var provider = GetStorageProvider();
            if (provider == null)
            {
                StatusMessage = "No window available for file dialog.";
                return;
            }

            var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Select First Performer Picture",
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Images")
                    {
                        Patterns = new[] { "*.jpg", "*.jpeg", "*.png", "*.gif", "*.bmp" }
                    }
                }
            });

            if (files.Count >= 1)
            {
                var path = files[0].Path.LocalPath;
                FirstPerformerPictureLabel = path;
                StatusMessage = $"Selected: {System.IO.Path.GetFileName(path)}";
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"OpenFirstPerformerPicture: {ex.Message}");
            StatusMessage = $"Failed to open picture: {ex.Message}";
        }
    }

    [RelayCommand]
    private async Task OpenSongSinglePicture()
    {
        try
        {
            var provider = GetStorageProvider();
            if (provider == null)
            {
                StatusMessage = "No window available for file dialog.";
                return;
            }

            var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Select Song/Single Cover",
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Images")
                    {
                        Patterns = new[] { "*.jpg", "*.jpeg", "*.png", "*.gif", "*.bmp" }
                    }
                }
            });

            if (files.Count >= 1)
            {
                var path = files[0].Path.LocalPath;
                SongSinglePictureLabel = path;
                StatusMessage = $"Selected: {System.IO.Path.GetFileName(path)}";
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"OpenSongSinglePicture: {ex.Message}");
            StatusMessage = $"Failed to open picture: {ex.Message}";
        }
    }

    [RelayCommand]
    private async Task NewCategory()
    {
        var tcs = new TaskCompletionSource<string?>();
        RequestShowInputDialog?.Invoke("New category", "Enter category name:", "", result =>
        {
            tcs.TrySetResult(result);
        });
        var title = await tcs.Task;
        if (string.IsNullOrWhiteSpace(title))
        {
            StatusMessage = "Cancelled or empty name.";
            return;
        }
        var (newId, error) = await D42DataService.InsertSongCategoryAsync(title.Trim());
        if (error != null)
        {
            StatusMessage = $"Failed to add category: {error}";
            return;
        }
        await LoadCategoryRowsFromDbAsync();
        await RefreshSongCategoryDropdownAsync();
        StatusMessage = $"Category '{title.Trim()}' added.";
    }

    [RelayCommand]
    private async Task DeleteCategory()
    {
        var row = SelectedCategoryRow;
        if (row == null)
        {
            StatusMessage = "Select a category to delete.";
            return;
        }
        var tcs = new TaskCompletionSource<bool>();
        RequestConfirmDelete?.Invoke($"Delete category '{row.SongCategory}'?", confirmed => tcs.TrySetResult(confirmed));
        var confirmed = await tcs.Task;
        if (!confirmed)
        {
            StatusMessage = "Delete cancelled.";
            return;
        }
        var (success, error) = await D42DataService.DeleteSongCategoryAsync(row.Id);
        if (error != null)
        {
            StatusMessage = $"Failed to delete: {error}";
            return;
        }
        SelectedCategoryRow = null;
        await LoadCategoryRowsFromDbAsync();
        await RefreshSongCategoryDropdownAsync();
        StatusMessage = "Category deleted.";
    }

    [RelayCommand]
    private async Task RestoreTrash()
    {
        var row = SelectedTrashRow;
        if (row == null)
        {
            StatusMessage = "Select an item to restore.";
            return;
        }
        var tcs = new TaskCompletionSource<bool>();
        RequestConfirmDelete?.Invoke($"Restore '{row.IdSong}' from trash?", confirmed => tcs.TrySetResult(confirmed));
        if (!await tcs.Task) { StatusMessage = "Cancelled."; return; }
        var (success, error) = await D42DataService.RestoreFromTrashAsync(row.Id, row.SoundFlag);
        if (error != null)
        {
            StatusMessage = $"Restore failed: {error}";
            return;
        }
        SelectedTrashRow = null;
        await LoadTrashRowsFromDbAsync();
        StatusMessage = "Item restored.";
    }

    [RelayCommand]
    private async Task PermanentDeleteTrash()
    {
        var row = SelectedTrashRow;
        if (row == null)
        {
            StatusMessage = "Select an item to permanently delete.";
            return;
        }
        var tcs = new TaskCompletionSource<bool>();
        RequestConfirmDelete?.Invoke($"Permanently delete '{row.IdSong}'? This cannot be undone.", confirmed => tcs.TrySetResult(confirmed));
        if (!await tcs.Task) { StatusMessage = "Cancelled."; return; }
        var (success, error) = await D42DataService.PermanentDeleteFromTrashAsync(row.Id, row.SoundFlag);
        if (error != null)
        {
            StatusMessage = $"Delete failed: {error}";
            return;
        }
        SelectedTrashRow = null;
        await LoadTrashRowsFromDbAsync();
        StatusMessage = "Item permanently deleted.";
    }

    [RelayCommand]
    private async Task SendExpiredToTrash()
    {
        var flag = GetTrashSoundFlag();
        var tcs = new TaskCompletionSource<bool>();
        RequestConfirmDelete?.Invoke("Send expired items to trash? Items with DayOfDeletion before today will be moved.", confirmed => tcs.TrySetResult(confirmed));
        if (!await tcs.Task) { StatusMessage = "Cancelled."; return; }
        var (count, error) = await D42DataService.SendExpiredToTrashAsync(flag);
        if (error != null)
        {
            StatusMessage = $"Failed: {error}";
            return;
        }
        await LoadTrashRowsFromDbAsync();
        StatusMessage = count > 0 ? $"{count} expired item(s) sent to trash." : "No expired items found.";
    }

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
        RadioStationItems.Clear();
        RadioStationItems.Add("");
        RadioStationItems.Add("All stations");
        if (cached.RadioStationTitles != null) foreach (var t in cached.RadioStationTitles) RadioStationItems.Add(t);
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
        RadioStationItems.Clear();
        SongCategoryItems.Add(EmptyOption);
        StyleItems.Add(EmptyOption);
        LanguageItems.Add(EmptyOption);
        PerformerItems.Add(EmptyOption);
        AlbumItems.Add(EmptyOption);
        PublisherItems.Add(EmptyOption);
        AuthorItems.Add(EmptyOption);
        RadioStationItems.Add("");
        RadioStationItems.Add("All stations");
        _radioStations = data.RadioStations ?? Array.Empty<(int, string)>();
        foreach (var (_, title) in _radioStations) RadioStationItems.Add(title);
        foreach (var t in data.SongCategoryOrSignalGroupTitles) SongCategoryItems.Add(t);
        foreach (var t in data.StyleTitles) StyleItems.Add(t);
        foreach (var t in data.LanguageTitles) LanguageItems.Add(t);
        foreach (var t in data.PerformerTitles) PerformerItems.Add(t);
        foreach (var t in data.AlbumTitles) AlbumItems.Add(t);
        foreach (var t in data.PublisherTitles) PublisherItems.Add(t);
        foreach (var t in data.AuthorTitles) AuthorItems.Add(t);
    }

    /// <summary>Ensures the current value exists in the dropdown so ComboBox SelectedItem can display it. Call after setting bound properties from loaded detail.</summary>
    private static void EnsureValueInDropdown(ObservableCollection<string> items, string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return;
        if (items.Contains(value)) return;
        items.Add(value);
    }
}

/// <summary>Serializable cache for MAM dropdown data (categories, style, language, performer, album, publisher, author).</summary>
public class MAMDropdownCacheDto
{
    public List<string> RadioStationTitles { get; set; } = new();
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
    /// <summary>Database ID for delete operations.</summary>
    public long Id { get; set; }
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
    /// <summary>Database ID and sound flag (D/S/V) for restore/delete.</summary>
    public long Id { get; set; }
    public string SoundFlag { get; set; } = "D";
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

    public bool GetDay(int dayIndex)
    {
        return dayIndex switch
        {
            0 => Mo,
            1 => Tu,
            2 => We,
            3 => Th,
            4 => Fr,
            5 => Sa,
            6 => Su,
            _ => true
        };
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
