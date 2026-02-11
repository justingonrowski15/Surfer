using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;
using Surfer.Views;

namespace Surfer.ViewModels;

public partial class MainViewModel : ViewModelBase
{
    private const int PreloadSongLimit = 200;

    public bool NeedsFullLoadOnOpen { get; private set; }

    [ObservableProperty]
    private string _statusMessage = "Ready";

    [ObservableProperty]
    private string _stationName = "Demo Radio";

    [ObservableProperty]
    private bool _isOnAir;

    [ObservableProperty]
    private string _selectedTab = "Songs";

    /// <summary>When true, the three main panels (category, song list, details) are visible. SB is a check/toggle button.</summary>
    [ObservableProperty]
    private bool _isSBChecked = true;

    /// <summary>Selected mode in the top button group (Core: fadeeditor, voicerecorder, jinglepalette). Empty = none active, bottom panel hidden.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsBottomPanelVisible))]
    private string _selectedTopButton = string.Empty;

    [ObservableProperty]
    private string _searchText = string.Empty;

    [ObservableProperty]
    private string _listTitle = string.Empty;

    [ObservableProperty]
    private string _selectedCategory = string.Empty;

    /// <summary>Currently selected category in the category panel; when changed, song list is loaded for this category.</summary>
    [ObservableProperty]
    private CategoryItem? _selectedCategoryItem;

    /// <summary>If set, categories failed to load from DB; show this message instead of the list.</summary>
    [ObservableProperty]
    private string? _categoriesLoadError;

    /// <summary>If set, song list failed to load from DB; show this message instead of the grid.</summary>
    [ObservableProperty]
    private string? _songsLoadError;

    /// <summary>True when categories failed to load; use to show error text instead of category list.</summary>
    public bool ShowCategoriesError => !string.IsNullOrEmpty(CategoriesLoadError);

    /// <summary>True when song list failed to load; use to show error text instead of song grid.</summary>
    public bool ShowSongsError => !string.IsNullOrEmpty(SongsLoadError);

    /// <summary>True when category list can be shown (no load error).</summary>
    public bool ShowCategoriesList => string.IsNullOrEmpty(CategoriesLoadError);

    /// <summary>True when song grid can be shown (no load error).</summary>
    public bool ShowSongsList => string.IsNullOrEmpty(SongsLoadError);

    /// <summary>True while song list query is executing; show loading icon.</summary>
    [ObservableProperty]
    private bool _isSongsLoading;

    /// <summary>Show song grid only when not loading and no error.</summary>
    public bool ShowSongsListContent => !IsSongsLoading && ShowSongsList;

    /// <summary>Show song error panel only when not loading and there is an error.</summary>
    public bool ShowSongsErrorContent => !IsSongsLoading && ShowSongsError;

    public ObservableCollection<CategoryItem> Categories { get; } = new();
    public ObservableCollection<SongItem> Songs { get; } = new();

    /// <summary>Cache of preloaded song details (songId -> detail). Used when switching to a preloaded first song.</summary>
    private readonly Dictionary<long, SongDetailDto> _songDetailCache = new();

    /// <summary>Cancellation for debounced search; when SearchText changes, previous pending reload is cancelled.</summary>
    private CancellationTokenSource? _searchDebounceCts;

    /// <summary>True while PreloadAllDataAsync is running. Prevents OnSelectedCategoryItemChanged from starting a second LoadSongsForCategoryAsync (which would race and can double the song count).</summary>
    private bool _isPreloading;

    /// <summary>Cache sync service for background synchronization</summary>
    private CacheSyncService? _cacheSyncService;

    /// <summary>Order dropdown options: Performer, Title, Length, Modify, Intro, Loop, Teaser, Bpm.</summary>
    public IReadOnlyList<string> SortOptions { get; } = new[] { "Performer", "Title", "Length", "Modify", "Intro", "Loop", "Teaser", "Bpm" };

    [ObservableProperty]
    private string _selectedSortField = "Performer";

    [ObservableProperty]
    private bool _sortAscending = true;

    /// <summary>Icon for sort direction: ▲ (ascending) or ▼ (descending).</summary>
    public string SortDirectionIcon => SortAscending ? "▲" : "▼";

    /// <summary>Tooltip for the sort direction button.</summary>
    public string SortDirectionToolTip => SortAscending ? "Ascending (click for descending)" : "Descending (click for ascending)";

    [ObservableProperty]
    private SongItem? _selectedSong;

    [ObservableProperty]
    private string _detailTitle = string.Empty;

    [ObservableProperty]
    private string _detailVersion = string.Empty;

    [ObservableProperty]
    private string _detailAuthor = string.Empty;

    [ObservableProperty]
    private string _detailPublisher = string.Empty;

    [ObservableProperty]
    private string _detailCategory = string.Empty;

    [ObservableProperty]
    private string _detailStyle = string.Empty;

    [ObservableProperty]
    private string _detailLanguage = string.Empty;

    [ObservableProperty]
    private string _detailYear = string.Empty;

    [ObservableProperty]
    private string _detailPerformer = string.Empty;

    [ObservableProperty]
    private string _detailShortInfo = string.Empty;

    [ObservableProperty]
    private string _detailTempo = string.Empty;

    [ObservableProperty]
    private string _detailIntro = string.Empty;

    [ObservableProperty]
    private string _detailAgeRating = string.Empty;

    [ObservableProperty]
    private string _detailMttv = string.Empty;

    [ObservableProperty]
    private string _detailOrigin = string.Empty;

    [ObservableProperty]
    private string _detailDurationLong = string.Empty;

    /// <summary>Activity log entries (e.g. last modified timestamps) for the right column.</summary>
    public ObservableCollection<string> DetailLogEntries { get; } = new();

    /// <summary>Record timestamp shown below előadó/dal buttons.</summary>
    [ObservableProperty]
    private string _detailRecordTimestamp = string.Empty;

    // ----- Wavs tab state -----
    public ObservableCollection<WavFolderItem> WavFolders { get; } = new();
    [ObservableProperty] private WavFolderItem? _selectedWavFolder;
    public ObservableCollection<WavItem> WavItems { get; } = new();
    [ObservableProperty] private WavItem? _selectedWavItem;
    [ObservableProperty] private string _wavListTitle = string.Empty;
    [ObservableProperty] private bool _isWavsLoading;
    [ObservableProperty] private string? _wavsLoadError;
    [ObservableProperty] private string _detailWavPath = string.Empty;
    [ObservableProperty] private string _detailWavLength = string.Empty;
    [ObservableProperty] private string _detailWavDurationLong = string.Empty;
    [ObservableProperty] private string _detailWavModified = string.Empty;
    [ObservableProperty] private bool _wavOnlyToday;

    public bool ShowWavsFolderList => string.IsNullOrEmpty(WavsLoadError);
    public bool ShowWavsFolderError => !string.IsNullOrEmpty(WavsLoadError);
    public bool ShowWavsListContent => !IsWavsLoading && string.IsNullOrEmpty(WavsLoadError);
    public bool ShowWavsErrorContent => !IsWavsLoading && !string.IsNullOrEmpty(WavsLoadError);

    public IReadOnlyList<string> WavSortOptions { get; } = new[] { "Name", "Length", "Modify", "Path" };
    [ObservableProperty] private string _selectedWavSortField = "Name";
    [ObservableProperty] private bool _wavSortAscending = true;
    public string WavSortDirectionIcon => WavSortAscending ? "▲" : "▼";
    public string WavSortDirectionToolTip => WavSortAscending ? "Ascending (click for descending)" : "Descending (click for ascending)";

    public MainViewModel()
    {
        // Sound Browser Info tab: Core-style GetInfoItems (SoundBrowserDataGet)
        foreach (var item in SoundBrowserDataGet.GetInfoItems())
            InfoItems.Add(item);
        I18nService.LanguageChanged += (_, _) => NotifyAllCaptionProperties();
    }

    /// <summary>
    /// Save cache before application exit
    /// </summary>
    public async Task SaveCacheBeforeExitAsync()
    {
        try
        {
            _cacheSyncService?.StopSync();
            
            var cacheData = new CacheService.CacheData
            {
                Categories = Categories.ToList(),
                Songs = Songs.ToList(),
                JingleCategories = JingleCategories.ToList(),
                Jingles = Jingles.ToList(),
                CLXCategories = CLXCategories.ToList(),
                CLXItems = CLXItems.ToList(),
                VoiceCategories = VoiceCategories.ToList(),
                VoiceItems = VoiceItems.ToList(),
                WavFolders = WavFolders.ToList(),
                SongDetails = new Dictionary<long, SongDetailDto>(_songDetailCache)
            };
            
            await CacheService.SaveCacheAsync(cacheData);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"SaveCacheBeforeExitAsync error: {ex.Message}");
        }
    }

    private void NotifyAllCaptionProperties()
    {
        OnPropertyChanged(nameof(CaptionToolsMenu));
        OnPropertyChanged(nameof(CaptionToolsSettings));
        OnPropertyChanged(nameof(CaptionSettings));
        OnPropertyChanged(nameof(CaptionToolsPlaylistEditor));
        OnPropertyChanged(nameof(CaptionToolsFadeEditor));
        OnPropertyChanged(nameof(CaptionToolsCueEditor));
        OnPropertyChanged(nameof(CaptionToolsRecEditor));
        OnPropertyChanged(nameof(CaptionToolsMusicScheduler));
        OnPropertyChanged(nameof(CaptionToolsMetaDataSearch));
        OnPropertyChanged(nameof(CaptionToolsGrouping));
        OnPropertyChanged(nameof(CaptionToolsCategorization));
        OnPropertyChanged(nameof(CaptionToolsSwitchOut));
        OnPropertyChanged(nameof(CaptionToolsCommercials));
        OnPropertyChanged(nameof(CaptionToolsNews));
        OnPropertyChanged(nameof(CaptionToolsUpdate));
        OnPropertyChanged(nameof(CaptionToolsJinglePalette));
        OnPropertyChanged(nameof(CaptionTabSongs));
        OnPropertyChanged(nameof(CaptionTabWavs));
        OnPropertyChanged(nameof(CaptionTabJingles));
        OnPropertyChanged(nameof(CaptionTabCLX));
        OnPropertyChanged(nameof(CaptionTabVoice));
        OnPropertyChanged(nameof(CaptionTabInfo));
        OnPropertyChanged(nameof(CaptionTopButtonFade));
        OnPropertyChanged(nameof(CaptionTopButtonRec));
        OnPropertyChanged(nameof(CaptionTopButtonJingle));
        OnPropertyChanged(nameof(CaptionSearchWatermark));
        OnPropertyChanged(nameof(CaptionAdvancedSearch));
        OnPropertyChanged(nameof(CaptionCategory));
        OnPropertyChanged(nameof(CaptionFolders));
        OnPropertyChanged(nameof(CaptionJingleCategory));
        OnPropertyChanged(nameof(CaptionCLXCategory));
        OnPropertyChanged(nameof(CaptionVoiceCategory));
        OnPropertyChanged(nameof(CaptionOrder));
        OnPropertyChanged(nameof(CaptionReload));
        OnPropertyChanged(nameof(CaptionStatus));
        OnPropertyChanged(nameof(CaptionLoading));
        OnPropertyChanged(nameof(CaptionClose));
        OnPropertyChanged(nameof(CaptionCloseButton));
        OnPropertyChanged(nameof(CaptionOnAir));
        OnPropertyChanged(nameof(CaptionMAM));
    }

    private void SelectFirstInfoItemIfNone()
    {
        if (SelectedInfoItem == null && InfoItems.Count > 0)
            SelectedInfoItem = InfoItems[0];
    }

    /// <summary>Reconnect and reload data from d42Database. Shown as Reload button when load fails.</summary>
    [RelayCommand]
    private async Task ReloadDataAsync()
    {
        await LoadDataAsync();
    }

    /// <summary>Set the selected top button; show that mode in the bottom panel. Click same button again or Close to deselect (hide panel).</summary>
    [RelayCommand]
    private void SelectTopButton(string? key)
    {
        if (key == null) return;
        // Empty = close/deselect (hide bottom panel)
        if (key.Length == 0)
        {
            SelectedTopButton = string.Empty;
            return;
        }
        if (key is not ("FadeEditor" or "VoiceRecorder" or "JinglePalette")) return;
        // Toggle: if already selected, deselect
        SelectedTopButton = SelectedTopButton == key ? string.Empty : key;
    }

    /// <summary>True when Fade, Rec, or Jingle is active – bottom panel is visible.</summary>
    public bool IsBottomPanelVisible => !string.IsNullOrEmpty(SelectedTopButton);

    /// <summary>Bottom panel height (resizable by dragging top edge).</summary>
    [ObservableProperty]
    private double _bottomPanelHeight = 220;

    public const double MinBottomPanelHeight = 120;
    /// <summary>Max total panel height so that content area (below grip + tab row) can be up to 500.</summary>
    public const double MaxBottomPanelHeight = 544; // 500 content + 8 grip + ~36 tab/close row

    /// <summary>Set bottom panel height (clamped). Called from view when user drags the resize grip.</summary>
    public void SetBottomPanelHeight(double value)
    {
        if (value < MinBottomPanelHeight) value = MinBottomPanelHeight;
        if (value > MaxBottomPanelHeight) value = MaxBottomPanelHeight;
        BottomPanelHeight = value;
    }

    /// <summary>Toggle sort direction (ascending ↔ descending) and re-sort the song list.</summary>
    [RelayCommand]
    private void ToggleSortDirection()
    {
        SortAscending = !SortAscending;
    }

    /// <summary>Open metadata editor dialog for the given item (SongItem, JingleItem, CLXItem, or VoiceItem). Reuses cached song detail when available.</summary>
    [RelayCommand]
    private async Task OpenMetadataEditorAsync(object? item)
    {
        if (item == null) return;
        SongDetailDto? cachedDetail = null;
        if (item is SongItem song && _songDetailCache.TryGetValue(song.Id, out var detail))
            cachedDetail = detail;
        var owner = (Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)?.MainWindow;
        var dialog = new MetadataEditorWindow(item, cachedDetail)
        {
            WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner
        };
        if (dialog.MAMViewModel != null)
        {
            dialog.MAMViewModel.SongDetailSaved += (songId, dto) =>
            {
                _songDetailCache[songId] = dto;
                if (SelectedSong?.Id == songId)
                {
                    ApplySongDetail(dto);
                    DetailPerformer = dto.Performer;
                    DetailTitle = dto.Title;
                    DetailRecordTimestamp = dto.LastModified;
                    var idx = Songs.ToList().FindIndex(s => s?.Id == songId);
                    if (idx >= 0 && SelectedSong is { } song)
                    {
                        var updated = new SongItem(song.Id, dto.Performer, dto.Title, song.Length, song.LengthMs, dto.LastModified, song.Intro, song.Loop, song.Teaser, song.Bpm);
                        Songs.RemoveAt(idx);
                        Songs.Insert(idx, updated);
                        SelectedSong = updated;
                    }
                }
            };
            dialog.MAMViewModel.SongDeleted += songId =>
            {
                _songDetailCache.Remove(songId);
                var song = Songs.FirstOrDefault(s => s?.Id == songId);
                if (song != null)
                    Songs.Remove(song);
            };
        }
        await dialog.ShowDialog(owner!);
    }

    /// <summary>Tools menu: all tool buttons are always enabled (active). Permission checks can be applied inside each Open* command if required.</summary>
    public bool CanOpenSettings => true;
    public bool CanOpenPlaylistEditor => true;
    public bool CanOpenFadeEditor => true;
    public bool CanOpenCueEditor => true;
    public bool CanOpenRecEditor => true;
    public bool CanOpenMusicScheduler => true;
    public bool CanOpenMetaDataSearch => true;
    public bool CanOpenGrouping => true;
    public bool CanOpenCategorization => true;
    public bool CanOpenSwitchOut => true;
    public bool CanOpenCommercials => true;
    public bool CanOpenNews => true;
    public bool CanOpenUpdate => true;
    /// <summary>Whether current user can open MAM (metadata) dialog. Core: JobIdMAM=12.</summary>
    public bool CanOpenMAM => PermissionsService.HasAccessToJob(PermissionsService.JobIdMAM);

    /// <summary>True when MAM can be opened and the detail panel has a selection (for Edit button in right panel). Enabled when selection exists so user can open MAM.</summary>
    public bool CanOpenMAMWithSelectedSong => SelectedSong != null;
    public bool CanOpenMAMWithSelectedJingle => SelectedJingle != null;
    public bool CanOpenMAMWithSelectedCLX => SelectedCLXItem != null;
    public bool CanOpenMAMWithSelectedVoice => SelectedVoiceItem != null;
    public bool CanOpenMAMWithSelectedWav => SelectedWavItem != null;

    // ----- I18n captions for main screen (refresh on LanguageChanged) -----
    public string CaptionToolsMenu => I18nService.GetCaption("Tools.Menu");
    public string CaptionToolsSettings => I18nService.GetCaption("Tools.Settings");
    public string CaptionToolsPlaylistEditor => I18nService.GetCaption("Tools.PlaylistEditor");
    public string CaptionToolsFadeEditor => I18nService.GetCaption("Tools.FadeEditor");
    public string CaptionToolsCueEditor => I18nService.GetCaption("Tools.CueEditor");
    public string CaptionToolsRecEditor => I18nService.GetCaption("Tools.RecEditor");
    public string CaptionToolsMusicScheduler => I18nService.GetCaption("Tools.MusicScheduler");
    public string CaptionToolsMetaDataSearch => I18nService.GetCaption("Tools.MetaDataSearch");
    public string CaptionToolsGrouping => I18nService.GetCaption("Tools.Grouping");
    public string CaptionToolsCategorization => I18nService.GetCaption("Tools.Categorization");
    public string CaptionToolsSwitchOut => I18nService.GetCaption("Tools.SwitchOut");
    public string CaptionToolsCommercials => I18nService.GetCaption("Tools.Commercials");
    public string CaptionToolsNews => I18nService.GetCaption("Tools.News");
    public string CaptionToolsUpdate => I18nService.GetCaption("Tools.Update");
    public string CaptionToolsJinglePalette => I18nService.GetCaption("Tools.JinglePalette");
    public string CaptionTabSongs => I18nService.GetCaption("Main.Tabs.Songs");
    public string CaptionTabWavs => I18nService.GetCaption("Main.Tabs.Wavs");
    public string CaptionTabJingles => I18nService.GetCaption("Main.Tabs.Jingles");
    public string CaptionTabCLX => I18nService.GetCaption("Main.Tabs.CLX");
    public string CaptionTabVoice => I18nService.GetCaption("Main.Tabs.Voice");
    public string CaptionTabInfo => I18nService.GetCaption("Main.Tabs.Info");
    public string CaptionTopButtonFade => I18nService.GetCaption("Main.TopButton.Fade");
    public string CaptionTopButtonRec => I18nService.GetCaption("Main.TopButton.Rec");
    public string CaptionTopButtonJingle => I18nService.GetCaption("Main.TopButton.Jingle");
    public string CaptionSearchWatermark => I18nService.GetCaption("Main.Search.Watermark");
    public string CaptionAdvancedSearch => I18nService.GetCaption("Main.AdvancedSearch");
    public string CaptionCategory => I18nService.GetCaption("Main.Category");
    public string CaptionFolders => I18nService.GetCaption("Main.Folders");
    public string CaptionJingleCategory => I18nService.GetCaption("Main.JingleCategory");
    public string CaptionCLXCategory => I18nService.GetCaption("Main.CLXCategory");
    public string CaptionVoiceCategory => I18nService.GetCaption("Main.VoiceCategory");
    public string CaptionOrder => I18nService.GetCaption("Main.Order");
    public string CaptionReload => I18nService.GetCaption("Main.Reload");
    public string CaptionStatus => I18nService.GetCaption("Main.Status");
    public string CaptionLoading => I18nService.GetCaption("Main.Loading");
    public string CaptionClose => I18nService.GetCaption("Main.Close");
    public string CaptionCloseButton => I18nService.GetCaption("Main.CloseButton");
    public string CaptionOnAir => I18nService.GetCaption("Main.OnAir");
    public string CaptionMAM => I18nService.GetCaption("MAM.Edit"); // MAM button in list uses Edit key for "MAM" context

    private static Avalonia.Controls.Window? GetMainWindow()
    {
        return (Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)?.MainWindow;
    }

    public string CaptionSettings => I18nService.GetCaption("Login.Settings");

    [RelayCommand]
    private async Task OpenLoginSettings()
    {
        try
        {
            var settingsWindow = new LoginSettingsWindow();
            var owner = GetMainWindow();
            if (owner != null)
            {
                settingsWindow.WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner;
                await settingsWindow.ShowDialog(owner);
            }
            else
            {
                settingsWindow.WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterScreen;
                await settingsWindow.ShowDialog(null);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("MAIN", $"OpenLoginSettings: {ex.Message}");
        }
    }

    [RelayCommand]
    private void OpenPlaylistEditor()
    {
        var owner = GetMainWindow();
        var w = new PlaylistEditorWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenFadeEditor()
    {
        var owner = GetMainWindow();
        var w = new FadeEditorWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenCueEditor()
    {
        var owner = GetMainWindow();
        var w = new CueEditorWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenRecEditor()
    {
        var owner = GetMainWindow();
        var w = new RecEditorWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenMusicScheduler()
    {
        var owner = GetMainWindow();
        var w = new MusicSchedulerWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenMetaDataSearch()
    {
        var owner = GetMainWindow();
        var w = new MetaDataSearchWindow(ApplyAdvancedSearchResults)
        {
            WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner
        };
        if (owner != null) w.Show(owner); else w.Show();
    }

    /// <summary>Called when Advanced Search returns results. Apply to Songs list and switch to Songs tab. Core: DataGetSong("SEARCHFORM").</summary>
    private void ApplyAdvancedSearchResults(IReadOnlyList<SongItem> songs)
    {
        Avalonia.Threading.Dispatcher.UIThread.Post(() =>
        {
            SelectedTab = "Songs";
            Songs.Clear();
            foreach (var s in songs)
                Songs.Add(s);
            ApplySort();
            SelectedSong = Songs.Count > 0 ? Songs[0] : null;
            ListTitle = $"Advanced search ({Songs.Count} items)";
        });
    }

    [RelayCommand]
    private void OpenGrouping()
    {
        var owner = GetMainWindow();
        var w = new GroupingWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenCategorization()
    {
        var owner = GetMainWindow();
        var w = new CategorizationWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenSwitchOut()
    {
        var owner = GetMainWindow();
        var w = new SwitchOutWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenUpdate()
    {
        var owner = GetMainWindow();
        var w = new UpdateWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenCommercials()
    {
        var owner = GetMainWindow();
        var w = new CommercialsWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenNews()
    {
        var owner = GetMainWindow();
        var w = new NewsWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    [RelayCommand]
    private void OpenJinglePalette()
    {
        var owner = GetMainWindow();
        var w = new JinglePaletteWindow { WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner };
        if (owner != null) w.Show(owner); else w.Show();
    }

    /// <summary>Set the active tab (Songs, Wavs, etc.).</summary>
    [RelayCommand]
    private void SelectTab(string? tab)
    {
        if (string.IsNullOrEmpty(tab)) return;
        SelectedTab = tab;
    }

    /// <summary>Reload Wavs folder list and file list. Shown when Wavs load fails.</summary>
    [RelayCommand]
    private async Task ReloadWavsAsync()
    {
        await LoadWavFoldersAsync();
        if (SelectedWavFolder != null)
            await LoadWavFilesForFolderAsync(SelectedWavFolder.FullPath);
    }

    /// <summary>Toggle Wav sort direction and re-sort the wav list.</summary>
    [RelayCommand]
    private void ToggleWavSortDirection()
    {
        WavSortAscending = !WavSortAscending;
    }

    /// <summary>Set Wav sort field (title/length/modify). When same field, toggles direction.</summary>
    [RelayCommand]
    private void SetWavSortField(string? field)
    {
        if (string.IsNullOrEmpty(field)) return;
        var norm = field.Trim();
        var map = norm.Equals("title", StringComparison.OrdinalIgnoreCase) ? "Name" : norm;
        if (string.Equals(SelectedWavSortField, map, StringComparison.OrdinalIgnoreCase))
            WavSortAscending = !WavSortAscending;
        else
        {
            SelectedWavSortField = map;
            WavSortAscending = true;
        }
    }

    /// <summary>Reload Jingles category list and jingle list.</summary>
    [RelayCommand]
    private async Task ReloadJinglesAsync()
    {
        await LoadJingleCategoriesAsync();
        if (SelectedJingleCategory != null)
            await LoadJinglesForCategoryAsync(SelectedJingleCategory.Id);
    }

    /// <summary>Set Jingle sort field (title/length/modify). When same field, toggles direction.</summary>
    [RelayCommand]
    private void SetJingleSortField(string? field)
    {
        if (string.IsNullOrEmpty(field)) return;
        var norm = field.Trim();
        if (string.Equals(SelectedJingleSortField, norm, StringComparison.OrdinalIgnoreCase))
            JingleSortAscending = !JingleSortAscending;
        else
        {
            SelectedJingleSortField = norm;
            JingleSortAscending = true;
        }
    }

    /// <summary>Toggle Jingle sort direction.</summary>
    [RelayCommand]
    private void ToggleJingleSortDirection()
    {
        JingleSortAscending = !JingleSortAscending;
    }

    /// <summary>Load categories and songs: get cache first; get from DB only when cache does not exist or is empty.</summary>
    public async Task LoadDataAsync(bool forceFullLoad = true)
    {
        if (forceFullLoad)
            NeedsFullLoadOnOpen = false;

        StatusMessage = "Loading...";
        CategoriesLoadError = null;
        SongsLoadError = null;
        Categories.Clear();
        Songs.Clear();
        SelectedSong = null;
        ListTitle = string.Empty;

        // Categories: cache first, then DB if not exist
        if (CacheService.CacheExists(CacheService.CacheType.Categories))
        {
            var catCache = await CacheService.LoadCacheAsync<List<CategoryItem>>(CacheService.CacheType.Categories);
            if (catCache != null && catCache.Count > 0)
            {
                Categories.Add(new CategoryItem("All song", false));
                var catNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "All song" };
                foreach (var c in catCache.Where(x => x != null))
                {
                    if (!string.Equals(c!.Name, "All song", StringComparison.OrdinalIgnoreCase) && catNames.Add(c.Name))
                        Categories.Add(c);
                }
                SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
                SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;
            }
        }
        if (Categories.Count <= 1)
        {
            var (categories, catError) = await SoundBrowserDataGet.GetSongCategoryAsync();
            if (catError != null)
            {
                CategoriesLoadError = "failed db connect for getting categories";
                SongsLoadError = "failed db connect for getting song list";
                StatusMessage = "Error: " + catError;
                return;
            }
            Categories.Clear();
            Categories.Add(new CategoryItem("All song", false));
            foreach (var c in categories)
            {
                if (!string.Equals(c.Name, "All song", StringComparison.OrdinalIgnoreCase))
                    Categories.Add(c);
            }
            SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
            SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;
            await CacheService.SaveCacheAsync(CacheService.CacheType.Categories, categories.ToList());
        }

        // Songs: cache first, then DB if not exist
        if (CacheService.CacheExists(CacheService.CacheType.Songs))
        {
            var songsCache = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs);
            if (songsCache != null && songsCache.Count > 0)
            {
                var toAdd = (forceFullLoad ? songsCache : songsCache.Take(PreloadSongLimit)).Where(s => s != null).ToList();
                var songIds = new HashSet<long>();
                foreach (var s in toAdd)
                {
                    if (songIds.Add(s!.Id))
                        Songs.Add(s);
                }
                ApplySort();
                if (Songs.Count > 0)
                    SelectedSong = Songs[0];
                var label = SelectedCategoryItem?.Name ?? "All song";
                ListTitle = $"All radios / {label} ({Songs.Count} items)";
            }
        }
        if (Songs.Count == 0)
        {
            await LoadSongsForCategoryAsync(SelectedCategoryItem?.Name, limit: forceFullLoad ? null : PreloadSongLimit);
        }

        // Song details: load from cache when present
        if (CacheService.CacheExists(CacheService.CacheType.SongDetails))
        {
            var details = await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails);
            if (details != null)
                foreach (var kvp in details)
                    if (kvp.Value != null)
                        _songDetailCache[kvp.Key] = kvp.Value;
        }

        NeedsFullLoadOnOpen = true;
        StatusMessage = "Ready";

        if (_cacheSyncService == null)
        {
            _cacheSyncService = new CacheSyncService
            {
                StatusUpdateCallback = (msg) => StatusMessage = msg
            };
            _cacheSyncService.StartSync();
        }
    }

    /// <summary>Preload data during progress screen. Loads from cache for types that are cached; fetches from database only for uncached types.</summary>
    /// <param name="progressStart">Start of progress range (0-100). Preload phase fills progressStart to 100.</param>
    public async Task PreloadAllDataAsync(System.IProgress<DatabaseProgress>? progress, int progressStart = 25)
    {
        _isPreloading = true;
        try
        {
            Categories.Clear();
            Songs.Clear();
            SelectedSong = null;
            SelectedCategoryItem = null;
            ListTitle = string.Empty;

            var range = 100 - progressStart;
            var step = 0;
            const int totalSteps = 8; // categories, songs, MAM x4, song detail, ready
            void Report(int s, string message)
            {
                var percent = progressStart + (int)(range * s / (double)totalSteps);
                progress?.Report(new DatabaseProgress(percent, message));
            }

            // ---- Categories ----
            if (CacheService.CacheExists(CacheService.CacheType.Categories))
            {
                Report(++step, "Loading categories from cache...");
                var cat = await CacheService.LoadCacheAsync<List<CategoryItem>>(CacheService.CacheType.Categories);
                if (cat != null && cat.Count > 0)
                {
                    Categories.Add(new CategoryItem("All song", false));
                    var catNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "All song" };
                    foreach (var c in cat)
                    {
                        if (c != null && !string.Equals(c.Name, "All song", StringComparison.OrdinalIgnoreCase) && catNames.Add(c.Name))
                            Categories.Add(c);
                }
                SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
                    SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;
                }
            }
            else
            {
                Report(++step, "Loading categories from database...");
                var (categories, catError) = await SoundBrowserDataGet.GetSongCategoryAsync();
                if (catError != null)
                {
                    CategoriesLoadError = "failed db connect for getting categories";
                    SongsLoadError = "failed db connect for getting song list";
                    Report(totalSteps, "Load failed - " + catError);
                    return;
                }
                Categories.Clear();
                Categories.Add(new CategoryItem("All song", false));
                foreach (var c in categories)
                {
                    if (!string.Equals(c.Name, "All song", StringComparison.OrdinalIgnoreCase))
                        Categories.Add(c);
                }
                SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
                SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;
                await CacheService.SaveCacheAsync(CacheService.CacheType.Categories, categories.ToList());
            }

            // ---- Songs ----
            if (CacheService.CacheExists(CacheService.CacheType.Songs))
            {
                Report(++step, "Loading songs from cache...");
                var songs = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs);
                if (songs != null && songs.Count > 0)
                {
                    var songIds = new HashSet<long>();
                    foreach (var s in songs.Take(PreloadSongLimit))
                    {
                        if (s != null && songIds.Add(s.Id))
                            Songs.Add(s);
                    }
                    ApplySort();
                    if (Songs.Count > 0)
                        SelectedSong = Songs[0];
                    var label = SelectedCategoryItem?.Name ?? "All song";
                    ListTitle = $"All radios / {label} ({Songs.Count} items)";
                }
            }
            else
            {
                Report(++step, "Loading songs from database...");
                await LoadSongsForCategoryAsync(SelectedCategoryItem?.Name, setSelectedSong: false, limit: PreloadSongLimit);
                await CacheService.SaveCacheAsync(CacheService.CacheType.Songs, Songs.ToList());
            }
            NeedsFullLoadOnOpen = true;

            // ---- Song details (from cache if present) ----
            var details = await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails);
            if (details != null && details.Count > 0)
            {
                foreach (var kvp in details)
                    _songDetailCache[kvp.Key] = kvp.Value;
            }

            // ---- MAM dropdowns (always from database; not cached per type yet) ----
            Report(++step, "Preloading MAM dropdowns (Song)...");
            var (_, mamSongError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync("Song");
            if (!string.IsNullOrEmpty(mamSongError))
                Report(step, "MAM Song preload failed - " + mamSongError);

            Report(++step, "Preloading MAM dropdowns (Jingles)...");
            var (_, mamJingleError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync("Jingles");
            if (!string.IsNullOrEmpty(mamJingleError))
                Report(step, "MAM Jingles preload failed - " + mamJingleError);

            Report(++step, "Preloading MAM dropdowns (CLX)...");
            var (_, mamClxError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync("CLX");
            if (!string.IsNullOrEmpty(mamClxError))
                Report(step, "MAM CLX preload failed - " + mamClxError);

            Report(++step, "Preloading MAM dropdowns (Voice)...");
            var (_, mamVoiceError) = await MAMDataGet.LoadAllDropdownDataForMAMAsync("Voice");
            if (!string.IsNullOrEmpty(mamVoiceError))
                Report(step, "MAM Voice preload failed - " + mamVoiceError);

            if (Songs.Count > 0)
            {
                var firstDetail = await D42DataService.LoadSongDetailAsync(Songs[0].Id);
                if (firstDetail != null)
                {
                    _songDetailCache[Songs[0].Id] = firstDetail;
                    var dict = new Dictionary<long, SongDetailDto>(_songDetailCache);
                    await CacheService.SaveCacheAsync(CacheService.CacheType.SongDetails, dict);
                }
                SelectedSong = Songs[0];
            }

            Report(totalSteps, "Ready.");

            if (_cacheSyncService == null)
            {
                _cacheSyncService = new CacheSyncService
                {
                    StatusUpdateCallback = (msg) => StatusMessage = msg
                };
                _cacheSyncService.StartSync();
            }
        }
        finally
        {
            _isPreloading = false;
        }
    }

    /// <summary>Load only from cache (no DB). Used when cache exists to skip the processing screen and show main window immediately.</summary>
    public async Task LoadFromCacheOnlyAsync()
    {
        _isPreloading = true;
        try
        {
            StatusMessage = "Loading from cache...";
            var cache = await CacheService.LoadCacheAsync();
            if (cache == null || cache.Categories.Count == 0)
            {
                StatusMessage = "Ready";
                return;
            }

            Categories.Clear();
            Songs.Clear();
            SelectedSong = null;
            ListTitle = string.Empty;
            CategoriesLoadError = null;
            SongsLoadError = null;

            Categories.Add(new CategoryItem("All song", false));
            var categoryNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "All song" };
            foreach (var c in cache.Categories)
            {
                if (c != null && !string.Equals(c.Name, "All song", StringComparison.OrdinalIgnoreCase) && categoryNames.Add(c.Name))
                    Categories.Add(c);
            }
            SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
            SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;

            if (cache.Songs.Count > 0)
            {
                var songIds = new HashSet<long>();
                foreach (var s in cache.Songs.Where(s => s != null))
                {
                    if (songIds.Add(s!.Id))
                        Songs.Add(s);
                }
                ApplySort();
                if (Songs.Count > 0)
                    SelectedSong = Songs[0];
                var label = SelectedCategoryItem?.Name ?? "All song";
                ListTitle = $"All radios / {label} ({Songs.Count} items)";
            }

            foreach (var kvp in cache.SongDetails)
                _songDetailCache[kvp.Key] = kvp.Value;

            NeedsFullLoadOnOpen = true;
            StatusMessage = "Ready";

            if (_cacheSyncService == null)
            {
                _cacheSyncService = new CacheSyncService
                {
                    StatusUpdateCallback = (msg) => StatusMessage = msg
                };
                _cacheSyncService.StartSync();
            }
        }
        finally
        {
            _isPreloading = false;
        }
    }

    private async Task PreloadJinglesAsync()
    {
        // Sound Browser: Core-style GetJingleCategories (SoundBrowserDataGet)
        var (categories, err) = await SoundBrowserDataGet.GetJingleCategoriesAsync();
        if (err != null)
        {
            JinglesLoadError = err;
            NotifyJinglesVisibility();
            return;
        }
        foreach (var c in categories)
            JingleCategories.Add(c);
        SelectedJingleCategory = JingleCategories.Count > 0 ? JingleCategories[0] : null;
        if (SelectedJingleCategory != null)
            await LoadJinglesForCategoryAsync(SelectedJingleCategory.Id);
        NotifyJinglesVisibility();
    }

    private async Task PreloadCLXAsync()
    {
        // Sound Browser: Core-style GetCLXCategories (SoundBrowserDataGet)
        var (categories, err) = await SoundBrowserDataGet.GetCLXCategoriesAsync();
        if (err != null)
        {
            ClxLoadError = err;
            NotifyCLXVisibility();
            return;
        }
        foreach (var c in categories)
            CLXCategories.Add(c);
        SelectedCLXCategory = CLXCategories.Count > 0 ? CLXCategories[0] : null;
        if (SelectedCLXCategory != null)
            await LoadCLXItemsForCategoryAsync((long?)SelectedCLXCategory.Id);
        NotifyCLXVisibility();
    }

    private async Task PreloadVoiceAsync()
    {
        // Sound Browser: Core-style GetVoiceCategories (SoundBrowserDataGet)
        var (categories, err) = await SoundBrowserDataGet.GetVoiceCategoriesAsync();
        if (err != null)
        {
            VoiceLoadError = err;
            NotifyVoiceVisibility();
            return;
        }
        foreach (var c in categories)
            VoiceCategories.Add(c);
        SelectedVoiceCategory = VoiceCategories.Count > 0 ? VoiceCategories[0] : null;
        if (SelectedVoiceCategory != null)
            await LoadVoiceItemsForCategoryAsync((long?)SelectedVoiceCategory.Id);
        NotifyVoiceVisibility();
    }

    /// <summary>Load song list: use cache when available (All song, no search); otherwise load from DB. Core: QUERY_FastSearch.</summary>
    private async Task LoadSongsForCategoryAsync(string? categoryName, string? searchText = null, bool setSelectedSong = true, int? limit = null)
    {
        Songs.Clear();
        SelectedSong = null;
        SongsLoadError = null;
        IsSongsLoading = true;
        StatusMessage = "Loading...";
        NotifySongsContentVisibility();

        var filter = string.IsNullOrWhiteSpace(categoryName) || string.Equals(categoryName, "All song", StringComparison.OrdinalIgnoreCase)
            ? null
            : categoryName;
        var search = string.IsNullOrWhiteSpace(searchText) ? null : searchText.Trim();
        var isAllSongNoSearch = filter == null && string.IsNullOrEmpty(search);

        try
        {
            // Use cache when we have it and request matches (All song, no search)
            if (isAllSongNoSearch && CacheService.CacheExists(CacheService.CacheType.Songs))
            {
                var cached = await CacheService.LoadCacheAsync<List<SongItem>>(CacheService.CacheType.Songs);
                if (cached != null && cached.Count > 0)
                {
                    var toShow = (limit.HasValue && limit.Value > 0 ? cached.Take(limit.Value) : cached).Where(s => s != null).ToList();
                    var songIds = new HashSet<long>();
                    foreach (var s in toShow)
                    {
                        if (songIds.Add(s!.Id))
                            Songs.Add(s);
                    }
                    ApplySort();
                    if (setSelectedSong && Songs.Count > 0)
                        SelectedSong = Songs[0];
                    var label = "All song";
                    ListTitle = limit.HasValue && limit.Value > 0 && Songs.Count >= limit.Value
                        ? $"All radios / {label} (first {Songs.Count} items)"
                        : $"All radios / {label} ({Songs.Count} items)";
                    StatusMessage = "Ready";
                    return;
                }
            }

            // No cache or different category/search: load from database
            var (songs, songsError) = await SoundBrowserDataGet.LoadSongsAsync(categoryName: filter, searchText: search, limit: limit);
            if (songsError != null)
            {
                SongsLoadError = songsError;
                ListTitle = "0 items";
                StatusMessage = "Error: " + songsError;
                return;
            }
            var seenIds = new HashSet<long>();
            foreach (var s in songs)
            {
                if (seenIds.Add(s.Id))
                    Songs.Add(s);
            }
            ApplySort();
            if (setSelectedSong && Songs.Count > 0)
                SelectedSong = Songs[0];
            var listLabel = string.IsNullOrWhiteSpace(filter) || filter == "All song" ? "All song" : filter;
            if (limit.HasValue && limit.Value > 0 && Songs.Count >= limit.Value)
                ListTitle = $"All radios / {listLabel} (first {Songs.Count} items)";
            else
                ListTitle = $"All radios / {listLabel} ({Songs.Count} items)";

            // Save to cache when we loaded "All song" with no search so next time we can use cache
            if (isAllSongNoSearch && Songs.Count > 0)
                await CacheService.SaveCacheAsync(CacheService.CacheType.Songs, Songs.ToList());
        }
        finally
        {
            IsSongsLoading = false;
            NotifySongsContentVisibility();
            if (string.IsNullOrEmpty(SongsLoadError))
                StatusMessage = "Ready";
        }
    }

    private void NotifySongsContentVisibility()
    {
        OnPropertyChanged(nameof(ShowSongsListContent));
        OnPropertyChanged(nameof(ShowSongsErrorContent));
    }

    public bool ShowSongsContent => SelectedTab == "Songs";
    public bool ShowWavsContent => SelectedTab == "Wavs";
    public bool ShowJinglesContent => SelectedTab == "Jingles";
    public bool ShowCLXContent => SelectedTab == "CLX";
    public bool ShowVoiceContent => SelectedTab == "Voice";
    public bool ShowInfoContent => SelectedTab == "Info";

    partial void OnSelectedTabChanged(string value)
    {
        OnPropertyChanged(nameof(ShowSongsContent));
        OnPropertyChanged(nameof(ShowWavsContent));
        OnPropertyChanged(nameof(ShowJinglesContent));
        OnPropertyChanged(nameof(ShowCLXContent));
        OnPropertyChanged(nameof(ShowVoiceContent));
        OnPropertyChanged(nameof(ShowInfoContent));
        if (value == "Wavs")
            _ = LoadWavFoldersAsync();
        if (value == "Jingles" && JingleCategories.Count == 0)
            _ = LoadJingleCategoriesAsync();
        if (value == "CLX" && CLXCategories.Count == 0)
            _ = LoadCLXCategoriesAsync();
        if (value == "Voice" && VoiceCategories.Count == 0)
            _ = LoadVoiceCategoriesAsync();
        if (value == "Info")
            SelectFirstInfoItemIfNone();
    }

    partial void OnSelectedWavFolderChanged(WavFolderItem? value)
    {
        _ = LoadWavFilesForFolderAsync(value?.FullPath);
    }

    partial void OnSelectedJingleCategoryChanged(JingleCategoryItem? value)
    {
        _ = LoadJinglesForCategoryAsync(value?.Id);
    }

    partial void OnSelectedCLXCategoryChanged(CLXCategoryItem? value)
    {
        OnPropertyChanged(nameof(DetailCLXHeader));
        _ = LoadCLXItemsForCategoryAsync(value?.Id);
    }

    partial void OnSelectedVoiceCategoryChanged(VoiceCategoryItem? value)
    {
        OnPropertyChanged(nameof(DetailVoiceHeader));
        _ = LoadVoiceItemsForCategoryAsync(value?.Id);
    }

    partial void OnSelectedInfoItemChanged(InfoItem? value)
    {
        if (value == null)
        {
            InfoTitle = "";
            InfoLength = "00:00";
            InfoText = "";
            InfoStream = "";
            SelectedInfoSwitchOutOption = "";
        }
        else
        {
            InfoTitle = value.Name;
            InfoLength = "00:00";
            if (value.Key == "InternetStream")
                InfoStream = "http://stream.42netmedia.com:8000";
            if (value.Key == "SwitchOutCommand")
                SelectedInfoSwitchOutOption = InfoSwitchOutOptions[0];
        }
        OnPropertyChanged(nameof(ShowInfoTextPanel));
        OnPropertyChanged(nameof(ShowInfoStreamPanel));
        OnPropertyChanged(nameof(ShowInfoSwitchOutPanel));
    }

    partial void OnInfoTextChanged(string value)
    {
        OnPropertyChanged(nameof(InfoTextCharCount));
    }

    private async Task LoadJingleCategoriesAsync()
    {
        JingleCategories.Clear();
        SelectedJingleCategory = null;
        Jingles.Clear();
        SelectedJingle = null;
        JinglesLoadError = null;

        if (CacheService.CacheExists(CacheService.CacheType.JingleCategories))
        {
            var cached = await CacheService.LoadCacheAsync<List<JingleCategoryItem>>(CacheService.CacheType.JingleCategories);
            if (cached != null && cached.Count > 0)
            {
                foreach (var c in cached)
                    JingleCategories.Add(c);
                SelectedJingleCategory = JingleCategories.Count > 0 ? JingleCategories[0] : null;
                NotifyJinglesVisibility();
                return;
            }
        }

        var (categories, err) = await SoundBrowserDataGet.GetJingleCategoriesAsync();
        if (err != null)
        {
            JinglesLoadError = err;
            NotifyJinglesVisibility();
            return;
        }
        foreach (var c in categories)
            JingleCategories.Add(c);
        SelectedJingleCategory = JingleCategories.Count > 0 ? JingleCategories[0] : null;
        if (categories.Count > 0)
            await CacheService.SaveCacheAsync(CacheService.CacheType.JingleCategories, categories.ToList());
        NotifyJinglesVisibility();
    }

    private async Task LoadJinglesForCategoryAsync(long? categoryId)
    {
        Jingles.Clear();
        SelectedJingle = null;
        JinglesLoadError = null;
        IsJinglesLoading = true;
        NotifyJinglesVisibility();
        try
        {
            // Always load from DB: cache is a single list (last-loaded category); using it for another category would show wrong count.
            var (jingles, err) = await SoundBrowserDataGet.LoadJinglesAsync(categoryId);
            if (err != null)
            {
                JinglesLoadError = err;
                JingleListTitle = "0 items";
                return;
            }
            foreach (var j in jingles)
                Jingles.Add(j);
            ApplyJingleSort();
            if (Jingles.Count > 0)
                SelectedJingle = Jingles[0];
            var listLabel = SelectedJingleCategory?.Name ?? "Total";
            var count = Jingles.Count;
            JingleListTitle = count == 1 ? $"{listLabel} (1 item)" : $"{listLabel} ({count} items)";
            if (jingles.Count > 0)
                await CacheService.SaveCacheAsync(CacheService.CacheType.Jingles, jingles.ToList());
        }
        finally
        {
            IsJinglesLoading = false;
            NotifyJinglesVisibility();
        }
    }

    private void NotifyJinglesVisibility()
    {
        OnPropertyChanged(nameof(ShowJinglesCategoryList));
        OnPropertyChanged(nameof(ShowJinglesCategoryError));
        OnPropertyChanged(nameof(ShowJinglesListContent));
        OnPropertyChanged(nameof(ShowJinglesErrorContent));
    }

    partial void OnSelectedJingleSortFieldChanged(string value) => ApplyJingleSort();
    partial void OnJingleSortAscendingChanged(bool value)
    {
        OnPropertyChanged(nameof(JingleSortDirectionIcon));
        OnPropertyChanged(nameof(JingleSortDirectionToolTip));
        ApplyJingleSort();
    }

    private void ApplyJingleSort()
    {
        if (Jingles.Count == 0) return;
        var field = SelectedJingleSortField ?? "title";
        var asc = JingleSortAscending;
        var list = Jingles.ToList();
        list.Sort((a, b) =>
        {
            int c = 0;
            switch (field.ToLowerInvariant())
            {
                case "title": c = string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase); break;
                case "length": c = a.LengthMs.CompareTo(b.LengthMs); break;
                case "modify": c = string.Compare(a.LastModified, b.LastModified, StringComparison.OrdinalIgnoreCase); break;
                default: c = string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase); break;
            }
            return asc ? c : -c;
        });
        var selected = SelectedJingle;
        Jingles.Clear();
        foreach (var j in list)
            Jingles.Add(j);
        SelectedJingle = selected;
    }

    partial void OnSelectedJingleChanged(JingleItem? value)
    {
        if (value == null)
        {
            ClearDetailFields();
            OnPropertyChanged(nameof(CanOpenMAMWithSelectedJingle));
            return;
        }
        DetailTitle = value.Title;
        DetailDurationLong = FormatDurationLong(value.LengthMs);
        DetailRecordTimestamp = value.LastModified;
        DetailIntro = value.Intro;
        DetailVersion = "";
        DetailShortInfo = "";
        DetailAuthor = "";
        DetailPublisher = "";
        DetailCategory = "";
        DetailStyle = "";
        DetailTempo = "";
        DetailLanguage = "";
        DetailAgeRating = "";
        DetailMttv = "";
        DetailOrigin = "";
        DetailJingleTitle = value.Title;
        DetailJingleLength = value.Length;
        DetailJingleDurationLong = FormatDurationLong(value.LengthMs);
        DetailJingleModified = value.LastModified;
        DetailJingleIntro = value.Intro;
        OnPropertyChanged(nameof(CanOpenMAMWithSelectedJingle));
    }

    partial void OnJinglesLoadErrorChanged(string? value) => NotifyJinglesVisibility();
    partial void OnIsJinglesLoadingChanged(bool value) => NotifyJinglesVisibility();

    [RelayCommand]
    private async Task ReloadCLXAsync()
    {
        await LoadCLXCategoriesAsync();
        if (SelectedCLXCategory != null)
            await LoadCLXItemsForCategoryAsync((long?)SelectedCLXCategory.Id);
    }

    [RelayCommand]
    private void SetCLXSortField(string? field)
    {
        if (string.IsNullOrEmpty(field)) return;
        var norm = field.Trim();
        if (string.Equals(SelectedCLXSortField, norm, StringComparison.OrdinalIgnoreCase))
            ClxSortAscending = !ClxSortAscending;
        else
        {
            SelectedCLXSortField = norm;
            ClxSortAscending = true;
        }
        OnPropertyChanged(nameof(CLXSortDirectionIcon));
        OnPropertyChanged(nameof(CLXSortDirectionToolTip));
        ApplyCLXSort();
    }

    [RelayCommand]
    private void ToggleCLXSortDirection()
    {
        ClxSortAscending = !ClxSortAscending;
        OnPropertyChanged(nameof(CLXSortDirectionIcon));
        OnPropertyChanged(nameof(CLXSortDirectionToolTip));
        ApplyCLXSort();
    }

    private async Task LoadCLXCategoriesAsync()
    {
        CLXCategories.Clear();
        SelectedCLXCategory = null;
        CLXItems.Clear();
        SelectedCLXItem = null;
        ClxLoadError = null;

        if (CacheService.CacheExists(CacheService.CacheType.CLXCategories))
        {
            var cached = await CacheService.LoadCacheAsync<List<CLXCategoryItem>>(CacheService.CacheType.CLXCategories);
            if (cached != null && cached.Count > 0)
            {
                foreach (var c in cached)
                    CLXCategories.Add(c);
                SelectedCLXCategory = CLXCategories.Count > 0 ? CLXCategories[0] : null;
                NotifyCLXVisibility();
                return;
            }
        }

        var (categories, err) = await SoundBrowserDataGet.GetCLXCategoriesAsync();
        if (err != null)
        {
            ClxLoadError = err;
            NotifyCLXVisibility();
            return;
        }
        foreach (var c in categories)
            CLXCategories.Add(c);
        SelectedCLXCategory = CLXCategories.Count > 0 ? CLXCategories[0] : null;
        if (categories.Count > 0)
            await CacheService.SaveCacheAsync(CacheService.CacheType.CLXCategories, categories.ToList());
        NotifyCLXVisibility();
    }

    private async Task LoadCLXItemsForCategoryAsync(long? categoryId)
    {
        CLXItems.Clear();
        SelectedCLXItem = null;
        ClxLoadError = null;
        IsCLXLoading = true;
        NotifyCLXVisibility();
        try
        {
            // Always load from DB: cache is a single list (last-loaded category); using it for another category would show wrong count.
            var (items, err) = await SoundBrowserDataGet.LoadCLXItemsAsync(categoryId);
            if (err != null)
            {
                ClxLoadError = err;
                ClxListTitle = "0 items";
                return;
            }
            foreach (var item in items)
                CLXItems.Add(item);
            ApplyCLXSort();
            if (CLXItems.Count > 0)
                SelectedCLXItem = CLXItems[0];
            var listLabel = SelectedCLXCategory?.Name ?? "CLX";
            var count = CLXItems.Count;
            ClxListTitle = count == 1 ? $"{listLabel} (1 item)" : $"{listLabel} ({count} items)";
            if (items.Count > 0)
                await CacheService.SaveCacheAsync(CacheService.CacheType.CLXItems, items.ToList());
        }
        finally
        {
            IsCLXLoading = false;
            NotifyCLXVisibility();
        }
    }

    private void NotifyCLXVisibility()
    {
        OnPropertyChanged(nameof(ShowCLXCategoryList));
        OnPropertyChanged(nameof(ShowCLXCategoryError));
        OnPropertyChanged(nameof(ShowCLXListContent));
        OnPropertyChanged(nameof(ShowCLXErrorContent));
    }

    partial void OnSelectedCLXSortFieldChanged(string value) => ApplyCLXSort();

    private void ApplyCLXSort()
    {
        if (CLXItems.Count == 0) return;
        var field = SelectedCLXSortField ?? "title";
        var asc = ClxSortAscending;
        var list = CLXItems.ToList();
        list.Sort((a, b) =>
        {
            int c = field switch
            {
                "title" => string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase),
                "length" => a.LengthMs.CompareTo(b.LengthMs),
                "modify" => string.Compare(a.LastModified, b.LastModified, StringComparison.OrdinalIgnoreCase),
                _ => string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase)
            };
            return asc ? c : -c;
        });
        var selected = SelectedCLXItem;
        CLXItems.Clear();
        foreach (var x in list)
            CLXItems.Add(x);
        SelectedCLXItem = selected;
    }

    partial void OnSelectedCLXItemChanged(CLXItem? value)
    {
        if (value == null)
        {
            ClearDetailFields();
            return;
        }
        DetailTitle = value.Title;
        DetailDurationLong = FormatDurationLong(value.LengthMs);
        DetailRecordTimestamp = value.LastModified;
        DetailCLXTitle = value.Title;
        DetailCLXDurationLong = FormatDurationLong(value.LengthMs);
        DetailCLXOpener = "";
        DetailCLXBedLoop = "";
        DetailCLXVish = "";
        DetailCLXCloser = "";
        DetailVersion = "";
        DetailShortInfo = "";
        DetailAuthor = "";
        DetailPublisher = "";
        DetailCategory = "";
        DetailStyle = "";
        DetailTempo = "";
        DetailLanguage = "";
        DetailIntro = "";
        DetailAgeRating = "";
        DetailMttv = "";
        DetailOrigin = "";
        OnPropertyChanged(nameof(CanOpenMAMWithSelectedCLX));
    }

    partial void OnIsCLXLoadingChanged(bool value) => NotifyCLXVisibility();

    [RelayCommand]
    private async Task ReloadVoiceAsync()
    {
        await LoadVoiceCategoriesAsync();
        if (SelectedVoiceCategory != null)
            await LoadVoiceItemsForCategoryAsync((long?)SelectedVoiceCategory.Id);
    }

    [RelayCommand]
    private void SetVoiceSortField(string? field)
    {
        if (string.IsNullOrEmpty(field)) return;
        var norm = field.Trim();
        if (string.Equals(SelectedVoiceSortField, norm, StringComparison.OrdinalIgnoreCase))
            VoiceSortAscending = !VoiceSortAscending;
        else
        {
            SelectedVoiceSortField = norm;
            VoiceSortAscending = true;
        }
        OnPropertyChanged(nameof(VoiceSortDirectionIcon));
        OnPropertyChanged(nameof(VoiceSortDirectionToolTip));
        ApplyVoiceSort();
    }

    [RelayCommand]
    private void ToggleVoiceSortDirection()
    {
        VoiceSortAscending = !VoiceSortAscending;
        OnPropertyChanged(nameof(VoiceSortDirectionIcon));
        OnPropertyChanged(nameof(VoiceSortDirectionToolTip));
        ApplyVoiceSort();
    }

    private async Task LoadVoiceCategoriesAsync()
    {
        VoiceCategories.Clear();
        SelectedVoiceCategory = null;
        VoiceItems.Clear();
        SelectedVoiceItem = null;
        VoiceLoadError = null;

        if (CacheService.CacheExists(CacheService.CacheType.VoiceCategories))
        {
            var cached = await CacheService.LoadCacheAsync<List<VoiceCategoryItem>>(CacheService.CacheType.VoiceCategories);
            if (cached != null && cached.Count > 0)
            {
                foreach (var c in cached)
                    VoiceCategories.Add(c);
                SelectedVoiceCategory = VoiceCategories.Count > 0 ? VoiceCategories[0] : null;
                NotifyVoiceVisibility();
                return;
            }
        }

        var (categories, err) = await SoundBrowserDataGet.GetVoiceCategoriesAsync();
        if (err != null)
        {
            VoiceLoadError = err;
            NotifyVoiceVisibility();
            return;
        }
        foreach (var c in categories)
            VoiceCategories.Add(c);
        SelectedVoiceCategory = VoiceCategories.Count > 0 ? VoiceCategories[0] : null;
        if (categories.Count > 0)
            await CacheService.SaveCacheAsync(CacheService.CacheType.VoiceCategories, categories.ToList());
        NotifyVoiceVisibility();
    }

    private async Task LoadVoiceItemsForCategoryAsync(long? categoryId)
    {
        VoiceItems.Clear();
        SelectedVoiceItem = null;
        VoiceLoadError = null;
        IsVoiceLoading = true;
        NotifyVoiceVisibility();
        try
        {
            // Always load from DB: cache is a single list (last-loaded category); using it for another category would show wrong count.
            var (items, err) = await SoundBrowserDataGet.LoadVoiceItemsAsync(categoryId);
            if (err != null)
            {
                VoiceLoadError = err;
                VoiceListTitle = "0 items";
                return;
            }
            var list = items.AsEnumerable();
            if (VoiceOnlyToday)
            {
                var today = DateTime.Today;
                list = list.Where(v =>
                {
                    if (string.IsNullOrWhiteSpace(v.LastModified)) return false;
                    if (DateTime.TryParse(v.LastModified.Replace('.', '-'), out var dt))
                        return dt.Date == today;
                    return false;
                });
            }
            if (VoiceLast1000)
                list = list.Take(1000);
            foreach (var item in list)
                VoiceItems.Add(item);
            ApplyVoiceSort();
            if (VoiceItems.Count > 0)
                SelectedVoiceItem = VoiceItems[0];
            var listLabel = SelectedVoiceCategory?.Name ?? "Total";
            var count = VoiceItems.Count;
            VoiceListTitle = count == 1 ? $"{listLabel} (1 item)" : $"{listLabel} ({count} items)";
            if (!VoiceOnlyToday && !VoiceLast1000 && items.Count > 0)
                await CacheService.SaveCacheAsync(CacheService.CacheType.VoiceItems, items.ToList());
        }
        finally
        {
            IsVoiceLoading = false;
            NotifyVoiceVisibility();
        }
    }

    private void NotifyVoiceVisibility()
    {
        OnPropertyChanged(nameof(ShowVoiceCategoryList));
        OnPropertyChanged(nameof(ShowVoiceCategoryError));
        OnPropertyChanged(nameof(ShowVoiceListContent));
        OnPropertyChanged(nameof(ShowVoiceErrorContent));
    }

    partial void OnSelectedVoiceSortFieldChanged(string value) => ApplyVoiceSort();

    private void ApplyVoiceSort()
    {
        if (VoiceItems.Count == 0) return;
        var field = SelectedVoiceSortField ?? "title";
        var asc = VoiceSortAscending;
        var list = VoiceItems.ToList();
        list.Sort((a, b) =>
        {
            int c = field switch
            {
                "title" => string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase),
                "length" => a.LengthMs.CompareTo(b.LengthMs),
                "modify" => string.Compare(a.LastModified, b.LastModified, StringComparison.OrdinalIgnoreCase),
                _ => string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase)
            };
            return asc ? c : -c;
        });
        var selected = SelectedVoiceItem;
        VoiceItems.Clear();
        foreach (var x in list)
            VoiceItems.Add(x);
        SelectedVoiceItem = selected;
    }

    partial void OnSelectedVoiceItemChanged(VoiceItem? value)
    {
        if (value == null)
        {
            ClearDetailFields();
            OnPropertyChanged(nameof(CanOpenMAMWithSelectedVoice));
            return;
        }
        DetailTitle = value.Title;
        DetailDurationLong = FormatDurationLong(value.LengthMs);
        DetailRecordTimestamp = value.LastModified;
        DetailVoiceTitle = value.Title;
        DetailVoiceDurationLong = FormatDurationLong(value.LengthMs);
        DetailVersion = "";
        DetailShortInfo = "";
        DetailAuthor = "";
        DetailPublisher = "";
        DetailCategory = "";
        DetailStyle = "";
        DetailTempo = "";
        DetailLanguage = "";
        DetailIntro = "";
        DetailAgeRating = "";
        DetailMttv = "";
        DetailOrigin = "";
        OnPropertyChanged(nameof(CanOpenMAMWithSelectedVoice));
    }

    private async Task LoadWavFoldersAsync()
    {
        WavFolders.Clear();
        SelectedWavFolder = null;
        WavItems.Clear();
        SelectedWavItem = null;
        WavsLoadError = null;

        if (CacheService.CacheExists(CacheService.CacheType.WavFolders))
        {
            var cached = await CacheService.LoadCacheAsync<List<WavFolderItem>>(CacheService.CacheType.WavFolders);
            if (cached != null && cached.Count > 0)
            {
                foreach (var f in cached)
                    WavFolders.Add(f);
                SelectedWavFolder = WavFolders.Count > 0 ? WavFolders[0] : null;
                NotifyWavsVisibility();
                return;
            }
        }

        var (folders, err) = await SoundBrowserDataGet.GetWavFoldersAsync();
        if (err != null)
        {
            WavsLoadError = err;
            NotifyWavsVisibility();
            return;
        }
        foreach (var f in folders)
            WavFolders.Add(f);
        SelectedWavFolder = WavFolders.Count > 0 ? WavFolders[0] : null;
        if (folders.Count > 0)
            await CacheService.SaveCacheAsync(CacheService.CacheType.WavFolders, folders.ToList());
        NotifyWavsVisibility();
    }

    private async Task LoadWavFilesForFolderAsync(string? folderPath)
    {
        WavItems.Clear();
        SelectedWavItem = null;
        WavsLoadError = null;
        IsWavsLoading = true;
        NotifyWavsVisibility();
        try
        {
            // Sound Browser: Core-style LoadWavFiles (SoundBrowserDataGet)
            var (items, err) = await SoundBrowserDataGet.LoadWavFilesAsync(folderPath);
            if (err != null)
            {
                WavsLoadError = err;
                WavListTitle = "0 items";
                return;
            }
            var list = items.AsEnumerable();
            if (WavOnlyToday)
            {
                var today = DateTime.Today;
                list = list.Where(w =>
                {
                    if (string.IsNullOrWhiteSpace(w.LastModified)) return false;
                    if (DateTime.TryParse(w.LastModified, out var dt))
                        return dt.Date == today;
                    return false;
                });
            }
            foreach (var w in list)
                WavItems.Add(w);
            ApplyWavSort();
            if (WavItems.Count > 0)
                SelectedWavItem = WavItems[0];
            var label = string.IsNullOrWhiteSpace(folderPath) ? "All wavs" : System.IO.Path.GetFileName(folderPath.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar)) ?? "Folder";
            var count = WavItems.Count;
            WavListTitle = count == 1 ? $"{label} (1 item)" : $"{label} ({count} items)";
        }
        finally
        {
            IsWavsLoading = false;
            NotifyWavsVisibility();
        }
    }

    private void NotifyWavsVisibility()
    {
        OnPropertyChanged(nameof(ShowWavsFolderList));
        OnPropertyChanged(nameof(ShowWavsFolderError));
        OnPropertyChanged(nameof(ShowWavsListContent));
        OnPropertyChanged(nameof(ShowWavsErrorContent));
    }

    partial void OnSelectedWavSortFieldChanged(string value) => ApplyWavSort();
    partial void OnWavSortAscendingChanged(bool value)
    {
        OnPropertyChanged(nameof(WavSortDirectionIcon));
        OnPropertyChanged(nameof(WavSortDirectionToolTip));
        ApplyWavSort();
    }

    private void ApplyWavSort()
    {
        if (WavItems.Count == 0) return;
        var field = SelectedWavSortField ?? "Name";
        var asc = WavSortAscending;
        var list = WavItems.ToList();
        list.Sort((a, b) =>
        {
            int c = 0;
            switch (field)
            {
                case "Name": c = string.Compare(a.FileName, b.FileName, StringComparison.OrdinalIgnoreCase); break;
                case "Length": c = a.LengthMs.CompareTo(b.LengthMs); break;
                case "Modify": c = string.Compare(a.LastModified, b.LastModified, StringComparison.OrdinalIgnoreCase); break;
                case "Path": c = string.Compare(a.FullPath, b.FullPath, StringComparison.OrdinalIgnoreCase); break;
                default: c = string.Compare(a.FileName, b.FileName, StringComparison.OrdinalIgnoreCase); break;
            }
            return asc ? c : -c;
        });
        var selected = SelectedWavItem;
        WavItems.Clear();
        foreach (var w in list)
            WavItems.Add(w);
        SelectedWavItem = selected;
    }

    partial void OnSelectedWavItemChanged(WavItem? value)
    {
        if (value == null)
        {
            DetailWavPath = "";
            DetailWavLength = "";
            DetailWavDurationLong = "";
            DetailWavModified = "";
            OnPropertyChanged(nameof(CanOpenMAMWithSelectedWav));
            return;
        }
        DetailWavPath = value.FullPath;
        DetailWavLength = value.Length;
        DetailWavDurationLong = FormatDurationLong(value.LengthMs);
        DetailWavModified = value.LastModified;
        OnPropertyChanged(nameof(CanOpenMAMWithSelectedWav));
    }

    private static string FormatDurationLong(long ms)
    {
        if (ms <= 0) return "00 hour 00 minutes 00 seconds";
        var totalSec = ms / 1000;
        var hours = totalSec / 3600;
        var minutes = (totalSec % 3600) / 60;
        var seconds = totalSec % 60;
        return $"{hours:D2} hour {minutes:D2} minutes {seconds:D2} seconds";
    }

    partial void OnWavOnlyTodayChanged(bool value)
    {
        _ = LoadWavFilesForFolderAsync(SelectedWavFolder?.FullPath);
    }

    partial void OnWavsLoadErrorChanged(string? value) => NotifyWavsVisibility();
    partial void OnIsWavsLoadingChanged(bool value) => NotifyWavsVisibility();

    // ----- Jingles tab state -----
    public ObservableCollection<JingleCategoryItem> JingleCategories { get; } = new();
    [ObservableProperty] private JingleCategoryItem? _selectedJingleCategory;
    public ObservableCollection<JingleItem> Jingles { get; } = new();
    [ObservableProperty] private JingleItem? _selectedJingle;
    [ObservableProperty] private string _jingleListTitle = string.Empty;
    [ObservableProperty] private bool _isJinglesLoading;
    [ObservableProperty] private string? _jinglesLoadError;
    [ObservableProperty] private string _detailJingleTitle = string.Empty;
    [ObservableProperty] private string _detailJingleLength = string.Empty;
    [ObservableProperty] private string _detailJingleDurationLong = string.Empty;
    [ObservableProperty] private string _detailJingleModified = string.Empty;
    [ObservableProperty] private string _detailJingleIntro = string.Empty;

    public bool ShowJinglesCategoryList => string.IsNullOrEmpty(JinglesLoadError);
    public bool ShowJinglesCategoryError => !string.IsNullOrEmpty(JinglesLoadError);
    public bool ShowJinglesListContent => !IsJinglesLoading && string.IsNullOrEmpty(JinglesLoadError);
    public bool ShowJinglesErrorContent => !IsJinglesLoading && !string.IsNullOrEmpty(JinglesLoadError);

    public IReadOnlyList<string> JingleSortOptions { get; } = new[] { "title", "length", "modify" };
    [ObservableProperty] private string _selectedJingleSortField = "title";
    [ObservableProperty] private bool _jingleSortAscending = true;
    public string JingleSortDirectionIcon => JingleSortAscending ? "▲" : "▼";
    public string JingleSortDirectionToolTip => JingleSortAscending ? "Ascending (click for descending)" : "Descending (click for ascending)";

    // ----- CLX tab state -----
    public ObservableCollection<CLXCategoryItem> CLXCategories { get; } = new();
    [ObservableProperty] private CLXCategoryItem? _selectedCLXCategory;
    public ObservableCollection<CLXItem> CLXItems { get; } = new();
    [ObservableProperty] private CLXItem? _selectedCLXItem;
    [ObservableProperty] private string _clxListTitle = string.Empty;
    [ObservableProperty] private bool _isCLXLoading;
    [ObservableProperty] private string? _clxLoadError;
    [ObservableProperty] private string _detailCLXTitle = string.Empty;
    [ObservableProperty] private string _detailCLXDurationLong = string.Empty;
    [ObservableProperty] private string _detailCLXOpener = string.Empty;
    [ObservableProperty] private string _detailCLXBedLoop = string.Empty;
    [ObservableProperty] private string _detailCLXVish = string.Empty;
    [ObservableProperty] private string _detailCLXCloser = string.Empty;

    /// <summary>Right panel header: selected CLX category name or "All CLX".</summary>
    public string DetailCLXHeader => SelectedCLXCategory?.Name ?? "All CLX";

    public bool ShowCLXCategoryList => string.IsNullOrEmpty(ClxLoadError);
    public bool ShowCLXCategoryError => !string.IsNullOrEmpty(ClxLoadError);
    public bool ShowCLXListContent => !IsCLXLoading && string.IsNullOrEmpty(ClxLoadError);
    public bool ShowCLXErrorContent => !IsCLXLoading && !string.IsNullOrEmpty(ClxLoadError);

    public IReadOnlyList<string> CLXSortOptions { get; } = new[] { "title", "length", "modify" };
    [ObservableProperty] private string _selectedCLXSortField = "title";
    [ObservableProperty] private bool _clxSortAscending = true;
    public string CLXSortDirectionIcon => ClxSortAscending ? "▲" : "▼";
    public string CLXSortDirectionToolTip => ClxSortAscending ? "Ascending (click for descending)" : "Descending (click for ascending)";

    // ----- Voice tab state -----
    public ObservableCollection<VoiceCategoryItem> VoiceCategories { get; } = new();
    [ObservableProperty] private VoiceCategoryItem? _selectedVoiceCategory;
    public ObservableCollection<VoiceItem> VoiceItems { get; } = new();
    [ObservableProperty] private VoiceItem? _selectedVoiceItem;
    [ObservableProperty] private string _voiceListTitle = string.Empty;
    [ObservableProperty] private bool _isVoiceLoading;
    [ObservableProperty] private string? _voiceLoadError;
    [ObservableProperty] private bool _voiceOnlyToday;
    [ObservableProperty] private bool _voiceLast1000;
    [ObservableProperty] private string _detailVoiceTitle = string.Empty;
    [ObservableProperty] private string _detailVoiceDurationLong = string.Empty;

    public string DetailVoiceHeader => SelectedVoiceCategory?.Name ?? "All voices";

    public bool ShowVoiceCategoryList => string.IsNullOrEmpty(VoiceLoadError);
    public bool ShowVoiceCategoryError => !string.IsNullOrEmpty(VoiceLoadError);
    public bool ShowVoiceListContent => !IsVoiceLoading && string.IsNullOrEmpty(VoiceLoadError);
    public bool ShowVoiceErrorContent => !IsVoiceLoading && !string.IsNullOrEmpty(VoiceLoadError);

    public IReadOnlyList<string> VoiceSortOptions { get; } = new[] { "title", "length", "modify" };
    [ObservableProperty] private string _selectedVoiceSortField = "title";
    [ObservableProperty] private bool _voiceSortAscending = true;
    public string VoiceSortDirectionIcon => VoiceSortAscending ? "▲" : "▼";
    public string VoiceSortDirectionToolTip => VoiceSortAscending ? "Ascending (click for descending)" : "Descending (click for ascending)";

    // ----- Info tab state -----
    public ObservableCollection<InfoItem> InfoItems { get; } = new();
    [ObservableProperty] private InfoItem? _selectedInfoItem;

    [ObservableProperty] private string _infoTitle = string.Empty;
    [ObservableProperty] private string _infoLength = "00:00";
    [ObservableProperty] private string _infoText = string.Empty;
    [ObservableProperty] private string _infoStream = string.Empty;
    [ObservableProperty] private string _selectedInfoSwitchOutOption = string.Empty;

    public const int InfoTextMaxLength = 200;
    public string InfoTextCharCount => $"{(_infoText?.Length ?? 0)}/{InfoTextMaxLength}character";

    public bool ShowInfoTextPanel => SelectedInfoItem?.Key == "PlaylistInfo" || SelectedInfoItem?.Key == "EmptyBuffer";
    public bool ShowInfoStreamPanel => SelectedInfoItem?.Key == "InternetStream";
    public bool ShowInfoSwitchOutPanel => SelectedInfoItem?.Key == "SwitchOutCommand";

    public IReadOnlyList<string> InfoSwitchOutOptions { get; } = new[]
    {
        "Wall slave start (WA1)",
        "Wall slave end (WA0)",
        "Fix start local window start (SP1)",
        "Fix start local window end (SP0)",
        "Serial RDS local window start (RD1)",
        "Serial RDS local window end (RD0)"
    };

    partial void OnSelectedCategoryItemChanged(CategoryItem? value)
    {
        SelectedCategory = value?.Name ?? string.Empty;
        if (_isPreloading)
            return;
        _ = LoadSongsForCategoryAsync(value?.Name, SearchText);
    }

    partial void OnSearchTextChanged(string value)
    {
        // Debounced fast search (Core: QUERY_FastSearch). Reload songs after 400ms of no typing.
        _searchDebounceCts?.Cancel();
        _searchDebounceCts = new CancellationTokenSource();
        var cts = _searchDebounceCts;
        _ = Task.Run(async () =>
        {
            try
            {
                await Task.Delay(400, cts.Token);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            if (cts.IsCancellationRequested) return;
            await Avalonia.Threading.Dispatcher.UIThread.InvokeAsync(async () =>
            {
                if (SelectedTab != "Songs") return;
                await LoadSongsForCategoryAsync(SelectedCategoryItem?.Name, string.IsNullOrWhiteSpace(value) ? null : value.Trim());
            });
        });
    }

    partial void OnCategoriesLoadErrorChanged(string? value)
    {
        OnPropertyChanged(nameof(ShowCategoriesError));
        OnPropertyChanged(nameof(ShowCategoriesList));
    }
    partial void OnSongsLoadErrorChanged(string? value)
    {
        OnPropertyChanged(nameof(ShowSongsError));
        OnPropertyChanged(nameof(ShowSongsList));
        NotifySongsContentVisibility();
    }

    partial void OnIsSongsLoadingChanged(bool value) => NotifySongsContentVisibility();

    partial void OnSelectedSortFieldChanged(string value) => ApplySort();
    partial void OnSortAscendingChanged(bool value)
    {
        OnPropertyChanged(nameof(SortDirectionIcon));
        OnPropertyChanged(nameof(SortDirectionToolTip));
        ApplySort();
    }

    private void ApplySort()
    {
        if (Songs.Count == 0) return;
        var field = SelectedSortField ?? "Performer";
        var asc = SortAscending;
        var list = Songs.Where(s => s != null).ToList();
        if (list.Count == 0) return;
        list.Sort((a, b) =>
        {
            if (a == null) return b == null ? 0 : 1;
            if (b == null) return -1;
            int c = 0;
            switch (field)
            {
                case "Performer": c = string.Compare(a.Performer, b.Performer, StringComparison.OrdinalIgnoreCase); break;
                case "Title": c = string.Compare(a.Title, b.Title, StringComparison.OrdinalIgnoreCase); break;
                case "Length": c = a.LengthMs.CompareTo(b.LengthMs); break;
                case "Modify": c = string.Compare(a.LastModified, b.LastModified, StringComparison.OrdinalIgnoreCase); break;
                case "Intro": c = string.Compare(a.Intro, b.Intro, StringComparison.OrdinalIgnoreCase); break;
                case "Loop": c = string.Compare(a.Loop, b.Loop, StringComparison.OrdinalIgnoreCase); break;
                case "Teaser": c = string.Compare(a.Teaser, b.Teaser, StringComparison.OrdinalIgnoreCase); break;
                case "Bpm": c = string.Compare(a.Bpm, b.Bpm, StringComparison.OrdinalIgnoreCase); break;
                default: c = string.Compare(a.Performer, b.Performer, StringComparison.OrdinalIgnoreCase); break;
            }
            return asc ? c : -c;
        });
        var selected = SelectedSong;
        Songs.Clear();
        foreach (var s in list)
            Songs.Add(s);
        SelectedSong = selected;
    }

    partial void OnSelectedSongChanged(SongItem? value)
    {
        if (value == null)
        {
            ClearDetailFields();
            OnPropertyChanged(nameof(CanOpenMAMWithSelectedSong));
            return;
        }
        DetailPerformer = value.Performer;
        DetailTitle = value.Title;
        DetailRecordTimestamp = value.LastModified;
        DetailLogEntries.Clear();
        if (!string.IsNullOrWhiteSpace(value.LastModified))
            DetailLogEntries.Add(value.LastModified);
        DetailDurationLong = "";
        _ = LoadDetailForSongAsync(value.Id);
        OnPropertyChanged(nameof(CanOpenMAMWithSelectedSong));
    }

    private void ClearDetailFields()
    {
        DetailPerformer = "";
        DetailTitle = "";
        DetailYear = "";
        DetailVersion = "";
        DetailShortInfo = "";
        DetailAuthor = "";
        DetailPublisher = "";
        DetailCategory = "";
        DetailStyle = "";
        DetailTempo = "";
        DetailLanguage = "";
        DetailIntro = "";
        DetailAgeRating = "";
        DetailMttv = "";
        DetailOrigin = "";
        DetailDurationLong = "";
        DetailRecordTimestamp = "";
        DetailJingleTitle = "";
        DetailJingleLength = "";
        DetailJingleDurationLong = "";
        DetailJingleModified = "";
        DetailJingleIntro = "";
        DetailCLXTitle = "";
        DetailCLXDurationLong = "";
        DetailCLXOpener = "";
        DetailCLXBedLoop = "";
        DetailCLXVish = "";
        DetailCLXCloser = "";
        DetailVoiceTitle = "";
        DetailVoiceDurationLong = "";
        DetailLogEntries.Clear();
    }

    private async Task LoadDetailForSongAsync(long songId)
    {
        if (_songDetailCache.TryGetValue(songId, out var cachedDetail))
        {
            ApplySongDetail(cachedDetail);
            return;
        }
        if (CacheService.CacheExists(CacheService.CacheType.SongDetails))
        {
            var diskCache = await CacheService.LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheService.CacheType.SongDetails);
            if (diskCache != null && diskCache.TryGetValue(songId, out var fromDisk))
            {
                _songDetailCache[songId] = fromDisk;
                ApplySongDetail(fromDisk);
                return;
            }
        }
        var detail = await D42DataService.LoadSongDetailAsync(songId);
        if (detail == null) return;
        _songDetailCache[songId] = detail;
        ApplySongDetail(detail);
    }

    private void ApplySongDetail(SongDetailDto detail)
    {
        DetailYear = detail.Year;
        DetailVersion = detail.Version;
        DetailShortInfo = detail.ShortInfo;
        DetailAuthor = detail.Author;
        DetailPublisher = detail.Publisher;
        DetailCategory = detail.Category;
        DetailStyle = detail.Style;
        DetailTempo = detail.TempoDisplay;
        DetailLanguage = detail.Language;
        DetailIntro = detail.Intro;
        DetailAgeRating = detail.AgeRating;
        DetailMttv = detail.Mttv;
        DetailOrigin = detail.Origin;
        DetailRecordTimestamp = detail.LastModified;
    }
}

public class CategoryItem
{
    public string Name { get; }
    public bool IsSelected { get; }

    public CategoryItem(string name, bool isSelected)
    {
        Name = name;
        IsSelected = isSelected;
    }
}

/// <summary>List-panel only. Detail loaded separately via LoadSongDetailAsync.</summary>
public class SongItem
{
    public long Id { get; }
    public string Performer { get; }
    public string Title { get; }
    public string Length { get; }
    public long LengthMs { get; }
    public string LastModified { get; }
    public string Intro { get; }
    public string Loop { get; }
    public string Teaser { get; }
    public string Bpm { get; }
    public string Valid { get; }

    public string PerformerTitleLine => string.IsNullOrWhiteSpace(Performer) ? Title : $"{Performer} - {Title}";

    public string LengthAndModifiedLine => string.IsNullOrWhiteSpace(LastModified)
        ? Length
        : $"{Length}  Last modified: {LastModified}";

    public SongItem(long id, string performer, string title, string length, long lengthMs, string lastModified, string intro, string loop, string teaser, string bpm)
    {
        Id = id;
        Performer = performer ?? "";
        Title = title ?? "";
        Length = length ?? "--:--";
        LengthMs = lengthMs;
        LastModified = lastModified ?? "";
        Intro = intro ?? "--";
        Loop = loop ?? "";
        Teaser = teaser ?? "";
        Bpm = bpm ?? "";
        Valid = "Valid";
    }
}

/// <summary>Left-panel folder for Wavs tab (display name + full path).</summary>
public class WavFolderItem
{
    public string Name { get; }
    public string FullPath { get; }

    public WavFolderItem(string name, string fullPath)
    {
        Name = name ?? "";
        FullPath = fullPath ?? "";
    }
}

/// <summary>Left-panel jingle category (Id = null for "Total", else group id).</summary>
public class JingleCategoryItem
{
    public long? Id { get; }
    public string Name { get; }

    public JingleCategoryItem(long? id, string name)
    {
        Id = id;
        Name = name ?? "";
    }
}

/// <summary>Left-panel CLX category (All stations, All CLX, or signal group id).</summary>
public class CLXCategoryItem
{
    public long Id { get; }
    public string Name { get; }

    public CLXCategoryItem(long id, string name)
    {
        Id = id;
        Name = name ?? "";
    }
}

/// <summary>Center-panel item for CLX tab.</summary>
public class CLXItem
{
    public long Id { get; }
    public string Title { get; }
    public string Length { get; }
    public long LengthMs { get; }
    public string LastModified { get; }

    public string LengthAndModifiedLine => string.IsNullOrWhiteSpace(LastModified)
        ? Length
        : $"{Length}  Last modified: {LastModified}";

    public CLXItem(long id, string title, string length, long lengthMs, string lastModified)
    {
        Id = id;
        Title = title ?? "";
        Length = length ?? "--:--";
        LengthMs = lengthMs;
        LastModified = lastModified ?? "";
    }
}

/// <summary>Left-panel Voice category (All stations, All voices, or signal group id).</summary>
public class VoiceCategoryItem
{
    public long Id { get; }
    public string Name { get; }

    public VoiceCategoryItem(long id, string name)
    {
        Id = id;
        Name = name ?? "";
    }
}

/// <summary>Center-panel item for Voice tab.</summary>
public class VoiceItem
{
    public long Id { get; }
    public string Title { get; }
    public string Length { get; }
    public long LengthMs { get; }
    public string LastModified { get; }
    public string AudioFormat { get; }
    public string State { get; }

    public string LengthAndModifiedLine => string.IsNullOrWhiteSpace(LastModified)
        ? Length
        : $"{Length}  Last modified: {LastModified}";

    public VoiceItem(long id, string title, string length, long lengthMs, string lastModified, string audioFormat = "", string state = "Valid")
    {
        Id = id;
        Title = title ?? "";
        Length = length ?? "--:--";
        LengthMs = lengthMs;
        LastModified = lastModified ?? "";
        AudioFormat = audioFormat ?? "";
        State = state ?? "Valid";
    }
}

/// <summary>Left-panel option for Info tab (Playlist info, Empty buffer, SwitchOut command, Internet stream).</summary>
public class InfoItem
{
    public string Key { get; }
    public string Name { get; }

    public InfoItem(string key, string name)
    {
        Key = key ?? "";
        Name = name ?? "";
    }
}

/// <summary>Center-panel item for Jingles tab.</summary>
public class JingleItem
{
    public long Id { get; }
    public string Title { get; }
    public string Length { get; }
    public long LengthMs { get; }
    public string LastModified { get; }
    public string Intro { get; }

    public string LengthAndModifiedLine => string.IsNullOrWhiteSpace(LastModified)
        ? Length
        : $"{Length}  Last modified: {LastModified}";

    public JingleItem(long id, string title, string length, long lengthMs, string lastModified, string intro)
    {
        Id = id;
        Title = title ?? "";
        Length = length ?? "--:--";
        LengthMs = lengthMs;
        LastModified = lastModified ?? "";
        Intro = intro ?? "00";
    }
}

/// <summary>Center-panel item for Wavs tab: one .wav file.</summary>
public class WavItem
{
    public string FileName { get; }
    public string FullPath { get; }
    public string Length { get; }
    public long LengthMs { get; }
    public string LastModified { get; }
    public string AudioFormat { get; }

    public string LengthAndModifiedLine => string.IsNullOrWhiteSpace(LastModified)
        ? Length
        : $"{Length}  Last modified: {LastModified}";

    public WavItem(string fileName, string fullPath, string length, long lengthMs, string lastModified, string audioFormat = "")
    {
        FileName = fileName ?? "";
        FullPath = fullPath ?? "";
        Length = length ?? "--:--";
        LengthMs = lengthMs;
        LastModified = lastModified ?? "";
        AudioFormat = audioFormat ?? "";
    }
}
