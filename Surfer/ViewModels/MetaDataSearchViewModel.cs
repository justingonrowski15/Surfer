using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// Advanced MetaData Search Form (Core: 42MetaDataSearchForm, modComDB_MetaData_SearchForm).
/// Search type D (Songs) with criteria: Category, Title, Version, Performer, Year range, Record date range, Short info.
/// Uses I18nService for captions; subscribes to LanguageChanged so UI follows main app language.
/// </summary>
public partial class MetaDataSearchViewModel : ViewModelBase
{
    private readonly Action<IReadOnlyList<SongItem>>? _onSearchApplied;

    [ObservableProperty]
    private string _title = "MetaData Search";

    [ObservableProperty]
    private string _statusMessage = "Search songs by metadata criteria. Select filters and click Search.";

    [ObservableProperty]
    private bool _isSearching;

    /// <summary>Category dropdown items (ID, Title). Core: cboMetaData_07_MainGroup_Song.</summary>
    public ObservableCollection<MetaDataSearchDataService.IdTitleItem> CategoryItems { get; } = new();

    /// <summary>Performer dropdown items. Core: cboMetaData_00_Performer(1..3).</summary>
    public ObservableCollection<MetaDataSearchDataService.IdTitleItem> PerformerItems { get; } = new();

    [ObservableProperty]
    private MetaDataSearchDataService.IdTitleItem? _selectedCategory;

    [ObservableProperty]
    private MetaDataSearchDataService.IdTitleItem? _selectedPerformer;

    [ObservableProperty]
    private string _searchTitle = string.Empty;

    [ObservableProperty]
    private string _searchVersion = string.Empty;

    [ObservableProperty]
    private string _searchShortInfo = string.Empty;

    [ObservableProperty]
    private string _yearFromText = string.Empty;

    [ObservableProperty]
    private string _yearToText = string.Empty;

    /// <summary>When true, Record date range is included in search. Core: chkMetaData_03_RecordDate.</summary>
    [ObservableProperty]
    private bool _useRecordDate;

    /// <summary>Record date from. Avalonia DatePicker uses DateTimeOffset?, so we bind this and convert for search.</summary>
    [ObservableProperty]
    private DateTimeOffset? _recordDateFrom;

    [ObservableProperty]
    private DateTimeOffset? _recordDateTo;

    public ObservableCollection<SongItem> SearchResults { get; } = new();

    public MetaDataSearchViewModel(Action<IReadOnlyList<SongItem>>? onSearchApplied = null)
    {
        _onSearchApplied = onSearchApplied;
        var today = DateTimeOffset.Now.Date;
        RecordDateFrom = today;
        RecordDateTo = today;
        I18nService.LanguageChanged += (_, _) => RefreshCaptions();
        RefreshCaptions();
    }

    private void RefreshCaptions()
    {
        Title = I18nService.GetCaption("MetaDataSearch.Title");
        StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusDefault");
        OnPropertyChanged(nameof(CaptionSearchFilters));
        OnPropertyChanged(nameof(CaptionCategory));
        OnPropertyChanged(nameof(CaptionPerformer));
        OnPropertyChanged(nameof(CaptionTitle));
        OnPropertyChanged(nameof(CaptionVersion));
        OnPropertyChanged(nameof(CaptionShortInfo));
        OnPropertyChanged(nameof(CaptionYearRange));
        OnPropertyChanged(nameof(CaptionYearFrom));
        OnPropertyChanged(nameof(CaptionYearTo));
        OnPropertyChanged(nameof(CaptionRecordDate));
        OnPropertyChanged(nameof(CaptionUseRecordDate));
        OnPropertyChanged(nameof(CaptionContains));
        OnPropertyChanged(nameof(CaptionSearch));
        OnPropertyChanged(nameof(CaptionClear));
        OnPropertyChanged(nameof(CaptionResultPerformer));
        OnPropertyChanged(nameof(CaptionResultTitle));
        OnPropertyChanged(nameof(CaptionResultLength));
        OnPropertyChanged(nameof(CaptionResultModified));
    }

    public string CaptionSearchFilters => I18nService.GetCaption("MetaDataSearch.SearchFilters");
    public string CaptionCategory => I18nService.GetCaption("MetaDataSearch.Category");
    public string CaptionPerformer => I18nService.GetCaption("MetaDataSearch.Performer");
    public string CaptionTitle => I18nService.GetCaption("MetaDataSearch.TitleLabel");
    public string CaptionVersion => I18nService.GetCaption("MetaDataSearch.Version");
    public string CaptionShortInfo => I18nService.GetCaption("MetaDataSearch.ShortInfo");
    public string CaptionYearRange => I18nService.GetCaption("MetaDataSearch.YearRange");
    public string CaptionYearFrom => I18nService.GetCaption("MetaDataSearch.YearFrom");
    public string CaptionYearTo => I18nService.GetCaption("MetaDataSearch.YearTo");
    public string CaptionRecordDate => I18nService.GetCaption("MetaDataSearch.RecordDate");
    public string CaptionUseRecordDate => I18nService.GetCaption("MetaDataSearch.UseRecordDate");
    public string CaptionContains => I18nService.GetCaption("MetaDataSearch.Contains");
    public string CaptionSearch => I18nService.GetCaption("MetaDataSearch.Search");
    public string CaptionClear => I18nService.GetCaption("MetaDataSearch.Clear");
    public string CaptionResultPerformer => I18nService.GetCaption("MetaDataSearch.ResultPerformer");
    public string CaptionResultTitle => I18nService.GetCaption("MetaDataSearch.ResultTitle");
    public string CaptionResultLength => I18nService.GetCaption("MetaDataSearch.ResultLength");
    public string CaptionResultModified => I18nService.GetCaption("MetaDataSearch.ResultModified");

    /// <summary>Load dropdown data. Call when window opens.</summary>
    public async Task LoadDropdownsAsync()
    {
        try
        {
            var categories = await MetaDataSearchDataService.LoadSongCategoriesForSearchAsync().ConfigureAwait(true);
            var performers = await MetaDataSearchDataService.LoadPerformersForSearchAsync().ConfigureAwait(true);

            CategoryItems.Clear();
            PerformerItems.Clear();
            foreach (var c in categories)
                CategoryItems.Add(c);
            foreach (var p in performers)
                PerformerItems.Add(p);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetaDataSearch LoadDropdowns: {ex.Message}");
            StatusMessage = "Could not load filter options. Search may still work with text fields.";
        }
    }

    [RelayCommand]
    private async Task SearchAsync()
    {
        int? yearFrom = int.TryParse(YearFromText?.Trim(), out var yf) ? yf : null;
        int? yearTo = int.TryParse(YearToText?.Trim(), out var yt) ? yt : null;

        var criteria = new MetaDataSearchDataService.SongSearchCriteria
        {
            CategoryId = SelectedCategory?.Id,
            Title = string.IsNullOrWhiteSpace(SearchTitle) ? null : SearchTitle.Trim(),
            Version = string.IsNullOrWhiteSpace(SearchVersion) ? null : SearchVersion.Trim(),
            PerformerId = SelectedPerformer?.Id,
            YearFrom = yearFrom,
            YearTo = yearTo,
            UseRecordDate = UseRecordDate,
            RecordDateFrom = UseRecordDate ? RecordDateFrom?.DateTime : null,
            RecordDateTo = UseRecordDate ? RecordDateTo?.DateTime : null,
            ShortInfo = string.IsNullOrWhiteSpace(SearchShortInfo) ? null : SearchShortInfo.Trim()
        };

        if (criteria.IsEmpty)
        {
            StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusSetFilter");
            return;
        }

        IsSearching = true;
        StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusSearching");
        try
        {
            var (songs, error) = await MetaDataSearchDataService.SearchSongsAsync(criteria).ConfigureAwait(true);
            SearchResults.Clear();
            foreach (var s in songs)
                SearchResults.Add(s);

            if (error != null)
                StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusError");
            else
                StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusFound", SearchResults.Count.ToString());

            if (error == null)
                _onSearchApplied?.Invoke(songs);
        }
        catch (Exception ex)
        {
            SearchResults.Clear();
            StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusError");
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetaDataSearch: {ex.Message}");
        }
        finally
        {
            IsSearching = false;
        }
    }

    [RelayCommand]
    private void ClearFilters()
    {
        SelectedCategory = null;
        SelectedPerformer = null;
        SearchTitle = string.Empty;
        SearchVersion = string.Empty;
        SearchShortInfo = string.Empty;
        YearFromText = string.Empty;
        YearToText = string.Empty;
        var today = DateTimeOffset.Now.Date;
        RecordDateFrom = today;
        RecordDateTo = today;
        SearchResults.Clear();
        StatusMessage = I18nService.GetCaption("MetaDataSearch.StatusCleared");
    }
}
