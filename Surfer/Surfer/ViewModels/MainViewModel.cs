using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

public partial class MainViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _stationName = "Rádió M - Miskolc";

    [ObservableProperty]
    private bool _isOnAir;

    [ObservableProperty]
    private string _selectedTab = "Songs";

    /// <summary>When true, the three main panels (category, song list, details) are visible. SB is a check/toggle button.</summary>
    [ObservableProperty]
    private bool _isSBChecked = true;

    /// <summary>Selected mode in the top button group: "FAD", "REC", or "CART" (radio group).</summary>
    [ObservableProperty]
    private string _selectedTopButton = "FAD";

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

    /// <summary>Activity log entries (e.g. last modified timestamps) for the right column.</summary>
    public ObservableCollection<string> DetailLogEntries { get; } = new();

    /// <summary>Record timestamp shown below előadó/dal buttons.</summary>
    [ObservableProperty]
    private string _detailRecordTimestamp = string.Empty;

    public MainViewModel()
    {
        // No sample data; data is loaded from d42Database in LoadDataAsync().
    }

    /// <summary>Reconnect and reload data from d42Database. Shown as Reload button when load fails.</summary>
    [RelayCommand]
    private async Task ReloadDataAsync()
    {
        await LoadDataAsync();
    }

    /// <summary>Set the selected top button (FAD, REC, CART) for the radio group.</summary>
    [RelayCommand]
    private void SelectTopButton(string key)
    {
        if (key is "FAD" or "REC" or "CART")
            SelectedTopButton = key;
    }

    /// <summary>Toggle sort direction (ascending ↔ descending) and re-sort the song list.</summary>
    [RelayCommand]
    private void ToggleSortDirection()
    {
        SortAscending = !SortAscending;
    }

    /// <summary>Load categories and songs from d42Database. Call when main window is shown.</summary>
    public async Task LoadDataAsync()
    {
        CategoriesLoadError = null;
        SongsLoadError = null;
        Categories.Clear();
        Songs.Clear();
        SelectedSong = null;
        ListTitle = string.Empty;

        var (categories, catError) = await D42DataService.LoadCategoriesAsync();
        if (catError != null)
        {
            CategoriesLoadError = "failed db connect for getting categories";
            SongsLoadError = "failed db connect for getting song list";
            return;
        }
        Categories.Add(new CategoryItem("All song", false));
        foreach (var c in categories)
        {
            if (!string.Equals(c.Name, "All song", StringComparison.OrdinalIgnoreCase))
                Categories.Add(c);
        }
        SelectedCategoryItem = Categories.Count > 0 ? Categories[0] : null;
        SelectedCategory = SelectedCategoryItem?.Name ?? string.Empty;

        // Load all songs for initial "All song" selection
        await LoadSongsForCategoryAsync(SelectedCategoryItem?.Name);
    }

    /// <summary>Load song list from t42Song filtered by category (cat.title). Called when category selection changes.</summary>
    private async Task LoadSongsForCategoryAsync(string? categoryName)
    {
        Songs.Clear();
        SelectedSong = null;
        SongsLoadError = null;
        IsSongsLoading = true;
        NotifySongsContentVisibility();
        try
        {
            var filter = string.IsNullOrWhiteSpace(categoryName) || string.Equals(categoryName, "All song", StringComparison.OrdinalIgnoreCase)
                ? null
                : categoryName;
            var (songs, songsError) = await D42DataService.LoadSongsAsync(categoryName: filter);
            if (songsError != null)
            {
                SongsLoadError = songsError;
                ListTitle = "0 items";
                return;
            }
            foreach (var s in songs)
                Songs.Add(s);
            ApplySort();
            if (Songs.Count > 0)
                SelectedSong = Songs[0];
            var label = string.IsNullOrWhiteSpace(filter) || filter == "All song" ? "All song" : filter;
            ListTitle = $"All radios / {label} ({Songs.Count} items)";
        }
        finally
        {
            IsSongsLoading = false;
            NotifySongsContentVisibility();
        }
    }

    private void NotifySongsContentVisibility()
    {
        OnPropertyChanged(nameof(ShowSongsListContent));
        OnPropertyChanged(nameof(ShowSongsErrorContent));
    }

    partial void OnSelectedCategoryItemChanged(CategoryItem? value)
    {
        SelectedCategory = value?.Name ?? string.Empty;
        _ = LoadSongsForCategoryAsync(value?.Name);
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
        var list = Songs.ToList();
        list.Sort((a, b) =>
        {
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
            DetailRecordTimestamp = "";
            DetailLogEntries.Clear();
            return;
        }
        DetailPerformer = value.Performer;
        DetailTitle = value.Title;
        DetailRecordTimestamp = value.LastModified;
        DetailLogEntries.Clear();
        if (!string.IsNullOrWhiteSpace(value.LastModified))
            DetailLogEntries.Add(value.LastModified);
        _ = LoadDetailForSongAsync(value.Id);
    }

    private async Task LoadDetailForSongAsync(long songId)
    {
        var detail = await D42DataService.LoadSongDetailAsync(songId);
        if (detail == null) return;
        DetailYear = detail.Year;
        DetailVersion = detail.Version;
        DetailShortInfo = detail.ShortInfo;
        DetailAuthor = detail.Author;
        DetailPublisher = detail.Publisher;
        DetailCategory = detail.Category;
        DetailStyle = detail.Style;
        DetailTempo = detail.TempoDisplay;
        DetailLanguage = detail.Language;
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
