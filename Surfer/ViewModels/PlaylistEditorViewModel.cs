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
/// Playlist Editor (Core: ComEvents_PlaylistEditor, Playflex_getPlaylistWhere). Grid, where-clause, layout.
/// </summary>
public partial class PlaylistEditorViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Playlist Editor";

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    [ObservableProperty]
    private string _whereClause = string.Empty;

    [ObservableProperty]
    private string _selectedHourText = "0";

    private int SelectedHour => Surfer.Services.SurferOwnFunctions.CheckNumeric(SelectedHourText);

    [ObservableProperty]
    private bool _trimOverflow = false;

    [ObservableProperty]
    private bool _isLoading;

    [ObservableProperty]
    private string? _loadError;

    /// <summary>When set, grid shows only rows for this hour. Empty = show all.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsFilterActive))]
    private string _filterHourText = string.Empty;

    /// <summary>Find position: hour input.</summary>
    [ObservableProperty]
    private string _findHourText = string.Empty;

    /// <summary>Find position: item id input.</summary>
    [ObservableProperty]
    private string _findItemIdText = string.Empty;

    /// <summary>Find position: type d (song) or s (jingle).</summary>
    [ObservableProperty]
    private string _findTypeText = "d";

    public IReadOnlyList<string> FindTypeOptions { get; } = new[] { "d", "s" };

    public ObservableCollection<PlaylistEditorDataService.PlaylistRow> Rows { get; } = new();
    private List<PlaylistEditorDataService.PlaylistRow> _rowsList = new();

    [ObservableProperty]
    private PlaylistEditorDataService.PlaylistRow? _selectedRow;

    public bool IsFilterActive => !string.IsNullOrWhiteSpace(FilterHourText);

    public PlaylistEditorViewModel()
    {
        StatusMessage = "Load playlist to see rows. Use Where clause to filter (e.g. Hour = 8).";
    }

    [RelayCommand]
    private async Task LoadAsync()
    {
        IsLoading = true;
        LoadError = null;
        StatusMessage = "Loading...";
        Rows.Clear();
        _rowsList.Clear();
        FilterHourText = string.Empty;
        try
        {
            var (rows, error) = await PlaylistEditorDataService.LoadPlaylistRowsAsync();
            _rowsList = rows.ToList();
            foreach (var r in _rowsList)
                Rows.Add(r);
            if (error != null)
                LoadError = error;
            else if (_rowsList.Count == 0)
                StatusMessage = "No playlist data (empty or d42Playlist not configured).";
            else
                StatusMessage = $"{_rowsList.Count} row(s) loaded.";
        }
        catch (Exception ex)
        {
            LoadError = ex.Message;
            StatusMessage = "Load failed.";
            SoundBrowserErrorLog.ErrorLogWrite("PLAYLIST", ex.Message);
        }
        finally
        {
            IsLoading = false;
        }
    }

    /// <summary>Core: getPlaylistWhere – compute next row index for hour boundary; then select that row in the grid.</summary>
    [RelayCommand]
    private void ComputeWhereResult()
    {
        if (_rowsList.Count == 0 || SelectedRow == null)
        {
            WhereClause = "Select a row and ensure playlist is loaded.";
            return;
        }
        int idx = _rowsList.IndexOf(SelectedRow);
        if (idx < 0) idx = 0;
        int result = PlaylistEditorDataService.GetPlaylistWhere(_rowsList, idx, SelectedHour, TrimOverflow);
        WhereClause = $"GetPlaylistWhere(row={idx}, hour={SelectedHour}, trimOverflow={TrimOverflow}) => {result}";
        StatusMessage = result >= 0 && result < _rowsList.Count
            ? $"Result row index {result}. Row selected."
            : $"Result row index {result}.";
        if (result >= 0 && result < _rowsList.Count)
        {
            var targetRow = _rowsList[result];
            SelectedRow = targetRow;
        }
    }

    /// <summary>Filter grid to show only rows for the given hour. Uses full list; filter applies to display.</summary>
    [RelayCommand]
    private void ApplyFilter()
    {
        int hour = Surfer.Services.SurferOwnFunctions.CheckNumeric(FilterHourText);
        Rows.Clear();
        if (hour < 0 || hour > 23)
        {
            foreach (var r in _rowsList)
                Rows.Add(r);
            StatusMessage = "Filter cleared (invalid hour). Showing all rows.";
            return;
        }
        foreach (var r in _rowsList.Where(r => r.Hour == hour))
            Rows.Add(r);
        StatusMessage = Rows.Count > 0 ? $"Showing {Rows.Count} row(s) for hour {hour}." : $"No rows for hour {hour}.";
    }

    /// <summary>Clear hour filter and show all rows.</summary>
    [RelayCommand]
    private void ClearFilter()
    {
        FilterHourText = string.Empty;
        Rows.Clear();
        foreach (var r in _rowsList)
            Rows.Add(r);
        StatusMessage = $"{_rowsList.Count} row(s) loaded.";
    }

    /// <summary>Core: getPositionInTemplate – find row index by hour + item id + type (d/s); select that row.</summary>
    [RelayCommand]
    private void FindPosition()
    {
        if (_rowsList.Count == 0)
        {
            WhereClause = "Load playlist first.";
            return;
        }
        int hour = Surfer.Services.SurferOwnFunctions.CheckNumeric(FindHourText);
        int itemId = Surfer.Services.SurferOwnFunctions.CheckNumeric(FindItemIdText);
        string typeFlag = string.IsNullOrWhiteSpace(FindTypeText) ? "d" : FindTypeText.Trim().ToLowerInvariant().Substring(0, 1);
        int result = PlaylistEditorDataService.GetPositionInTemplate(_rowsList, typeFlag, hour, itemId);
        WhereClause = $"GetPositionInTemplate(hour={hour}, itemId={itemId}, type={typeFlag}) => {result}";
        StatusMessage = result >= 0 ? $"Found at row index {result}. Row selected." : "Not found.";
        if (result >= 0 && result < _rowsList.Count)
            SelectedRow = _rowsList[result];
    }
}
