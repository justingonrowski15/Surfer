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

    public ObservableCollection<PlaylistEditorDataService.PlaylistRow> Rows { get; } = new();
    private List<PlaylistEditorDataService.PlaylistRow> _rowsList = new();

    [ObservableProperty]
    private PlaylistEditorDataService.PlaylistRow? _selectedRow;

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

    /// <summary>Core: getPlaylistWhere – compute next row index for hour boundary.</summary>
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
    }
}
