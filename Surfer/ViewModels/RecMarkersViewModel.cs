using System;
using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

public class MarkerItem
{
    public int Index { get; set; }
    public string Time { get; set; } = string.Empty;
}

public partial class RecMarkersViewModel : ViewModelBase
{
    public ObservableCollection<MarkerItem> Markers { get; } = new();

    public RecMarkersViewModel(RecPanelViewModel? _ = null)
    {
        LoadMarkers();
    }

    public void LoadMarkers()
    {
        Markers.Clear();
        var list = RecEditorService.Markers;
        for (var i = 0; i < list.Count; i++)
            Markers.Add(new MarkerItem { Index = i, Time = AudioPlaybackService.FormatTime(list[i]) });
    }

    [RelayCommand]
    private void RemoveMarker(object? parameter)
    {
        if (parameter is not int index) return;
        var (ok, _) = RecEditorService.RemoveMarker(index);
        if (ok)
            LoadMarkers();
    }

    [RelayCommand]
    private void SeekToMarker(object? parameter)
    {
        if (parameter is not int index) return;
        RecEditorService.SeekToMarker(index);
    }
}
