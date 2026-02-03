using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// SwitchOut / Copy (Core: ModSwitchOutCopy – SetRadioArray, ProcessCopyAdDispoAndFiles).
/// </summary>
public partial class SwitchOutViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "SwitchOut / Copy";

    [ObservableProperty]
    private string _statusMessage = "Load radios and run copy/dispo to create paths.";

    [ObservableProperty]
    private string _basePath = "";

    [ObservableProperty]
    private string? _lastError;

    public ObservableCollection<SwitchOutDataService.RadioItem> Radios { get; } = new();

    [ObservableProperty]
    private SwitchOutDataService.RadioItem? _selectedRadio;

    [RelayCommand]
    private void LoadRadios()
    {
        Radios.Clear();
        LastError = null;
        var (radios, error) = SwitchOutDataService.GetRadioList();
        foreach (var r in radios)
            Radios.Add(r);
        if (error != null) LastError = error;
        StatusMessage = radios.Count > 0 ? $"{radios.Count} radio(s) loaded." : "No radios (d42Structure.strRadios missing or empty).";
    }

    [RelayCommand]
    private void RunCopyDispo()
    {
        if (SelectedRadio == null)
        {
            StatusMessage = "Select a radio first.";
            return;
        }
        var targetPath = !string.IsNullOrWhiteSpace(SelectedRadio.Path) ? SelectedRadio.Path : BasePath;
        var (ok, err) = SwitchOutDataService.ProcessCopyDispo(SelectedRadio.RadioId, SelectedRadio.ShortTitle, targetPath);
        if (ok)
        {
            SwitchOutDataService.SaveRadioPaths(Radios);
            StatusMessage = $"Copy/dispo completed for {SelectedRadio.Title}.";
        }
        else
        {
            LastError = err;
            StatusMessage = "Copy/dispo failed.";
        }
    }

    /// <summary>Save current grid paths to INI without running copy.</summary>
    [RelayCommand]
    private void SavePaths()
    {
        SwitchOutDataService.SaveRadioPaths(Radios);
        StatusMessage = "Paths saved.";
    }
}
