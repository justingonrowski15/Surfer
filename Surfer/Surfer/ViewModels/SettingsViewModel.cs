using System;
using System.Collections.Generic;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// ViewModel for Settings window (Core-style ComSettings / ComSettings_Player).
/// Uses I18nService for captions when available.
/// </summary>
public partial class SettingsViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _applicationPath = string.Empty;

    [ObservableProperty]
    private string _commonPath = string.Empty;

    [ObservableProperty]
    private string _localSettingsPath = string.Empty;

    [ObservableProperty]
    private string _localLogPath = string.Empty;

    [ObservableProperty]
    private int _soundBrowserFontSize = 10;

    [ObservableProperty]
    private int _soundBuffer = 1000;

    [ObservableProperty]
    private int _stationNumber = 1;

    [ObservableProperty]
    private string _playerIniPath = string.Empty;

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    [ObservableProperty]
    private int _languageIndex = 1; // 0 = Hungarian, 1 = English

    public IReadOnlyList<string> LanguageOptions { get; } = new[] { "Magyar", "English" };

    public SettingsViewModel()
    {
        LoadFromConfig();
    }

    private void LoadFromConfig()
    {
        LanguageIndex = I18nService.LanguageIndex;
        ApplicationPath = ConfigGlobals.DefApplicationPath;
        CommonPath = ConfigGlobals.DefCommonPath;
        LocalSettingsPath = SettingsService.DefLocalSettingsPath;
        LocalLogPath = SettingsService.DefLocalLogPath;
        SoundBrowserFontSize = SurferOwnDefinitions.DefSoundBrowserFontSize;
        SoundBuffer = SurferOwnDefinitions.DefSoundBuffer;
        StationNumber = 1;
        PlayerIniPath = ConfigService.GetPlayerStationIniPath(StationNumber);
        SettingsService.CheckStationSettings(StationNumber);
    }

    [RelayCommand]
    private void Save()
    {
        try
        {
            I18nService.LanguageIndex = LanguageIndex;
            ConfigService.WriteIni(ConfigService.CommonIniPath, "App", "Language", LanguageIndex.ToString());
            ConfigService.WriteIni(ConfigService.CommonIniPath, "App", "Path", ApplicationPath);
            ConfigService.WriteIni(ConfigService.CommonIniPath, "App", "CommonPath", CommonPath);
            ConfigGlobals.DefApplicationPath = ApplicationPath;
            ConfigGlobals.DefCommonPath = CommonPath;
            SurferOwnDefinitions.DefSoundBrowserFontSize = SoundBrowserFontSize;
            SurferOwnDefinitions.DefSoundBuffer = SoundBuffer;
            SettingsService.CheckStationSettings(StationNumber);
            PlayerIniPath = ConfigService.GetPlayerStationIniPath(StationNumber);
            StatusMessage = "Settings saved.";
        }
        catch (Exception ex)
        {
            StatusMessage = "Error: " + ex.Message;
            SoundBrowserErrorLog.ErrorLogWrite("SETTINGS", ex.Message);
        }
    }

    [RelayCommand]
    private void Reload()
    {
        ConfigService.ReadIniStartup();
        LoadFromConfig();
        StatusMessage = "Reloaded from config.";
    }
}
