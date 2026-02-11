using System;
using System.Collections.Generic;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// ViewModel for Login Settings dialog (language and database configuration).
/// </summary>
public partial class LoginSettingsViewModel : ViewModelBase
{
    [ObservableProperty]
    private int _languageIndex = 1; // 0 = Hungarian, 1 = English

    [ObservableProperty]
    private string _mssqlServer = "localhost";

    [ObservableProperty]
    private string _mssqlUser = "SA";

    [ObservableProperty]
    private string _mssqlPassword = string.Empty;

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    public IReadOnlyList<string> LanguageOptions { get; } = new[] { "Magyar", "English" };

    public LoginSettingsViewModel()
    {
        LoadFromConfig();
    }

    private void LoadFromConfig()
    {
        // Load language setting
        LanguageIndex = I18nService.LanguageIndex;

        // Load database connection settings (use current values from DatabaseService as defaults)
        var currentServer = DatabaseService.MssqlServer;
        var currentUser = DatabaseService.MssqlUser;
        var currentPassword = DatabaseService.MssqlPassword;
        
        MssqlServer = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "Server", currentServer);
        MssqlUser = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "User", currentUser);
        MssqlPassword = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "Password", currentPassword);
    }

    [RelayCommand]
    private void Save()
    {
        try
        {
            // Save language setting
            I18nService.LanguageIndex = LanguageIndex;
            ConfigService.WriteIni(ConfigService.CommonIniPath, "App", "Language", LanguageIndex.ToString());

            // Save database connection settings
            ConfigService.WriteIni(ConfigService.SurferIniPath, "Database", "Server", MssqlServer);
            ConfigService.WriteIni(ConfigService.SurferIniPath, "Database", "User", MssqlUser);
            ConfigService.WriteIni(ConfigService.SurferIniPath, "Database", "Password", MssqlPassword);

            // Update DatabaseService properties
            DatabaseService.SetMssqlServer(MssqlServer);
            DatabaseService.SetMssqlUser(MssqlUser);
            DatabaseService.SetMssqlPassword(MssqlPassword);

            StatusMessage = "Settings saved.";
            // Close window after successful save
            RequestClose?.Invoke(this, EventArgs.Empty);
        }
        catch (Exception ex)
        {
            StatusMessage = "Error: " + ex.Message;
            SoundBrowserErrorLog.ErrorLogWrite("LOGIN_SETTINGS", ex.Message);
        }
    }

    public event EventHandler? RequestClose;

    [RelayCommand]
    private void Cancel()
    {
        RequestClose?.Invoke(this, EventArgs.Empty);
    }
}
