using System;
using System.Linq;
using System.Windows.Input;
using Avalonia.Controls.ApplicationLifetimes;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

public partial class LoginViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _username = string.Empty;

    [ObservableProperty]
    private string _password = string.Empty;

    [ObservableProperty]
    private string _errorMessage = string.Empty;

    [ObservableProperty]
    private bool _hasError;

    public ICommand LoginCommand { get; }
    public ICommand CancelCommand { get; }
    public ICommand OpenSettingsCommand { get; }

    // Caption properties for UI binding
    public string CaptionTitle => I18nService.GetCaption("Login.Title");
    public string CaptionName => I18nService.GetCaption("Login.Name");
    public string CaptionPassword => I18nService.GetCaption("Login.Password");
    public string CaptionUsernameWatermark => I18nService.GetCaption("Login.UsernameWatermark");
    public string CaptionPasswordWatermark => I18nService.GetCaption("Login.PasswordWatermark");
    public string CaptionLoginButton => I18nService.GetCaption("Login.LoginButton");
    public string CaptionCancelButton => I18nService.GetCaption("Login.CancelButton");
    public string CaptionSettings => I18nService.GetCaption("Login.Settings");

    public LoginViewModel()
    {
        LoginCommand = new RelayCommand(OnLogin);
        CancelCommand = new RelayCommand(OnCancel);
        OpenSettingsCommand = new RelayCommand(OpenSettings);
        LoginDataGet.ResetLoginCheck();
        // Subscribe to language changes to refresh captions
        I18nService.LanguageChanged += (_, _) => NotifyCaptionPropertiesChanged();
    }

    private void NotifyCaptionPropertiesChanged()
    {
        OnPropertyChanged(nameof(CaptionTitle));
        OnPropertyChanged(nameof(CaptionName));
        OnPropertyChanged(nameof(CaptionPassword));
        OnPropertyChanged(nameof(CaptionUsernameWatermark));
        OnPropertyChanged(nameof(CaptionPasswordWatermark));
        OnPropertyChanged(nameof(CaptionLoginButton));
        OnPropertyChanged(nameof(CaptionCancelButton));
        OnPropertyChanged(nameof(CaptionSettings));
    }

    public bool LoginSucceeded { get; private set; }

    /// <summary>Core-style login via LoginDataGet (passwTries, admin bypass 01101/0110101, ErrorLogWrite).</summary>
    private void OnLogin()
    {
        HasError = false;
        ErrorMessage = string.Empty;

        var (success, errorMessage) = LoginDataGet.ProcessLogin(Username, Password);
        if (success)
        {
            LoginSucceeded = true;
            LoginCompleted?.Invoke(this, EventArgs.Empty);
        }
        else
        {
            ErrorMessage = errorMessage ?? "Invalid username or password.";
            HasError = true;
        }
    }

    private void OnCancel()
    {
        LoginSucceeded = false;
        LoginCompleted?.Invoke(this, EventArgs.Empty);
    }

    private async void OpenSettings()
    {
        try
        {
            var settingsWindow = new Views.LoginSettingsWindow();
            // Get the login window as owner - should always exist during login flow
            var lifetime = Avalonia.Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime;
            var owner = lifetime?.Windows.OfType<Views.LoginWindow>().FirstOrDefault() 
                       ?? lifetime?.MainWindow 
                       ?? lifetime?.Windows.FirstOrDefault();
            
            if (owner != null)
            {
                settingsWindow.WindowStartupLocation = Avalonia.Controls.WindowStartupLocation.CenterOwner;
                await settingsWindow.ShowDialog(owner);
            }
            else
            {
                // This should not happen during login flow, but handle gracefully
                SoundBrowserErrorLog.ErrorLogWrite("LOGIN", "OpenSettings: No owner window found");
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("LOGIN", $"OpenSettings: {ex.Message}");
        }
    }

    public event EventHandler? LoginCompleted;
}
