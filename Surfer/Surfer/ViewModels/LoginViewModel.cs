using System;
using System.Windows.Input;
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

    [ObservableProperty]
    private bool _skipPreload;

    public ICommand LoginCommand { get; }
    public ICommand CancelCommand { get; }

    public LoginViewModel()
    {
        LoginCommand = new RelayCommand(OnLogin);
        CancelCommand = new RelayCommand(OnCancel);
        LoginDataGet.ResetLoginCheck();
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
            // Core: admin debug (0110101) can skip preload; optional
            if (Password == "0110101")
                SkipPreload = true;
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

    public event EventHandler? LoginCompleted;
}
