using System;
using System.Windows.Input;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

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
    }

    public bool LoginSucceeded { get; private set; }

    private void OnLogin()
    {
        HasError = false;
        ErrorMessage = string.Empty;

        if (string.IsNullOrWhiteSpace(Username))
        {
            ErrorMessage = "Please enter username.";
            HasError = true;
            return;
        }

        if (string.IsNullOrWhiteSpace(Password))
        {
            ErrorMessage = "Please enter password.";
            HasError = true;
            return;
        }

        // Check credentials: admin / admin123
        if (Username.Equals("admin", StringComparison.OrdinalIgnoreCase) && 
            Password == "admin123")
        {
            LoginSucceeded = true;
            LoginCompleted?.Invoke(this, EventArgs.Empty);
        }
        else
        {
            ErrorMessage = "Invalid username or password.";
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
