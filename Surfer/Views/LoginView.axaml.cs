using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Threading;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class LoginView : UserControl
{
    public LoginView()
    {
        InitializeComponent();
        Loaded += OnLoaded;
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        Loaded -= OnLoaded;
        // Focus username first so it's the selected input when login screen appears
        Dispatcher.UIThread.Post(() => UsernameInput.Focus(), DispatcherPriority.Loaded);
        UsernameInput.KeyDown += (_, ev) =>
        {
            if (ev.Key == Key.Enter)
            {
                ev.Handled = true;
                PasswordInput.Focus();
            }
        };
        PasswordInput.KeyDown += (_, ev) =>
        {
            if (ev.Key == Key.Enter)
            {
                ev.Handled = true;
                if (DataContext is LoginViewModel vm && vm.LoginCommand.CanExecute(null))
                    vm.LoginCommand.Execute(null);
            }
        };
    }
}
