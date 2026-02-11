using Avalonia.Controls;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class LoginSettingsWindow : Window
{
    public LoginSettingsWindow()
    {
        InitializeComponent();
        var vm = new LoginSettingsViewModel();
        DataContext = vm;
        vm.RequestClose += (sender, e) => Close();
    }
}
