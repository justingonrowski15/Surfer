using Avalonia.Controls;

namespace Surfer.Views;

public partial class SettingsWindow : Window
{
    public SettingsWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.SettingsViewModel();
    }
}
