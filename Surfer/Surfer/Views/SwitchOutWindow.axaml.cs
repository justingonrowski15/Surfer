using Avalonia.Controls;

namespace Surfer.Views;

public partial class SwitchOutWindow : Window
{
    public SwitchOutWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.SwitchOutViewModel();
    }
}
