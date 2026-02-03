using Avalonia.Controls;

namespace Surfer.Views;

public partial class CategorizationWindow : Window
{
    public CategorizationWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.CategorizationViewModel();
    }
}
