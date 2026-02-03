using Avalonia.Controls;

namespace Surfer.Views;

public partial class CommercialsWindow : Window
{
    public CommercialsWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.CommercialsViewModel();
    }
}
