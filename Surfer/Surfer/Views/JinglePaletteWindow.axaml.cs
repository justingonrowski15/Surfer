using Avalonia.Controls;

namespace Surfer.Views;

public partial class JinglePaletteWindow : Window
{
    public JinglePaletteWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.JinglePaletteViewModel();
    }
}
