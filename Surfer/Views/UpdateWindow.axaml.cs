using Avalonia.Controls;

namespace Surfer.Views;

public partial class UpdateWindow : Window
{
    public UpdateWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.UpdateViewModel();
    }
}
