using Avalonia.Controls;

namespace Surfer.Views;

public partial class NewsWindow : Window
{
    public NewsWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.NewsViewModel();
    }
}
