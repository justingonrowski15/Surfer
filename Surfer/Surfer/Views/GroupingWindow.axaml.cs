using Avalonia.Controls;

namespace Surfer.Views;

public partial class GroupingWindow : Window
{
    public GroupingWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.GroupingViewModel();
    }
}
