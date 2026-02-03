using Avalonia.Controls;

namespace Surfer.Views;

public partial class MusicSchedulerWindow : Window
{
    public MusicSchedulerWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.MusicSchedulerViewModel();
    }
}
