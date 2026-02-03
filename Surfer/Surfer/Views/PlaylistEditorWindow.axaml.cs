using Avalonia.Controls;

namespace Surfer.Views;

public partial class PlaylistEditorWindow : Window
{
    public PlaylistEditorWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.PlaylistEditorViewModel();
    }
}
