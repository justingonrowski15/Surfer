using Avalonia.Controls;

namespace Surfer.Views;

public partial class CueEditorWindow : Window
{
    public CueEditorWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.CueEditorViewModel();
    }
}
