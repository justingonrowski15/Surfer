using Avalonia.Controls;

namespace Surfer.Views;

public partial class FadeEditorWindow : Window
{
    public FadeEditorWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.FadeEditorViewModel();
    }
}
