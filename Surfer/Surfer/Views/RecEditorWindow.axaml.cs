using Avalonia.Controls;

namespace Surfer.Views;

public partial class RecEditorWindow : Window
{
    public RecEditorWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.RecEditorViewModel();
    }
}
