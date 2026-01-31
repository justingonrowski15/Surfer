using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;

namespace Surfer.Views;

public partial class MetadataEditorWindow : Window
{
    public MetadataEditorWindow(object? sourceItem)
    {
        InitializeComponent();
        DataContext = new ViewModels.MetadataEditorViewModel(sourceItem);
    }

    private void OkButton_OnClick(object? sender, RoutedEventArgs e)
    {
        Close();
    }
}
