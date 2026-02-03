using Avalonia.Controls;

namespace Surfer.Views;

public partial class MetaDataSearchWindow : Window
{
    public MetaDataSearchWindow()
    {
        InitializeComponent();
        DataContext = new ViewModels.MetaDataSearchViewModel();
    }
}
