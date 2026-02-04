using Avalonia.Controls;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class RecPanelView : UserControl
{
    public RecPanelView()
    {
        InitializeComponent();
        var vm = new RecPanelViewModel();
        DataContext = vm;
        DetachedFromVisualTree += (_, _) => vm.Dispose();
    }
}
