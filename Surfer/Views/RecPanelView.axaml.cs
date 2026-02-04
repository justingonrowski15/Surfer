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
        Loaded += OnLoaded;
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        UpdateWaveformViewWidth();
        if (WaveformContainer != null)
            WaveformContainer.SizeChanged += (_, _) => UpdateWaveformViewWidth();
    }

    private void UpdateWaveformViewWidth()
    {
        if (DataContext is RecPanelViewModel vm && WaveformScrollViewer != null)
        {
            var w = WaveformScrollViewer.Bounds.Width;
            if (w > 0) vm.SetWaveformViewWidth(w);
        }
    }
}
