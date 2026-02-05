using System;
using Avalonia.Controls;
using Avalonia.Threading;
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
        SizeChanged += (_, _) => ScheduleWaveformWidthUpdate();
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        ScheduleWaveformWidthUpdate();
        if (WaveformContainer != null)
            WaveformContainer.SizeChanged += (_, _) => ScheduleWaveformWidthUpdate();
    }

    private void ScheduleWaveformWidthUpdate()
    {
        // Run after layout so Bounds are updated (Avalonia updates Bounds during layout).
        Dispatcher.UIThread.Post(UpdateWaveformViewWidth, DispatcherPriority.Loaded);
    }

    private void UpdateWaveformViewWidth()
    {
        if (DataContext is not RecPanelViewModel vm) return;
        // Prefer the waveform container width; fallback to ScrollViewer or this control.
        double w = 0;
        if (WaveformContainer != null && WaveformContainer.Bounds.Width > 0)
            w = WaveformContainer.Bounds.Width;
        else if (WaveformScrollViewer != null && WaveformScrollViewer.Bounds.Width > 0)
            w = WaveformScrollViewer.Bounds.Width;
        if (w <= 0 && Bounds.Width > 0)
            w = Math.Max(0, Bounds.Width - 180); // approximate: full width minus right panel
        if (w > 0)
            vm.SetWaveformViewWidth(w);
    }
}
