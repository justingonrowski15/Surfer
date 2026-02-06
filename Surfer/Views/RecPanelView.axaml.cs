using System;
using System.ComponentModel;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class RecPanelView : UserControl
{
    private RecPanelViewModel? _recVm;

    public RecPanelView()
    {
        InitializeComponent();
        var vm = new RecPanelViewModel();
        _recVm = vm;
        DataContext = vm;
        vm.PropertyChanged += OnRecVmPropertyChanged;
        DetachedFromVisualTree += (_, _) => OnDetached();
        Loaded += OnLoaded;
        SizeChanged += (_, _) => ScheduleWaveformSizeUpdate();
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        ScheduleWaveformSizeUpdate();
        if (WaveformContainer != null)
            WaveformContainer.SizeChanged += (_, _) => ScheduleWaveformSizeUpdate();
        PushStatusToMain();
    }

    private void OnDetached()
    {
        if (_recVm != null)
        {
            _recVm.PropertyChanged -= OnRecVmPropertyChanged;
            _recVm.Dispose();
        }
        _recVm = null;
    }

    private void OnRecVmPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(RecPanelViewModel.StatusMessage))
            PushStatusToMain();
    }

    private void PushStatusToMain()
    {
        if (_recVm == null) return;
        if (this.GetVisualRoot() is not Window window) return;
        if (window.DataContext is not MainViewModel mainVm) return;
        if (!string.IsNullOrWhiteSpace(_recVm.StatusMessage))
            mainVm.StatusMessage = _recVm.StatusMessage;
    }

    private void ScheduleWaveformSizeUpdate()
    {
        // Run after layout so Bounds are updated (Avalonia updates Bounds during layout).
        Dispatcher.UIThread.Post(UpdateWaveformViewSize, DispatcherPriority.Loaded);
    }

    private void UpdateWaveformViewSize()
    {
        if (DataContext is not RecPanelViewModel vm) return;
        // Prefer the waveform container size; fallback to ScrollViewer or this control.
        double w = 0;
        double h = 0;
        if (WaveformContainer != null && WaveformContainer.Bounds.Width > 0)
        {
            w = WaveformContainer.Bounds.Width;
            h = WaveformContainer.Bounds.Height;
        }
        else if (WaveformScrollViewer != null && WaveformScrollViewer.Bounds.Width > 0)
        {
            w = WaveformScrollViewer.Bounds.Width;
            h = WaveformScrollViewer.Bounds.Height;
        }
        if (w <= 0 && Bounds.Width > 0)
            w = Math.Max(0, Bounds.Width); // fallback: full width
        if (h <= 0 && Bounds.Height > 0)
            h = Math.Max(0, Bounds.Height - 120); // approximate: exclude headers/footers
        if (w > 0 || h > 0)
            vm.SetWaveformViewSize(w, h);
    }

}
