using System;
using System.ComponentModel;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class RecPanelView : UserControl
{
    private RecPanelViewModel? _recVm;
    private bool _isSelecting;
    private double _selectionStartSec;
    private bool _hasPointerRatio;
    private double _lastPointerRatio;
    private double _lastPointerDiff;

    public RecPanelView()
    {
        InitializeComponent();
        var vm = new RecPanelViewModel();
        _recVm = vm;
        DataContext = vm;
        AddHandler(KeyDownEvent, OnPreviewKeyDown, RoutingStrategies.Tunnel);
        vm.PropertyChanged += OnRecVmPropertyChanged;
        DetachedFromVisualTree += (_, _) => OnDetached();
        Loaded += OnLoaded;
        SizeChanged += (_, _) => ScheduleWaveformSizeUpdate();
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        ScheduleWaveformSizeUpdate();
        if (WaveformContainer != null)
        {
            WaveformContainer.SizeChanged += (_, _) => ScheduleWaveformSizeUpdate();
            WaveformContainer.PointerPressed += OnWaveformPointerPressed;
            WaveformContainer.PointerMoved += OnWaveformPointerMoved;
            WaveformContainer.PointerReleased += OnWaveformPointerReleased;
        }
        if (WaveformScrollViewer != null)
            WaveformScrollViewer.ScrollChanged += (_, _) => ScheduleWaveformSizeUpdate();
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
        if (e.PropertyName == nameof(RecPanelViewModel.ZoomLevel))
            ScheduleZoomScrollAdjust();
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
        var offset = WaveformScrollViewer?.Offset.X ?? 0;
        var extent = WaveformScrollViewer?.Extent.Width ?? 0;
        var viewport = WaveformScrollViewer?.Viewport.Width ?? 0;
        if (w > 0 || h > 0)
            vm.SetWaveformViewState(w, h, offset, extent, viewport);
    }

    private void OnWaveformPointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (DataContext is not RecPanelViewModel vm) return;
        if (e.GetCurrentPoint(this).Properties.IsLeftButtonPressed == false) return;
        if (WaveformContainer == null) return;
        if (vm.TotalDurationSeconds <= 0) return;

        TrackPointerRatio(e);
        _isSelecting = true;
        var pos = e.GetPosition(WaveformContainer);
        _selectionStartSec = PositionToSeconds(pos.X, vm);
        vm.UpdateSelectionFromSeconds(_selectionStartSec, _selectionStartSec);
        e.Pointer.Capture(WaveformContainer);
        e.Handled = true;
    }

    private void OnWaveformPointerMoved(object? sender, PointerEventArgs e)
    {
        if (!_isSelecting) return;
        if (DataContext is not RecPanelViewModel vm) return;
        if (WaveformContainer == null) return;
        if (vm.TotalDurationSeconds <= 0) return;
        if (e.GetCurrentPoint(this).Properties.IsLeftButtonPressed == false) return;

        TrackPointerRatio(e);
        var pos = e.GetPosition(WaveformContainer);
        var currentSec = PositionToSeconds(pos.X, vm);
        vm.UpdateSelectionFromSeconds(_selectionStartSec, currentSec);
        e.Handled = true;
    }

    private void OnWaveformPointerReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (!_isSelecting) return;
        _isSelecting = false;
        if (WaveformContainer != null)
            e.Pointer.Capture(null);
        e.Handled = true;
    }

    private double PositionToSeconds(double x, RecPanelViewModel vm)
    {
        var width = WaveformContainer?.Bounds.Width ?? 0;
        if (width <= 0) return 0;
        var ratio = Math.Clamp(x / width, 0, 1);
        return ratio * vm.TotalDurationSeconds;
    }

    private void TrackPointerRatio(PointerEventArgs e)
    {
        if (WaveformScrollViewer == null || WaveformContainer == null) return;
        var viewport = WaveformScrollViewer.Viewport.Width;
        var extent = WaveformScrollViewer.Extent.Width;
        if (viewport <= 0 || extent <= 0) return;
        var pos = e.GetPosition(WaveformContainer);
        var pointerX = Math.Clamp(pos.X, 0, viewport);
        _lastPointerDiff = viewport > 0 ? pointerX / viewport : 0.5;
        var contentX = WaveformScrollViewer.Offset.X + pointerX;
        _lastPointerRatio = Math.Clamp(contentX / extent, 0, 1);
        _hasPointerRatio = true;
    }

    private void ScheduleZoomScrollAdjust()
    {
        Dispatcher.UIThread.Post(AdjustScrollForZoom, DispatcherPriority.Loaded);
    }

    private void AdjustScrollForZoom()
    {
        if (WaveformScrollViewer == null) return;
        var viewport = WaveformScrollViewer.Viewport.Width;
        var extent = WaveformScrollViewer.Extent.Width;
        if (viewport <= 0 || extent <= 0) return;

        var diff = _hasPointerRatio ? _lastPointerDiff : 0.5;
        var ratio = _hasPointerRatio
            ? _lastPointerRatio
            : Math.Clamp((WaveformScrollViewer.Offset.X + viewport * 0.5) / extent, 0, 1);

        var newOffset = ratio * extent - diff * viewport;
        newOffset = Math.Clamp(newOffset, 0, Math.Max(0, extent - viewport));
        WaveformScrollViewer.Offset = new Vector(newOffset, 0);
    }

    private void OnPreviewKeyDown(object? sender, KeyEventArgs e)
    {
        if (_recVm == null) return;
        if (!e.KeyModifiers.HasFlag(KeyModifiers.Control)) return;
        if (IsTextInputContext(e.Source)) return;

        var shift = e.KeyModifiers.HasFlag(KeyModifiers.Shift);

        if (e.Key == Key.Z && !shift)
        {
            if (_recVm.CanUndoAction)
            {
                _ = _recVm.UndoFromShortcutAsync();
                e.Handled = true;
            }
            else
            {
                _recVm.StatusMessage = "Nothing to undo. [Ctrl+Z]";
                e.Handled = true;
            }
            return;
        }

        if (e.Key == Key.S)
        {
            if (_recVm.SaveCommand.CanExecute(null))
            {
                _ = _recVm.SaveFromShortcutAsync();
                e.Handled = true;
            }
            return;
        }

        if (e.Key == Key.Y || (e.Key == Key.Z && shift))
        {
            if (_recVm.CanRedoAction)
            {
                _ = _recVm.RedoFromShortcutAsync();
                e.Handled = true;
            }
            else
            {
                _recVm.StatusMessage = "Nothing to redo. [Ctrl+Y]";
                e.Handled = true;
            }
        }
    }

    private static bool IsTextInputContext(object? source)
    {
        if (source is TextBox or AutoCompleteBox)
            return true;
        if (source is Visual visual)
        {
            foreach (var parent in visual.GetSelfAndVisualAncestors())
            {
                if (parent is TextBox or AutoCompleteBox)
                    return true;
            }
        }
        return false;
    }

}
