using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.VisualTree;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class MainView : UserControl
{
    private bool _bottomPanelResizing;
    private double _bottomPanelResizeStartY;
    private double _bottomPanelResizeStartHeight;

    public MainView()
    {
        InitializeComponent();
        Loaded += OnLoaded;
    }

    private void OnLoaded(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        if (BottomPanelResizeGrip == null) return;
        if (DataContext is not MainViewModel vm) return;

        BottomPanelResizeGrip.PointerEntered += (s, ev) =>
        {
            if (s is Control c) c.Cursor = new Cursor(StandardCursorType.SizeNorthSouth);
        };
        BottomPanelResizeGrip.PointerExited += (s, ev) =>
        {
            if (!_bottomPanelResizing && s is Control c) c.Cursor = Cursor.Default;
        };
        BottomPanelResizeGrip.PointerPressed += (s, ev) =>
        {
            if (ev.GetCurrentPoint(BottomPanelResizeGrip).Properties.IsLeftButtonPressed && ev.Pointer.Type == PointerType.Mouse)
            {
                _bottomPanelResizing = true;
                var topLevel = this.GetVisualRoot() as Visual;
                _bottomPanelResizeStartY = topLevel != null ? ev.GetPosition(topLevel).Y : ev.GetPosition(this).Y;
                _bottomPanelResizeStartHeight = vm.BottomPanelHeight;
                BottomPanelResizeGrip.Cursor = new Cursor(StandardCursorType.SizeNorthSouth);
                ev.Pointer.Capture(BottomPanelResizeGrip);
                ev.Handled = true;
            }
        };
        BottomPanelResizeGrip.PointerMoved += (s, ev) =>
        {
            if (!_bottomPanelResizing) return;
            var topLevel = this.GetVisualRoot() as Visual;
            double currentY = topLevel != null ? ev.GetPosition(topLevel).Y : ev.GetPosition(this).Y;
            double deltaY = _bottomPanelResizeStartY - currentY;
            vm.SetBottomPanelHeight(_bottomPanelResizeStartHeight + deltaY);
            ev.Handled = true;
        };
        BottomPanelResizeGrip.PointerReleased += (s, ev) =>
        {
            _bottomPanelResizing = false;
            ev.Pointer.Capture(null);
            if (BottomPanelResizeGrip is Control grip) grip.Cursor = Cursor.Default;
            ev.Handled = true;
        };
    }
}
