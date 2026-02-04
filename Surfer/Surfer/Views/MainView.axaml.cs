using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.VisualTree;
using Surfer.ViewModels;
using Surfer.Services;

namespace Surfer.Views;

public partial class MainView : UserControl
{
    private const double DragThresholdPixels = 5;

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

        var window = this.GetVisualRoot() as Avalonia.Controls.Window;
        if (window != null && window.Height > 0)
        {
            var half = window.Height / 2;
            vm.SetBottomPanelHeight(Math.Max(MainViewModel.MinBottomPanelHeight, Math.Min(MainViewModel.MaxBottomPanelHeight, half)));
        }

        SetupListsDragDrop();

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

    private void SetupListsDragDrop()
    {
        if (DataContext is not MainViewModel vm) return;

        static string? GetPathForItem(object? item)
        {
            if (item is SongItem song)
                return SoundPathService.TryGetSongPath(song.Id);
            if (item is JingleItem jingle)
                return SoundPathService.TryGetJinglePath(jingle.Id);
            if (item is VoiceItem voice)
                return SoundPathService.TryGetVoicePath(voice.Id);
            if (item is WavItem wav)
                return wav.FullPath;
            return null;
        }

        static string? GetDisplayNameForItem(object? item)
        {
            if (item is SongItem song)
                return song.PerformerTitleLine;
            if (item is JingleItem jingle)
                return jingle.Title;
            if (item is VoiceItem voice)
                return voice.Title;
            if (item is WavItem wav)
                return wav.FileName;
            return null;
        }

        void AddDragHandler(ListBox? list, Func<object?> getSelectedItem)
        {
            if (list == null) return;

            Avalonia.Point? dragPressPosition = null;
            object? dragPressItem = null;
            bool dragStarted = false;
            const double thresholdSq = DragThresholdPixels * DragThresholdPixels;

            list.PointerPressed += (s, e) =>
            {
                if (!e.GetCurrentPoint(list).Properties.IsLeftButtonPressed) return;
                var listItem = (e.Source as Visual)?.FindAncestorOfType<ListBoxItem>();
                var item = listItem?.DataContext ?? getSelectedItem();
                if (string.IsNullOrWhiteSpace(GetPathForItem(item))) return;
                dragPressPosition = e.GetPosition(list);
                dragPressItem = item;
                dragStarted = false;
                e.Pointer.Capture(list);
            };

            list.PointerMoved += async (s, e) =>
            {
                if (dragPressPosition == null || dragStarted) return;
                var pos = e.GetPosition(list);
                double dx = pos.X - dragPressPosition.Value.X;
                double dy = pos.Y - dragPressPosition.Value.Y;
                if (dx * dx + dy * dy < thresholdSq) return;
                dragStarted = true;
                e.Pointer.Capture(null);
                var path = GetPathForItem(dragPressItem);
                var displayName = GetDisplayNameForItem(dragPressItem);
                dragPressPosition = null;
                dragPressItem = null;
                if (string.IsNullOrWhiteSpace(path)) return;
                var item = new DataTransferItem();
                item.SetText(path);
                item.Set(CartPanelView.CartImportDataFormat, path);
                if (!string.IsNullOrWhiteSpace(displayName))
                    item.Set(CartPanelView.CartImportDisplayNameDataFormat, displayName);
                var data = new DataTransfer();
                data.Add(item);
                _ = await DragDrop.DoDragDropAsync(e, data, DragDropEffects.Copy);
            };

            list.PointerReleased += (s, e) =>
            {
                e.Pointer.Capture(null);
                dragPressPosition = null;
                dragPressItem = null;
            };
        }

        AddDragHandler(SongsListBox, () => vm.SelectedSong);
        AddDragHandler(WavsListBox, () => vm.SelectedWavItem);
        AddDragHandler(JinglesListBox, () => vm.SelectedJingle);
        AddDragHandler(VoiceListBox, () => vm.SelectedVoiceItem);
    }
}
