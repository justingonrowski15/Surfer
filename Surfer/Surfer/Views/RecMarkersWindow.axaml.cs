using System;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class RecMarkersWindow : Window
{
    public RecMarkersWindow()
    {
        InitializeComponent();
    }

    private void GoToMarker_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not int index || DataContext is not RecMarkersViewModel vm)
            return;
        vm.SeekToMarkerCommand.Execute(index);
    }

    private void RemoveMarker_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not int index || DataContext is not RecMarkersViewModel vm)
            return;
        vm.RemoveMarkerCommand.Execute(index);
    }
}
