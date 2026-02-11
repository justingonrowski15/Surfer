using System;
using System.Linq;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.VisualTree;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        Opened += OnOpened;
        AddHandler(KeyDownEvent, OnKeyDown, Avalonia.Interactivity.RoutingStrategies.Tunnel | Avalonia.Interactivity.RoutingStrategies.Bubble);
    }

    private void OnKeyDown(object? sender, KeyEventArgs e)
    {
        if (DataContext is not MainViewModel vm || vm.SelectedTopButton != "JinglePalette")
            return;

        int? slotIndex = e.Key switch
        {
            Key.F1 => 0,
            Key.F2 => 1,
            Key.F3 => 2,
            Key.F4 => 3,
            Key.F5 => 4,
            Key.F6 => 5,
            Key.F7 => 6,
            Key.F8 => 7,
            Key.F9 => 8,
            Key.F10 => 9,
            _ => null
        };
        if (slotIndex == null) return;

        var cartView = this.GetVisualDescendants().OfType<CartPanelView>().FirstOrDefault();
        if (cartView?.DataContext is CartPanelViewModel cartVm)
        {
            cartVm.PlaySlotByIndex(slotIndex.Value);
            e.Handled = true;
        }
    }

    private async void OnOpened(object? sender, EventArgs e)
    {
        Opened -= OnOpened;
        if (DataContext is MainViewModel vm)
        {
            if (vm.Categories.Count == 0)
                await vm.LoadDataAsync(forceFullLoad: true);
        }
    }
}