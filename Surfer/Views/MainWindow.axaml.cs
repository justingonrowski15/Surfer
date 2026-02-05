using System;
using Avalonia.Controls;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        Opened += OnOpened;
    }

    private async void OnOpened(object? sender, EventArgs e)
    {
        Opened -= OnOpened;
        if (DataContext is MainViewModel vm)
        {
            if (vm.Categories.Count == 0 || vm.NeedsFullLoadOnOpen)
                await vm.LoadDataAsync(forceFullLoad: true);
        }
    }
}