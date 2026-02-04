using System;
using System.Collections.Generic;
using Avalonia.Controls;
using Surfer.ViewModels;

namespace Surfer.Views;

public partial class MetaDataSearchWindow : Window
{
    public MetaDataSearchWindow() : this(null) { }

    public MetaDataSearchWindow(Action<IReadOnlyList<SongItem>>? onSearchApplied)
    {
        InitializeComponent();
        var vm = new MetaDataSearchViewModel(onSearchApplied);
        DataContext = vm;
        Opened += async (_, _) =>
        {
            await vm.LoadDropdownsAsync().ConfigureAwait(true);
        };
    }
}
