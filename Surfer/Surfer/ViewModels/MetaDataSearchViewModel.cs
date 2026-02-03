using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for MetaData Search Form (Core: 42MetaDataSearchForm).
/// </summary>
public partial class MetaDataSearchViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "MetaData Search";

    [ObservableProperty]
    private string _statusMessage = "MetaData Search – skeleton. Dedicated search form not yet implemented.";
}
