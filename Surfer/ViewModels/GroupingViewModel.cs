using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for Grouping (Core: 42NetGrouping, ComGrouping_Layout).
/// </summary>
public partial class GroupingViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Grouping";

    [ObservableProperty]
    private string _statusMessage = "Grouping – skeleton. Not yet implemented.";
}
