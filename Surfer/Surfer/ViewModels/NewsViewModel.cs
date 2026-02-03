using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// News (Core: ComUsers_Permissions_Extract_09_News, ComInternetNews). Skeleton.
/// </summary>
public partial class NewsViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "News";

    [ObservableProperty]
    private string _statusMessage = "News and internet news – per-product; not yet implemented.";
}
