using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Commercials (Core: ComUsers_Permissions_Extract_08_Commercials). Permissions and UI skeleton.
/// </summary>
public partial class CommercialsViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Commercials";

    [ObservableProperty]
    private string _statusMessage = "Commercials – permissions and module. Per-product; not yet implemented.";
}
