using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for Update / version form (Core: Update, UpdateFormLogic).
/// </summary>
public partial class UpdateViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Update";

    [ObservableProperty]
    private string _versionInfo = "Surfer 1.0";

    [ObservableProperty]
    private string _statusMessage = "Update – skeleton. Version check not yet implemented.";
}
