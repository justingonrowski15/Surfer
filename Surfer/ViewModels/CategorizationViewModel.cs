using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for Categorization (Core: 42NetCategorization).
/// </summary>
public partial class CategorizationViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Categorization";

    [ObservableProperty]
    private string _statusMessage = "Categorization – skeleton. Not yet implemented.";
}
