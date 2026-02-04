using CommunityToolkit.Mvvm.ComponentModel;

namespace Surfer.ViewModels;

public partial class SplashScreenViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _statusMessage = "Connecting to database...";

    [ObservableProperty]
    private double _progressPercent;

    [ObservableProperty]
    private bool _isIndeterminate = true;
}
