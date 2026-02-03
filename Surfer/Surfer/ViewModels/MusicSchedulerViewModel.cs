using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for Music Scheduler (Core: ComUsers_Permissions_Extract_06_MusicScheduler).
/// </summary>
public partial class MusicSchedulerViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Music Scheduler";

    [ObservableProperty]
    private string _statusMessage = "Music Scheduler – skeleton. Not yet implemented.";
}
