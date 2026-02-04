using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace Surfer.ViewModels;

/// <summary>
/// Skeleton ViewModel for Rec Editor (Core: 42RecEditor, Receditor, ComRecEditor_*).
/// </summary>
public partial class RecEditorViewModel : ViewModelBase
{
    [ObservableProperty]
    private string _title = "Rec Editor";

    [ObservableProperty]
    private string _statusMessage = "Rec Editor – skeleton. Recording editor not yet implemented.";
}
