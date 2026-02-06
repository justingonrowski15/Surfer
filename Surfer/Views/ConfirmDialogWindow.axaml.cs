using Avalonia.Controls;

namespace Surfer.Views;

public partial class ConfirmDialogWindow : Window
{
    public string DialogTitle { get; }
    public string Message { get; }
    public bool? Result { get; private set; }

    public ConfirmDialogWindow()
        : this("Confirm", "")
    {
    }

    public ConfirmDialogWindow(string title, string message)
    {
        InitializeComponent();
        DialogTitle = title ?? "Confirm";
        Message = message ?? "";
        DataContext = this;
    }

    private void OkButton_OnClick(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        Result = true;
        Close();
    }

    private void CancelButton_OnClick(object? sender, Avalonia.Interactivity.RoutedEventArgs e)
    {
        Result = false;
        Close();
    }
}
