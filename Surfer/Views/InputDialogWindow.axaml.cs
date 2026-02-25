using Avalonia.Controls;
using Avalonia.Interactivity;

namespace Surfer.Views;

public partial class InputDialogWindow : Window
{
    public string DialogTitle { get; }
    public string Message { get; }
    public string Watermark { get; }
    public string InputText { get; set; }
    public bool Accepted { get; private set; }
    public string? Result => Accepted ? (InputTextBox?.Text?.Trim() ?? InputText?.Trim()) : null;

    public InputDialogWindow() : this("Input", "", "") { }

    public InputDialogWindow(string title, string message, string defaultText = "", string watermark = "")
    {
        InitializeComponent();
        DialogTitle = title ?? "Input";
        Message = message ?? "";
        Watermark = watermark ?? "";
        InputText = defaultText ?? "";
        DataContext = this;
    }

    protected override void OnLoaded(RoutedEventArgs e)
    {
        base.OnLoaded(e);
        InputTextBox?.Focus();
    }

    private void OkButton_OnClick(object? sender, RoutedEventArgs e)
    {
        Accepted = true;
        Close();
    }

    private void CancelButton_OnClick(object? sender, RoutedEventArgs e)
    {
        Accepted = false;
        Close();
    }
}
