using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media;

namespace Surfer.Views;

public partial class TempoPickerWindow : Window
{
    private static readonly int[] BpmPresets = { 60, 70, 80, 90, 100, 110, 120, 130, 140, 150, 160, 170, 180 };

    public bool Accepted { get; private set; }
    public int SelectedBpm => BpmInput != null ? (int)decimal.Round(BpmInput.Value ?? 0) : 0;

    public TempoPickerWindow()
    {
        InitializeComponent();
        DataContext = this;
    }

    public TempoPickerWindow(int initialBpm) : this()
    {
        if (BpmInput != null)
            BpmInput.Value = System.Math.Clamp(initialBpm, 0, 999);
    }

    protected override void OnLoaded(RoutedEventArgs e)
    {
        base.OnLoaded(e);
        BuildPresetButtons();
    }

    private void BuildPresetButtons()
    {
        if (PresetButtonsPanel == null) return;
        PresetButtonsPanel.Children.Clear();
        foreach (var bpm in BpmPresets)
        {
            var btn = new Button
            {
                Content = bpm.ToString(),
                Background = new SolidColorBrush(Color.FromRgb(0x2f, 0x2f, 0x35)),
                Foreground = new SolidColorBrush(Color.FromRgb(0xe8, 0xe8, 0xec)),
                Padding = new Avalonia.Thickness(12, 4),
                FontSize = 10,
                Margin = new Avalonia.Thickness(0, 0, 6, 6),
                Tag = bpm
            };
            btn.Click += (_, _) =>
            {
                if (btn.Tag is int v && BpmInput != null)
                    BpmInput.Value = v;
            };
            PresetButtonsPanel.Children.Add(btn);
        }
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
