namespace Surfer.ViewModels;

/// <summary>Single bar for waveform display: peak value (0–1) and width in pixels. Used so the template binds to the item, not DataContext.</summary>
public sealed class WaveformBarItem
{
    public double Peak { get; }
    public double BarWidth { get; }

    public WaveformBarItem(double peak, double barWidth)
    {
        Peak = peak;
        BarWidth = barWidth;
    }
}
