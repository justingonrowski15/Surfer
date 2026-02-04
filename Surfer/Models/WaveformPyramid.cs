using System;
using System.Collections.Generic;

namespace Surfer.Models;

/// <summary>
/// Multi-resolution (pyramid) waveform model for sample-accurate display across zoom and DPI.
/// Resolution-independent: each level is a fixed number of bars over the full duration (time-based, not pixel-based).
/// </summary>
public sealed class WaveformPyramid
{
    /// <summary>Peak levels from coarsest (overview) to finest (sample-accurate). Each level is peaks 0–1 over full duration.</summary>
    public IReadOnlyList<IReadOnlyList<double>> Levels { get; }

    /// <summary>Total sample count (all channels). Used for time/sample mapping.</summary>
    public long TotalSamples { get; }

    /// <summary>Sample rate (e.g. 44100).</summary>
    public int SampleRate { get; }

    /// <summary>Duration in seconds.</summary>
    public double DurationSeconds { get; }

    /// <summary>Bar count at each level. Level index 0 = coarsest, last = finest.</summary>
    public IReadOnlyList<int> BarCounts { get; }

    public WaveformPyramid(
        IReadOnlyList<IReadOnlyList<double>> levels,
        long totalSamples,
        int sampleRate,
        IReadOnlyList<int> barCounts)
    {
        Levels = levels ?? throw new ArgumentNullException(nameof(levels));
        BarCounts = barCounts ?? throw new ArgumentNullException(nameof(barCounts));
        TotalSamples = totalSamples;
        SampleRate = sampleRate;
        DurationSeconds = sampleRate > 0 ? (double)totalSamples / sampleRate : 0;
    }

    /// <summary>Gets the best level index for the given approximate bar count (e.g. from visible width * zoom).</summary>
    public int GetLevelForBarCount(int desiredBarCount)
    {
        if (BarCounts.Count == 0) return 0;
        var best = 0;
        for (var i = 0; i < BarCounts.Count; i++)
        {
            if (BarCounts[i] <= desiredBarCount)
                best = i;
            else
                break;
        }
        return best;
    }

    /// <summary>Peaks for a given level (0 = coarsest).</summary>
    public IReadOnlyList<double> GetLevel(int levelIndex)
    {
        if (levelIndex < 0 || levelIndex >= Levels.Count)
            return Array.Empty<double>();
        return Levels[levelIndex];
    }
}
