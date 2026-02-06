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

    /// <summary>Left channel peak levels (stereo). Null if mono or mixed.</summary>
    public IReadOnlyList<IReadOnlyList<double>>? LeftLevels { get; }

    /// <summary>Right channel peak levels (stereo). Null if mono or mixed.</summary>
    public IReadOnlyList<IReadOnlyList<double>>? RightLevels { get; }

    /// <summary>True if this pyramid contains stereo (separate left/right) data.</summary>
    public bool IsStereo => LeftLevels != null && RightLevels != null;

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
        IReadOnlyList<int> barCounts,
        IReadOnlyList<IReadOnlyList<double>>? leftLevels = null,
        IReadOnlyList<IReadOnlyList<double>>? rightLevels = null)
    {
        Levels = levels ?? throw new ArgumentNullException(nameof(levels));
        BarCounts = barCounts ?? throw new ArgumentNullException(nameof(barCounts));
        LeftLevels = leftLevels;
        RightLevels = rightLevels;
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

    /// <summary>Left channel peaks for a given level. Returns empty if not stereo.</summary>
    public IReadOnlyList<double> GetLeftLevel(int levelIndex)
    {
        if (LeftLevels == null || levelIndex < 0 || levelIndex >= LeftLevels.Count)
            return Array.Empty<double>();
        return LeftLevels[levelIndex];
    }

    /// <summary>Right channel peaks for a given level. Returns empty if not stereo.</summary>
    public IReadOnlyList<double> GetRightLevel(int levelIndex)
    {
        if (RightLevels == null || levelIndex < 0 || levelIndex >= RightLevels.Count)
            return Array.Empty<double>();
        return RightLevels[levelIndex];
    }
}
