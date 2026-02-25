using System;
using System.Globalization;

namespace Surfer.Helpers;

/// <summary>Parse and format time strings used for cue points, Jingle Intro, etc. Format: MM:SS.mmm or HH:MM:SS.mmm.</summary>
public static class TimeFormatHelper
{
    /// <summary>Parse time string "MM:SS.mmm" or "HH:MM:SS.mmm" to seconds.</summary>
    public static bool TryParseTimeToSeconds(string? timeStr, out double seconds)
    {
        seconds = 0;
        if (string.IsNullOrWhiteSpace(timeStr)) return false;
        var parts = timeStr.Trim().Split(':');
        if (parts.Length < 2) return false;
        try
        {
            if (parts.Length == 2)
            {
                if (int.TryParse(parts[0], out var min) && double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out var sec))
                {
                    seconds = min * 60 + sec;
                    return true;
                }
            }
            else if (parts.Length == 3)
            {
                if (int.TryParse(parts[0], out var hour) && int.TryParse(parts[1], out var min) && double.TryParse(parts[2], NumberStyles.Float, CultureInfo.InvariantCulture, out var sec))
                {
                    seconds = hour * 3600 + min * 60 + sec;
                    return true;
                }
            }
        }
        catch { }
        return false;
    }

    /// <summary>Format seconds as MM:SS.mmm (e.g. 00:30.000). Uses InvariantCulture for consistent file format.</summary>
    public static string FormatSecondsToTime(double sec)
    {
        var m = (int)(sec / 60);
        var s = sec - (m * 60);
        return string.Format(CultureInfo.InvariantCulture, "{0:D2}:{1:00.000}", m, s);
    }
}
