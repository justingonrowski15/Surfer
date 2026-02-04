using System;

namespace Surfer.Services;

/// <summary>
/// Core-style error logging for Sound Browser. Matches Surfer.Core.LegacyLogic ErrorLogWrite(level, message) pattern.
/// </summary>
public static class SoundBrowserErrorLog
{
    /// <summary>
    /// Write a log entry. Level examples: "ERR", "OPT - ERR", "PLAYER - ERR".
    /// </summary>
    public static void ErrorLogWrite(string level, string message)
    {
        try
        {
            var line = $"[{level}] {message}";
            Console.WriteLine(line);
            // TODO: optionally write to file or application logger
        }
        catch
        {
            Console.WriteLine($"[ERR] SoundBrowserErrorLog.ErrorLogWrite failed: {message}");
        }
    }
}
