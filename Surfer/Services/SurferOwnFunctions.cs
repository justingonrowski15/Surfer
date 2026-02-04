using System;
using System.IO;

namespace Surfer.Services;

/// <summary>
/// Core-style helper functions (mirrors Own_Functions): text, file, numeric, array helpers.
/// Uses SoundBrowserErrorLog for errors.
/// </summary>
public static class SurferOwnFunctions
{
    /// <summary>Normalize Hungarian accented characters to ASCII (á→a, ö/ő→o, etc.).</summary>
    public static string ClearHunText(string setText)
    {
        try
        {
            if (string.IsNullOrEmpty(setText)) return setText;
            var newText = setText.ToLowerInvariant()
                .Replace("á", "a").Replace("é", "e").Replace("í", "i").Replace("ó", "o")
                .Replace("ö", "o").Replace("ő", "o").Replace("ú", "u").Replace("ü", "u").Replace("ű", "u");
            return newText;
        }
        catch
        {
            return setText;
        }
    }

    /// <summary>Make a simple filename (clear Hun, remove quotes/slashes/dots, etc.).</summary>
    public static string MakeSimpleFile(string inFileName)
    {
        try
        {
            var outFileName = ClearHunText(inFileName ?? "")
                .Replace("'", "").Replace("/", "").Replace("--", "-").Replace(".", "")
                .Replace(",", "").Replace("+", " ").Replace(";", "").Replace("!", "").Replace("?", "").Replace("&", "_");
            return outFileName.Trim();
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MakeSimpleFile: {ex.Message}");
            return string.Empty;
        }
    }

    /// <summary>Copy source to target (overwrite). Logs on error.</summary>
    public static void CopyFile(string caller, string sourceFile, string targetFile)
    {
        try
        {
            File.Copy(sourceFile, targetFile, true);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CopyFile: {caller} {ex.Message} {sourceFile} -> {targetFile}");
        }
    }

    /// <summary>Remove ReadOnly and Archive attributes from file.</summary>
    public static void RemoveFileAttr(string fileName)
    {
        try
        {
            if (File.Exists(fileName))
            {
                var attributes = File.GetAttributes(fileName);
                attributes &= ~FileAttributes.ReadOnly;
                attributes &= ~FileAttributes.Archive;
                File.SetAttributes(fileName, attributes);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RemoveFileAttr: {ex.Message}");
        }
    }

    /// <summary>Return non-null string for DB (replace ' with chr(39) or space).</summary>
    public static string SetTextFieldNotNull(string? selText)
    {
        try
        {
            return string.IsNullOrEmpty(selText) ? " " : selText.Replace("'", "''");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SetTextFieldNotNull: {ex.Message}");
            return " ";
        }
    }

    /// <summary>Parse to int; return 0 on failure.</summary>
    public static int CheckNumeric(object? checkValue)
    {
        try
        {
            return int.TryParse(checkValue?.ToString(), out var result) ? result : 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CheckNumeric: {ex.Message}");
            return 0;
        }
    }

    /// <summary>Parse to long; return 0 on failure.</summary>
    public static long CheckLongNumeric(object? checkValue)
    {
        try
        {
            return long.TryParse(checkValue?.ToString(), out var result) ? result : 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CheckLongNumeric: {ex.Message}");
            return 0;
        }
    }

    public static string GetAvailableElement(object?[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                return ctlArr[intIndex]?.ToString() ?? string.Empty;
            return string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    public static string GetAvailableElementString(string?[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                return ctlArr[intIndex] ?? string.Empty;
            return string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    public static string GetAvailableElementStringWithMinus(string?[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length && ctlArr[intIndex] != null)
                return ctlArr[intIndex]!;
            return "-";
        }
        catch
        {
            return "-";
        }
    }

    public static long GetAvailableElementLong(long[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                return ctlArr[intIndex];
            return 0;
        }
        catch
        {
            return 0;
        }
    }

    public static int GetAvailableElementInteger(int[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                return ctlArr[intIndex];
            return 0;
        }
        catch
        {
            return 0;
        }
    }

    public static bool GetAvailableElementBoolean(bool[]? ctlArr, long intIndex)
    {
        try
        {
            if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                return ctlArr[intIndex];
            return false;
        }
        catch
        {
            return false;
        }
    }
}
