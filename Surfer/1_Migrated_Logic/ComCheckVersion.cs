
using System;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCheckVersion
    {
        public static string checkVersion(string appName, string thisVersion)
        {
            try
            {
                string file_name = Path.Combine(GlobalVariables.defCurrentVersionPath, appName + ".ver");
                string currentVersion = string.Empty;

                if (sFileExist2(file_name))
                {
                    currentVersion = ReadFileContentsString(file_name);
                }

                if (string.Compare(currentVersion, thisVersion, StringComparison.Ordinal) > 0)
                {
                    return currentVersion;
                }
                else if (string.Compare(currentVersion, thisVersion, StringComparison.Ordinal) < 0)
                {
                    WriteNewVersion(appName, thisVersion);
                    return string.Empty;
                }
                else
                {
                    return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"checkVersion: {ex.GetType().Name} {ex.Message}");
                return string.Empty;
            }
        }

        public static void WriteNewVersion(string appName, string thisVersion)
        {
            try
            {
                string appVersionPath = GlobalVariables.defCurrentVersionPath;

                if (!Directory.Exists(appVersionPath))
                {
                    if (!FileSystemHelper.CreateDir(appVersionPath))
                    {
                        return;
                    }
                }

                string file_name = Path.Combine(appVersionPath, appName + ".ver");

                if (File.Exists(file_name))
                {
                    FileSystemHelper.removeFileAttr(file_name);
                    File.Delete(file_name);
                }

                File.WriteAllText(file_name, thisVersion);
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"WriteNewVersion: {ex.GetType().Name} {ex.Message}");
            }
        }

        public static void WriteVersion(string appName, string thisVersion)
        {
            try
            {
                string appVersionPath = Path.Combine(GlobalVariables.defCurrentVersionPath, appName);

                if (!Directory.Exists(appVersionPath))
                {
                    if (!FileSystemHelper.CreateDir(appVersionPath))
                    {
                        return;
                    }
                }

                string useComputername = GlobalVariables.thisComputerName.Replace("[", "").Replace("]", "").Trim();
                string file_name = Path.Combine(appVersionPath, useComputername + ".ver");

                if (File.Exists(file_name))
                {
                    FileSystemHelper.removeFileAttr(file_name);
                    File.Delete(file_name);
                }

                File.WriteAllText(file_name, thisVersion);
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"WriteVersion: {ex.GetType().Name} {ex.Message}");
            }
        }

        public static string ReadFileContentsString(string FileName)
        {
            try
            {
                string file_name = FileName;

                if (!sFileExist2(file_name))
                {
                    ErrorLogger.ErrorLogWrite("ERR", $"ReadFileContentsString: {FileName} nem található");
                    return string.Empty;
                }

                string fileString = File.ReadAllText(file_name);
                return fileString;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"ReadFileContentsString: {ex.GetType().Name} {ex.Message}");
                return string.Empty;
            }
        }

        private static bool sFileExist2(string fileName)
        {
            return File.Exists(fileName);
        }
    }

    public static class GlobalVariables
    {
        public static string defCurrentVersionPath { get; set; }
        public static string thisComputerName { get; set; }
    }

    public static class FileSystemHelper
    {
        public static bool CreateDir(string path)
        {
            try
            {
                Directory.CreateDirectory(path);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static void removeFileAttr(string fileName)
        {
            try
            {
                if (File.Exists(fileName))
                {
                    File.SetAttributes(fileName, FileAttributes.Normal);
                }
            }
            catch
            {
            }
        }
    }

    public static class ErrorLogger
    {
        public static void ErrorLogWrite(string level, string message)
        {
            // Log implementation placeholder
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

