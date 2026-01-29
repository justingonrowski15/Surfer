
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class OwnFunctions
    {
        [DllImport("kernel32.dll")]
        public static extern uint GetTickCount();

        public static string ClearHunText(string setText)
        {
            try
            {
                string newText = setText;
                newText = newText.ToLower();
                newText = newText.Replace("á", "a");
                newText = newText.Replace("é", "e");
                newText = newText.Replace("í", "i");
                newText = newText.Replace("ó", "o");
                newText = newText.Replace("ö", "o");
                newText = newText.Replace("ő", "o");
                newText = newText.Replace("ú", "u");
                newText = newText.Replace("ü", "u");
                newText = newText.Replace("ű", "u");
                return newText;
            }
            catch
            {
                return setText;
            }
        }

        public static string MakeSimpleFile(string inFileName)
        {
            try
            {
                string outFileName = ClearHunText(inFileName);
                outFileName = outFileName.Replace("'", "");
                outFileName = outFileName.Replace("/", "");
                outFileName = outFileName.Replace("--", "-");
                outFileName = outFileName.Replace(".", "");
                outFileName = outFileName.Replace(",", "");
                outFileName = outFileName.Replace("+", " ");
                outFileName = outFileName.Replace(";", "");
                outFileName = outFileName.Replace("!", "");
                outFileName = outFileName.Replace("?", "");
                outFileName = outFileName.Replace("&", "_");
                
                return outFileName.Trim();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"makeSimpleFile {ex.Message}");
                return string.Empty;
            }
        }

        public static void CopyFile(string caller, string sourceFile, string targetFile)
        {
            try
            {
                File.Copy(sourceFile, targetFile, true);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"copyFile: {caller} {ex.Message} {sourceFile} -> {targetFile}");
            }
        }

        public static void RemoveFileAttr(string fileName)
        {
            try
            {
                if (File.Exists(fileName))
                {
                    FileAttributes attributes = File.GetAttributes(fileName);
                    attributes &= ~FileAttributes.ReadOnly;
                    attributes &= ~FileAttributes.Archive;
                    File.SetAttributes(fileName, attributes);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"removeFileAttr {ex.Message}");
            }
        }

        public static string SetTextFieldNotNull(string selText)
        {
            try
            {
                if (!string.IsNullOrEmpty(selText))
                {
                    return selText.Replace("'", "chr(39)");
                }
                else
                {
                    return " ";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setTextFieldNotNull: {ex.Message}");
                return " ";
            }
        }

        public static int CheckNumeric(object checkValue)
        {
            try
            {
                if (int.TryParse(checkValue?.ToString(), out int result))
                {
                    return result;
                }
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkNumeric: {ex.Message}");
                return 0;
            }
        }

        public static long CheckLongNumeric(object checkValue)
        {
            try
            {
                if (long.TryParse(checkValue?.ToString(), out long result))
                {
                    return result;
                }
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkLongNumeric: {ex.Message}");
                return 0;
            }
        }

        public static string GetAvailableElement(object[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex]?.ToString() ?? string.Empty;
                }
                return string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetAvailableElementString(string[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex] ?? string.Empty;
                }
                return string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetAvailableElementStringWithMinus(string[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return "-";
            }
            catch
            {
                return "-";
            }
        }

        public static long GetAvailableElementLong(long[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return 0;
            }
            catch
            {
                return 0;
            }
        }

        public static int GetAvailableElementInteger(int[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return 0;
            }
            catch
            {
                return 0;
            }
        }

        public static bool GetAvailableElementBoolean(bool[] ctlArr, long intIndex)
        {
            try
            {
                if (ctlArr != null && intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

