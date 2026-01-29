
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFileStuffsServer
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct SECURITY_ATTRIBUTES
        {
            public int nLength;
            public IntPtr lpSecurityDescriptor;
            public int bInheritHandle;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int CreateDirectory(string lpPathName, ref SECURITY_ATTRIBUTES lpSecurityAttributes);

        public static void CopyFast(string Source, string Destination, object ProgressBar)
        {
            try
            {
                if (!sFileExist(Source))
                {
                    ErrorLogWrite("CATCH - ERR", "CopyFast: hibás forrásfájl: " + Source + " " + 0);
                    return;
                }

                string destDir = ExtractPath(Destination);

                if (!DirExists(destDir))
                {
                    CreateDir(destDir);
                }

                if (sFileExist(Destination))
                {
                    removeFileAttr(Destination);
                    File.Delete(Destination);
                }

                using (FileStream sourceStream = new FileStream(Source, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(Destination, FileMode.Create, FileAccess.Write))
                {
                    long fileLength = sourceStream.Length;
                    int chunkSize = 20000;
                    int whole = (int)(fileLength / chunkSize);
                    int part = (int)(fileLength % chunkSize);
                    byte[] buffer = new byte[chunkSize];
                    long pointer = 0;

                    dynamic progressBarDynamic = ProgressBar;
                    progressBarDynamic.Minimum = 0;
                    progressBarDynamic.Value = 0;
                    progressBarDynamic.Maximum = (int)fileLength;
                    progressBarDynamic.Visible = true;

                    for (int x = 0; x < whole; x++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        int bytesRead = sourceStream.Read(buffer, 0, chunkSize);
                        destStream.Write(buffer, 0, bytesRead);
                        pointer += chunkSize;

                        if (pointer < progressBarDynamic.Maximum)
                        {
                            progressBarDynamic.Value = (int)pointer;
                        }
                        else
                        {
                            progressBarDynamic.Value = progressBarDynamic.Maximum;
                        }
                    }

                    if (part > 0)
                    {
                        buffer = new byte[part];
                        sourceStream.Read(buffer, 0, part);
                        destStream.Write(buffer, 0, part);
                    }

                    progressBarDynamic.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CopyFast: " + ex.Message + " " + Source + " -> " + Destination);
            }
        }

        public static void CopyFastImport(string Source, string Destination, object ProgressBar)
        {
            try
            {
                if (!sFileExist(Source))
                {
                    ErrorLogWrite("CATCH - ERR", "CopyFast: hibás forrásfájl: " + Source + " " + 0);
                    return;
                }

                string destDir = ExtractPath(Destination);

                if (!DirExists(destDir))
                {
                    CreateDir(destDir);
                }

                if (sFileExist(Destination))
                {
                    removeFileAttr(Destination);
                    File.Delete(Destination);
                }

                using (FileStream sourceStream = new FileStream(Source, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(Destination, FileMode.Create, FileAccess.Write))
                {
                    long fileLength = sourceStream.Length;
                    int chunkSize = 20000;
                    int whole = (int)(fileLength / chunkSize);
                    int part = (int)(fileLength % chunkSize);
                    byte[] buffer = new byte[chunkSize];
                    long pointer = 0;

                    dynamic progressBarDynamic = ProgressBar;
                    progressBarDynamic.Minimum = 0;
                    progressBarDynamic.Value = 0;
                    progressBarDynamic.Maximum = (int)fileLength;
                    progressBarDynamic.Visible = true;

                    for (int x = 0; x < whole; x++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        int bytesRead = sourceStream.Read(buffer, 0, chunkSize);
                        destStream.Write(buffer, 0, bytesRead);
                        pointer += chunkSize;

                        if (pointer < progressBarDynamic.Maximum)
                        {
                            progressBarDynamic.Value = (int)pointer;
                        }
                        else
                        {
                            progressBarDynamic.Value = progressBarDynamic.Maximum;
                        }
                    }

                    if (part > 0)
                    {
                        buffer = new byte[part];
                        sourceStream.Read(buffer, 0, part);
                        destStream.Write(buffer, 0, part);
                    }

                    progressBarDynamic.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CopyFastImport: " + ex.Message);
            }
        }

        public static string ExtractPath(string FullPath)
        {
            try
            {
                int iPos = FullPath.LastIndexOf("\\");
                if (iPos > 0)
                {
                    return FullPath.Substring(0, iPos);
                }
                return FullPath;
            }
            catch
            {
                return FullPath;
            }
        }

        public static string ExtractFileName(string FullPath)
        {
            try
            {
                int iPos = FullPath.LastIndexOf("\\");
                if (iPos > 0)
                {
                    return FullPath.Substring(iPos + 1);
                }
                return FullPath;
            }
            catch
            {
                return FullPath;
            }
        }

        public static bool DirExists(string sDirName)
        {
            try
            {
                if (string.IsNullOrEmpty(sDirName))
                {
                    return false;
                }
                return Directory.Exists(sDirName);
            }
            catch
            {
                return false;
            }
        }

        public static bool CreateDir(string PathName)
        {
            try
            {
                SECURITY_ATTRIBUTES security = new SECURITY_ATTRIBUTES();
                int lRet = CreateDirectory(PathName, ref security);
                return lRet != 0;
            }
            catch
            {
                return false;
            }
        }

        public static int FileExistOrNot(string strFile)
        {
            try
            {
                if (!File.Exists(strFile))
                {
                    return -1;
                }

                FileInfo fileInfo = new FileInfo(strFile);
                long lSize = fileInfo.Length;

                if (lSize == 0)
                {
                    return 0;
                }
                else if (lSize > 0)
                {
                    return 1;
                }
                else
                {
                    return -1;
                }
            }
            catch
            {
                return -1;
            }
        }

        public static bool DirectoryExists(string DirectoryName, string Path, bool CreateDirectoryIfNotExist = false)
        {
            try
            {
                bool fRet;
                string fullPath = System.IO.Path.Combine(Path, DirectoryName);

                if (DirExists(fullPath))
                {
                    fRet = true;
                }
                else
                {
                    if (CreateDirectoryIfNotExist)
                    {
                        fRet = CreateDir(fullPath);
                    }
                    else
                    {
                        fRet = false;
                    }
                }

                return fRet;
            }
            catch
            {
                return false;
            }
        }

        private static bool sFileExist(string filePath)
        {
            return File.Exists(filePath);
        }

        private static void removeFileAttr(string filePath)
        {
            try
            {
                File.SetAttributes(filePath, FileAttributes.Normal);
            }
            catch
            {
            }
        }

        private static void ErrorLogWrite(string type, string message)
        {
        }
    }
}

