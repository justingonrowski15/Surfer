
using System;
using System.IO;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComFileStuffs
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern bool CreateDirectory(string lpPathName, IntPtr lpSecurityAttributes);

        public static void CopyFast(string source, string destination, object progressBar)
        {
            try
            {
                if (!sFileExist(source))
                {
                    ErrorLogWrite("CATCH-ERR", $"CopyFast: hibás forrásfájl: {source}");
                    return;
                }

                string destDir = ExtractPath(destination);

                if (!DirExists(destDir))
                {
                    CreateDir(destDir);
                }

                if (sFileExist(destination))
                {
                    removeFileAttr(destination);
                    File.Delete(destination);
                }

                using (FileStream sourceStream = new FileStream(source, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(destination, FileMode.Create, FileAccess.Write))
                {
                    long fileLength = sourceStream.Length;
                    int whole = (int)(fileLength / 20000);
                    int part = (int)(fileLength % 20000);
                    byte[] buffer = new byte[20000];
                    long pointer = 0;

                    dynamic pb = progressBar;
                    pb.Minimum = 0;
                    pb.Value = 0;
                    pb.Maximum = (int)Math.Min(fileLength, int.MaxValue);
                    pb.Visible = true;

                    for (int x = 0; x < whole; x++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        sourceStream.Read(buffer, 0, 20000);
                        destStream.Write(buffer, 0, 20000);
                        pointer += 20000;
                        if (pointer < pb.Maximum)
                        {
                            pb.Value = (int)pointer;
                        }
                        else
                        {
                            pb.Value = pb.Maximum;
                        }
                    }

                    if (part > 0)
                    {
                        byte[] partBuffer = new byte[part];
                        sourceStream.Read(partBuffer, 0, part);
                        destStream.Write(partBuffer, 0, part);
                    }

                    pb.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFast: {ex.Message} {source} -> {destination}");
            }
        }

        public static void CopyFastImport(string source, string destination, object progressBar)
        {
            try
            {
                if (!sFileExist(source))
                {
                    ErrorLogWrite("CATCH-ERR", $"CopyFast: hibás forrásfájl: {source}");
                    return;
                }

                string destDir = ExtractPath(destination);

                if (!DirExists(destDir))
                {
                    CreateDir(destDir);
                }

                if (sFileExist(destination))
                {
                    removeFileAttr(destination);
                    File.Delete(destination);
                }

                using (FileStream sourceStream = new FileStream(source, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(destination, FileMode.Create, FileAccess.Write))
                {
                    long fileLength = sourceStream.Length;
                    int whole = (int)(fileLength / 20000);
                    int part = (int)(fileLength % 20000);
                    byte[] buffer = new byte[20000];
                    long pointer = 0;

                    dynamic pb = progressBar;
                    pb.Minimum = 0;
                    pb.Value = 0;
                    pb.Maximum = (int)Math.Min(fileLength, int.MaxValue);
                    pb.Visible = true;

                    for (int x = 0; x < whole; x++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        sourceStream.Read(buffer, 0, 20000);
                        destStream.Write(buffer, 0, 20000);
                        pointer += 20000;
                        if (pointer < pb.Maximum)
                        {
                            pb.Value = (int)pointer;
                        }
                        else
                        {
                            pb.Value = pb.Maximum;
                        }
                    }

                    if (part > 0)
                    {
                        byte[] partBuffer = new byte[part];
                        sourceStream.Read(partBuffer, 0, part);
                        destStream.Write(partBuffer, 0, part);
                    }

                    pb.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFastImport: {ex.Message}");
            }
        }

        public static void CopyFast_SimpleCLX(string caller, string source, string destination, object progressBar)
        {
            try
            {
                if (!sFileExist2(source))
                {
                    ErrorLogWrite("CATCH-ERR", $"CopyFast_SimpleCLX: hibás forrásfájl: {source}");
                    return;
                }

                string destDir = ExtractPath(destination);

                if (!DirExists(destDir))
                {
                    CreateDir(destDir);
                }

                if (sFileExist2(destination))
                {
                    removeFileAttr(destination);
                    File.Delete(destination);
                }

                using (FileStream sourceStream = new FileStream(source, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(destination, FileMode.Create, FileAccess.Write))
                {
                    long fileLength = sourceStream.Length;
                    int whole = (int)(fileLength / 20000);
                    int part = (int)(fileLength % 20000);
                    byte[] buffer = new byte[20000];
                    long pointer = 0;

                    dynamic pb = progressBar;
                    pb.Minimum = 0;
                    pb.Value = 0;
                    pb.Maximum = (int)Math.Min(fileLength, int.MaxValue);
                    pb.Visible = true;

                    for (int x = 0; x < whole; x++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        sourceStream.Read(buffer, 0, 20000);
                        destStream.Write(buffer, 0, 20000);
                        pointer += 20000;
                        if (pointer < pb.Maximum)
                        {
                            pb.Value = (int)pointer;
                        }
                        else
                        {
                            pb.Value = pb.Maximum;
                        }
                    }

                    if (part > 0)
                    {
                        byte[] partBuffer = new byte[part];
                        sourceStream.Read(partBuffer, 0, part);
                        destStream.Write(partBuffer, 0, part);
                    }

                    pb.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFast_SimpleCLX: {caller} {ex.Message} {source} -> {destination}");
            }
        }

        public static string ExtractPath(string fullPath)
        {
            try
            {
                int iPos = fullPath.LastIndexOf("\\");
                if (iPos > 0)
                {
                    return fullPath.Substring(0, iPos);
                }
                return fullPath;
            }
            catch
            {
                return fullPath;
            }
        }

        public static string ExtractFileName(string fullPath)
        {
            try
            {
                int iPos = fullPath.LastIndexOf("\\");
                if (iPos > 0)
                {
                    return fullPath.Substring(iPos + 1);
                }
                return fullPath;
            }
            catch
            {
                return fullPath;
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

        public static bool CreateDir(string pathName)
        {
            try
            {
                if (!Directory.Exists(pathName))
                {
                    Directory.CreateDirectory(pathName);
                }
                return true;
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
                if (fileInfo.Length == 0)
                {
                    return 0;
                }
                else if (fileInfo.Length > 0)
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

        public static bool DirectoryExists(string directoryName, string path, bool createDirectoryIfNotExist = false)
        {
            try
            {
                string fullPath = Path.Combine(path, directoryName);
                
                if (DirExists(fullPath))
                {
                    return true;
                }
                else
                {
                    if (createDirectoryIfNotExist)
                    {
                        return CreateDir(fullPath);
                    }
                    else
                    {
                        return false;
                    }
                }
            }
            catch
            {
                return false;
            }
        }

        public static void renameFileTo42Format(string oldFile)
        {
            try
            {
                string tmpFileName = oldFile.ToLower();
                tmpFileName = tmpFileName.Replace(".wav", "." + defVoiceExt);
                tmpFileName = tmpFileName.Replace(".mp3", "." + defVoiceExt);
                tmpFileName = tmpFileName.Replace(".ogg", "." + defVoiceExt);
                tmpFileName = tmpFileName.Replace(".wma", "." + defVoiceExt);
                tmpFileName = tmpFileName.Replace(".raw", "." + defVoiceExt);

                File.Move(oldFile, tmpFileName);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"renameFileTo42Format: {ex.Message}");
            }
        }

        private static bool sFileExist(string path)
        {
            return File.Exists(path);
        }

        private static bool sFileExist2(string path)
        {
            return File.Exists(path);
        }

        private static void removeFileAttr(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.SetAttributes(path, FileAttributes.Normal);
                }
            }
            catch
            {
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
        }

        private static string defVoiceExt = "42v";
    }
}

