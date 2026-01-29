
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    /// <summary>
    /// Legacy security module - NOT USED
    /// Converted from VB6 modComSecurity_NotUsed
    /// All methods are commented out in original source
    /// </summary>
    public static class ComSecurityNotUsed
    {
        // Declare Function GetDriveType Lib "KERNEL32" _
        // Alias "GetDriveTypeA" (ByVal nDrive As String) As Long
        
        // Public Const DRIVE_CDROM = 5
        
        // Private Declare Function GetLogicalDriveStrings Lib "KERNEL32" _
        //     Alias "GetLogicalDriveStringsA" _
        //     (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
        
        // Private Declare Function SetVolumeLabel Lib "KERNEL32" Alias "SetVolumeLabelA" (ByVal lpRootPathName As String, ByVal lpVolumeName As String) As Long
        
        /*
        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int GetDriveType(string nDrive);

        private const int DRIVE_CDROM = 5;

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int GetLogicalDriveStrings(int nBufferLength, StringBuilder lpBuffer);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int SetVolumeLabel(string lpRootPathName, string lpVolumeName);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int GetVolumeInformation(
            string lpRootPathName,
            StringBuilder lpVolumeNameBuffer,
            int nVolumeNameSize,
            int lpVolumeSerialNumber,
            int lpMaximumComponentLength,
            int lpFileSystemFlags,
            StringBuilder lpFileSystemNameBuffer,
            int nFileSystemNameSize);

        public static void CheckSecurity(string drive, string path, string fileName)
        {
            try
            {
                string fullPath = drive + path + fileName;
                if (FileExists(fullPath))
                {
                    string fileContent = ReadStringFromFile(fullPath);
                    string securityValue = GetSecurityValue(drive);
                    
                    if (fileContent != securityValue)
                    {
                        KeyError("3");
                    }
                }
                else
                {
                    KeyError("2");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CheckSecurity: " + ex.Message);
            }
        }

        public static void CheckDrive(string drives)
        {
            try
            {
                int pos = 0;
                string drive;
                string selDrive = string.Empty;
                bool foundKeyDrive = false;

                while (pos < drives.Length && drives[pos] != '\0')
                {
                    if (pos + 2 < drives.Length)
                    {
                        drive = drives.Substring(pos, 3);
                        pos += 4;

                        if (drive != "A:\\")
                        {
                            string volumeName = GetVolumeName(drive.ToUpper());
                            if (volumeName.Trim() == "42NETSEC")
                            {
                                selDrive = drive;
                                CheckSecurity(selDrive, GlobalVariables.secPath, GlobalVariables.secFile);
                                foundKeyDrive = true;
                                break;
                            }
                        }
                    }
                    else
                    {
                        break;
                    }
                }

                if (!foundKeyDrive)
                {
                    KeyError("1");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CheckDrive: " + ex.Message);
            }
        }

        public static bool DriveChangeName(string sDrive, string sDriveLabel)
        {
            try
            {
                sDrive = sDrive.Substring(0, 1) + ":\\";
                return SetVolumeLabel(sDrive, sDriveLabel) != 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "DriveChangeName: " + ex.Message);
                return false;
            }
        }

        public static string GetVolumeName(string drive = "C:\\")
        {
            try
            {
                StringBuilder sBuffer = new StringBuilder(255);

                // fix bad parameter values
                if (drive.Length == 1)
                {
                    drive = drive + ":\\";
                }
                if (drive.Length == 2 && drive.EndsWith(":"))
                {
                    drive = drive + "\\";
                }

                int result = GetVolumeInformation(
                    drive,
                    sBuffer,
                    sBuffer.Capacity,
                    0,
                    0,
                    0,
                    new StringBuilder(255),
                    255);

                if (result != 0)
                {
                    string volumeName = sBuffer.ToString();
                    int nullIndex = volumeName.IndexOf('\0');
                    if (nullIndex >= 0)
                    {
                        return volumeName.Substring(0, nullIndex);
                    }
                    return volumeName;
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetVolumeName: " + ex.Message);
                return string.Empty;
            }
        }

        public static string GetDriveStrings()
        {
            try
            {
                int result = GetLogicalDriveStrings(0, null);
                
                if (result > 0)
                {
                    StringBuilder strDrives = new StringBuilder(result);
                    result = GetLogicalDriveStrings(result, strDrives);

                    if (result == 0)
                    {
                        return string.Empty;
                    }
                    else
                    {
                        return strDrives.ToString();
                    }
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetDriveStrings: " + ex.Message);
                return string.Empty;
            }
        }

        public static bool DriveExists(string sDrive)
        {
            try
            {
                if (string.IsNullOrEmpty(sDrive))
                {
                    return false;
                }

                StringBuilder buffer = new StringBuilder(64);
                GetLogicalDriveStrings(buffer.Capacity, buffer);

                string drives = buffer.ToString();
                return drives.IndexOf(sDrive.Substring(0, 1), StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "DriveExists: " + ex.Message);
                return false;
            }
        }

        public static void GoAndCheck()
        {
            try
            {
                CheckSecurity("C:\\", GlobalVariables.secPath, GlobalVariables.secFile);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "goAndCheck: " + ex.Message);
            }
        }

        public static void ListDrive(string drives)
        {
            try
            {
                int pos = 0;
                string drive;

                while (pos < drives.Length && drives[pos] != '\0')
                {
                    if (pos + 2 < drives.Length)
                    {
                        drive = drives.Substring(pos, 3);
                        pos += 4;
                        
                        string driveInfo = drive.ToUpper() + GetVolumeName(drive);
                        // UI interaction removed - would need to be handled by calling code
                        // Original: frmName.lstDrives.AddItem UCase(drive) & GetVolumeName(drive)
                    }
                    else
                    {
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "ListDrive: " + ex.Message);
            }
        }

        // Helper methods referenced but not defined in original module
        private static bool FileExists(string path)
        {
            return File.Exists(path);
        }

        private static string ReadStringFromFile(string path)
        {
            return File.ReadAllText(path);
        }

        private static string GetSecurityValue(string drive)
        {
            // Implementation would depend on external module
            return string.Empty;
        }

        private static void KeyError(string errorCode)
        {
            // Implementation would depend on external module
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Implementation would depend on external module
        }

        // Placeholder for global variables referenced
        private static class GlobalVariables
        {
            public static string secPath = string.Empty;
            public static string secFile = string.Empty;
        }
        */
    }
}

