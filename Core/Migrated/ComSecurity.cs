```csharp
using System;
using System.IO;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;
using Microsoft.Win32;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSecurity
    {
        private const bool DisplayErrorMsg = false;
        public const string defAdminPwd = "78877";
        
        private const string webUrlCheck = "http://www.42netmedia.com/admin/resources/date/setup.php?";
        public const string regKeyPath = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\SysRun";
        public const string regTitle_Setup = "service";
        public const string regKeyPath_CustomerNR = "HKEY_LOCAL_MACHINE\\SOFTWARE\\42NET\\User\\NR";
        public const string regTitle_CustomerNR = "nr";
        
        public static string lccEndDate = string.Empty;
        public static int lccDaysRemain = 0;
        public static string lccNowTime = string.Empty;
        public static string lccNextCheckTime_Web = string.Empty;
        public static string lccNextCheckTime_Local = string.Empty;
        
        public static bool secOldMode = false;
        public static bool allowNewStuffs = false;

        public static long GetSerialNumber(string strDrive)
        {
            try
            {
                DriveInfo drive = new DriveInfo(strDrive);
                string volumeLabel = drive.VolumeLabel;
                
                uint serialNumber = 0;
                uint maxComponentLength = 0;
                uint fileSystemFlags = 0;
                StringBuilder volumeName = new StringBuilder(256);
                StringBuilder fileSystemName = new StringBuilder(256);
                
                if (GetVolumeInformation(strDrive, volumeName, (uint)volumeName.Capacity, 
                    out serialNumber, out maxComponentLength, out fileSystemFlags, 
                    fileSystemName, (uint)fileSystemName.Capacity))
                {
                    return serialNumber;
                }
                
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetSerialNumber: " + ex.Message);
                return 0;
            }
        }

        [System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true, CharSet = System.Runtime.InteropServices.CharSet.Auto)]
        private static extern bool GetVolumeInformation(
            string lpRootPathName,
            StringBuilder lpVolumeNameBuffer,
            uint nVolumeNameSize,
            out uint lpVolumeSerialNumber,
            out uint lpMaximumComponentLength,
            out uint lpFileSystemFlags,
            StringBuilder lpFileSystemNameBuffer,
            uint nFileSystemNameSize);

        private static string checkFileModifiedDate_Security(string selFile)
        {
            try
            {
                if (!File.Exists(selFile)) return string.Empty;
                
                FileInfo fileInfo = new FileInfo(selFile);
                return fileInfo.LastWriteTime.ToShortDateString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkFileModifiedDate_Security: " + ex.Message);
                return string.Empty;
            }
        }

        public static string ReadingStringFromFile_Security(string fileName)
        {
            try
            {
                string variable1 = File.ReadAllText(fileName);
                return variable1.Trim();
            }
            catch
            {
                return string.Empty;
            }
        }

        public static void WriteStringToFile_Security(string selFile, string selValue)
        {
            try
            {
                if (File.Exists(selFile))
                {
                    File.SetAttributes(selFile, FileAttributes.Normal);
                    File.Delete(selFile);
                }
                
                File.WriteAllText(selFile, selValue.Trim());
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "WriteStringToFile_Security: " + ex.Message);
            }
        }

        private static string getHardwareValue()
        {
            try
            {
                string hardwareNR = GetSerialNumber("C:\\").ToString().Trim();
                return XOREncryption(addPrePosts_Setup(hardwareNR), hardwareNR);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getHardwareValue: " + ex.Message);
                return string.Empty;
            }
        }

        private static string getHardwareValueForCheck()
        {
            try
            {
                string hardwareNR = GetSerialNumber("C:\\").ToString().Trim();
                return hardwareNR;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getHardwareValueForCheck: " + ex.Message);
                return string.Empty;
            }
        }

        public static string getStringValueFromRegistry(string selKey, string selName, int knownLength)
        {
            try
            {
                string resultString = GetStringValue(selKey, selName);
                if (resultString.Length >= knownLength)
                {
                    return resultString.Substring(0, knownLength);
                }
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getStringValueFromRegistry: " + ex.Message);
                return string.Empty;
            }
        }

        public static void goAndCheckNewWay()
        {
            try
            {
                if (!goAndCheck1(false))
                {
                    goAndCheck2();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "goAndCheckNewWay: " + ex.Message);
            }
        }

        public static void CheckSecurityOldMode()
        {
            try
            {
                string secDrive = "C:\\";
                string secPath = "_sec\\";
                string secFile = "security.sec";
                
                secOldMode = true;
                
                string fullPath = secDrive + secPath + secFile;
                
                if (File.Exists(fullPath))
                {
                    string value1 = ReadingStringFromFile_Security(fullPath).Replace("\r\n", "").Trim();
                    string value2 = getSecurityValueOld(secDrive).Replace("\r\n", "").Trim();
                    
                    if (value1 != value2)
                    {
                        keyError("3");
                    }
                }
                else
                {
                    keyError("2");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CheckSecurityOldMode: " + ex.Message);
            }
        }

        private static bool goAndCheck1(bool toNotifyAndEnd)
        {
            try
            {
                string stringValue = getStringValueFromRegistry(regKeyPath, regTitle_Setup, getHardwareValue().Length).Trim();
                string stringForLog;
                
                if (stringValue == getHardwareValue())
                {
                    stringForLog = DateTime.Now + " new key found";
                    return true;
                }
                else
                {
                    stringForLog = DateTime.Now + " new key not found";
                    
                    if (toNotifyAndEnd)
                    {
                        keyError("4", DateTime.Now + " at end new key not found, application terminates");
                    }
                    return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "goAndCheck1: " + ex.Message);
                return false;
            }
        }

        public static void goAndCheck2()
        {
            try
            {
                string secDrive = "C:\\";
                string secPath = "_sec\\";
                string secFile = "security.sec";
                string secFileFullPath = secDrive + secPath + secFile;
                string stringForLog = DateTime.Now + " try find old key";
                
                if (File.Exists(secFileFullPath))
                {
                    if (ReadingStringFromFile_Security(secFileFullPath) == getSecurityValueOld(secDrive))
                    {
                        stringForLog = DateTime.Now + " old key found, move to new";
                        
                        if (!secOldMode)
                        {
                            CreateKey(regKeyPath);
                            SetStringValue(regKeyPath, regTitle_Setup, getHardwareValue());
                        }
                    }
                    else
                    {
                        stringForLog = DateTime.Now + " old key (sec file) found, but wrong string value";
                        keyError("3", stringForLog);
                    }
                    
                    if (!secOldMode)
                    {
                        stringForLog = DateTime.Now + " remove old key";
                        
                        if (goAndCheck1(true))
                        {
                            File.SetAttributes(secFileFullPath, FileAttributes.Normal);
                            File.Delete(secFileFullPath);
                        }
                    }
                }
                else
                {
                    stringForLog = DateTime.Now + " neader old key not found";
                    keyError("2", stringForLog);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CheckSecurity2: " + ex.Message);
            }
        }

        private static void keyError(string flag, string logString = "")
        {
            System.Windows.Forms.MessageBox.Show("No hardware key! Application will terminate!" + flag, 
                "Critical", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            Environment.Exit(0);
        }

        private static string getSecurityValueOld(string selDrive)
        {
            return secEnCrypt(GetSerialNumber(selDrive).ToString());
        }

        private static string secEnCrypt(string text)
        {
            return EncryptText(addPrePosts_Setup(text), "11");
        }

        private static string addPrePosts_Setup(string text)
        {
            return "42security" + text + "00000000";
        }

        private static string addPrePosts_Check(string text)
        {
            return "42blablabl" + text + "99999999";
        }

        public static string EncryptText(string strText, string strPwd)
        {
            try
            {
                strPwd = strPwd.ToUpper();
                StringBuilder strBuff = new StringBuilder();
                
                if (strPwd.Length > 0)
                {
                    for (int i = 0; i < strText.Length; i++)
                    {
                        int c = (int)strText[i];
                        c = c + (int)strPwd[i % strPwd.Length];
                        strBuff.Append((char)(c & 0xFF));
                    }
                }
                else
                {
                    strBuff.Append(strText);
                }
                
                return strBuff.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "EncryptText: " + ex.Message);
                return string.Empty;
            }
        }

        public static string DecryptText(string strText, string strPwd)
        {
            try
            {
                strPwd = strPwd.ToUpper();
                StringBuilder strBuff = new StringBuilder();
                
                if (strPwd.Length > 0)
                {
                    for (int i = 0; i < strText.Length; i++)
                    {
                        int c = (int)strText[i];
                        c = c - (int)strPwd[i % strPwd.Length];
                        strBuff.Append((char)(c & 0xFF));
                    }
                }
                else
                {
                    strBuff.Append(strText);
                }
                
                return strBuff.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "DecryptText: " + ex.Message);
                return string.Empty;
            }
        }

        public static string XORDecryption(string codeKey, string dataIn)
        {
            try
            {
                StringBuilder strDataOut = new StringBuilder();
                
                for (int lonDataPtr = 1; lonDataPtr <= dataIn.Length / 2; lonDataPtr++)
                {
                    int intXOrValue1 = Convert.ToInt32(dataIn.Substring((2 * lonDataPtr) - 2, 2), 16);
                    int intXOrValue2 = (int)codeKey[((lonDataPtr - 1) % codeKey.Length)];
                    
                    strDataOut.Append((char)(intXOrValue1 ^ intXOrValue2));
                }
                
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "XORDecryption: " + ex.Message);
                return string.Empty;
            }
        }

        public static string XOREncryption(string codeKey, string dataIn)
        {
            try
            {
                StringBuilder strDataOut = new StringBuilder();
                
                for (int lonDataPtr = 0; lonDataPtr < dataIn.Length; lonDataPtr++)
                {
                    int intXOrValue1 = (int)dataIn[lonDataPtr];
                    int intXOrValue2 = (int)codeKey[lonDataPtr % codeKey.Length];
                    
                    int temp = intXOrValue1 ^ intXOrValue2;
                    string tempstring = temp.ToString("X");
                    if (tempstring.Length == 1) tempstring = "0" + tempstring;
                    
                    strDataOut.Append(tempstring);
                }
                
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "XOREncryption: " + ex.Message);
                return string.Empty;
            }
        }

        public static string GetStringValue(string subKey, string entry)
        {
            try
            {
                string mainKey;
                string subKeyPath;
                
                ParseKey(subKey, out mainKey, out subKeyPath);
                
                using (RegistryKey key = GetRegistryKey(mainKey))
                {
                    if (key != null)
                    {
                        using (RegistryKey subKeyObj = key.OpenSubKey(subKeyPath))
                        {
                            if (subKeyObj != null)
                            {
                                object value = subKeyObj.GetValue(entry);
                                if (value != null)
                                {
                                    return value.ToString().Trim().TrimEnd('\0');
                                }
                            }
                        }
                    }
                }
                
                return "Error";
            }
            catch
            {
                return "Error";
            }
        }

        public static void CreateKey(string subKey)
        {
            try
            {
                string mainKey;
                string subKeyPath;
                
                ParseKey(subKey, out mainKey, out subKeyPath);
                
                using (RegistryKey key = GetRegistryKey(mainKey))
                {
                    if (key != null)
                    {
                        key.CreateSubKey(subKeyPath);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CreateKey: " + ex.Message);
            }
        }

        public static void SetStringValue(string subKey, string entry, string value)
        {
            try
            {
                string mainKey;
                string subKeyPath;
                
                ParseKey(subKey, out mainKey, out subKeyPath);
                
                using (RegistryKey key = GetRegistryKey(mainKey))
                {
                    if (key != null)
                    {
                        using
