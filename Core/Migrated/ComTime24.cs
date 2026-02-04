```csharp
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComTime24
    {
        private static BASS_CHANNELINFO info;

        [StructLayout(LayoutKind.Sequential)]
        private struct SYSTEMTIME
        {
            public short wYear;
            public short wMonth;
            public short wDayOfWeek;
            public short wDay;
            public short wHour;
            public short wMinute;
            public short wSecond;
            public short wMilliseconds;
        }

        public static int TempStreamHandleForMSLength;

        [DllImport("kernel32.dll")]
        private static extern void GetSystemTime(out SYSTEMTIME lpSystemTime);

        private static SYSTEMTIME theTime;
        private static SYSTEMTIME theTime2;

        public static bool checkMMSVersion(string componentIS, string versionString)
        {
            try
            {
                bool blnReturnValue = false;
                string[] thisVersionStringArray = versionString.Split('.');
                int versionMajorNumber = modCommon.checkNumeric(modCommon.getAvailableElementString(thisVersionStringArray, 0));

                switch (componentIS)
                {
                    case "engine":
                        if (versionMajorNumber == 10)
                            blnReturnValue = true;
                        break;
                    case "dj":
                        if (versionMajorNumber == 7)
                            blnReturnValue = true;
                        break;
                    case "editor":
                        if (versionMajorNumber == 4)
                            blnReturnValue = true;
                        break;
                    case "recorder":
                        if (versionMajorNumber == 6)
                            blnReturnValue = true;
                        break;
                }

                System.Diagnostics.Debug.WriteLine($"{componentIS}: {versionString}");
                return blnReturnValue;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"checkMMSVersion: {ex.Message}");
                return false;
            }
        }

        public static string getMMSVersionNotification()
        {
            try
            {
                string strReturn;

                if (modCommon.defSelectedLanguageCode != "hu")
                {
                    strReturn = "Invalid sound engine detected." + Environment.NewLine +
                                "It is highly recommended to run" + Environment.NewLine + 
                                "recent ComponentRegister from 42NETMedia!";
                }
                else
                {
                    strReturn = "A munkaállomáson egy korábbi audio rendszert telepítettek!" + Environment.NewLine + 
                                "A program megfelelő működése érdekében" + Environment.NewLine +
                                "javasoljuk a 42NETMedia által kiadott legfrissebb ComponentRegister futtatását.";
                }

                return strReturn;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"getMMSVersionNotification: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetShortDayName3Digits(string selDate)
        {
            try
            {
                DateTime date = DateTime.Parse(selDate);
                int dayNumber = (int)date.DayOfWeek + 1;
                string myday = string.Empty;

                switch (dayNumber)
                {
                    case 1: myday = modCommon.sysDay3Digits[1]; break;
                    case 2: myday = modCommon.sysDay3Digits[2]; break;
                    case 3: myday = modCommon.sysDay3Digits[3]; break;
                    case 4: myday = modCommon.sysDay3Digits[4]; break;
                    case 5: myday = modCommon.sysDay3Digits[5]; break;
                    case 6: myday = modCommon.sysDay3Digits[6]; break;
                    case 7: myday = modCommon.sysDay3Digits[7]; break;
                }

                return myday;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetDay(DateTime dattime)
        {
            int myweekday = (int)dattime.DayOfWeek + 1;
            string myday = string.Empty;

            switch (myweekday)
            {
                case 1: myday = modCommon.sysDayNormal[1]; break;
                case 2: myday = modCommon.sysDayNormal[2]; break;
                case 3: myday = modCommon.sysDayNormal[3]; break;
                case 4: myday = modCommon.sysDayNormal[4]; break;
                case 5: myday = modCommon.sysDayNormal[5]; break;
                case 6: myday = modCommon.sysDayNormal[6]; break;
                case 7: myday = modCommon.sysDayNormal[7]; break;
            }

            return myday;
        }

        public static string GetShortDayNameNormal(int dayNumber)
        {
            string myday = string.Empty;

            switch (dayNumber)
            {
                case 1: myday = modCommon.sysDay1Digit[2]; break;
                case 2: myday = modCommon.sysDay1Digit[3]; break;
                case 3: myday = modCommon.sysDay1Digit[4]; break;
                case 4: myday = modCommon.sysDay1Digit[5]; break;
                case 5: myday = modCommon.sysDay1Digit[6]; break;
                case 6: myday = modCommon.sysDay1Digit[7]; break;
                case 7: myday = modCommon.sysDay1Digit[1]; break;
            }

            return myday;
        }

        public static long GetFileLength(int pflDevice, string selFile)
        {
            try
            {
                Bass.BASS_SetDevice(pflDevice);
                int infoHandle = Bass.BASS_StreamCreateFile(selFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                long length = Bass.BASS_ChannelGetLength(infoHandle, BASSMode.BASS_POS_BYTE);
                Bass.BASS_StreamFree(infoHandle);
                return length;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"GetFileLength: {ex.Message}");
                return 0;
            }
        }

        public static string getTheTime()
        {
            GetSystemTime(out theTime);
            return theTime.wHour.ToString() + theTime.wMinute.ToString() + theTime.wSecond.ToString() + theTime.wMilliseconds.ToString();
        }

        public static int getTheTimeMS()
        {
            GetSystemTime(out theTime);
            return theTime.wMilliseconds;
        }

        public static long getTheTimeInMS()
        {
            try
            {
                GetSystemTime(out theTime);
                DateTime now = DateTime.Now;
                return (((now.Hour * 3600) + (now.Minute * 60) + now.Second) * 1000) + theTime.wMilliseconds;
            }
            catch
            {
                return 0;
            }
        }

        public static string GetFormatedTimeWithMs()
        {
            try
            {
                GetSystemTime(out theTime2);
                return DateTime.Now.ToString() + "." + theTime2.wMilliseconds.ToString("000");
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetTimeOwnFormatted_DoubleForHugeLengths(double length)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(length / 1000);
                
                string hrs = result.ToString("HH");
                string mins = result.ToString("mm");
                string secs = result.ToString("ss");

                return modCommon.GetThisLangText(modCommon.sysCaptions_common_expression[152], $"{hrs}|{mins}|{secs}");
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"GetTimeOwnFormatted_DoubleForHugeLengths: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetTimeOwnFormatted(int length)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(length / 1000.0);

                string hrs = result.ToString("HH");
                string mins = result.ToString("mm");
                string secs = result.ToString("ss");

                return modCommon.GetThisLangText(modCommon.sysCaptions_common_expression[152], $"{hrs}|{mins}|{secs}");
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"GetTimeOwnFormatted: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetTimeOwnFormatted_ShorterDesc(int length)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(length / 1000.0);

                string dispLength = result.ToString("HH") + " h " +
                                    result.ToString("mm") + " m " +
                                    result.ToString("ss") + " s";

                return dispLength;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"GetTimeOwnFormatted_ShorterDesc: {ex.Message}");
                return string.Empty;
            }
        }

        public static string setDblTime(string dateText)
        {
            DateTime date = DateTime.Parse(dateText);
            return date.ToString("yyyyMMdd,HHmmss");
        }

        public static bool IsTime2(string time)
        {
            try
            {
                if (DateTime.TryParse(time, out DateTime dt))
                {
                    string strTime = time.ToString();
                    if (!strTime.Contains("#.#"))
                    {
                        if (dt.Date == DateTime.MinValue.Date)
                        {
                            return true;
                        }
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        public static string GetTimeWithHour(double dSeconds)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(dSeconds);
                return result.ToString("HH:mm:ss");
            }
            catch
            {
                return "00:00:00";
            }
        }

        public static int GetTimeInSeconds(string strTime)
        {
            try
            {
                strTime = strTime.Replace("_", "0");
                int strDay = int.Parse(strTime.Substring(0, 2)) + 1;
                string strDayFormatted = strDay.ToString("00");

                DateTime baseDate = new DateTime(1970, 1, 1, 0, 0, 0);
                DateTime targetDate = DateTime.Parse($"1970.01.{strDayFormatted}{strTime.Substring(strTime.Length - 9)}");
                
                return (int)(targetDate - baseDate).TotalSeconds;
            }
            catch
            {
                return 0;
            }
        }

        public static string GetTimeWithDay(double dSeconds)
        {
            try
            {
                DateTime baseDate = new DateTime(1970, 1, 1, 0, 0, 0);
                DateTime result = baseDate.AddSeconds(dSeconds);
                
                int strDay = result.Day - 1;
                string strDayFormatted = strDay.ToString("00");

                return strDayFormatted + ". " + result.ToString("HH:mm:ss");
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetShortTime(double dSeconds)
        {
            try
            {
                if (dSeconds < 3600)
                {
                    DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                    DateTime result = baseTime.AddSeconds(dSeconds);
                    return result.ToString("mm:ss");
                }
                else
                {
                    DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                    DateTime result = baseTime.AddSeconds(dSeconds);
                    return result.ToString("H:mm:ss");
                }
            }
            catch
            {
                return "00:00";
            }
        }

        public static string GetShortMSTime(double dSeconds)
        {
            try
            {
                int msTime = (int)(dSeconds * 1000);
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(dSeconds);
                
                string ms = (msTime % 1000).ToString("000");
                return result.ToString("mm:ss") + "." + ms;
            }
            catch
            {
                return "00:00.000";
            }
        }

        public static string GetTimeWithMS(int dMiliSeconds)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(dMiliSeconds / 1000.0);
                
                string ms = (dMiliSeconds % 1000).ToString("000");
                return result.ToString("HH:mm:ss") + "." + ms;
            }
            catch
            {
                return "00:00:00.000";
            }
        }

        public static string GetShortTimeWithMS(int dMiliSeconds)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(dMiliSeconds / 1000.0);
                
                string ms = (dMiliSeconds % 1000).ToString("000");
                return result.ToString("mm:ss") + "." + ms;
            }
            catch
            {
                return "00:00.000";
            }
        }

        public static string GetShortTimeWithShortMS(int dMiliSeconds)
        {
            try
            {
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = baseTime.AddSeconds(dMiliSeconds / 1000.0);
                
                string ms = ((dMiliSeconds % 1000) / 100).ToString("0");
                return result.ToString("mm:ss") + "." + ms;
            }
            catch
            {
                return "00:00.0";
            }
        }

        public static string GetShortMSTime2(double dSeconds)
        {
            try
            {
                int msTime = (int)(dSeconds * 1000);
                DateTime baseTime = new DateTime(1900, 1, 1, 0, 0, 0);
                DateTime result = base
