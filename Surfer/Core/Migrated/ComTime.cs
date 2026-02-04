using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComTime
    {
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

        [DllImport("kernel32.dll")]
        private static extern void GetSystemTime(out SYSTEMTIME lpSystemTime);

        private static SYSTEMTIME theTime;
        private static SYSTEMTIME theTime2;
        private static BASS_CHANNELINFO info;

        public static long TempStreamHandleForMSLength;

        public static long GetFileLength(int pflDevice, string selFile)
        {
            try
            {
                BASS_SetDevice(pflDevice);
                long infoHandle = BASS_StreamCreateFile(BASSFALSE, selFile, 0, 0, BASS_STREAM_AUTOFREE);
                long length = BASS_ChannelGetLength(infoHandle);
                BASS_StreamFree(infoHandle);
                return length;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GetFileLength: {ex.Message}");
                return 0;
            }
        }

        public static string getTheTime()
        {
            GetSystemTime(out theTime);
            return (theTime.wHour + theTime.wMinute + theTime.wSecond + theTime.wMilliseconds).ToString();
        }

        public static long getTheTimeMS()
        {
            try
            {
                GetSystemTime(out theTime);
                return theTime.wMilliseconds;
            }
            catch
            {
                return 0;
            }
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

        public static string GetTimeWithMS(long dMiliSeconds)
        {
            try
            {
                DateTime baseTime = DateTime.ParseExact("00:00:00", "HH:mm:ss", null);
                DateTime result = baseTime.AddSeconds(dMiliSeconds / 1000.0);
                string ms = (dMiliSeconds % 1000).ToString("000");
                return result.ToString("HH:mm:ss") + "." + ms;
            }
            catch
            {
                return "";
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
                return "";
            }
        }

        public static string GetDayInternational(DateTime dattime)
        {
            try
            {
                int myweekday = (int)dattime.DayOfWeek + 1;
                return sysDayNormal(myweekday);
            }
            catch
            {
                return "";
            }
        }

        public static string GetDay(DateTime dattime)
        {
            try
            {
                int myweekday = (int)dattime.DayOfWeek + 1;
                return sysDayNormal(myweekday);
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortDayNameNormal(int dayNumber)
        {
            try
            {
                return sysDay1Digit(dayNumber);
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortDayName3Digits(string selDate)
        {
            try
            {
                DateTime dt = DateTime.Parse(selDate);
                int dayNumber = (int)dt.DayOfWeek + 1;
                return sysDay3Digits(dayNumber);
            }
            catch
            {
                return "";
            }
        }

        public static string setDblTime(string dateText)
        {
            DateTime dt = DateTime.Parse(dateText);
            return dt.ToString("yyyyMMdd,HHmmss");
        }

        public static bool IsTime2(object time)
        {
            try
            {
                if (DateTime.TryParse(time.ToString(), out DateTime dt))
                {
                    string strTime = time.ToString();
                    if (!strTime.Contains("#.#"))
                    {
                        if (dt.Date == DateTime.MinValue.Date)
                        {
                            if (!System.Text.RegularExpressions.Regex.IsMatch(strTime, @"1[3-9].*[aApP]"))
                            {
                                if (!System.Text.RegularExpressions.Regex.IsMatch(strTime, @"2[0-3].*[aApP]"))
                                {
                                    return true;
                                }
                            }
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

        public static string GetShortTime(double dSeconds)
        {
            try
            {
                DateTime baseTime = dSeconds < 3600 
                    ? DateTime.ParseExact("00:00", "HH:mm", null)
                    : DateTime.ParseExact("0:00:00", "H:mm:ss", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                return dSeconds < 3600 ? result.ToString("mm:ss") : result.ToString("H:mm:ss");
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortTime2(double seconds)
        {
            try
            {
                int hour = (int)(seconds / 3600);
                int sec = (int)(seconds % 60);
                int min = (int)((hour - (int)hour) * 60);
                return $"{min:00}:{sec:00}";
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortMSTime(double dSeconds)
        {
            try
            {
                long msTime = (int)(dSeconds * 1000);
                DateTime baseTime = DateTime.ParseExact("00:00", "HH:mm", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                string ms = (msTime % 1000).ToString("000");
                return result.ToString("mm:ss") + "." + ms;
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortMSTime2(double dSeconds)
        {
            try
            {
                long msTime = (int)(dSeconds * 1000);
                DateTime baseTime = DateTime.ParseExact("00:00", "HH:mm", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                string ms = ((msTime % 1000) / 10).ToString("00");
                return result.ToString("mm:ss") + "." + ms;
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortTimeFromMS(long miliseconds)
        {
            try
            {
                double ms = miliseconds / 1000.0;
                int hour = (int)(ms / 3600);
                int min = (int)((ms % 3600) / 60);
                int sec = (int)((ms % 3600) % 60);
                return $"{min:00}:{sec:00}";
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortTimeFromMilliseconds(long Milliseconds)
        {
            try
            {
                double seconds = Milliseconds / 1000.0;
                DateTime baseTime = DateTime.ParseExact("00:00", "HH:mm", null);
                DateTime result = baseTime.AddSeconds(seconds);
                return result.ToString("mm:ss");
            }
            catch
            {
                return "";
            }
        }

        public static string GetTimeFromMilliseconds(long Milliseconds)
        {
            try
            {
                double dSeconds = Milliseconds / 1000.0;
                DateTime baseTime = DateTime.ParseExact("00:00:00", "HH:mm:ss", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                string ms = ((Milliseconds % 1000) / 100).ToString("0");
                return result.ToString("HH:mm:ss") + "." + ms;
            }
            catch
            {
                return "";
            }
        }

        public static string GetSecFromMS(long miliseconds)
        {
            try
            {
                double ms = miliseconds / 1000.0;
                return ((int)ms).ToString();
            }
            catch
            {
                return "";
            }
        }

        public static string GetJustMSTime(double dSeconds)
        {
            try
            {
                long msTime = (int)(dSeconds * 1000);
                string ms = (msTime % 1000).ToString("000");
                return "." + ms;
            }
            catch
            {
                return "";
            }
        }

        public static string GetHours(double seconds)
        {
            try
            {
                int hour = (int)(seconds / 3600);
                return hour.ToString("00");
            }
            catch
            {
                return "";
            }
        }

        public static string GetMins(double seconds)
        {
            try
            {
                double hour = seconds / 3600;
                int min = (int)((hour - (int)hour) * 60);
                return min.ToString("00");
            }
            catch
            {
                return "";
            }
        }

        public static string GetSecs(double seconds)
        {
            try
            {
                int sec = (int)(seconds % 60);
                return sec.ToString("00");
            }
            catch
            {
                return "";
            }
        }

        public static string GetShortSecTime(double seconds)
        {
            try
            {
                int sec = (int)(seconds % 60);
                return sec.ToString("00");
            }
            catch
            {
                return "";
            }
        }

        public static string SecondsToTime(double dSeconds)
        {
            try
            {
                DateTime baseTime = DateTime.ParseExact("00:00:00", "HH:mm:ss", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                return result.ToString("HH:mm:ss");
            }
            catch
            {
                return "";
            }
        }

        public static string SecondsToShortTime(double dSeconds)
        {
            try
            {
                DateTime baseTime = DateTime.ParseExact("00:00", "HH:mm", null);
                DateTime result = baseTime.AddSeconds(dSeconds);
                return result.ToString("mm:ss");
            }
            catch
            {
                return "";
            }
        }

        public static long TimeToSeconds(string dattime)
        {
            try
            {
                if (string.IsNullOrEmpty(dattime))
                {
                    return 0;
                }
                DateTime dt = DateTime.Parse(dattime);
                return (dt.Hour * 3600) + (dt.Minute * 60) + dt.Second;
            }
            catch
            {
                return 0;
            }
        }

        public static long ShortTimeToSeconds(string shortTime)
        {
            try
            {
                if (string.IsNullOrEmpty(shortTime) || shortTime == "__:__")
                {
                    return 0;
                }
                DateTime dt = DateTime.Parse("00:" + shortTime);
                return (dt.Hour * 3600) + (dt.Minute * 60) + dt.Second;
            }
            catch
            {
                return 0;
            }
        }

        public static long ShortTimeToMS(string shortTime)
        {
            try
            {
                if (string.IsNullOrEmpty(shortTime) || shortTime == "__:__")
                {
                    return 0;
                }
                DateTime dt = DateTime.Parse("00:" + shortTime);
                return ((dt.Hour * 3600) + (dt.Minute * 60) + dt.Second) * 1000;
            }
            catch
            {
                return 0;
            }
        }

        public static long TimeToMS(string dattime)
        {
            try
            {
                DateTime dt = DateTime.Parse(dattime);
                return ((dt.Hour * 3600) + (dt.Minute * 60) + dt.Second) * 1000;
            }
            catch
            {
                return 0;
            }
        }

        public static bool IsTime(string sTime)
        {
            try
            {
                if (!string.IsNullOrEmpty(sTime) && char.IsDigit(sTime.Trim()[0]))
                {
                    return DateTime.TryParse(DateTime.Today.ToShortDateString() + " " + sTime, out _);
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        public static double GetPlayingPos(long handle)
        {
            try
            {
                return BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetPosition(handle));
            }
            catch
            {
                return 0;
            }
        }

        public static double GetMSPlayingPos(long handle)
        {
            try
            {
                return Math.Round(1000 * BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetPosition(handle)));
            }
            catch
            {
                return 0;
            }
        }

        public static double GetDuration(long handle)
        {
            try
            {
                return BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetLength(handle));
            }
            catch
            {
                return 0;
            }
        }

        public static long GetMSDuration(long handle)
        {
            try
            {
                return (long)Math.Round(1000 * BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetLength(handle)));
            }
            catch
            {
                return 0;
            }
        }

        public static double GetSoundLength(string fileName)
        {
            try
            {
                long TempStreamHandle = BASS_StreamCreateFile(BASSFALSE, fileName, 0, 0, BASS_STREAM_AUTOFREE);
                double length = GetDuration(TempStreamHandle);
                BASS_StreamFree(TempStreamHandle);
                return length;
            }
            catch
            {
                return 0;
            }
        }

        public static long GetSoundMSLength(string fileName)
        {
            try
            {
                long TempStreamHandle = BASS_StreamCreateFile(BASSFALSE, fileName, 0, 0, BASS_STREAM_DECODE);
                long length = GetMSDuration(TempStreamHandle);
                BASS_StreamFree(TempStreamHandle);
                return length;
            }
            catch
            {
                return 0;
            }
        }

        public static long GetSoundMSLength2(string fileName)
        {
            try
            {
                long TempStreamHandle = BASS_StreamCreateFile(BASSFALSE, fileName, 0, 0, BASS_STREAM_DECODE);
                long TempMSLengths = GetMSDuration(TempStreamHandle);
                BASS_StreamF
