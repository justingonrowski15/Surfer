
using System;
using System.Globalization;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUnixToNormal
    {
        public static int defTimeZone;

        public static string makeNormalDateFormShortDottedDate(string selDate)
        {
            try
            {
                // "12.09.15"
                int year = 2000 + int.Parse(selDate.Substring(0, 2));
                int month = int.Parse(selDate.Substring(3, 2));
                int day = int.Parse(selDate.Substring(6, 2));
                return new DateTime(year, month, day).ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"makeNormalDateFormShortDottedDate: {ex.Message}");
                return string.Empty;
            }
        }

        public static string getShortDateFormat(string selDate)
        {
            try
            {
                string resultDate = selDate.Replace(".", "/");
                resultDate = resultDate.Replace(" ", "");
                DateTime dt = DateTime.Parse(resultDate);
                return dt.ToString("yyMMdd");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getShortDateFormat: {ex.Message}");
                return string.Empty;
            }
        }

        public static string getRecognizedDateFormat(string selDate)
        {
            try
            {
                string resultDate = selDate.Trim();
                resultDate = resultDate.Replace(".", "/");
                resultDate = resultDate.Replace(" ", "");

                if (resultDate.Length > 0)
                {
                    return resultDate;
                }
                else
                {
                    return "0";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getRecognizedDateFormat: {ex.Message}");
                return string.Empty;
            }
        }

        public static long NormalToUnix(object d1, string callerIS = "")
        {
            try
            {
                DateTime d1Conv = DateTime.Parse(d1.ToString().Replace(".", "/"));
                DateTime d2 = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
                long ssv = (long)(d1Conv - d2).TotalSeconds;
                
                // date correction
                ssv = ssv - 7200;
                return ssv;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"NormalToUnix: {ex.Message} d1: {d1} callerIs: {callerIS}");
                return 0;
            }
        }

        public static long NormalToUnix_Greenwich(object d1, string callerIS = "")
        {
            try
            {
                DateTime d1Conv = DateTime.Parse(d1.ToString().Replace(".", "/"));
                DateTime d2 = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
                long ssv = (long)(d1Conv - d2).TotalSeconds;
                
                // date correction
                // ssv = ssv - (3600 * timeZone)
                return ssv;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"NormalToUnix_Greenwich: {ex.Message} d1: {d1} callerIs: {callerIS}");
                return 0;
            }
        }

        public static string UnixToNormal(long dVar)
        {
            try
            {
                long timeZone = 2;  // your timezone (taking in consideration daylight savings)
                long UnixDate = dVar + 3600 * timeZone;
                DateTime VBDate = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(UnixDate);
                return VBDate.ToShortDateString() + " " + VBDate.ToString("hh:mm:ss");
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string UnixToNormal_Greenwich(long dVar)
        {
            try
            {
                long UnixDate = dVar + (3600 * defTimeZone);
                DateTime VBDate = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(UnixDate);
                return VBDate.ToShortDateString() + " " + VBDate.ToString("hh:mm:ss");
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string UnixToNormal_With_Time(long dVar)
        {
            try
            {
                long timeZone = 2;  // your timezone (taking in consideration daylight savings)
                long UnixDate = dVar + 3600 * timeZone;
                DateTime VBDate = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(UnixDate);
                return VBDate.ToShortDateString() + " " + VBDate.ToString("hh:mm:ss");
            }
            catch
            {
                return string.Empty;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            Console.WriteLine($"[{level}] {message}");
        }
    }
}

