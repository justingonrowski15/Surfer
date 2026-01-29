
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCommon
    {
        public static long NormalToUnix(DateTime d1)
        {
            DateTime d2 = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            long ssv = (long)((d1 - d2).TotalSeconds);

            // date correction
            ssv = ssv - 7200;
            return ssv;
        }

        public static string UnixToNormal(long dVar)
        {
            int timeZone = 2; // your timezone (taking in consideration daylight savings)
            long UnixDate = dVar + 3600 * timeZone;
            DateTime VBDate = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(UnixDate);
            return VBDate.ToString("yyyy-MM-dd HH:mm:ss");
        }
    }
}

