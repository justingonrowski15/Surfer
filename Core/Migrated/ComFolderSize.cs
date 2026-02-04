
using System;
using System.IO;
using System.Linq;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFolderSize
    {
        public static long GetFolderSize(string strFolder)
        {
            if (string.IsNullOrEmpty(strFolder) || !Directory.Exists(strFolder))
            {
                return 0;
            }

            try
            {
                DirectoryInfo directoryInfo = new DirectoryInfo(strFolder);
                return directoryInfo.EnumerateFiles("*", SearchOption.AllDirectories)
                    .Sum(file => file.Length);
            }
            catch
            {
                return 0;
            }
        }

        public static double GetFolderSizeDouble(string strFolder)
        {
            if (string.IsNullOrEmpty(strFolder) || !Directory.Exists(strFolder))
            {
                return 0.0;
            }

            try
            {
                DirectoryInfo directoryInfo = new DirectoryInfo(strFolder);
                long totalSize = directoryInfo.EnumerateFiles("*", SearchOption.AllDirectories)
                    .Sum(file => file.Length);
                return totalSize / 100.0;
            }
            catch
            {
                return 0.0;
            }
        }
    }
}

