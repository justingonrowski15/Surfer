
using System;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFileExist
    {
        public static bool sFileExist(string FileName)
        {
            try
            {
                if (File.Exists(FileName))
                {
                    FileInfo fileInfo = new FileInfo(FileName);
                    if (fileInfo.Length == 0)
                    {
                        return false;
                    }
                    else
                    {
                        return true;
                    }
                }
                else
                {
                    return false;
                }
            }
            catch
            {
                return false;
            }
        }

        public static bool sFileExist2(string FileName)
        {
            try
            {
                if (File.Exists(FileName))
                {
                    FileInfo fileInfo = new FileInfo(FileName);
                    if (fileInfo.Length == 0)
                    {
                        return false;
                    }
                    else
                    {
                        return true;
                    }
                }
                else
                {
                    return false;
                }
            }
            catch
            {
                return false;
            }
        }
    }
}

