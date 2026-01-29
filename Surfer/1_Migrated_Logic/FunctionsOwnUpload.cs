
using System;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modFunctionsOwnUpload
    {
        public static string ExtractFileName(string FullPath)
        {
            try
            {
                string ExtractFileName = FullPath;
                int iPos = FullPath.LastIndexOf("\\");
                if (iPos > 0)
                {
                    ExtractFileName = FullPath.Substring(iPos + 1);
                }
                return ExtractFileName;
            }
            catch
            {
                return FullPath;
            }
        }
    }
}

