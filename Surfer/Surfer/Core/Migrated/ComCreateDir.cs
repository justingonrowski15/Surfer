
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCreateDir
    {
        [DllImport("imagehlp.dll", CharSet = CharSet.Ansi)]
        public static extern int MakeSureDirectoryPathExists(string lpPath);
    }
}

