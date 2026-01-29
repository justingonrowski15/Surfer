
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSleep
    {
        [DllImport("kernel32.dll")]
        public static extern void Sleep(int dwMilliseconds);
    }
}

