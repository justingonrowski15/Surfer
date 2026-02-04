
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComNetwork
    {
        [DllImport("mpr.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int WNetGetConnectionA(
            string lpszLocalName,
            StringBuilder lpszRemoteName,
            ref int cbRemoteName);

        [DllImport("shlwapi.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int PathIsNetworkPathA(string pszPath);

        [DllImport("shlwapi.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int PathIsUNCA(string pszPath);

        [DllImport("wininet.dll", SetLastError = true)]
        private static extern int InternetGetConnectedState(ref int lpdwFlags, int dwReserved);

        private const int INTERNET_CONNECTION_MODEM = 1;
        private const int INTERNET_CONNECTION_LAN = 2;
        private const int INTERNET_CONNECTION_PROXY = 4;
        private const int INTERNET_CONNECTION_MODEM_BUSY = 8;

        public static int WNetGetConnection(string lpszLocalName, StringBuilder lpszRemoteName, ref int cbRemoteName)
        {
            return WNetGetConnectionA(lpszLocalName, lpszRemoteName, ref cbRemoteName);
        }

        public static bool PathIsNetworkPath(string pszPath)
        {
            return PathIsNetworkPathA(pszPath) != 0;
        }

        public static bool PathIsUNC(string pszPath)
        {
            return PathIsUNCA(pszPath) != 0;
        }

        public static bool InternetGetConnectedState(ref int lpdwFlags)
        {
            return InternetGetConnectedState(ref lpdwFlags, 0) != 0;
        }

        public static bool IsInternetConnectionModem(int flags)
        {
            return (flags & INTERNET_CONNECTION_MODEM) != 0;
        }

        public static bool IsInternetConnectionLan(int flags)
        {
            return (flags & INTERNET_CONNECTION_LAN) != 0;
        }

        public static bool IsInternetConnectionProxy(int flags)
        {
            return (flags & INTERNET_CONNECTION_PROXY) != 0;
        }

        public static bool IsInternetConnectionModemBusy(int flags)
        {
            return (flags & INTERNET_CONNECTION_MODEM_BUSY) != 0;
        }
    }
}

