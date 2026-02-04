
using System;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComPuterIP
    {
        private const int WS_VERSION_REQD = 0x101;
        private const int WS_VERSION_MAJOR = (WS_VERSION_REQD / 0x100) & 0xFF;
        private const int WS_VERSION_MINOR = WS_VERSION_REQD & 0xFF;
        private const int MIN_SOCKETS_REQD = 1;
        private const int SOCKET_ERROR = -1;
        private const int WSADescription_Len = 256;
        private const int WSASYS_Status_Len = 128;

        [StructLayout(LayoutKind.Sequential)]
        private struct HOSTENT
        {
            public int hName;
            public int hAliases;
            public short hAddrType;
            public short hLength;
            public int hAddrList;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WSADATA
        {
            public short wversion;
            public short wHighVersion;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = WSADescription_Len + 1)]
            public byte[] szDescription;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = WSASYS_Status_Len + 1)]
            public byte[] szSystemStatus;
            public short iMaxSockets;
            public short iMaxUdpDg;
            public int lpszVendorInfo;
        }

        [DllImport("WSOCK32.DLL")]
        private static extern int WSAGetLastError();

        [DllImport("WSOCK32.DLL")]
        private static extern int WSAStartup(short wVersionRequired, ref WSADATA lpWSAData);

        [DllImport("WSOCK32.DLL")]
        private static extern int WSACleanup();

        [DllImport("WSOCK32.DLL")]
        private static extern int gethostname(StringBuilder hostName, int HostLen);

        [DllImport("WSOCK32.DLL")]
        private static extern int gethostbyname(string hostName);

        [DllImport("KERNEL32", EntryPoint = "RtlMoveMemory")]
        private static extern void RtlMoveMemory(ref HOSTENT hpvDest, int hpvSource, int cbCopy);

        [DllImport("KERNEL32", EntryPoint = "RtlMoveMemory")]
        private static extern void RtlMoveMemory(ref int hpvDest, int hpvSource, int cbCopy);

        [DllImport("KERNEL32", EntryPoint = "RtlMoveMemory")]
        private static extern void RtlMoveMemory(byte[] hpvDest, int hpvSource, int cbCopy);

        private static int hibyte(short wParam)
        {
            try
            {
                return (wParam / 0x100) & 0xFF;
            }
            catch
            {
                return 0;
            }
        }

        private static int lobyte(short wParam)
        {
            try
            {
                return wParam & 0xFF;
            }
            catch
            {
                return 0;
            }
        }

        private static string LocalHostName()
        {
            try
            {
                StringBuilder hostName = new StringBuilder(256);

                if (gethostname(hostName, 256) == SOCKET_ERROR)
                {
                    return "<Error>";
                }
                else
                {
                    return hostName.ToString().Trim('\0').Trim();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "ErrorHandler: " + ex.Message);
                return "<Error>";
            }
        }

        private static void InitializeSockets()
        {
            try
            {
                WSADATA WSAD = new WSADATA
                {
                    szDescription = new byte[WSADescription_Len + 1],
                    szSystemStatus = new byte[WSASYS_Status_Len + 1]
                };
                int iReturn;
                string sLowByte, sHighByte, sMsg;

                iReturn = WSAStartup(WS_VERSION_REQD, ref WSAD);

                if (iReturn != 0)
                {
                    ErrorLogWrite("ERR", "InitializeSockets: Winsock.dll is not responding.");
                    return;
                }

                if (lobyte(WSAD.wversion) < WS_VERSION_MAJOR || 
                    (lobyte(WSAD.wversion) == WS_VERSION_MAJOR && hibyte(WSAD.wversion) < WS_VERSION_MINOR))
                {
                    sHighByte = hibyte(WSAD.wversion).ToString().Trim();
                    sLowByte = lobyte(WSAD.wversion).ToString().Trim();
                    sMsg = "Windows Sockets version " + sLowByte + "." + sHighByte;
                    sMsg = sMsg + " is not supported by winsock.dll ";
                    ErrorLogWrite("ERR", "InitializeSockets: " + sMsg);
                    return;
                }

                if (WSAD.iMaxSockets < MIN_SOCKETS_REQD)
                {
                    sMsg = "This application requires a minimum of ";
                    sMsg = sMsg + MIN_SOCKETS_REQD.ToString().Trim() + " supported sockets.";
                    ErrorLogWrite("ERR", "InitializeSockets: " + sMsg);
                    return;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "InitializeSockets: " + ex.Message);
            }
        }

        private static void CleanupSockets()
        {
            try
            {
                int lReturn = WSACleanup();

                if (lReturn != 0)
                {
                    ErrorLogWrite("ERR", "CleanupSockets: " + lReturn.ToString().Trim() + " occurred in Cleanup");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "CleanupSockets: " + ex.Message);
            }
        }

        private static string IPAddressFromHostName(string hostName)
        {
            try
            {
                int hostent_addr;
                HOSTENT host = new HOSTENT();
                int hostip_addr;
                byte[] temp_ip_address;
                int i;
                string ip_address = "";
                string result = "";
                string resultFirst = "";

                hostent_addr = gethostbyname(hostName);

                if (hostent_addr == 0)
                {
                    return "<error>";
                }

                RtlMoveMemory(ref host, hostent_addr, Marshal.SizeOf(typeof(HOSTENT)));
                RtlMoveMemory(ref hostip_addr, host.hAddrList, 4);

                do
                {
                    temp_ip_address = new byte[host.hLength];
                    RtlMoveMemory(temp_ip_address, hostip_addr, host.hLength);

                    for (i = 0; i < host.hLength; i++)
                    {
                        ip_address = ip_address + temp_ip_address[i] + ".";
                    }

                    ip_address = ip_address.Substring(0, ip_address.Length - 1);
                    result = result + ip_address + "\r\n";
                    if (resultFirst.Length == 0)
                    {
                        resultFirst = ip_address;
                    }

                    ip_address = "";

                    host.hAddrList = host.hAddrList + Marshal.SizeOf(typeof(int));
                    RtlMoveMemory(ref hostip_addr, host.hAddrList, 4);
                } while (hostip_addr != 0);

                if (result.Length > 0)
                {
                    result = result.Substring(0, result.Length - 2);
                }

                return resultFirst;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "IPAddressFromHostName: " + ex.Message);
                return "<error>";
            }
        }

        public static string getFirstIPAddressFromHost()
        {
            try
            {
                string hostName;
                string resultFirstIP;

                InitializeSockets();

                hostName = LocalHostName();

                resultFirstIP = IPAddressFromHostName(hostName);

                CleanupSockets();

                return resultFirstIP;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getFirstIPAddressFromHost: " + ex.Message);
                return "";
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"{level}: {message}");
        }
    }
}

