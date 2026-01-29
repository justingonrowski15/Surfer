
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUniqID
    {
        [DllImport("rpcrt4.dll", SetLastError = true)]
        private static extern int UuidCreate(out UUID pId);

        [DllImport("rpcrt4.dll", EntryPoint = "UuidToStringA", SetLastError = true)]
        private static extern int UuidToString(ref UUID uuidID, out IntPtr ppUuid);

        [DllImport("rpcrt4.dll", EntryPoint = "RpcStringFreeA", SetLastError = true)]
        private static extern int RpcStringFree(ref IntPtr ppStringUuid);

        [StructLayout(LayoutKind.Sequential)]
        private struct UUID
        {
            public int Data1;
            public int Data2;
            public int Data3;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 8)]
            public byte[] Data4;
        }

        public static string checkAndCreatePlaylistUniqID(string selText)
        {
            try
            {
                string checkString = selText?.Trim() ?? string.Empty;

                if (checkString.Length == 36)
                {
                    return selText;
                }
                else
                {
                    string sId;
                    GenUuid(out sId);
                    return sId;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkAndCreatePlaylistUniqID " + " " + ex.Message);
                return string.Empty;
            }
        }

        public static string createPlaylistUniqID()
        {
            try
            {
                string sId;
                GenUuid(out sId);
                return sId;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "createPlaylistUniqID " + " " + ex.Message);
                return string.Empty;
            }
        }

        public static bool GenUuid(out string sUuid)
        {
            sUuid = string.Empty;
            
            try
            {
                const int RPC_S_OK = 0;
                const int SZ_UUID_LEN = 36;
                
                UUID uuidID = new UUID { Data4 = new byte[8] };
                IntPtr ppUuid = IntPtr.Zero;

                if (UuidCreate(out uuidID) == RPC_S_OK)
                {
                    if (UuidToString(ref uuidID, out ppUuid) == RPC_S_OK)
                    {
                        sUuid = Marshal.PtrToStringAnsi(ppUuid, SZ_UUID_LEN);
                        
                        if (RpcStringFree(ref ppUuid) == RPC_S_OK)
                        {
                            return true;
                        }
                    }
                }

                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GenUuid " + " " + ex.Message);
                return false;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder - implementáció a logging modulból
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

