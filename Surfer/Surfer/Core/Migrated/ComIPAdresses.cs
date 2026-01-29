
using System;
using System.Runtime.InteropServices;
using System.Collections.Generic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComIPAdresses
    {
        [DllImport("IpHlpApi.dll", EntryPoint = "GetIpAddrTable")]
        private static extern int GetIpAddrTable_API(byte[] pIPAddrTable, ref int pdwSize, int bOrder);

        // Returns an array with the local IP addresses (as strings).
        // Author: Christian d'Heureuse, www.source-code.biz
        public static string[] GetIpAddrTable()
        {
            try
            {
                byte[] Buf = new byte[512];
                int BufSize = Buf.Length;
                int rc = GetIpAddrTable_API(Buf, ref BufSize, 1);
                
                if (rc != 0)
                {
                    throw new Exception("GetIpAddrTable failed with return value " + rc);
                }

                int NrOfEntries = Buf[1] * 256 + Buf[0];
                
                if (NrOfEntries == 0)
                {
                    return new string[0];
                }

                string[] IpAddrs = new string[NrOfEntries];
                
                for (int i = 0; i < NrOfEntries; i++)
                {
                    string s = "";
                    for (int j = 0; j < 4; j++)
                    {
                        s = s + (j > 0 ? "." : "") + Buf[4 + i * 24 + j].ToString();
                    }
                    IpAddrs[i] = s;
                }
                
                return IpAddrs;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetIpAddrTable: " + ex.Message);
                return new string[0];
            }
        }

        public static void Test()
        {
            string[] IpAddrs = GetIpAddrTable();
            System.Diagnostics.Debug.WriteLine("Nr of IP addresses: " + IpAddrs.Length);
            
            for (int i = 0; i < IpAddrs.Length; i++)
            {
                System.Diagnostics.Debug.WriteLine(IpAddrs[i]);
            }
        }

        private static void ErrorLogWrite(string errorType, string message)
        {
            // Placeholder for error logging functionality
            System.Diagnostics.Debug.WriteLine($"[{errorType}] {message}");
        }
    }
}

