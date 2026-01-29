
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComputerName
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern bool GetComputerNameA(System.Text.StringBuilder lpBuffer, ref int nSize);

        public static string thisComputerName()
        {
            try
            {
                var computer_name = new System.Text.StringBuilder(256);
                int length = computer_name.Capacity;
                
                GetComputerNameA(computer_name, ref length);
                
                return "[" + computer_name.ToString().Substring(0, length) + "]";
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string thisComputerName_Normal_LowCase()
        {
            try
            {
                var computer_name = new System.Text.StringBuilder(256);
                int length = computer_name.Capacity;
                
                GetComputerNameA(computer_name, ref length);
                
                return computer_name.ToString().Substring(0, length).ToLower();
            }
            catch
            {
                return string.Empty;
            }
        }
    }
}

