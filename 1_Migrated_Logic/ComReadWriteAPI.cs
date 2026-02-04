
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class ComReadWriteAPI
    {
        private const uint GENERIC_WRITE = 0x40000000;
        private const uint GENERIC_READ = 0x80000000;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x80;
        private const uint CREATE_ALWAYS = 2;
        private const uint OPEN_ALWAYS = 4;
        private const int INVALID_HANDLE_VALUE = -1;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern int ReadFile(
            IntPtr hFile,
            byte[] lpBuffer,
            int nNumberOfBytesToRead,
            out int lpNumberOfBytesRead,
            IntPtr lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern int CloseHandle(IntPtr hObject);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern int WriteFile(
            IntPtr hFile,
            byte[] lpBuffer,
            int nNumberOfBytesToWrite,
            out int lpNumberOfBytesWritten,
            IntPtr lpOverlapped);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern IntPtr CreateFileA(
            string lpFileName,
            uint dwDesiredAccess,
            uint dwShareMode,
            IntPtr lpSecurityAttributes,
            uint dwCreationDisposition,
            uint dwFlagsAndAttributes,
            IntPtr hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern int FlushFileBuffers(IntPtr hFile);

        public static bool WriteStringToFile(string fileName, string theData, bool noOverwrite = false)
        {
            int lSuccess = 0;
            int lBytesWritten;
            int lBytesToWrite;

            if (noOverwrite && File.Exists(fileName))
            {
                return false;
            }

            lBytesToWrite = theData.Length;
            IntPtr lHandle = CreateFileA(fileName, GENERIC_WRITE | GENERIC_READ,
                                     0, IntPtr.Zero, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero);

            if (lHandle.ToInt32() != INVALID_HANDLE_VALUE)
            {
                byte[] buffer = Encoding.Default.GetBytes(theData);
                lSuccess = WriteFile(lHandle, buffer, lBytesToWrite, out lBytesWritten, IntPtr.Zero);
                
                if (lSuccess != 0)
                {
                    lSuccess = FlushFileBuffers(lHandle);
                    lSuccess = CloseHandle(lHandle);
                }
            }

            return lSuccess != 0;
        }

        public static string ReadStringFromFile(string fileName)
        {
            try
            {
                int lSuccess;
                int lBytesRead;
                int lBytesToRead;
                string sAns = string.Empty;

                if (!File.Exists(fileName))
                {
                    return string.Empty;
                }

                FileInfo fileInfo = new FileInfo(fileName);
                lBytesToRead = (int)fileInfo.Length;
                byte[] bytArr = new byte[lBytesToRead];

                IntPtr lHandle = CreateFileA(fileName, GENERIC_WRITE | GENERIC_READ,
                                         0, IntPtr.Zero, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero);
                
                if (lHandle.ToInt32() != INVALID_HANDLE_VALUE)
                {
                    lSuccess = ReadFile(lHandle, bytArr, lBytesToRead, out lBytesRead, IntPtr.Zero);
                    sAns = ByteArrayToString(bytArr);
                    CloseHandle(lHandle);
                }

                return sAns;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static byte[] ReadBytesFromFile(string fileName)
        {
            try
            {
                int lSuccess;
                int lBytesRead;
                int lBytesToRead;
                byte[] bytArr = null;

                if (!File.Exists(fileName))
                {
                    return new byte[0];
                }

                FileInfo fileInfo = new FileInfo(fileName);
                lBytesToRead = (int)fileInfo.Length;
                bytArr = new byte[lBytesToRead];

                IntPtr lHandle = CreateFileA(fileName, GENERIC_WRITE | GENERIC_READ,
                                         0, IntPtr.Zero, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero);
                
                if (lHandle.ToInt32() != INVALID_HANDLE_VALUE)
                {
                    lSuccess = ReadFile(lHandle, bytArr, lBytesToRead, out lBytesRead, IntPtr.Zero);
                    CloseHandle(lHandle);
                }

                return bytArr;
            }
            catch
            {
                return new byte[0];
            }
        }

        public static bool WriteBytesToFile(string fileName, byte[] theData, bool noOverwrite = false)
        {
            int lSuccess = 0;
            int lBytesWritten;
            int lBytesToWrite;

            if (noOverwrite && File.Exists(fileName))
            {
                return false;
            }

            lBytesToWrite = theData.Length;

            IntPtr lHandle = CreateFileA(fileName, GENERIC_WRITE | GENERIC_READ,
                                     0, IntPtr.Zero, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero);

            if (lHandle.ToInt32() != INVALID_HANDLE_VALUE)
            {
                lSuccess = WriteFile(lHandle, theData, lBytesToWrite, out lBytesWritten, IntPtr.Zero);
                
                if (lSuccess != 0)
                {
                    lSuccess = FlushFileBuffers(lHandle);
                    lSuccess = CloseHandle(lHandle);
                }
            }

            return lSuccess != 0;
        }

        private static string ByteArrayToString(byte[] bytArray)
        {
            string sAns = Encoding.Default.GetString(bytArray);
            int iPos = sAns.IndexOf('\0');
            
            if (iPos > 0)
            {
                sAns = sAns.Substring(0, iPos);
            }

            return sAns;
        }

        public static string ReadingStringFromFile_methode2(string fileName)
        {
            try
            {
                if (!File.Exists(fileName))
                {
                    return string.Empty;
                }

                using (StreamReader sr = new StreamReader(fileName))
                {
                    string variable1 = sr.ReadLine();
                    return variable1?.Trim() ?? string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }
    }
}

