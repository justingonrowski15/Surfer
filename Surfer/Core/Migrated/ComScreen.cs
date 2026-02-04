
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public struct RECT
    {
        public int x1;
        public int y1;
        public int x2;
        public int y2;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
    public struct DEVMODE
    {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string dmDeviceName;
        public short dmSpecVersion;
        public short dmDriverVersion;
        public short dmSize;
        public short dmDriverExtra;
        public int dmFields;
        public short dmOrientation;
        public short dmPaperSize;
        public short dmPaperLength;
        public short dmPaperWidth;
        public short dmScale;
        public short dmCopies;
        public short dmDefaultSource;
        public short dmPrintQuality;
        public short dmColor;
        public short dmDuplex;
        public short dmYResolution;
        public short dmTTOption;
        public short dmCollate;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string dmFormName;
        public short dmUnusedPadding;
        public int dmBitsPerPel;
        public int dmPelsWidth;
        public int dmPelsHeight;
        public int dmDisplayFlags;
        public int dmDisplayFrequency;
    }

    public static class modComScreen
    {
        private const int DM_PELSWIDTH = 0x80000;
        private const int DM_PELSHEIGHT = 0x100000;

        [DllImport("user32.dll")]
        private static extern int GetDesktopWindow();

        [DllImport("user32.dll")]
        private static extern int GetWindowRect(int hWnd, ref RECT rectangle);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int ChangeDisplaySettingsA(ref DEVMODE lpDevMode, int dwFlags);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern bool EnumDisplaySettingsA(int lpszDeviceName, int iModeNum, ref DEVMODE lpDevMode);

        public static int scrWidth;
        public static int scrHeight;
        public static bool screenIsWide;

        public static int assistantLeft;
        public static int assistantWidth;
        public static int assistantHeight;

        public static void Change_Resolution(int iWidth, int iHeight)
        {
            try
            {
                DEVMODE DevM = new DEVMODE();
                bool a;
                int I = 0;
                int b;

                do
                {
                    a = EnumDisplaySettingsA(0, I, ref DevM);
                    I = I + 1;
                } while (a != false);

                DevM.dmFields = DM_PELSWIDTH | DM_PELSHEIGHT;
                DevM.dmPelsWidth = iWidth;
                DevM.dmPelsHeight = iHeight;

                b = ChangeDisplaySettingsA(ref DevM, 0);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Change_Resolution: " + ex.Message);
            }
        }

        public static string GetScreenResolutionPlayer()
        {
            try
            {
                RECT R = new RECT();
                int hWnd;
                int RetVal;

                int origWidth;
                int origHeight;
                double screenProportion;

                hWnd = GetDesktopWindow();
                RetVal = GetWindowRect(hWnd, ref R);
                string result = (R.x2 - R.x1) + "x" + (R.y2 - R.y1);

                origWidth = R.x2 - R.x1;
                origHeight = R.y2 - R.y1;

                screenProportion = (double)origHeight / (double)origWidth;

                if (screenProportion < 0.75)
                {
                    scrWidth = (int)(origHeight / 0.8);
                    screenIsWide = true;

                    assistantWidth = origWidth - scrWidth;
                    assistantLeft = scrWidth;
                    assistantHeight = origHeight;
                }
                else
                {
                    scrWidth = origWidth;
                }

                scrHeight = origHeight;

                return result;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetScreenResolutionPlayer: " + ex.Message);
                return string.Empty;
            }
        }

        public static void GetScreenResolution_SetForm(dynamic frm)
        {
            try
            {
                RECT R = new RECT();
                int hWnd;
                int RetVal;
                int newWidth;
                int newHeight;

                hWnd = GetDesktopWindow();
                RetVal = GetWindowRect(hWnd, ref R);
                newWidth = R.x2 - R.x1;
                newHeight = R.y2 - R.y1;
                frm.Width = newWidth * 100;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetScreenResolution_SetForm: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

