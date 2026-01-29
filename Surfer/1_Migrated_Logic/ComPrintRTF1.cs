
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    internal struct Rect
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct CHARRANGE
    {
        public int cpMin;
        public int cpMax;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct FORMATRANGE
    {
        public IntPtr hdc;
        public IntPtr hdcTarget;
        public Rect rc;
        public Rect rcPage;
        public CHARRANGE chrg;
    }

    public static class modComPrintRTF1
    {
        private const int WM_USER = 0x400;
        private const int EM_FORMATRANGE = WM_USER + 57;
        private const int EM_SETTARGETDEVICE = WM_USER + 72;
        private const int PHYSICALOFFSETX = 112;
        private const int PHYSICALOFFSETY = 113;

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(IntPtr hwnd, int msg, int wp, ref FORMATRANGE lp);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(IntPtr hwnd, int msg, int wp, IntPtr lp);

        public static bool PrintRTFWithMargins(object RTFControl, float LeftMargin, float TopMargin, float RightMargin, float BottomMargin)
        {
            try
            {
                dynamic rtfCtrl = RTFControl;
                IntPtr hwnd = rtfCtrl.Handle;
                string text = rtfCtrl.Text;
                
                int lngLeftOffset;
                int lngTopOffSet;
                int lngLeftMargin;
                int lngTopMargin;
                int lngRightMargin;
                int lngBottomMargin;

                FORMATRANGE typFr = new FORMATRANGE();
                Rect rectPrintTarget = new Rect();
                Rect rectPage = new Rect();
                int lngTxtLen;
                int lngPos;
                int lngRet;

                System.Drawing.Printing.PrintDocument printer = new System.Drawing.Printing.PrintDocument();
                System.Drawing.Graphics graphics = printer.PrinterSettings.CreateMeasurementGraphics();
                IntPtr hdc = graphics.GetHdc();

                lngLeftOffset = PixelsToTwips(GetDeviceCaps(hdc, PHYSICALOFFSETX), true);
                lngTopOffSet = PixelsToTwips(GetDeviceCaps(hdc, PHYSICALOFFSETY), false);

                int printerWidthTwips = (int)(printer.DefaultPageSettings.PaperSize.Width * 1440 / 100);
                int printerHeightTwips = (int)(printer.DefaultPageSettings.PaperSize.Height * 1440 / 100);

                lngLeftMargin = InchesToTwips(LeftMargin) - lngLeftOffset;
                lngTopMargin = InchesToTwips(TopMargin) - lngTopOffSet;
                lngRightMargin = (printerWidthTwips - InchesToTwips(RightMargin)) - lngLeftOffset;
                lngBottomMargin = (printerHeightTwips - InchesToTwips(BottomMargin)) - lngTopOffSet;

                rectPage.Left = 0;
                rectPage.Top = 0;
                rectPage.Right = printerWidthTwips;
                rectPage.Bottom = printerHeightTwips;

                rectPrintTarget.Left = lngLeftMargin;
                rectPrintTarget.Top = lngTopMargin;
                rectPrintTarget.Right = lngRightMargin;
                rectPrintTarget.Bottom = lngBottomMargin;

                typFr.hdc = hdc;
                typFr.hdcTarget = hdc;
                typFr.rc = rectPrintTarget;
                typFr.rcPage = rectPage;
                typFr.chrg.cpMin = 0;
                typFr.chrg.cpMax = -1;

                lngTxtLen = text.Length;

                do
                {
                    lngPos = SendMessage(hwnd, EM_FORMATRANGE, 1, ref typFr);

                    if (lngPos >= lngTxtLen) break;
                    
                    typFr.chrg.cpMin = lngPos;
                    
                    graphics.ReleaseHdc(hdc);
                    graphics = printer.PrinterSettings.CreateMeasurementGraphics();
                    hdc = graphics.GetHdc();
                    typFr.hdc = hdc;
                    typFr.hdcTarget = hdc;
                } while (true);

                lngRet = SendMessage(hwnd, EM_FORMATRANGE, 0, IntPtr.Zero);
                
                graphics.ReleaseHdc(hdc);
                graphics.Dispose();

                return true;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(ex.Message, ex);
            }
        }

        private static int InchesToTwips(float inches)
        {
            return (int)(1440 * inches);
        }

        private static int PixelsToTwips(int pixels, bool isHorizontal)
        {
            return (int)(pixels * 1440.0 / (isHorizontal ? 96.0 : 96.0));
        }
    }
}

