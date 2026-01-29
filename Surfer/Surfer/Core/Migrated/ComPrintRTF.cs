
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
    internal struct CharRange
    {
        public int cpMin;
        public int cpMax;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct FormatRange
    {
        public IntPtr hdc;
        public IntPtr hdcTarget;
        public Rect rc;
        public Rect rcPage;
        public CharRange chrg;
    }

    public static class modComPrintRTF
    {
        private const int WM_USER = 0x400;
        private const int EM_FORMATRANGE = WM_USER + 57;
        private const int EM_SETTARGETDEVICE = WM_USER + 72;
        private const int PHYSICALOFFSETX = 112;
        private const int PHYSICALOFFSETY = 113;

        [DllImport("gdi32.dll", CharSet = CharSet.Ansi)]
        private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(IntPtr hWnd, int msg, int wp, ref FormatRange lp);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(IntPtr hWnd, int msg, int wp, IntPtr lp);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(IntPtr hWnd, int msg, int wp, int lp);

        [DllImport("gdi32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr CreateDC(string lpDriverName, string lpDeviceName, IntPtr lpOutput, IntPtr lpInitData);

        public static void WYSIWYG_RTF(
            IntPtr rtfHWnd,
            IntPtr printerHdc,
            int printerWidth,
            int printerHeight,
            string printerDriverName,
            string printerDeviceName,
            int leftMarginWidth,
            int rightMarginWidth,
            int topMarginWidth,
            int bottomMarginWidth,
            out int printableWidth,
            out int printableHeight)
        {
            int leftOffset;
            int leftMargin;
            int rightMargin;
            int topOffset;
            int topMargin;
            int bottomMargin;
            IntPtr printerHDC;
            int r;

            leftOffset = GetDeviceCaps(printerHdc, PHYSICALOFFSETX);
            leftOffset = ScaleX(leftOffset, printerHdc);

            leftMargin = leftMarginWidth - leftOffset;
            rightMargin = (printerWidth - rightMarginWidth) - leftOffset;

            printableWidth = rightMargin - leftMargin;

            topOffset = GetDeviceCaps(printerHdc, PHYSICALOFFSETY);
            topOffset = ScaleY(topOffset, printerHdc);

            topMargin = topMarginWidth - topOffset;
            bottomMargin = (printerHeight - bottomMarginWidth) - topOffset;

            printableHeight = bottomMargin - topMargin;

            printerHDC = CreateDC(printerDriverName, printerDeviceName, IntPtr.Zero, IntPtr.Zero);

            r = SendMessage(rtfHWnd, EM_SETTARGETDEVICE, printerHDC.ToInt32(), printableWidth);
        }

        public static void PrintRTF(
            IntPtr rtfHWnd,
            string rtfText,
            IntPtr printerHdc,
            int printerWidth,
            int printerHeight,
            int leftMarginWidth,
            int topMarginHeight,
            int rightMarginWidth,
            int bottomMarginHeight,
            string headerText = "",
            string footerText = "")
        {
            int leftOffset;
            int topOffset;
            int leftMargin;
            int topMargin;
            int rightMargin;
            int bottomMargin;
            FormatRange fr = new FormatRange();
            Rect rcDrawTo = new Rect();
            Rect rcPage = new Rect();
            int textLength;
            int nextCharPosition;
            int r;
            string txt;
            int pageNumber = 1;

            leftOffset = ScaleX(GetDeviceCaps(printerHdc, PHYSICALOFFSETX), printerHdc);
            topOffset = ScaleY(GetDeviceCaps(printerHdc, PHYSICALOFFSETY), printerHdc);

            leftMargin = leftMarginWidth - leftOffset;
            topMargin = topMarginHeight - topOffset;
            rightMargin = (printerWidth - rightMarginWidth) - leftOffset;
            bottomMargin = (printerHeight - bottomMarginHeight) - topOffset;

            rcPage.Left = 0;
            rcPage.Top = 0;
            rcPage.Right = printerWidth;
            rcPage.Bottom = printerHeight;

            rcDrawTo.Left = leftMargin;
            rcDrawTo.Top = topMargin;
            rcDrawTo.Right = rightMargin;
            rcDrawTo.Bottom = bottomMargin;

            fr.hdc = printerHdc;
            fr.hdcTarget = printerHdc;
            fr.rc = rcDrawTo;
            fr.rcPage = rcPage;
            fr.chrg.cpMin = 0;
            fr.chrg.cpMax = -1;

            textLength = rtfText.Length;

            do
            {
                nextCharPosition = SendMessage(rtfHWnd, EM_FORMATRANGE, 1, ref fr);
                if (nextCharPosition >= textLength) break;
                fr.chrg.cpMin = nextCharPosition;

                pageNumber++;
            } while (true);

            r = SendMessage(rtfHWnd, EM_FORMATRANGE, 0, IntPtr.Zero);
        }

        private static int ScaleX(int pixels, IntPtr hdc)
        {
            const int LOGPIXELSX = 88;
            int logPixels = GetDeviceCaps(hdc, LOGPIXELSX);
            return (pixels * 1440) / logPixels;
        }

        private static int ScaleY(int pixels, IntPtr hdc)
        {
            const int LOGPIXELSY = 90;
            int logPixels = GetDeviceCaps(hdc, LOGPIXELSY);
            return (pixels * 1440) / logPixels;
        }
    }
}

