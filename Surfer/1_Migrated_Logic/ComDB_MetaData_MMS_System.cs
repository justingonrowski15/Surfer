
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    public struct POINTAPI
    {
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct Rectangle
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    public static class ModComDB_MetaData_MMS_System
    {
        [DllImport("gdi32.dll")]
        public static extern int BitBlt(
            int hDC_Destination,
            int X_Dest,
            int Y_Dest,
            int Width_Dest,
            int Height_Dest,
            int hDC_Source,
            int X_Src,
            int Y_Src,
            int RasterOperation);

        [DllImport("gdi32.dll")]
        public static extern int DeleteDC(int hdc);

        [DllImport("gdi32.dll")]
        public static extern int CreateCompatibleDC(int hdc);

        [DllImport("gdi32.dll")]
        public static extern int CreateCompatibleBitmap(int hdc, int nWidth, int nHeight);

        [DllImport("user32.dll")]
        public static extern int GetDC(int hwnd);

        [DllImport("gdi32.dll")]
        public static extern int SelectObject(int hdc, int hGDIObj);

        [DllImport("gdi32.dll")]
        public static extern int DeleteObject(int hGDIObj);

        [DllImport("user32.dll")]
        public static extern int ReleaseDC(int hwnd, int hdc);

        [DllImport("gdi32.dll")]
        public static extern int MoveToEx(int hdc, int X, int Y, ref POINTAPI lpPoint);

        [DllImport("gdi32.dll")]
        public static extern int LineTo(int hdc, int X, int Y);

        [DllImport("gdi32.dll")]
        public static extern int CreatePen(int nPenStyle, int nWidth, int crColor);

        [DllImport("user32.dll")]
        public static extern int InvalidateRect(int hwnd, ref Rectangle lpRect, int bErase);
    }
}

