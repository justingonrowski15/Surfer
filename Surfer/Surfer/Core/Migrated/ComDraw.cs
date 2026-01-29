
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDraw
    {
        [DllImport("gdi32.dll")]
        private static extern bool Polygon(IntPtr hdc, PointLocation[] lpPoint, int nCount);

        [StructLayout(LayoutKind.Sequential)]
        private struct PointLocation
        {
            public int X;
            public int Y;
        }

        private static PointLocation[] m_Points = new PointLocation[4];

        private static void showPoligon(IntPtr hdc, int scaleMode, float twipsPerPixelX, float twipsPerPixelY, 
            int x1, int y1, int x2, int y2, int x3, int y3, int x4, int y4)
        {
            float sXRatio, sYRatio;
            
            // Check PictureBox scale mode and adjust ratio
            const int vbTwips = 1;
            if (scaleMode == vbTwips)
            {
                sXRatio = 1 / twipsPerPixelX;
                sYRatio = 1 / twipsPerPixelY;
            }
            else
            {
                sXRatio = 1;
                sYRatio = 1;
            }
            
            m_Points[0].X = (int)(x1 * sXRatio);
            m_Points[0].Y = (int)(y1 * sXRatio);
            m_Points[1].X = (int)(x2 * sXRatio);
            m_Points[1].Y = (int)(y2 * sXRatio);
            m_Points[2].X = (int)(x3 * sXRatio);
            m_Points[2].Y = (int)(y3 * sXRatio);
            m_Points[3].X = (int)(x4 * sXRatio);
            m_Points[3].Y = (int)(y4 * sXRatio);
            
            Polygon(hdc, m_Points, 4);
        }

        public static void drawpoligon(int track, IntPtr picTargetHdc, int picTargetWidth, 
            int scaleMode, float twipsPerPixelX, float twipsPerPixelY,
            int lineFadeInX1Track, int lineFadeInX2Track, 
            int lineFadeOutX1Track, int lineFadeOutX2Track)
        {
            return;
            
            if (track > 1)
            {
                showPoligon(picTargetHdc, scaleMode, twipsPerPixelX, twipsPerPixelY,
                    lineFadeInX1Track, 0, 0, 0, 0, 800, lineFadeInX2Track, 800);
            }
            
            if (track < 3)
            {
                showPoligon(picTargetHdc, scaleMode, twipsPerPixelX, twipsPerPixelY,
                    picTargetWidth, 0, lineFadeOutX1Track, 0, 
                    lineFadeOutX2Track, 800, picTargetWidth, 800);
            }
        }
    }
}

