
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComColorPicker
    {
        [DllImport("comdlg32.dll", CharSet = CharSet.Ansi)]
        private static extern int ChooseColorA(ref tChooseColor pChoosecolor);

        [DllImport("user32.dll")]
        private static extern IntPtr GetActiveWindow();

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        private struct tChooseColor
        {
            public int lStructSize;
            public IntPtr hwndOwner;
            public IntPtr hInstance;
            public int rgbResult;
            [MarshalAs(UnmanagedType.LPStr)]
            public string lpCustColors;
            public int flags;
            public int lCustData;
            public IntPtr lpfnHook;
            [MarshalAs(UnmanagedType.LPStr)]
            public string lpTemplateName;
        }

        public static int ShowColor()
        {
            tChooseColor tColor = new tChooseColor();
            int lThisColor;
            byte[] abytCustomColors = new byte[16 * 4];

            for (lThisColor = 0; lThisColor < abytCustomColors.Length; lThisColor++)
            {
                abytCustomColors[lThisColor] = 0;
            }

            tColor.lStructSize = Marshal.SizeOf(typeof(tChooseColor));
            tColor.hwndOwner = GetActiveWindow();
            tColor.hInstance = (IntPtr)1;
            tColor.lpCustColors = System.Text.Encoding.Unicode.GetString(abytCustomColors);
            tColor.flags = 0;

            if (ChooseColorA(ref tColor) != 0)
            {
                return tColor.rgbResult;
            }
            else
            {
                return -1;
            }
        }
    }
}

