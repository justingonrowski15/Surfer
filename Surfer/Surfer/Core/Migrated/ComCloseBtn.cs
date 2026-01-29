
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCloseBtn
    {
        private const int SC_CLOSE = 0xF060;
        private const int MIIM_STATE = 0x1;
        private const int MIIM_ID = 0x2;
        private const int MFS_GRAYED = 0x3;
        private const int WM_NCACTIVATE = 0x86;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        private struct MENUITEMINFO
        {
            public int cbSize;
            public int fMask;
            public int fType;
            public int fState;
            public int wID;
            public int hSubMenu;
            public int hbmpChecked;
            public int hbmpUnchecked;
            public int dwItemData;
            [MarshalAs(UnmanagedType.LPStr)]
            public string dwTypeData;
            public int cch;
        }

        [DllImport("user32.dll")]
        private static extern int GetSystemMenu(int hwnd, int bRevert);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int GetMenuItemInfo(int hMenu, int un, bool b, ref MENUITEMINFO lpMenuItemInfo);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SetMenuItemInfo(int hMenu, int un, bool b, ref MENUITEMINFO lpcMenuItemInfo);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int SendMessage(int hwnd, int wMsg, int wParam, int lParam);

        [DllImport("user32.dll")]
        private static extern int IsWindow(int hwnd);

        public static int EnableCloseButton(int hwnd, bool Enable)
        {
            const int xSC_CLOSE = -10;

            if (IsWindow(hwnd) == 0)
            {
                return -1;
            }

            int hMenu = GetSystemMenu(hwnd, 0);

            MENUITEMINFO MII = new MENUITEMINFO();
            MII.cbSize = Marshal.SizeOf(MII);
            MII.dwTypeData = new string('\0', 80);
            MII.cch = MII.dwTypeData.Length;
            MII.fMask = MIIM_STATE;

            if (Enable)
            {
                MII.wID = xSC_CLOSE;
            }
            else
            {
                MII.wID = SC_CLOSE;
            }

            if (GetMenuItemInfo(hMenu, MII.wID, false, ref MII) == 0)
            {
                return -0;
            }

            int lngMenuID = MII.wID;

            if (Enable)
            {
                MII.wID = SC_CLOSE;
            }
            else
            {
                MII.wID = xSC_CLOSE;
            }

            MII.fMask = MIIM_ID;
            if (SetMenuItemInfo(hMenu, lngMenuID, false, ref MII) == 0)
            {
                return -2;
            }

            if (Enable)
            {
                MII.fState = (MII.fState | MFS_GRAYED);
                MII.fState = MII.fState - MFS_GRAYED;
            }
            else
            {
                MII.fState = (MII.fState | MFS_GRAYED);
            }

            MII.fMask = MIIM_STATE;
            if (SetMenuItemInfo(hMenu, MII.wID, false, ref MII) == 0)
            {
                return -3;
            }

            SendMessage(hwnd, WM_NCACTIVATE, 1, 0);

            return 0;
        }
    }
}

