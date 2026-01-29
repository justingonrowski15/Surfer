
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComMixer
    {
        public static int hMixer;
        public static int MaxSources;
        public static string ProductName;
        public static int Destinations;
        
        public static MIXERCONTROLDETAILS MCD;
        public static MIXERLINE ML;

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int rLeft;
            public int rTop;
            public int rRight;
            public int rBottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MIXERSETTINGS
        {
            public int MxrChannels;
            public int MxrLeftVol;
            public int MxrRightVol;
            public int MxrVol;
            public int MxrVolID;
            public int MxrMute;
            public int MxrMuteID;
            public int MxrPeakID;
        }

        public static MIXERSETTINGS[] MixerState;

        [DllImport("gdi32.dll")]
        public static extern int BitBlt(int hDestDC, int x1, int y1, int nWidth, int nHeight, int hSrcDC, int xSrc, int ySrc, int dwRop);

        [DllImport("user32.dll")]
        public static extern int DrawEdge(int ahDc, ref RECT lpRect, int nEdge, int nFlags);

        [DllImport("user32.dll")]
        public static extern int SetRect(ref RECT lpRect, int x1, int y1, int x2, int y2);

        [DllImport("kernel32.dll", EntryPoint = "RtlMoveMemory")]
        public static extern void CopyStructFromPtr(out MIXERCONTROL struct_, IntPtr ptr, int cb);

        [DllImport("kernel32.dll", EntryPoint = "RtlMoveMemory")]
        public static extern void CopyPtrFromStruct(IntPtr ptr, ref MIXERCONTROL struct_, int cb);

        [DllImport("kernel32.dll")]
        public static extern IntPtr GlobalAlloc(int wFlags, int dwBytes);

        [DllImport("kernel32.dll")]
        public static extern IntPtr GlobalFree(IntPtr hMem);

        [DllImport("kernel32.dll")]
        public static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll")]
        public static extern int GlobalUnlock(IntPtr hMem);

        [DllImport("winmm.dll")]
        public static extern int mixerGetNumDevs();

        [DllImport("winmm.dll")]
        public static extern int mixerOpen(out int phmx, int uMxId, int dwCallback, int dwInstance, int fdwOpen);

        [DllImport("winmm.dll")]
        public static extern int mixerGetDevCaps(int uMxId, ref MIXERCAPS pmxcaps, int cbmxcaps);

        [DllImport("winmm.dll")]
        public static extern int mixerGetLineInfo(int hmxobj, ref MIXERLINE pmxl, int fdwInfo);

        [DllImport("winmm.dll")]
        public static extern int mixerGetLineControls(int hmxobj, ref MIXERLINECONTROLS pmxlc, int fdwControls);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        public struct MIXERCAPS
        {
            public short wMid;
            public short wPid;
            public int vDriverVersion;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
            public string szPname;
            public int fdwSupport;
            public int cDestinations;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MIXERLINE
        {
            public int cbStruct;
            public int dwDestination;
            public int dwSource;
            public int dwLineID;
            public int fdwLine;
            public int dwUser;
            public int dwComponentType;
            public int cChannels;
            public int cConnections;
            public int cControls;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 16)]
            public string szShortName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
            public string szName;
            public int dwType;
            public int dwDeviceID;
            public short wMid;
            public short wPid;
            public int vDriverVersion;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
            public string szPname;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MIXERCONTROL
        {
            public int cbStruct;
            public int dwControlID;
            public int dwControlType;
            public int fdwControl;
            public int cMultipleItems;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 16)]
            public string szShortName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
            public string szName;
            public int lMinimum;
            public int lMaximum;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 10)]
            public int[] reserved;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MIXERLINECONTROLS
        {
            public int cbStruct;
            public int dwLineID;
            public int dwControl;
            public int cControls;
            public int cbmxctrl;
            public IntPtr pamxctrl;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MIXERCONTROLDETAILS
        {
            public int cbStruct;
            public int dwControlID;
            public int cChannels;
            public int hwndOwner;
            public int cbDetails;
            public IntPtr paDetails;
        }

        public const string Ttl = "Volume Control";
        public const int MIXER_GETLINEINFOF_COMPONENTTYPE = 3;
        public const int MIXER_GETLINECONTROLSF_ONEBYTYPE = 2;

        public static int defSwitchDeviceLocalID = 0;

        public static bool mixeractivate()
        {
            if (!MixerPresent())
            {
                ErrorLogWrite("ERR", "Mixer Not Present (local ID = " + defSwitchDeviceLocalID + ")");
                return false;
            }

            if (!OpenMixer())
            {
                ErrorLogWrite("ERR", "Can't Open Mixer (local ID = " + defSwitchDeviceLocalID + ")");
                return false;
            }

            if (!GetDeviceCapabilities())
            {
                ErrorLogWrite("ERR", "Can't get Device Capabilities (local ID = " + defSwitchDeviceLocalID + ")");
                return false;
            }

            GetMixerInfo();
            return true;
        }

        public static bool MixerPresent()
        {
            if (mixerGetNumDevs() > 0)
            {
                return true;
            }
            else
            {
                string Msg = "Unable to detect a mixer.";
                Msg = Msg + Environment.NewLine + Environment.NewLine;
                Msg = Msg + "Terminating...";
                System.Windows.Forms.MessageBox.Show(Msg, Ttl + " - Error", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return false;
            }
        }

        private static bool OpenMixer()
        {
            if (mixerOpen(out hMixer, defSwitchDeviceLocalID, 0, 0, 0) == 0)
            {
                return true;
            }
            else
            {
                string Msg = "Unable to open mixer.";
                Msg = Msg + Environment.NewLine + Environment.NewLine;
                Msg = Msg + "Terminating...";
                System.Windows.Forms.MessageBox.Show(Msg, Ttl + " - Error", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return false;
            }
        }

        private static bool GetDeviceCapabilities()
        {
            MIXERCAPS MxrCaps = new MIXERCAPS();

            if (mixerGetDevCaps(0, ref MxrCaps, Marshal.SizeOf(MxrCaps)) == 0)
            {
                Destinations = MxrCaps.cDestinations - 1;
                int nullPos = MxrCaps.szPname.IndexOf('\0');
                ProductName = nullPos >= 0 ? MxrCaps.szPname.Substring(0, nullPos) : MxrCaps.szPname;
                return true;
            }
            else
            {
                string Msg = "Unable to aquire mixer capabilities.";
                Msg = Msg + Environment.NewLine + Environment.NewLine;
                Msg = Msg + "Terminating...";
                System.Windows.Forms.MessageBox.Show(Msg, Ttl + " - Error", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return false;
            }
        }

        public static int GetControlID(int ComponentType, int ControlType)
        {
            IntPtr hMem;
            MIXERCONTROL MC;
            MIXERLINE MxrLine = new MIXERLINE();
            MIXERLINECONTROLS MLC;

            MxrLine.cbStruct = Marshal.SizeOf(MxrLine);
            MxrLine.dwComponentType = ComponentType;

            if (mixerGetLineInfo(hMixer, ref MxrLine, MIXER_GETLINEINFOF_COMPONENTTYPE) == 0)
            {
                MLC = new MIXERLINECONTROLS();
                MLC.cbStruct = Marshal.SizeOf(MLC);
                MLC.dwLineID = ML.dwLineID;
                MLC.dwControl = ControlType;
                MLC.cControls = 1;
                MLC.cbmxctrl = Marshal.SizeOf(typeof(MIXERCONTROL));

                hMem = GlobalAlloc(0x40, Marshal.SizeOf(typeof(MIXERCONTROL)));
                MLC.pamxctrl = GlobalLock(hMem);

                if (mixerGetLineControls(hMixer, ref MLC, MIXER_GETLINECONTROLSF_ONEBYTYPE) == 0)
                {
                    CopyStructFromPtr(out MC, MLC.pamxctrl, Marshal.SizeOf(typeof(MIXERCONTROL)));
                    GlobalUnlock(hMem);
                    GlobalFree(hMem);
                    return MC.dwControlID;
                }

                GlobalUnlock(hMem);
                GlobalFree(hMem);
            }

            return 0;
        }

        private static void GetMixerInfo()
        {
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

