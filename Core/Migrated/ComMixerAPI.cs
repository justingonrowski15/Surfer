```csharp
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // AUTHOR:
    // Name:     Stuart Pennington.
    // Location: England.
    // Status:   Unemployed.

    // PROJECT:
    // Name:          Audio Mixer.
    // Test Platform: Windows 98 SE
    // Processor:     Pentium II - 300MhZ

    // The Complete Mixer API ...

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

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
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
        public int[] Reserved;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MIXERCONTROLDETAILS
    {
        public int cbStruct;
        public int dwControlID;
        public int cChannels;
        public int item;
        public int cbDetails;
        public int paDetails;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MIXERCONTROLDETAILS_BOOLEAN
    {
        public int fValue;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
    public struct MIXERCONTROLDETAILS_LISTTEXT
    {
        public int dwParam1;
        public int dwParam2;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
        public string szName;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MIXERCONTROLDETAILS_SIGNED
    {
        public int lValue;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MIXERCONTROLDETAILS_UNSIGNED
    {
        public uint dwValue;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
    public struct Target
    {
        public int dwType;
        public int dwDeviceID;
        public short wMid;
        public short wPid;
        public int vDriverVersion;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string szPname;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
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
        public Target lpTarget;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MIXERLINECONTROLS
    {
        public int cbStruct;
        public int dwLineID;
        public int dwControl;
        public int cControls;
        public int cbmxctrl;
        public int pamxctrl;
    }

    public static class MixerApi
    {
        [DllImport("winmm.dll")]
        public static extern int mixerClose(int hmx);

        [DllImport("winmm.dll", CharSet = CharSet.Ansi)]
        public static extern int mixerGetControlDetailsA(int hmxobj, ref MIXERCONTROLDETAILS pmxcd, int fdwDetails);

        [DllImport("winmm.dll", CharSet = CharSet.Ansi)]
        public static extern int mixerGetDevCapsA(int uMxId, ref MIXERCAPS pmxcaps, int cbmxcaps);

        [DllImport("winmm.dll")]
        public static extern int mixerGetID(int hmxobj, ref int pumxID, int fdwId);

        [DllImport("winmm.dll", CharSet = CharSet.Ansi)]
        public static extern int mixerGetLineControlsA(int hmxobj, ref MIXERLINECONTROLS pmxlc, int fdwControls);

        [DllImport("winmm.dll", CharSet = CharSet.Ansi)]
        public static extern int mixerGetLineInfoA(int hmxobj, ref MIXERLINE pmxl, int fdwInfo);

        [DllImport("winmm.dll")]
        public static extern int mixerGetNumDevs();

        [DllImport("winmm.dll")]
        public static extern int mixerMessage(int hmx, int umsg, int dwParam1, int dwParam2);

        [DllImport("winmm.dll")]
        public static extern int mixerOpen(ref int phmx, int uMxId, int dwCallback, int dwInstance, int fdwOpen);

        [DllImport("winmm.dll")]
        public static extern int mixerSetControlDetails(int hmxobj, ref MIXERCONTROLDETAILS pmxcd, int fdwDetails);

        public const int MM_MIXM_LINE_CHANGE = 0x3D0;
        public const int MM_MIXM_CONTROL_CHANGE = 0x3D1;

        public const int MIXER_GETCONTROLDETAILSF_LISTTEXT = 0x1;
        public const int MIXER_GETCONTROLDETAILSF_QUERYMASK = 0xF;
        public const int MIXER_GETCONTROLDETAILSF_VALUE = 0x0;

        public const int MIXER_GETLINECONTROLSF_ALL = 0x0;
        public const int MIXER_GETLINECONTROLSF_ONEBYID = 0x1;
        public const int MIXER_GETLINECONTROLSF_ONEBYTYPE = 0x2;
        public const int MIXER_GETLINECONTROLSF_QUERYMASK = 0xF;

        public const int MIXER_GETLINEINFOF_COMPONENTTYPE = 0x3;
        public const int MIXER_GETLINEINFOF_DESTINATION = 0x0;
        public const int MIXER_GETLINEINFOF_LINEID = 0x2;
        public const int MIXER_GETLINEINFOF_QUERYMASK = 0xF;
        public const int MIXER_GETLINEINFOF_SOURCE = 0x1;
        public const int MIXER_GETLINEINFOF_TARGETTYPE = 0x4;

        public const int MIXER_OBJECTF_AUX = 0x50000000;
        public const int MIXER_OBJECTF_HANDLE = unchecked((int)0x80000000);
        public const int MIXER_OBJECTF_HMIDIIN = unchecked((int)0xC0000000);
        public const int MIXER_OBJECTF_HMIDIOUT = unchecked((int)0xB0000000);
        public const int MIXER_OBJECTF_HMIXER = unchecked((int)0x80000000);
        public const int MIXER_OBJECTF_HWAVEIN = unchecked((int)0xA0000000);
        public const int MIXER_OBJECTF_HWAVEOUT = unchecked((int)0x90000000);
        public const int MIXER_OBJECTF_MIDIIN = 0x40000000;
        public const int MIXER_OBJECTF_MIDIOUT = 0x30000000;
        public const int MIXER_OBJECTF_MIXER = 0x0;
        public const int MIXER_OBJECTF_WAVEIN = 0x20000000;
        public const int MIXER_OBJECTF_WAVEOUT = 0x10000000;

        public const int MIXER_SETCONTROLDETAILSF_CUSTOM = 0x1;
        public const int MIXER_SETCONTROLDETAILSF_QUERYMASK = 0xF;
        public const int MIXER_SETCONTROLDETAILSF_VALUE = 0x0;

        public const int MIXERCONTROL_CONTROLF_DISABLED = unchecked((int)0x80000000);
        public const int MIXERCONTROL_CONTROLF_MULTIPLE = 0x2;
        public const int MIXERCONTROL_CONTROLF_UNIFORM = 0x1;

        public const int MIXERCONTROL_CT_CLASS_CUSTOM = 0x0;
        public const int MIXERCONTROL_CT_CLASS_FADER = 0x50000000;
        public const int MIXERCONTROL_CT_CLASS_LIST = 0x70000000;
        public const int MIXERCONTROL_CT_CLASS_MASK = unchecked((int)0xF0000000);
        public const int MIXERCONTROL_CT_CLASS_METER = 0x10000000;
        public const int MIXERCONTROL_CT_CLASS_NUMBER = 0x30000000;
        public const int MIXERCONTROL_CT_CLASS_SLIDER = 0x40000000;
        public const int MIXERCONTROL_CT_CLASS_SWITCH = 0x20000000;
        public const int MIXERCONTROL_CT_CLASS_TIME = 0x60000000;

        public const int MIXERCONTROL_CT_UNITS_BOOLEAN = 0x10000;
        public const int MIXERCONTROL_CT_UNITS_CUSTOM = 0x0;
        public const int MIXERCONTROL_CT_UNITS_DECIBELS = 0x40000;
        public const int MIXERCONTROL_CT_UNITS_MASK = 0xFF0000;
        public const int MIXERCONTROL_CT_UNITS_PERCENT = 0x50000;
        public const int MIXERCONTROL_CT_UNITS_SIGNED = 0x20000;
        public const int MIXERCONTROL_CT_UNITS_UNSIGNED = 0x30000;

        public const int MIXERCONTROL_CT_SC_LIST_MULTIPLE = 0x1000000;
        public const int MIXERCONTROL_CT_SC_LIST_SINGLE = 0x0;
        public const int MIXERCONTROL_CT_SC_METER_POLLED = 0x0;
        public const int MIXERCONTROL_CT_SC_SWITCH_BOOLEAN = 0x0;
        public const int MIXERCONTROL_CT_SC_SWITCH_BUTTON = 0x1000000;
        public const int MIXERCONTROL_CT_SC_TIME_MICROSECS = 0x0;
        public const int MIXERCONTROL_CT_SC_TIME_MILLISECS = 0x1000000;
        public const int MIXERCONTROL_CT_SUBCLASS_MASK = 0xF000000;

        public const int MIXERCONTROL_CONTROLTYPE_BASS = 0x50030002;
        public const int MIXERCONTROL_CONTROLTYPE_BOOLEAN = 0x20010000;
        public const int MIXERCONTROL_CONTROLTYPE_BOOLEANMETER = 0x10010000;
        public const int MIXERCONTROL_CONTROLTYPE_BUTTON = 0x21010000;
        public const int MIXERCONTROL_CONTROLTYPE_CUSTOM = 0x0;
        public const int MIXERCONTROL_CONTROLTYPE_DECIBELS = 0x30040000;
        public const int MIXERCONTROL_CONTROLTYPE_EQUALIZER = 0x50030004;
        public const int MIXERCONTROL_CONTROLTYPE_FADER = 0x50030000;
        public const int MIXERCONTROL_CONTROLTYPE_LOUDNESS = 0x20010004;
        public const int MIXERCONTROL_CONTROLTYPE_MICROTIME = 0x60030000;
        public const int MIXERCONTROL_CONTROLTYPE_MILLITIME = 0x61030000;
        public const int MIXERCONTROL_CONTROLTYPE_MIXER = 0x71010001;
        public const int MIXERCONTROL_CONTROLTYPE_MONO = 0x20010003;
        public const int MIXERCONTROL_CONTROLTYPE_MULTIPLESELECT = 0x71010000;
        public const int MIXERCONTROL_CONTROLTYPE_MUTE = 0x20010002;
        public const int MIXERCONTROL_CONTROLTYPE_MUX = 0x70010001;
        public const int MIXERCONTROL_CONTROLTYPE_ONOFF = 0x20010001;
        public const int MIXERCONTROL_CONTROLTYPE_PAN = 0x40020001;
        public const int MIXERCONTROL_CONTROLTYPE_PEAKMETER = 0x10020001;
        public const int MIXERCONTROL_CONTROLTYPE_PERCENT = 0x30050000;
        public const int MIXERCONTROL_CONTROLTYPE_QSOUNDPAN = 0x40020002;
        public const int MIXERCONTROL_CONTROLTYPE_SIGNED = 0x30020000;
        public const int MIXERCONTROL_CONTROLTYPE_SIGNEDMETER = 0x10020000;
        public const int MIXERCONTROL_CONTROLTYPE_SINGLESELECT = 0x70010000;
        public const int MIXERCONTROL_CONTROLTYPE_SLIDER = 0x40020000;
        public const int MIXERCONTROL_CONTROLTYPE_STEREOENH = 0x20010005;
        public const int MIXERCONTROL_CONTROLTYPE_TREBLE = 0x50030003;
        public const int MIXERCONTROL_CONTROLTYPE_UNSIGNED = 0x30030000;
        public const int MIXERCONTROL_CONTROLTYPE_UNSIGNEDMETER = 0x10030000;
        public const int MIXERCONTROL_CONTROLTYPE_VOLUME = 0x50030001;

        public const int MIXERLINE_COMPONENTTYPE_DST_FIRST = 0x0;
        public const int MIXERLINE_COMPONENTTYPE_DST_DIGITAL = 0x1;
        public const int MIXERLINE_COMPONENTTYPE_DST_HEADPHONES = 0x5;
        public const int MIXERLINE_COMPONENTTYPE_DST_LAST = 0x8;
        public const int MIXERLINE_COMPONENTTYPE_DST_LINE = 0x2;
        public const int MIXERLINE_COMPONENTTYPE_DST_MONITOR = 0x3;
        public const int MIXERLINE_COMPONENTTYPE_DST_SPEAKERS = 0x4;
        public const int MIXERLINE_COMPONENTTYPE_DST_TELEPHONE = 0x6;
        public const int MIXERLINE_COMPONENTTYPE_DST_UNDEFINED = 0x0;
        public const int MIXERLINE_COMPONENTTYPE_DST_VOICEIN = 0x8;
        public const int MIXERLINE_
