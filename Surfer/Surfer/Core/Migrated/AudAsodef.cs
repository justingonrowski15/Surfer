
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // enumAnalyzerResolutions enum (referenced but not defined in source)
    public enum enumAnalyzerResolutions
    {
        // Define values based on original VB6 enum
    }

    // enumWaveformStereoModes enum (referenced but not defined in source)
    public enum enumWaveformStereoModes
    {
        // Define values based on original VB6 enum
    }

    // enumWaveformLineModes enum (referenced but not defined in source)
    public enum enumWaveformLineModes
    {
        // Define values based on original VB6 enum
    }

    // enumGraphicBarOrientations enum (referenced but not defined in source)
    public enum enumGraphicBarOrientations
    {
        // Define values based on original VB6 enum
    }

    // enumGraphicBarShapes enum (referenced but not defined in source)
    public enum enumGraphicBarShapes
    {
        // Define values based on original VB6 enum
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct WAVEFORM_ANALYZER_SETTINGS
    {
        [MarshalAs(UnmanagedType.Bool)]
        public bool bAppearance3d;
        public int colorWaveLine;
        public int colorWaveBackground;
        public int colorWavePositionLine;
        public int colorWavePlaybackLine;
        public int colorRulersBackground;
        public int colorRulersLines;
        public int colorRulersText;
        public int colorScrollbarsBackground;
        public int colorScrollbarsThumb;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bRulerAmplitudeVisibleLeft;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bRulerAmplitudeVisibleRight;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bRulerTimeVisibleTop;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bRulerTimeVisibleBottom;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bScrollbarVisibleTop;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bScrollbarVisibleBottom;
        public enumAnalyzerResolutions nResolution;
        public float fZoomFactor;
        public enumWaveformStereoModes nStereoVisualizationMode;
        public enumWaveformLineModes nWavePositionLineType;
        public enumWaveformLineModes nWavePlaybackLineType;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bWavePlaybackLineVisible;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct VST_EFFECT_INFO
    {
        public int nRegisteredUniqueID;
        public int nVersion;
        public int nVstVersion;
        public int nVstMaxSupportedVersion;
        public int nInputChannels;
        public int nOutputChannels;
        public int nInitialDelay;
        public IntPtr ptrUnderlyingAEffect;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct VST_EDITOR_INFO
    {
        public short bIsEditorAvailable;
        public short bIsEditorVisible;
        public short nEditorLeft;
        public short nEditorTop;
        public short nEditorWidth;
        public short nEditorHeight;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct GRAPHIC_BAR_SETTINGS
    {
        public enumGraphicBarOrientations nOrientation;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bAppearance3d;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bSmoothing;
        [MarshalAs(UnmanagedType.Bool)]
        public bool bAutomaticDrop;
        public int colorStart;
        public int colorEnd;
        public int colorBackground;
        public enumGraphicBarShapes nShape;
    }
}

