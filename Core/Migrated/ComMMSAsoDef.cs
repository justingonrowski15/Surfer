
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    public struct WAVEFORM_ANALYZER_SETTINGS
    {
        public bool bAppearance3d;
        public uint colorWaveLine;
        public uint colorWaveBackground;
        public uint colorWavePositionLine;
        public uint colorWavePlaybackLine;
        public uint colorRulersBackground;
        public uint colorRulersLines;
        public uint colorRulersText;
        public uint colorScrollbarsBackground;
        public uint colorScrollbarsThumb;
        public bool bRulerAmplitudeVisibleLeft;
        public bool bRulerAmplitudeVisibleRight;
        public bool bRulerTimeVisibleTop;
        public bool bRulerTimeVisibleBottom;
        public bool bScrollbarVisibleTop;
        public bool bScrollbarVisibleBottom;
        public int nResolution;
        public float fZoomFactor;
        public int nStereoVisualizationMode;
        public int nWavePositionLineType;
        public int nWavePlaybackLineType;
        public bool bWavePlaybackLineVisible;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct WAVEFORM_ANALYZER_SETTINGS_2
    {
        public bool bAppearance3d;
        public uint colorWaveLine;
        public uint colorWaveBackground;
        public uint colorWavePositionLine;
        public uint colorWavePlaybackLine;
        public uint colorRulersBackground;
        public uint colorRulersLines;
        public uint colorRulersText;
        public uint colorScrollbarsBackground;
        public uint colorScrollbarsThumb;
        public bool bRulerAmplitudeVisibleLeft;
        public bool bRulerAmplitudeVisibleRight;
        public bool bRulerTimeVisibleTop;
        public bool bRulerTimeVisibleBottom;
        public bool bScrollbarVisibleTop;
        public bool bScrollbarVisibleBottom;
        public int nResolution;
        public float fZoomFactor;
        public int nStereoVisualizationMode;
        public int nWavePositionLineType;
        public int nWavePlaybackLineType;
        public bool bWavePlaybackLineVisible;
        public float fVerticalZoomFactor;
        public uint colorVolumeLevelLine;
        public uint colorTimeLine;
        public bool bUseHalfColorsForPeaks;
        public int nScaleType;
        public bool bInvalidateAll;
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
        public int ptrUnderlyingAEffect;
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
    public struct CURVE_DESIGNER_SETTINGS
    {
        public bool bAppearance3d;
        public bool bFadeIn;
        public uint colorCurveLine;
        public uint colorBackground;
        public uint colorHandles;
        public uint colorHandlesBorder;
        public uint colorHandleLines;
        public uint colorBorder;
        public short nCurveLineWidth;
        public bool bHandleLinesVisible;
    }
}

