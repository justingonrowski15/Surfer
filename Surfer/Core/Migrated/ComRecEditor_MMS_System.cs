
using System;
using System.Drawing;

namespace Surfer.Core.LegacyLogic
{
    public enum enumAnalyzerResolutions
    {
        // Define enum values as needed
    }

    public enum enumWaveformStereoModes
    {
        // Define enum values as needed
    }

    public enum enumWaveformLineModes
    {
        // Define enum values as needed
    }

    public enum enumVolumeScales
    {
        // Define enum values as needed
    }

    public enum enumGraphicBarOrientations
    {
        // Define enum values as needed
    }

    public enum enumGraphicBarShapes
    {
        // Define enum values as needed
    }

    public struct WAVEFORM_ANALYZER_SETTINGS
    {
        public bool bAppearance3d;
        public Color colorWaveLine;
        public Color colorWaveBackground;
        public Color colorWavePositionLine;
        public Color colorWavePlaybackLine;
        public Color colorRulersBackground;
        public Color colorRulersLines;
        public Color colorRulersText;
        public Color colorScrollbarsBackground;
        public Color colorScrollbarsThumb;
        public bool bRulerAmplitudeVisibleLeft;
        public bool bRulerAmplitudeVisibleRight;
        public bool bRulerTimeVisibleTop;
        public bool bRulerTimeVisibleBottom;
        public bool bScrollbarVisibleTop;
        public bool bScrollbarVisibleBottom;
        public enumAnalyzerResolutions nResolution;
        public float fZoomFactor;
        public enumWaveformStereoModes nStereoVisualizationMode;
        public enumWaveformLineModes nWavePositionLineType;
        public enumWaveformLineModes nWavePlaybackLineType;
        public bool bWavePlaybackLineVisible;
    }

    public struct WAVEFORM_ANALYZER_SETTINGS_2
    {
        public bool bAppearance3d;
        public Color colorWaveLine;
        public Color colorWaveBackground;
        public Color colorWavePositionLine;
        public Color colorWavePlaybackLine;
        public Color colorRulersBackground;
        public Color colorRulersLines;
        public Color colorRulersText;
        public Color colorScrollbarsBackground;
        public Color colorScrollbarsThumb;
        public bool bRulerAmplitudeVisibleLeft;
        public bool bRulerAmplitudeVisibleRight;
        public bool bRulerTimeVisibleTop;
        public bool bRulerTimeVisibleBottom;
        public bool bScrollbarVisibleTop;
        public bool bScrollbarVisibleBottom;
        public enumAnalyzerResolutions nResolution;
        public float fZoomFactor;
        public enumWaveformStereoModes nStereoVisualizationMode;
        public enumWaveformLineModes nWavePositionLineType;
        public enumWaveformLineModes nWavePlaybackLineType;
        public bool bWavePlaybackLineVisible;
        public float fVerticalZoomFactor;
        public Color colorVolumeLevelLine;
        public Color colorTimeLine;
        public bool bUseHalfColorsForPeaks;
        public enumVolumeScales nScaleType;
        public bool bInvalidateAll;
    }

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

    public struct VST_EDITOR_INFO
    {
        public int bIsEditorAvailable;
        public int bIsEditorVisible;
        public int nEditorLeft;
        public int nEditorTop;
        public int nEditorWidth;
        public int nEditorHeight;
    }

    public struct GRAPHIC_BAR_SETTINGS
    {
        public enumGraphicBarOrientations nOrientation;
        public bool bAppearance3d;
        public bool bSmoothing;
        public bool bAutomaticDrop;
        public Color colorStart;
        public Color colorEnd;
        public Color colorBackground;
        public enumGraphicBarShapes nShape;
    }

    public struct CURVE_DESIGNER_SETTINGS
    {
        public bool bAppearance3d;
        public bool bFadeIn;
        public Color colorCurveLine;
        public Color colorBackground;
        public Color colorHandles;
        public Color colorHandlesBorder;
        public Color colorHandleLines;
        public Color colorBorder;
        public short nCurveLineWidth;
        public bool bHandleLinesVisible;
    }
}

