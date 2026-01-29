Attribute VB_Name = "modAudAsodef"
Option Explicit

Public Type WAVEFORM_ANALYZER_SETTINGS
    bAppearance3d As Boolean
    colorWaveLine As OLE_COLOR
    colorWaveBackground As OLE_COLOR
    colorWavePositionLine As OLE_COLOR
    colorWavePlaybackLine As OLE_COLOR
    colorRulersBackground As OLE_COLOR
    colorRulersLines As OLE_COLOR
    colorRulersText As OLE_COLOR
    colorScrollbarsBackground As OLE_COLOR
    colorScrollbarsThumb As OLE_COLOR
    bRulerAmplitudeVisibleLeft As Boolean
    bRulerAmplitudeVisibleRight As Boolean
    bRulerTimeVisibleTop As Boolean
    bRulerTimeVisibleBottom As Boolean
    bScrollbarVisibleTop As Boolean
    bScrollbarVisibleBottom As Boolean
    nResolution As enumAnalyzerResolutions
    fZoomFactor As Single
    nStereoVisualizationMode As enumWaveformStereoModes
    nWavePositionLineType As enumWaveformLineModes
    nWavePlaybackLineType As enumWaveformLineModes
    bWavePlaybackLineVisible As Boolean
End Type

Type VST_EFFECT_INFO
    nRegisteredUniqueID As Long
    nVersion As Long
    nVstVersion As Long
    nVstMaxSupportedVersion As Long
    nInputChannels As Long
    nOutputChannels As Long
    nInitialDelay As Long
    ptrUnderlyingAEffect As Long
End Type

Type VST_EDITOR_INFO
    bIsEditorAvailable As Integer
    bIsEditorVisible As Integer
    nEditorLeft As Integer
    nEditorTop As Integer
    nEditorWidth As Integer
    nEditorHeight As Integer
End Type

Public Type GRAPHIC_BAR_SETTINGS
    nOrientation As enumGraphicBarOrientations
    bAppearance3d As Boolean
    bSmoothing As Boolean
    bAutomaticDrop As Boolean
    colorStart As OLE_COLOR
    colorEnd As OLE_COLOR
    colorBackground As OLE_COLOR
    nShape As enumGraphicBarShapes
End Type


