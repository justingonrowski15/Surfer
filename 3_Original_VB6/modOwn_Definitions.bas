Attribute VB_Name = "modOwn_Definitions"
Option Explicit


Public selScroll As String
Public selScrollType As String

Public fadeEditorAppLoaded As Boolean

Public loadedFromPlayer As Boolean
Public loadedOnlineModeIs As String ' online, offlineeditor, onlineeditor
Public loadedTopic As String

'Public defApplicationCalle

Public defIsAdminMode As Boolean

Public doCanExit As Boolean

Public programIsLoaded As Boolean
Public playerIsLocked As Boolean

Public defSearchMode As Integer
Public defSearchInCategory As Integer

Public defPeekShow As Integer
Public defDisableDblClick As Integer
Public defEnableDeleteMustPlay As Integer   ' added 20110512

Public defSoundBrowserFontSize As Integer

Public defJingleCartFontSize As Integer
Public defSurferJinglesSndCrd As Integer
Public defSurferJinglesPausedMode As Integer

Public defSurferJinglesImportInto As String
Public defSurferJinglesImportCategory_Jingles As Long
Public defSurferJinglesImportCategory_Voices As Long

'Public defVoiceEditorExportPath As String
'Public defVoiceEditorTempRecordPath As String



Public defSoundBuffer As Integer
Public defSoundBufferTracks As Integer

Public defMainBuffer As Integer
Public defMainUpdate As Integer
Public defSampleSoftware As Integer
Public defSampleRate1 As Long
Public defSampleRate2 As Long
Public defSampleRate3 As Long
Public defSampleRatePFL As Long


Public defApplicationLeft As Integer
Public defApplicationTop As Integer
Public defApplicationWidth As Integer
Public defApplicationHeight As Integer

Public defApplicationMaximized As Integer


'***********************************************************************************
'*** FadeEditor
'***********************************************************************************
Public defSlideSize As Integer

'***********************************************************************************
'*** ' var duck values
'***********************************************************************************
Public defDuckIntVolume As Integer
Public defDuckNextIntVolume As Integer
Public defDuckStart As Integer
Public defDuckEnd As Integer
        
Public defDropInDuckIntVolume(1 To 3) As Integer
Public defDropInDuckNextIntVolume(1 To 3) As Integer
Public defDropInDuckStart(1 To 3) As Integer
Public defDropInDuckEnd(1 To 3) As Integer


Public defVisibleTracks As Integer
Public defVisibleDropIn As Integer
Public defFirstTrackLeft As Long ' position of track1 in fraMain

Public defPlayerIsWide As Integer

Public defDebugmode As Integer

Public defCompactJinglesEnabled As Integer
Public defCompactSongsEnabled As Integer
Public defCompactJingleGroup(1 To 4) As Long ' added 20101207 for compacting in As fm novi sad
Public defCompactSongGroup(1 To 4) As Long

Public defCompactJingleCommand As String ' added 20101219 for set time interval and folder order like: 0600~1859_3~1~4~3|1900~2359_3~2~4~3

