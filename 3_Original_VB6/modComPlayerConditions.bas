Attribute VB_Name = "modComPlayerConditions"
Option Explicit: DefObj A-Z

Public thisRadioID As Integer
Public doCanExit As Boolean


Public playerIsLoaded As Boolean ' prevent load login form


Public playerIsInIdleMode As Boolean
Public idleTime As Long

Public stoppedFromButton As Boolean  ' don't free devices if stop clicked, only if track stopped from playlist

Public statusIndicatorElse As Boolean

Public disableButtonAction As Boolean

Public adminOn As Boolean

Public playNextShowed As Boolean
Public playNextShowedDisabled As Boolean

Public sliderDown As Boolean
Public sliderDiff As Long


Public ErrorString As String


' PFL info
Public pflInfoDown(10) As Boolean
Public pflInfo_down_X(10) As Long


'***********************************************************************************
'***********************************************************************************
'** ' var: simple PFL values
'***********************************************************************************
'***********************************************************************************
Public SPflHandle As Long

Public pflOn As Boolean
Public pflLength As Long
Public pflStartCue As Long
Public pflIntro1 As Long
Public pflIntro2 As Long
Public pflOutro As Long

Public RdsTaOn As Boolean

'**************************************************************************************
'*** common button variables
'**************************************************************************************
Public commonButtonIs As String
Public disableExit As Boolean
' playlist read
Public readFrom As String
Public readWhat As String

' playlist save
Public saveFrom As String

'***********************************************************************************
'** ' var: playlist flexgrid
'***********************************************************************************

Public actList As String
Public nowID As Long

' playlist flexgrid move items
Public ButtonDown As Boolean
Public rowToMove As Integer
Public destRow As Integer

' Complex flexgrid move items
Public clxRowToMove As Integer
Public clxButtonDown As Boolean
Public clxDestRow As Integer

' selected scrollable flexGrid
Public selScroll As String

' playlist witch Col
Public WhichCol As Integer

' playlist row, that's opened as CLX
Public clxRow As Integer

Public clxIsProtected As Boolean    ' added 090717 protect ad block from editing

' playlist flexgrid  topRow Calc
Public CurrY, CurrRow As Integer

'***********************************************************************************
'** ' var: current conditions
'***********************************************************************************
' set tracks clx
Public setCLXTo As Integer

Public nowPlayedRow As Integer
Public nextPlayedRow As Integer

Public nowTopRow As Integer
Public goBigSmallBottom As Long

Public playListOverArea As Boolean ' if txtSongIcon position < playlist or > plalist

Public mixerOn As Boolean

Public realTime As Boolean
Public rowPlace As Integer

' time of next fix start hour in seconds
Public nextFixHourStart As Long
Public nowTimeInSec As Long
Public nextFixCanStart As Boolean

' progressbar mather: which pb to show login or player
Public update As Boolean

' prevent updating if alredy updates
Public isUpdating As Boolean

' update ads only from local time
Public adsOnlyFromNowTime As Boolean

' playing tracks
Public track1On As Boolean
Public track2On As Boolean
Public track3On As Boolean

Public clx1On As Boolean
Public clx2On As Boolean
Public clx3On As Boolean

Public justStarted As Integer

' is clx playlist open or not
Public clxOn As Boolean

' playlist
Public deletedRow As Integer


Public noSilenceAtt As Integer
Public silenceTime As Long

Public peekNow As Long
Public peekSilenceTime As Long

' store progress indication string
Public tempIndication As String

' wich time to show
Public timeClick(3) As Boolean

Public fixSettingsOldTime As String
