Attribute VB_Name = "modPlayerScreen"
Option Explicit

'************************************************* ****************
' DECLARATIONS SECTION
'************************************************* ****************

'Option Compare Database

Type RECT
x1 As Long
y1 As Long
x2 As Long
y2 As Long
End Type

' NOTE: The following declare statements are case sensitive.

Declare Function GetDesktopWindow Lib "user32" () As Long
Declare Function GetWindowRect Lib "user32" _
(ByVal hwnd As Long, rectangle As RECT) As Long
'================================================= =====

'This code shows how to change the screen resolution.

'Call the function like this:

' ChangeResolution 640, 480

'This would change the screen resolution to 640 pixels x 480 pixels. Notethat
'you can only change the resolution to values supported by the display.

'Paste the following code into a module:'

Private Declare Function ChangeDisplaySettings Lib "user32" Alias _
"ChangeDisplaySettingsA" (lpDevMode As Any, ByVal dwFlags As Long) As Long
Private Declare Function EnumDisplaySettings Lib "user32" Alias _
"EnumDisplaySettingsA" (ByVal lpszDeviceName As Long, ByVal iModeNum As _
Long, lpDevMode As Any) As Boolean

    Const DM_PELSWIDTH = &H80000
    Const DM_PELSHEIGHT = &H100000
    Const CCFORMNAME = 32
    Const CCDEVICENAME = 32
    
    Private Type DEVMODE
    dmDeviceName As String * CCDEVICENAME
    dmSpecVersion As Integer
    dmDriverVersion As Integer
    dmSize As Integer
    dmDriverExtra As Integer
    
    dmFields As Long
    dmOrientation As Integer
    dmPaperSize As Integer
    dmPaperLength As Integer
    dmPaperWidth As Integer
    dmScale As Integer
    dmCopies As Integer
    dmDefaultSource As Integer
    dmPrintQuality As Integer
    dmColor As Integer
    dmDuplex As Integer
    dmYResolution As Integer
    dmTTOption As Integer
    dmCollate As Integer
    
    dmFormName As String * CCFORMNAME
    dmUnusedPadding As Integer
    dmBitsPerPel As Integer
    dmPelsWidth As Long
    dmPelsHeight As Long
    dmDisplayFlags As Long
    dmDisplayFrequency As Long
End Type

Public scrWidth As Long ' that is in use
Public scrWidthNormal As Long '
Public scrHeight As Long

Public assistantLeft As Long
Public assistantWidth As Long
Public assistantHeight As Long




Public Function Change_Resolution(iWidth As Single, iHeight As Single)
On Error GoTo ErrorHandler

    Dim DevM As DEVMODE
    Dim a As Boolean
    Dim i As Long
    Dim b As Long
    
    i = 0
    
    'Enumerate settings
    Do
    a = EnumDisplaySettings(0&, i&, DevM)
    i = i + 1
    Loop Until (a = False)
    
    'Change settings
    DevM.dmFields = DM_PELSWIDTH Or DM_PELSHEIGHT
    
    DevM.dmPelsWidth = iWidth
    DevM.dmPelsHeight = iHeight
    
    b = ChangeDisplaySettings(DevM, 0)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Change_Resolution: " & Err.Number)
End Function

'************************************************* ****************
' FUNCTION: GetScreenResolution()
'
' PURPOSE:
' To determine the current screen size or resolution.
'
' RETURN:
' The current screen resolution. Typically one of the following:
' 640 x 480
' 800 x 600
' 1024 x 768        ' 1024 x 600    '  1366 x 1024      '  1366 x 800
' 1280 x 1024       ' 1152 x 864
' 1920 * 1024       ' 1680 x 1050
'************************************************* ****************
Function GetScreenResolutionPlayer() As String
On Error GoTo ErrorHandler

    Dim R As RECT
    Dim hwnd As Long
    Dim RetVal As Long
    
    Dim origWidth As Long
    Dim origHeight As Long
    Dim screenProportion As Single
    
    hwnd = GetDesktopWindow()
    RetVal = GetWindowRect(hwnd, R)
    GetScreenResolutionPlayer = (R.x2 - R.x1) & "x" & (R.y2 - R.y1)
    
    origWidth = R.x2 - R.x1
    origHeight = R.y2 - R.y1
    
    'screenProportion = origHeight / origWidth
    
    ' by 3:4 screenProportion is 0.75
    ' 3 : 4 = origHeight : X
    ' X = (4 * origHeight)/3
    
    'If screenProportion < 0.75 Then
        'scrWidthNormal = origHeight / 0.8 '(4 * origHeight) / 3
        'screenIsWide = True
    'Else
        'scrWidthNormal = origWidth
    'End If
    
    'scrWidthWide = origWidth ' use if wide
    scrWidth = origWidth
    scrHeight = origHeight
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetScreenResolutionPlayer: " & Err.Number)
End Function

Public Sub GetScreenResolution_SetForm(frm As Form)
On Error GoTo ErrorHandler

    Dim R As RECT
    Dim hwnd As Long
    Dim RetVal As Long
    Dim newWidth As Long
    Dim newHeight As Long
    
    hwnd = GetDesktopWindow()
    RetVal = GetWindowRect(hwnd, R)
    newWidth = R.x2 - R.x1
    newHeight = R.y2 - R.y1
    frm.Width = (newWidth * 100)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetScreenResolution_SetForm: " & Err.Number)
End Sub
