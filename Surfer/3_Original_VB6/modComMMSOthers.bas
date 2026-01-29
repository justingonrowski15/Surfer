Attribute VB_Name = "modComMMSOthers"
Option Explicit

Public Const VOLUME_FLAT As Integer = 0
Public Const VOLUME_SLIDING As Integer = 1


Public Const GWL_STYLE As Long = (-16)
Public Const ES_NUMBER As Long = &H2000


Declare Function SHGetSpecialFolderPath Lib "shell32.dll" Alias "SHGetSpecialFolderPathA" (ByVal _
hWnd As Long, ByVal lpszPath As String, ByVal nFolder As Integer, ByVal fCreate As Boolean) As Boolean

Public Const CSIDL_PERSONAL = 5


Type ConvertPOINTAPI  ' Used by WM_SYSCOMMAND - converts mouse location.
  xy As Long
End Type

Public Const PS_SOLID As Long = 0

