Attribute VB_Name = "modComRegionalSettings"
Option Explicit

Public Function checkRegionalSettings() As Boolean
10    On Error GoTo ErrorHandler
          
          Dim stringValue As String
          Dim lngValue As Long

          checkRegionalSettings = True
          'Exit Function

20        stringValue = "2010.05.12"

30        lngValue = NormalToUnix(Format(stringValue, "yyyy.mm.dd") & " " & "00:00:00", "checkRegionalSettings")

40        If lngValue > 0 Then checkRegionalSettings = True
          
ErrorExiting:
50        Exit Function
ErrorHandler:
        If Err.Number = 13 Then
            ' type mismatch with non hungarian settings
        Else
60        Call ErrorLogWrite("ERR", "checkRegionalSettings: " & Err.Number & "  " & Err.Description & " " & Erl)
        End If
70      Resume ErrorExiting
End Function
