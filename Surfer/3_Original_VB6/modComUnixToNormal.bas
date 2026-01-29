Attribute VB_Name = "modComUnixToNormal"
Option Explicit

Public defTimeZone As Integer

Function makeNormalDateFormShortDottedDate(selDate As String) As String
On Error GoTo ErrorHandler
    
    ' "12.09.15"
    makeNormalDateFormShortDottedDate = DateSerial("20" & Left$(selDate, 2), Mid$(selDate, 4, 2), Right$(selDate, 2))
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "makeNormalDateFormShortDottedDate: " & Err.Number & "  " & Err.Description)
End Function

Function getShortDateFormat(selDate As String) As String
On Error GoTo ErrorHandler
    
    Dim resultDate As String
    
    resultDate = Replace(selDate, ".", "/")
    resultDate = Replace(resultDate, " ", "")
    getShortDateFormat = Format(resultDate, "yyMMdd")
    
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getShortDateFormat: " & Err.Number & "  " & Err.Description)
End Function

'
'Function ClearAndFormatDate(selDate As String) As String
'On Error GoTo ErrorHandler
'
'
'
'Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ClearAndFormatDate: " & Err.Number & "  " & Err.Description)
'End Function

Function getRecognizedDateFormat(selDate As String) As String
On Error GoTo ErrorHandler
    
    Dim resultDate As String
    
    resultDate = Trim(selDate)
    resultDate = Replace(resultDate, ".", "/")
    resultDate = Replace(resultDate, " ", "")
    
    If Len(resultDate) > 0 Then
        getRecognizedDateFormat = resultDate
    Else
        getRecognizedDateFormat = "0"
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getRecognizedDateFormat: " & Err.Number & "  " & Err.Description)
End Function

Function NormalToUnix(d1 As Variant, Optional callerIS As String) As Long
10    On Error GoTo ErrorHandler
          
          Dim d1Conv As Date
          Dim d2 As Date
          Dim ssv As Long
          
20        d1Conv = CDate(Replace$(d1, ".", "/"))
         
30        d2 = "1/1/70 12:00:00 AM"
         
40        ssv = (d1Conv - d2) * 24 * 3600
          
          ' date correction
50        ssv = ssv - 7200
60        NormalToUnix = ssv
          
70    Exit Function
ErrorHandler:
80       Call ErrorLogWrite("ERR", "NormalToUnix: " & Err.Number & "  " & Err.Description & " " & Erl & " d1: " & d1 & " callerIs: " & callerIS)
End Function

Function NormalToUnix_Greenwich(d1 As Variant, Optional callerIS As String) As Long
    
    Dim d1Conv As Date
    Dim d2 As Date
    Dim ssv As Long
    
    d1Conv = CDate(Replace$(d1, ".", "/"))
   
    d2 = "1/1/70 12:00:00 AM"
   
    ssv = (d1Conv - d2) * 24 * 3600
    
    ' date correction
    ssv = ssv ' - (3600 * timeZone)
    NormalToUnix_Greenwich = ssv
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "NormalToUnix_Greenwich: " & Err.Number & "  " & Err.Description & " " & Erl & " d1: " & d1 & " callerIs: " & callerIS)
End Function

Function UnixToNormal(dVar As Long) As String
   Dim UnixDate As Long
   Dim VBDate As Date
   Dim timeZone As Long
   
   timeZone = 2  'your timezone (taking in consideration daylight savings)
   UnixDate = dVar + 3600 * timeZone
   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
   UnixToNormal = FormatDateTime$(VBDate, vbShortDate) & " " & Format$(VBDate, "hh:mm:ss") 'Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
   'Debug.Print dVar & " " & UnixToNormal
   
   
End Function

Function UnixToNormal_Greenwich(dVar As Long) As String
   Dim UnixDate As Long
   Dim VBDate As Date
   
   'timeZone = 2  'your timezone (taking in consideration daylight savings)
   UnixDate = dVar + (3600 * defTimeZone)
   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
   UnixToNormal_Greenwich = FormatDateTime$(VBDate, vbShortDate) & " " & Format$(VBDate, "hh:mm:ss") 'Format$(VBDate, "yyyy-mm-dd hh:mm:ss")

End Function

Function UnixToNormal_With_Time(dVar As Long) As String
   Dim UnixDate As Long
   Dim VBDate As Date
   Dim timeZone As Long
   
   timeZone = 2  'your timezone (taking in consideration daylight savings)
   UnixDate = dVar + 3600 * timeZone
   DoEvents
   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
   'UnixToNormal_With_Time = Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
   UnixToNormal_With_Time = FormatDateTime$(VBDate, vbShortDate) & " " & Format$(VBDate, "hh:mm:ss")
End Function

'Function NormalToUnix(d0 As String)
'On Error GoTo errHandeler
'
'    Dim d1 As Date
'    Dim d2 As Date
'    Dim ssv As Long
'
'    d0 = Replace$(d0, ". ", " ")
'    d1 = Format(d0, "yyyy-MM-dd hh:mm:ss")
'    d2 = "1/1/70 12:00:00 AM"
'    ssv = (d1 - d2) * 24 * 3600
'
'    ' date correction
'    ssv = ssv - 7200
'    NormalToUnix = ssv
'
'Exiting:
'    Exit Function
'errHandeler:
'    Resume Exiting
'End Function
'
'
'Function UnixToNormal(dVar As Long) As String
'10    On Error GoTo errHandeler
'
'         Dim UnixDate As Long
'         Dim VBDate As Date
'         Dim timeZone As Long
'
'20       timeZone = 2  'your timezone (taking in consideration daylight savings)
'30       UnixDate = dVar + (3600 * timeZone)
'         DoEvents
'40       VBDate = DateAdd("s", UnixDate, #1/1/1970#)
'50       UnixToNormal = Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
'
'Exiting:
'60        Exit Function
'errHandeler:
'80        UnixToNormal = "____-__-__ __:__:__"
'90        Resume Exiting
'End Function


