Attribute VB_Name = "modComCommon"
Option Explicit


Function NormalToUnix(d1 As Date)
    Dim d2 As Date
    Dim ssv As Long
    d2 = "1/1/70 12:00:00 AM"
    ssv = (d1 - d2) * 24 * 3600

    ' date correction
    ssv = ssv - 7200
    NormalToUnix = ssv
End Function

Function UnixToNormal(dVar As Long) As String
   Dim UnixDate As Long
   Dim VBDate As Date
   Dim timeZone As Long

   timeZone = 2  'your timezone (taking in consideration daylight savings)
   UnixDate = dVar + 3600 * timeZone
   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
   UnixToNormal = Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
End Function


