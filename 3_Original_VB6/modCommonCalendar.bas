Attribute VB_Name = "modCommonCalendar"
Option Explicit

Public Sub setupCalendar(cboYear As ComboBox, cboMonth As ComboBox, calendarComponent As stCalendar)
On Error GoTo ErrorHandler
    
   '******************
   '* Calendar stuffs
   '******************
   
   Dim i As Long
   Dim Yr As Long
   
   Yr = Val(Format(Now, "yyyy"))
   For i = Yr - 6 To Yr + 6
      cboYear.AddItem Str(i)
   Next i
   cboYear.ListIndex = 6
   
   For i = 1 To 12
      cboMonth.AddItem Format(CDate(i & "/1/1999"), "mmmm")
   Next i
   
   cboMonth.ListIndex = Month(Now) - 1
   
   calendarComponent.SelectionType = Multi_Cell
   
   Select Case defLanguage
        Case 0
            calendarComponent.ViewHeaderLang = Hungarian
        Case Else
            calendarComponent.ViewHeaderLang = English
   End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setupCalendar: " & Err.Number & "  " & Err.Description)
End Sub
