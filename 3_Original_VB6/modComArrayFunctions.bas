Attribute VB_Name = "modComArrayFunctions"
Option Explicit

Public Sub bArrRemoveDuplicate(ByRef longArray() As Long)
    
    Dim LowBound As Long, UpBound As Long
    Dim TempArray() As Long, TempString As String, Cur As Long
    Dim A As Long, B As Long

    'check for empty array
    If (Not longArray) = True Then Exit Sub

    'we need these often
    LowBound = LBound(longArray)
    UpBound = UBound(longArray)

    'reserve check buffer
    ReDim TempArray(LowBound To UpBound)

    'set first item
    Cur = LowBound
    TempArray(Cur) = longArray(LowBound)

    'loop through all items
    For A = LowBound + 1 To UpBound
        TempString = longArray(A)
        'make a comparison against all items
        For B = LowBound To Cur
            'if is a duplicate, exit array
            If (TempArray(B) Xor TempString) = 0 Then Exit For
        Next B
        'check if the loop was exited: add new item to check buffer if not
        If B > Cur Then Cur = B: TempArray(Cur) = longArray(A)
    Next A

    'fix size
    ReDim Preserve TempArray(LowBound To Cur)
    'copy
    longArray = TempArray
    
End Sub

Public Sub sArrRemoveDuplicate(ByRef strArray() As String)
10    On Error GoTo ErrorHandler
          
          Dim LowBound As Long, UpBound As Long
          Dim TempArray() As String, TempString As String, Cur As Long
          Dim A As Long, B As Long

          'check for empty array
20        If (Not strArray) = True Then Exit Sub

          'we need these often
30        LowBound = LBound(strArray)
40        UpBound = UBound(strArray)

          'reserve check buffer
50        ReDim TempArray(LowBound To UpBound)

          'set first item
60        Cur = LowBound
70        TempArray(Cur) = strArray(LowBound)

          'loop through all items
80        For A = LowBound + 1 To UpBound
90            TempString = Trim$(strArray(A))
              'make a comparison against all items
100           For B = LowBound To Cur
                  'if is a duplicate, exit array
110               If Trim$(TempArray(B)) = TempString Then Exit For
120           Next B
              'check if the loop was exited: add new item to check buffer if not
130           If B > Cur Then Cur = B: TempArray(Cur) = strArray(A)
140       Next A

          'fix size
150       ReDim Preserve TempArray(LowBound To Cur)
          'copy
160       strArray = TempArray

170   Exit Sub
ErrorHandler:
180       Call ErrorLogWrite("ERR", "sArrRemoveDuplicate: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub
