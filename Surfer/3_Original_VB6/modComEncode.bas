Attribute VB_Name = "modComEncode"
Option Explicit

Public Function encodeTo(dataIn As String) As String
On Error GoTo ErrorHandler
    
    encodeTo = XOREncryption("CCCCCCCCCCCCCCCCCCCCC", dataIn)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "encodeTo: " & Err.Number & "  " & Err.Description)
End Function

Public Function decodeBack(dataIn As String) As String
On Error GoTo ErrorHandler
    
    decodeBack = XORDecryption("CCCCCCCCCCCCCCCCCCCCC", dataIn)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "decodeBack: " & Err.Number & "  " & Err.Description)
End Function

Private Function XOREncryption(CodeKey As String, dataIn As String) As String
On Error GoTo ErrorHandler

    Dim lonDataPtr As Long
    Dim strDataOut As String
    Dim temp As Integer
    Dim tempstring As String
    Dim intXOrValue1 As Integer
    Dim intXOrValue2 As Integer

    For lonDataPtr = 1 To Len(dataIn)
        'The first value to be XOr-ed comes from the data to be encrypted
        intXOrValue1 = Asc(Mid$(dataIn, lonDataPtr, 1))
        'The second value comes from the code key
        intXOrValue2 = Asc(Mid$(CodeKey, ((lonDataPtr Mod Len(CodeKey)) + 1), 1))
        
        temp = (intXOrValue1 Xor intXOrValue2)
        tempstring = Hex(temp)
        If Len(tempstring) = 1 Then tempstring = "0" & tempstring
        
        strDataOut = strDataOut + tempstring
    Next lonDataPtr
    
    XOREncryption = strDataOut
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "XOREncryption: " & Err.Number & "  " & Err.Description)
End Function

Private Function XORDecryption(CodeKey As String, dataIn As String) As String
On Error GoTo ErrorHandler

    Dim lonDataPtr As Long
    Dim strDataOut As String
    Dim intXOrValue1 As Integer
    Dim intXOrValue2 As Integer

    For lonDataPtr = 1 To (Len(dataIn) / 2)
        'The first value to be XOr-ed comes from the data to be encrypted
        intXOrValue1 = Val("&H" & (Mid$(dataIn, (2 * lonDataPtr) - 1, 2)))
        'The second value comes from the code key
        intXOrValue2 = Asc(Mid$(CodeKey, ((lonDataPtr Mod Len(CodeKey)) + 1), 1))
        
        strDataOut = strDataOut + Chr(intXOrValue1 Xor intXOrValue2)
    Next lonDataPtr
    
    XORDecryption = strDataOut
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "XORDecryption: " & Err.Number & "  " & Err.Description)
End Function
