Attribute VB_Name = "modComUniqID"
Option Explicit

Private Declare Function UuidCreate Lib _
    "rpcrt4.dll" (pId As UUID) As Long
Private Declare Function UuidToString Lib _
    "rpcrt4.dll" Alias "UuidToStringA" (uuidID _
    As UUID, ppUuid As Long) As Long
Private Declare Function RpcStringFree Lib _
    "rpcrt4.dll" Alias "RpcStringFreeA" _
    (ppStringUuid As Long) As Long
Private Declare Function CopyMemory Lib _
    "kernel32.dll" Alias "RtlMoveMemory" (pDst _
    As Any, pSrc As Any, ByVal nSize As Long) _
    As Long

Private Type UUID
    Data1 As Long
    Data2 As Long
    Data3 As Long
    Data4(8) As Byte
End Type

Public Function checkAndCreatePlaylistUniqID(selText As String) As String
On Error GoTo ErrorHandler
    
    Dim checkString As String
    Dim sId As String
    
    checkString = Trim$(selText)
    
    If Len(checkString) = 36 Then
        checkAndCreatePlaylistUniqID = selText
    Else
        Call GenUuid(sId)
        checkAndCreatePlaylistUniqID = sId
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkAndCreatePlaylistUniqID " & " " & Err.Description)
End Function

Public Function createPlaylistUniqID() As String
On Error GoTo ErrorHandler
    
    Dim sId As String
    
    Call GenUuid(sId)
    createPlaylistUniqID = sId
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createPlaylistUniqID " & " " & Err.Description)
End Function

Public Function GenUuid(sUuid As String) As Boolean
On Error GoTo ErrorHandler

    
    Const RPC_S_OK As Long = 0
    Const SZ_UUID_LEN As Long = 36
    Dim uuidID As UUID
    Dim sUid As String
    Dim ppUuid As Long

    sUid = String(SZ_UUID_LEN, 0)
    If UuidCreate(uuidID) = RPC_S_OK Then
        If UuidToString(uuidID, ppUuid) = _
            RPC_S_OK Then
            CopyMemory ByVal sUid, ByVal ppUuid, _
                SZ_UUID_LEN
            If RpcStringFree(ppUuid) = RPC_S_OK Then
                sUuid = sUid
                GenUuid = True
            End If
        End If
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GenUuid " & " " & Err.Description)
End Function

