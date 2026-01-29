Attribute VB_Name = "modComPuterIP"
Option Explicit

Private Const WS_VERSION_REQD = &H101
Private Const WS_VERSION_MAJOR = WS_VERSION_REQD \ &H100 And &HFF&
Private Const WS_VERSION_MINOR = WS_VERSION_REQD And &HFF&
Private Const MIN_SOCKETS_REQD = 1
Private Const SOCKET_ERROR = -1
Private Const WSADescription_Len = 256
Private Const WSASYS_Status_Len = 128

Private Type HOSTENT
    hName As Long
    hAliases As Long
    hAddrType As Integer
    hLength As Integer
    hAddrList As Long
End Type

Private Type WSADATA
    wversion As Integer
    wHighVersion As Integer
    szDescription(0 To WSADescription_Len) As Byte
    szSystemStatus(0 To WSASYS_Status_Len) As Byte
    iMaxSockets As Integer
    iMaxUdpDg As Integer
    lpszVendorInfo As Long
End Type

Private Declare Function WSAGetLastError Lib "WSOCK32.DLL" () As Long
Private Declare Function WSAStartup Lib "WSOCK32.DLL" (ByVal wVersionRequired As Integer, lpWSAData As WSADATA) As Long
Private Declare Function WSACleanup Lib "WSOCK32.DLL" () As Long

Private Declare Function gethostname Lib "WSOCK32.DLL" (ByVal hostName$, ByVal HostLen As Long) As Long
Private Declare Function gethostbyname Lib "WSOCK32.DLL" (ByVal hostName$) As Long
Private Declare Sub RtlMoveMemory Lib "KERNEL32" (hpvDest As Any, ByVal hpvSource&, ByVal cbCopy&)

Function hibyte(ByVal wParam As Integer)
On Error Resume Next

    hibyte = wParam \ &H100 And &HFF&
    
End Function

Function lobyte(ByVal wParam As Integer)
On Error Resume Next

    lobyte = wParam And &HFF&
    
End Function

' Return the local host's name.
Function LocalHostName() As String
On Error GoTo ErrorHandler

    Dim hostName As String * 256

    If gethostname(hostName, 256) = SOCKET_ERROR Then
        LocalHostName = "<Error>"
    Else
        LocalHostName = Trim$(hostName)
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "ErrorHandler: " & Err.Number & "  " & Err.description)
End Function

Private Sub InitializeSockets()
On Error GoTo ErrorHandler

    Dim WSAD As WSADATA
    Dim iReturn As Integer
    Dim sLowByte As String, sHighByte As String, sMsg As String

    iReturn = WSAStartup(WS_VERSION_REQD, WSAD)

    If iReturn <> 0 Then
        ErrorLogWrite "ERR", "InitializeSockets: " & "Winsock.dll is not responding."
        Exit Sub
    End If

    If lobyte(WSAD.wversion) < WS_VERSION_MAJOR Or (lobyte(WSAD.wversion) = _
        WS_VERSION_MAJOR And hibyte(WSAD.wversion) < WS_VERSION_MINOR) Then

        sHighByte = Trim$(str$(hibyte(WSAD.wversion)))
        sLowByte = Trim$(str$(lobyte(WSAD.wversion)))
        sMsg = "Windows Sockets version " & sLowByte & "." & sHighByte
        sMsg = sMsg & " is not supported by winsock.dll "
        ErrorLogWrite "ERR", "InitializeSockets: " & sMsg
        Exit Sub
    End If

    'iMaxSockets is not used in winsock 2. So the following check is only
    'necessary for winsock 1. If winsock 2 is requested,
    'the following check can be skipped.

    If WSAD.iMaxSockets < MIN_SOCKETS_REQD Then
        sMsg = "This application requires a minimum of "
        sMsg = sMsg & Trim$(str$(MIN_SOCKETS_REQD)) & " supported sockets."
        ErrorLogWrite "ERR", "InitializeSockets: " & sMsg
        Exit Sub
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "InitializeSockets: " & Err.Number & "  " & Err.description)
End Sub

Private Sub CleanupSockets()
On Error GoTo ErrorHandler

    Dim lReturn As Long

    lReturn = WSACleanup()

    If lReturn <> 0 Then
        ErrorLogWrite "ERR", "CleanupSockets: " & Trim$(str$(lReturn)) & " occurred in Cleanup"
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CleanupSockets: " & Err.Number & "  " & Err.description)
End Sub

' Return this host's IP address.
Private Function IPAddressFromHostName(ByVal hostName As String) As String
On Error Resume Next

    Dim hostent_addr As Long
    Dim host As HOSTENT
    Dim hostip_addr As Long
    Dim temp_ip_address() As Byte
    Dim i As Integer
    Dim ip_address As String
    Dim result As String
    
    Dim resultFirst As String

    hostent_addr = gethostbyname(hostName)
    
    If hostent_addr = 0 Then
        IPAddressFromHostName = "<error>"
        Exit Function
    End If

    RtlMoveMemory host, hostent_addr, LenB(host)
    RtlMoveMemory hostip_addr, host.hAddrList, 4

    ' Get multiple pieces of the IP address
    ' if machine is multi-homed.
    Do
        ReDim temp_ip_address(1 To host.hLength)
        RtlMoveMemory temp_ip_address(1), hostip_addr, host.hLength

        For i = 1 To host.hLength
            ip_address = ip_address & temp_ip_address(i) & "."
        Next

        ip_address = Mid$(ip_address, 1, Len(ip_address) - 1)
        result = result & ip_address & vbCrLf
        If Len(resultFirst) = 0 Then resultFirst = ip_address
        
        ip_address = ""

        host.hAddrList = host.hAddrList + LenB(host.hAddrList)
        RtlMoveMemory hostip_addr, host.hAddrList, 4
    Loop While (hostip_addr <> 0)

    ' Remove the last vbCrLf.
    If Len(result) > 0 Then result = Left$(result, Len(result) - Len(vbCrLf))

    IPAddressFromHostName = resultFirst 'result
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "IPAddressFromHostName: " & Err.Number & "  " & Err.description)
End Function

'**********************************************************************************************
'**********************************************************************************************

'**********************************************************************************************
'**********************************************************************************************
Public Function getFirstIPAddressFromHost() As String
On Error GoTo ErrorHandler
    
    Dim hostName As String
    Dim resultFirstIP As String
    
    ' Initialize the sockets library.
    InitializeSockets
    
    ' get the local host's name.
    hostName = LocalHostName()
    
    resultFirstIP = IPAddressFromHostName(hostName)
    
    ' Clean up the sockets library.
    CleanupSockets
    
    getFirstIPAddressFromHost = resultFirstIP

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getFirstIPAddressFromHost: " & Err.Number & "  " & Err.description)
End Function


