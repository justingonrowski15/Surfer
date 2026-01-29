Attribute VB_Name = "modComSecurity_NotUsed"
Option Explicit


'Declare Function GetDriveType Lib "KERNEL32" _
'Alias "GetDriveTypeA" (ByVal nDrive As String) As Long
'
'
'Public Const DRIVE_CDROM = 5
'
'Private Declare Function GetLogicalDriveStrings Lib "KERNEL32" _
'    Alias "GetLogicalDriveStringsA" _
'    (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
'


'Private Declare Function SetVolumeLabel Lib "KERNEL32" Alias "SetVolumeLabelA" (ByVal lpRootPathName As String, ByVal lpVolumeName As String) As Long


'Public Sub CheckSecurity(drive As String, Path As String, FileName As String)
'On Error GoTo ErrorHandler
'
'    If sFileExist(drive & Path & FileName) = True Then
'        'MsgBox "1: " & ReadStringFromFile(drive & Path & fileName) & vbNewLine & "2: " & getSecurityValue(drive)
'        If ReadStringFromFile(drive & Path & FileName) = getSecurityValue(drive) Then
'
'        Else:
'            Call keyError("3")
'        End If
'    Else
'        Call keyError("2")
'    End If
'
'Exiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "CheckSecurity: " & Err.Number)
'    Resume Exiting
'End Sub


'Public Sub CheckDrive(drives As String)
'    Dim pos As Long
'    Dim drive As String
'    Dim selDrive As String
'    Dim foundKeyDrive As Boolean
'
'    On Error GoTo ErrorHandler
'
'
'    pos = 1
'
'    Do While Not Mid$(drives, pos, 1) = Chr(0)
'        DoEvents
'        drive = Mid$(drives, pos, 3)
'        pos = pos + 4
'        If drive <> "A:\" Then
'            If Trim$(GetVolumeName(UCase(drive))) = "42NETSEC" Then
'
'                selDrive = drive
'                Call CheckSecurity(selDrive, secPath, secFile)
'                foundKeyDrive = True
'                Exit Do
'            End If
'        End If
'    Loop
'
'
'    If foundKeyDrive = False Then Call keyError("1")
'
'Exiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "CheckDrive: " & Err.Number)
'    Resume Exiting
'End Sub
'
'Public Function DriveChangeName(ByVal sDrive As String, sDriveLabel As String) As Boolean
'    On Error GoTo ErrorHandler
'
'    sDrive = Left$(sDrive, 1) & ":\"
'    DriveChangeName = (SetVolumeLabel(sDrive, sDriveLabel) <> 0)
'
'Exiting:
'    Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "DriveChangeName: " & Err.Number)
'    Resume Exiting
'End Function

'Public Function GetVolumeName(Optional drive As String = "C:\") As String
'    Dim sBuffer As String
'
'    On Error GoTo ErrorHandler
'
'
'    sBuffer = Space$(255)
'
'    'fix bad parameter values
'    If Len(drive) = 1 Then drive = drive & ":\"
'    If Len(drive) = 2 And Right$(drive, 1) = ":" _
'        Then drive = drive & "\"
'
'    If GetVolumeInformation(drive, sBuffer, Len(sBuffer), 0, 0, 0, _
'        Space$(255), 255) = 0 Then
'    Else
'        GetVolumeName = Left$(sBuffer, InStr(sBuffer, Chr$(0)) - 1)
'    End If
'
'Exiting:
'    Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "GetVolumeName: " & Err.Number)
'    Resume Exiting
'End Function

'Public Function GetDriveStrings() As String
'    ' Wrapper for calling the GetLogicalDriveStrings API
'
'    Dim result As Long          ' Result of our api calls
'    Dim strDrives As String     ' String to pass to api call
'    Dim lenStrDrives As Long    ' Length of the above string
'
'    On Error GoTo ErrorHandler
'
'
'    ' Call GetLogicalDriveStrings with a buffer size of zero to
'    ' find out how large our stringbuffer needs to be
'    result = GetLogicalDriveStrings(0, strDrives)
'
'    strDrives = String(result, 0)
'    lenStrDrives = result
'
'    ' Call again with our new buffer
'    result = GetLogicalDriveStrings(lenStrDrives, strDrives)
'
'    If result = 0 Then
'        ' There was some error calling the API
'        ' Pass back an empty string
'        ' NOTE - TODO: Implement proper error handling here
'        GetDriveStrings = ""
'    Else
'        GetDriveStrings = strDrives
'    End If
'Exiting:
'    Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "GetDriveStrings: " & Err.Number)
'    Resume Exiting
'End Function

'
'Function DriveExists(ByVal sDrive As String) As Boolean
'    Dim buffer As String
'
'    On Error GoTo ErrorHandler
'
'    buffer = Space(64)
'    ' return False if invalid argument
'    If Len(sDrive) = 0 Then Exit Function
'    'get the string that contains all drives
'    GetLogicalDriveStrings Len(buffer), buffer
'    ' check that the letter we're looking for is there
'    DriveExists = InStr(1, buffer, Left$(sDrive, 1), vbTextCompare)
'
'Exiting:
'    Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "DriveExists: " & Err.Number)
'    Resume Exiting
'End Function

'Public Sub goAndCheck()
'
'    On Error GoTo ErrorHandler
'
'    Call CheckSecurity("C:\", secPath, secFile)
'
'Exiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "goAndCheck: " & Err.Number)
'    Resume Exiting
'End Sub

'Public Sub ListDrive(drives As String, frmName As Form)
'    Dim pos As Long
'    Dim drive As String
'
'    On Error GoTo ErrorHandler
'
'
'    pos = 1
'
'    frmName.lstDrives.Visible = True
'    frmName.lstDrives.Clear
'    Do While Not Mid$(drives, pos, 1) = Chr(0)
'        drive = Mid$(drives, pos, 3)
'        pos = pos + 4
'        frmName.lstDrives.AddItem UCase(drive) & GetVolumeName(drive)
'    Loop
'
'Exiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ListDrive: " & Err.Number)
'    Resume Exiting
'End Sub

