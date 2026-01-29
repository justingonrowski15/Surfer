VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Begin VB.Form frmPlaylistStatisticSoundSelect 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Hanganyagok kiválasztása"
   ClientHeight    =   3375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6450
   ControlBox      =   0   'False
   Icon            =   "frmPlaylistStatisticSoundSelect.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3375
   ScaleWidth      =   6450
   StartUpPosition =   3  'Windows Default
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectedSounds 
      Height          =   2055
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Width           =   6440
      _ExtentX        =   11351
      _ExtentY        =   3625
      _Version        =   393216
      HighLight       =   0
      FillStyle       =   1
      ScrollBars      =   2
      SelectionMode   =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin AIFCmp1.asxPowerButton OKButton 
      Height          =   375
      Left            =   1440
      TabIndex        =   2
      Top             =   2880
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      FocusStyle      =   2
      BackColor       =   33023
      HighlightDkColor=   -2147483630
      ShadowColor     =   -2147483634
      BorderStyle     =   3
      Caption         =   "OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   16777215
   End
   Begin AIFCmp1.asxPowerButton CancelButton 
      Cancel          =   -1  'True
      Height          =   375
      Left            =   3120
      TabIndex        =   3
      Top             =   2880
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      FocusStyle      =   2
      BackColor       =   8421504
      HighlightDkColor=   -2147483630
      ShadowColor     =   -2147483634
      BorderStyle     =   3
      Caption         =   "Mégsem"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   16777215
   End
   Begin VB.Label lblSounds 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6135
   End
End
Attribute VB_Name = "frmPlaylistStatisticSoundSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim soundsInUseString As String
Dim soundArrayString() As String

Private Sub showSounds()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim where As Integer
    Dim rs As ADODB.Recordset
    
    Dim selSoundID As Long
    Dim selSoundString As String
    
    soundArrayString = Split(soundsInUseString, "|")
    
    If (Not soundArrayString) = True Then
        Erase soundsInStatistic
        Erase soundsInStatisticTitle
        
        ReDim Preserve soundsInStatistic(0)
        ReDim Preserve soundsInStatisticTitle(0)
        
        soundsInStatistic(0) = checkLongNumeric(frm42Commercials.txtAdOrdersSoundID.text)
        soundsInStatisticTitle(0) = ""
        Unload Me
        Set frmPlaylistStatisticSoundSelect = Nothing
        
        frmPlayListStatistic.Show vbModal
        Exit Sub
    Else
        ' check frm42NETDatabase.conSQLSongs
        If checkSQLDatabase("songs") = False Then
            Set rs = Nothing
            Exit Sub
        End If
        
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        rs.Open "SELECT " & defSoundCommercialID & ", " & defSoundCommercialTitle & ",  " & defSoundCommercialMSLength & " FROM " & defSoundTblCommercial, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
        
        soundStatisticsFlexInit
        With flxSelectedSounds
            For i = 0 To UBound(soundArrayString)
                selSoundID = checkLongNumeric(soundArrayString(i))
                If selSoundID > 0 Then
                    rs.MoveFirst
                    rs.Find defSoundCommercialID & " = '" & str(selSoundID) & "'"
                    
                    If rs.AbsolutePosition > 0 Then
                        selSoundString = rs(defSoundCommercialTitle)
                    Else
                         selSoundString = "törölve: " & rs(defSoundCommercialTitle)
                    End If
                    
                    .AddItem soundArrayString(i), where
                    .TextMatrix(where, 1) = selSoundString
                    .TextMatrix(where, 2) = GetShortTime(rs(defSoundCommercialMSLength) / 1000)
                    .TextMatrix(where, 4) = 0
                    Call SetSoundStatisticFlexPic(where, 3, 7)
                    where = where + 1
                End If
            Next i
        End With
    End If
    
    rs.Close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Set rs = Nothing
    Call ErrorLogWrite("ERR", "Ads showSounds: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxSelectedSounds_Click()
On Error GoTo ErrorHandler
    
    With flxSelectedSounds
        If Len(.TextMatrix(.MouseRow, 4)) = 0 Then Exit Sub
        
        If checkNumeric(.TextMatrix(.MouseRow, 4)) = 0 Then
            .TextMatrix(.MouseRow, 4) = 1
            Call SetSoundStatisticFlexPic(.MouseRow, 3, 6)
            Call colorSoundStatisticRow(flxSelectedSounds, .MouseRow, 4)
        Else
            .TextMatrix(.MouseRow, 4) = 0
            Call SetSoundStatisticFlexPic(.MouseRow, 3, 7)
            Call unColorSoundStatisticRow(flxSelectedSounds, .MouseRow, 4)
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSelectedSounds_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub OKButton_Click()
On Error GoTo ErrorHandler
    
    Dim lrow As Integer
    Dim i As Integer
    
    Erase soundsInStatistic
    Erase soundsInStatisticTitle
    
    With flxSelectedSounds
        For lrow = 0 To .Rows - 1
            If checkNumeric(.TextMatrix(lrow, 4)) = 1 Then
                ReDim Preserve soundsInStatistic(i)
                ReDim Preserve soundsInStatisticTitle(i)
                soundsInStatistic(i) = checkLongNumeric(.TextMatrix(lrow, 0))
                soundsInStatisticTitle(i) = .TextMatrix(lrow, 1)
                i = i + 1
            End If
        Next lrow
    End With
    
    Unload Me
    Set frmPlaylistStatisticSoundSelect = Nothing
    
    frmPlayListStatistic.Show ' vbModal

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "OKButton_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub CancelButton_Click()
    Unload Me
    Set frmPlaylistStatisticSoundSelect = Nothing
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Set frmPlaylistStatisticSoundSelect = Nothing
    End If
End Sub

Private Sub Form_Load()
    lblSounds.Caption = sysDisplay_commecials_common_caption(75)
    
    CancelButton.Caption = sysMessages_common_display(2)
    
    soundsInUseString = frm42Commercials.txtSoundsInUse.text
    
    showSounds
End Sub
    
