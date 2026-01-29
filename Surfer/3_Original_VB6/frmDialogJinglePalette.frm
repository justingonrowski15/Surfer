VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Begin VB.Form frmDialogJinglePalette 
   AutoRedraw      =   -1  'True
   Caption         =   " "
   ClientHeight    =   4365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11130
   FillColor       =   &H8000000F&
   Icon            =   "frmDialogJinglePalette.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   291
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   742
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraSoundDatas 
      Height          =   3180
      Left            =   6000
      TabIndex        =   3
      Top             =   0
      Width           =   3615
      Begin AIFCmp1.asxPanel lblSoundTitle 
         Height          =   300
         Left            =   120
         Top             =   240
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundAlbum 
         Height          =   300
         Left            =   120
         Top             =   960
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundPerformer 
         Height          =   300
         Left            =   120
         Top             =   600
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundYear 
         Height          =   300
         Left            =   120
         Top             =   1320
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundInfo 
         Height          =   300
         Left            =   120
         Top             =   1680
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundTime 
         Height          =   300
         Left            =   120
         Top             =   2400
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundFrequency 
         Height          =   300
         Left            =   120
         Top             =   2040
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundGenre 
         Height          =   300
         Left            =   1035
         Top             =   1320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblSoundFileLength 
         Height          =   300
         Left            =   1755
         Top             =   2400
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
      Begin AIFCmp1.asxPanel lblFileInfo 
         Height          =   300
         Left            =   120
         Top             =   2760
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
      End
   End
   Begin VB.Frame fraSoundButtons 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1335
      Left            =   6000
      TabIndex        =   0
      Top             =   3000
      Width           =   3615
      Begin VB.CommandButton cmdPlay 
         Caption         =   "Lejátszás"
         Height          =   345
         Left            =   120
         TabIndex        =   2
         Top             =   300
         Width           =   1110
      End
      Begin VB.CommandButton cmdAuto 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         Caption         =   "Auto"
         Height          =   345
         Left            =   120
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   720
         Width           =   1110
      End
   End
End
Attribute VB_Name = "frmDialogJinglePalette"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public autoPlay As Boolean
Public isPlaying As Boolean
Public isAuto As Boolean

Public playFile As String

'Private Sub chkUseDefaultDir_Click()
'On Error GoTo ErrorHandler
'
''    If chkUseDefaultDir.value = vbChecked Then
''        defUseDefaultPath = 1
''    Else
''        defUseDefaultPath = 0
''    End If
'
'    'Call sWriteINI("Browser", "UseDefault", Str(defUseDefaultPath))
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "chkUseDefaultDir_Click: " & Err.Number & "  " & Err.Description)
'End Sub

Public Sub cmdPlay_Click()
   If isPlaying = False Then
      Call SoundPlay(playFile)
   Else
      cmdPlay.Caption = "Lejátszás"
       If (BASS_ChannelIsActive(dialogSoundhandle)) Then Call BASS_ChannelStop(dialogSoundhandle)
      isPlaying = False
   End If
End Sub

Private Sub cmdAuto_Click()
    If isAuto = False Then
      cmdAuto.backColor = &HE0E0E0
      isAuto = True
   Else
      cmdAuto.backColor = &H80000000
      isAuto = False
   End If
End Sub

Public Sub SoundInfo(playFile As String)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelStop(dialogInfohandle)
    Call BASS_SetDevice(defSndCrdPFL)
    dialogInfohandle = BASS_StreamCreateFile(BASSFALSE, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    
    'lblSoundPerformer.Caption = GetTags(dialogInfohandle).strArtist
    'lblSoundTitle.Caption = GetTags(dialogInfohandle).strTitle
    'lblSoundAlbum.Caption = GetTags(dialogInfohandle).strAlbum
    'lblSoundYear.Caption = GetTags(dialogInfohandle).strYear
    'lblSoundGenre.Caption = GetTags(dialogInfohandle).strGenre
    
    ' make the accessable for a later use
    'frmSoundSource.browsePerformer = lblSoundPerformer.Caption
    'frmSoundSource.browseTitle = lblSoundTitle.Caption
    'frmSoundSource.browseAlbum = lblSoundAlbum.Caption
    'frmSoundSource.browseYear = lblSoundYear.Caption
    'frmSoundSource.browseGenre = lblSoundGenre.Caption
   
    
    lblSoundInfo.Caption = GetType(dialogInfohandle) & " " & GetBitrate(dialogInfohandle)
    lblSoundFrequency.Caption = GetFrequency(dialogInfohandle) & "Hz " & GetBits(dialogInfohandle) & " bit " & GetMode(dialogInfohandle)
    lblSoundTime.Caption = "Hossz: " & GetShortMSTime(GetDuration(dialogInfohandle))
    lblSoundFileLength.Caption = BASS_ChannelGetLength(dialogInfohandle, BASS_POS_BYTE) / 1000 & " K"
    
    Call BASS_ChannelStop(dialogInfohandle)
    Call BASS_StreamFree(dialogInfohandle)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog SoundInfo: " & Err.Number & "  " & Err.Description & " " & playFile)
    If dialogSoundhandle <> 0 Then Resume Next
End Sub

Public Sub SoundPlay(playFile As String)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelStop(dialogSoundhandle)
    Call BASS_SetDevice(defSndCrdPFL)
    dialogSoundhandle = BASS_StreamCreateFile(BASSFALSE, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    
    If (BASS_ChannelPlay(dialogSoundhandle, BASSFALSE) = 0) Then
       'Call MsgBox("A hanganyagot nem sikerül lejátszani, mert nem található!", vbCritical, "Hiba a lejátszásnál")
       ' this is a temporary errorhandling mode
    Else
       cmdPlay.Caption = "Stop"
       isPlaying = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog SoundInfo: " & Err.Number & "  " & Err.Description & " " & playFile)
End Sub

Public Sub clearSoundInfos()
    lblSoundTitle.Caption = ""
    lblSoundPerformer.Caption = ""
    lblSoundAlbum.Caption = ""
    lblSoundYear.Caption = ""
    lblSoundGenre.Caption = ""
    lblSoundInfo.Caption = ""
    lblSoundFrequency.Caption = ""
    lblSoundFileLength.Caption = ""
    lblSoundTime.Caption = ""
End Sub


Private Sub Form_Load()
On Error GoTo ErrorHandler

    Call OnTop(Me)
    
    Set Me.Icon = frm42SoundBrowser.Icon
    
    'cmdPlay.Caption = sysDisplay_commecials_common_caption(66)
    'chkUseDefaultDir.Caption = sysDisplay_commecials_common_caption(67)
    
'    If defUseDefaultPath = 1 Then
'        chkUseDefaultDir.value = vbChecked
'    Else
'        chkUseDefaultDir.value = vbUnchecked
'    End If
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog load: " & Err.Number & "  " & Err.Description & " " & playFile)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    dialogVisible = False
'    Dim t As Form
'
'    For Each t In Forms
'        Unload t
'    Next
End Sub
