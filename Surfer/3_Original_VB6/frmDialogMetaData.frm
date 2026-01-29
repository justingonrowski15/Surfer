VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Begin VB.Form frmDialogMetaData 
   AutoRedraw      =   -1  'True
   Caption         =   " "
   ClientHeight    =   4140
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   10215
   FillColor       =   &H8000000F&
   Icon            =   "frmDialogMetaData.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   276
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   681
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctSoundInfo 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3255
      Left            =   6300
      ScaleHeight     =   217
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   273
      TabIndex        =   11
      Top             =   60
      Width           =   4095
      Begin AIFCmp1.asxPanel lblSoundExtID 
         Height          =   300
         Left            =   2520
         Top             =   1920
         Visible         =   0   'False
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
      Begin AIFCmp1.asxPanel lblSoundTitle 
         Height          =   300
         Left            =   0
         Top             =   0
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   34
         Begin VB.Label Label6 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "title"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   18
            Top             =   40
            Width           =   420
         End
      End
      Begin AIFCmp1.asxPanel lblSoundAlbum 
         Height          =   300
         Left            =   1920
         Top             =   1440
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   25
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "alb"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   20
            Top             =   40
            Width           =   300
         End
      End
      Begin AIFCmp1.asxPanel lblSoundPerformer 
         Height          =   300
         Left            =   0
         Top             =   360
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   34
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "perf1"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   13
            Top             =   40
            Width           =   420
         End
      End
      Begin AIFCmp1.asxPanel lblSoundYear 
         Height          =   300
         Left            =   0
         Top             =   1800
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   30
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "year"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   21
            Top             =   40
            Width           =   340
         End
      End
      Begin AIFCmp1.asxPanel lblSoundInfo 
         Height          =   300
         Left            =   0
         Top             =   2160
         Width           =   3855
         _ExtentX        =   6800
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
         Left            =   0
         Top             =   2880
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
         Left            =   0
         Top             =   2520
         Width           =   3855
         _ExtentX        =   6800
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
         Left            =   1155
         Top             =   1800
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   30
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "style"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   22
            Top             =   40
            Width           =   360
         End
      End
      Begin AIFCmp1.asxPanel lblSoundFileLength 
         Height          =   300
         Left            =   1635
         Top             =   2880
         Width           =   2220
         _ExtentX        =   3916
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
      Begin AIFCmp1.asxPanel lblSoundPerformer2 
         Height          =   300
         Left            =   915
         Top             =   720
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   34
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "perf2"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   16
            Top             =   40
            Width           =   420
         End
      End
      Begin AIFCmp1.asxPanel lblSoundPerformer3 
         Height          =   300
         Left            =   915
         Top             =   1080
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   34
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "perf3"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   17
            Top             =   40
            Width           =   420
         End
      End
      Begin AIFCmp1.asxPanel lblSoundCollab1 
         Height          =   300
         Left            =   0
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   17
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "c1"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   14
            Top             =   40
            Width           =   200
         End
      End
      Begin AIFCmp1.asxPanel lblSoundCollab2 
         Height          =   300
         Left            =   0
         Top             =   1080
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   3
         CaptionOffsetX  =   17
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "c2"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   15
            Top             =   40
            Width           =   200
         End
      End
      Begin AIFCmp1.asxPanel lblSoundVersion 
         Height          =   300
         Left            =   0
         Top             =   1440
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   529
         BorderStyle     =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   -2147483640
         CaptionAlignment=   6
         CaptionOffsetX  =   25
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            Caption         =   "ver"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   50
            TabIndex        =   19
            Top             =   40
            Width           =   300
         End
      End
   End
   Begin VB.PictureBox pctButtons 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   -120
      ScaleHeight     =   49
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   689
      TabIndex        =   0
      Top             =   3360
      Width           =   10335
      Begin VB.CheckBox chkDivideCollab 
         Caption         =   "Elõadó formázás"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   8040
         TabIndex        =   12
         Top             =   0
         Width           =   2175
      End
      Begin VB.CommandButton cmdAuto 
         Appearance      =   0  'Flat
         Caption         =   "Auto"
         Height          =   345
         Left            =   2400
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   240
         Width           =   1110
      End
      Begin VB.CommandButton cmdPlay 
         Caption         =   "Lejátszás"
         Height          =   345
         Left            =   1200
         TabIndex        =   9
         Top             =   240
         Width           =   1110
      End
      Begin VB.CheckBox chkFormatFileName 
         Caption         =   "Fájlnév formázás"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6390
         TabIndex        =   4
         Top             =   0
         Width           =   1815
      End
      Begin VB.TextBox txtDivideTitle 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Height          =   285
         Left            =   6960
         MaxLength       =   1
         TabIndex        =   3
         Text            =   "-"
         Top             =   435
         Width           =   255
      End
      Begin VB.TextBox txtDivideVersion 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7800
         MaxLength       =   1
         TabIndex        =   2
         Text            =   "("
         Top             =   435
         Width           =   255
      End
      Begin VB.TextBox txtDivideExtID 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8760
         MaxLength       =   1
         TabIndex        =   1
         Text            =   "_"
         Top             =   435
         Width           =   255
      End
      Begin VB.Label lblFormatPerformer 
         Alignment       =   1  'Right Justify
         Caption         =   "elõadó"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6240
         TabIndex        =   8
         Top             =   480
         Width           =   585
      End
      Begin VB.Label lblFormatVersion 
         Caption         =   "verzió"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8160
         TabIndex        =   7
         Top             =   480
         Width           =   555
      End
      Begin VB.Label lblFormatTitle 
         Caption         =   "cím"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7320
         TabIndex        =   6
         Top             =   480
         Width           =   585
      End
      Begin VB.Label lblFormatExtID 
         Caption         =   "ext ID"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9120
         TabIndex        =   5
         Top             =   480
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmDialogMetaData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public isWindowLoaded As Boolean
Public autoPlay As Boolean
Public isPlaying As Boolean
Public isAuto As Boolean

Public playFile As String

' browse in dialog (tag thing)
Public browsePerformer As String
Public browseTitle As String
Public browseAlbum As String
Public browseYear As String
Public browseGenre As String


Private Sub chkFormatFileName_Click()
On Error GoTo ErrorHandler
    
    Call SoundInfoDialog(playFile)
    
    If chkFormatFileName.value = vbChecked Then
        defUseFormatingTitle = 1
        
        txtDivideTitle.Enabled = True
        txtDivideVersion.Enabled = True
        txtDivideExtID.Enabled = True
        
        txtDivideTitle.backColor = vbWhite
        txtDivideVersion.backColor = vbWhite
        txtDivideExtID.backColor = vbWhite
        
        chkDivideCollab.Enabled = True
    Else
        defUseFormatingTitle = 0
        
        txtDivideTitle.Enabled = False
        txtDivideVersion.Enabled = False
        txtDivideExtID.Enabled = False
        
        txtDivideTitle.backColor = &HC0C0C0
        txtDivideVersion.backColor = &HC0C0C0
        txtDivideExtID.backColor = &HC0C0C0
        
        chkDivideCollab.Enabled = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkFormatFileName_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub chkDivideCollab_Click()
On Error GoTo ErrorHandler

    Call SoundInfoDialog(playFile)
    
    If chkDivideCollab.value = vbChecked Then
        defDivideCollab = 1
    Else
        defDivideCollab = 0
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkDivideCollab_Click: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub cmdPlay_Click()
   If isPlaying = False Then
      Call SoundPlay(playFile)
   Else
      cmdPlay.Caption = sysCaptions_common_expression(46) '"Lejátszás"
       If (BASS_ChannelIsActive(SPflHandle)) Then Call BASS_ChannelStop(SPflHandle)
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

Public Sub SoundInfoDialog(playFile As String)
On Error GoTo ErrorHandler
    
    Static performer As String
    Dim infoHandle As Long
    
    Call BASS_ChannelStop(infoHandle)
    Call BASS_SetDevice(defSndCrdPFL)
    infoHandle = BASS_StreamCreateFile(False, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    
    lblSoundPerformer.Caption = Replace$(GetTags(infoHandle).strArtist, "&", "&&")
    lblSoundTitle.Caption = Replace$(GetTags(infoHandle).strTitle, "&", "&&")
    lblSoundAlbum.Caption = Replace$(GetTags(infoHandle).strAlbum, "&", "&&")
    lblSoundYear.Caption = checkNumeric(GetTags(infoHandle).strYear)
    lblSoundGenre.Caption = Replace$(GetTags(infoHandle).strGenre, "&", "&&")
    
    ' make the accessable for a later use
    browsePerformer = lblSoundPerformer.Caption
    browseTitle = lblSoundTitle.Caption
    browseAlbum = lblSoundAlbum.Caption
    browseYear = lblSoundYear.Caption
    browseGenre = lblSoundGenre.Caption
    
    lblSoundInfo.Caption = GetType(infoHandle) & " " & GetBitrate(infoHandle)
    lblSoundFrequency.Caption = GetFrequency(infoHandle) & "Hz " & GetBits(infoHandle) & " bit " & GetMode(infoHandle)
    lblSoundTime.Caption = sysCaptions_common_browser(5) & ": " & GetShortMSTime(GetDuration(infoHandle))
    lblSoundFileLength.Caption = BASS_ChannelGetLength(infoHandle, BASS_POS_BYTE) / 1000 & " K"
    
    If metaDataFlagIs = "D" Then
        If chkFormatFileName.value = vbChecked Then
            Call formatTitleFromFileName(frmDialogMetaData, ExtractF(playFile))
            performer = lblSoundPerformer.Tag
            If chkDivideCollab.value = vbChecked Then
                Call DividePerformer(performer, "caption", lblSoundPerformer, lblSoundPerformer2, lblSoundPerformer3, lblSoundCollab1, lblSoundCollab2)
            Else
                lblSoundPerformer2.Caption = ""
                lblSoundPerformer3.Caption = ""
            
                lblSoundCollab1.Caption = ""
                lblSoundCollab2.Caption = ""
            End If
        Else
            lblSoundTitle.Caption = Replace$(ExtractF(playFile), "&", "&&")
            lblSoundPerformer.Caption = ""
            lblSoundPerformer2.Caption = ""
            lblSoundPerformer3.Caption = ""
            
            lblSoundCollab1.Caption = ""
            lblSoundCollab2.Caption = ""
        End If
    Else
        lblSoundTitle.Caption = Replace$(ExtractF(playFile), "&", "&&")
    End If
    
    Call BASS_ChannelStop(infoHandle)
    Call BASS_StreamFree(infoHandle)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog SoundInfoDialog: " & Err.Number & "  " & Err.Description & " " & playFile)
    If infoHandle <> 0 Then Resume Next
End Sub

Public Sub SoundPlay(playFile As String)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelStop(SPflHandle)
    Call BASS_SetDevice(defSndCrdPFL)
    SPflHandle = BASS_StreamCreateFile(False, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    
    If (BASS_ChannelPlay(SPflHandle, BASSFALSE) = 0) Then
       'Call MsgBox("A hanganyagot nem sikerül lejátszani, mert nem található!", vbCritical, "Hiba a lejátszásnál")
       ' this is a temporary errorhandling mode
    Else
       cmdPlay.Caption = "Stop"
       isPlaying = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog SoundPlay: " & Err.Number & "  " & Err.Description & " " & playFile)
End Sub

Public Sub clearSoundInfos()
On Error GoTo ErrorHandler

    lblSoundTitle.Caption = ""
    lblSoundPerformer.Caption = ""
    lblSoundAlbum.Caption = ""
    lblSoundYear.Caption = ""
    lblSoundGenre.Caption = ""
    lblSoundInfo.Caption = ""
    lblSoundFrequency.Caption = ""
    lblSoundFileLength.Caption = ""
    lblSoundTime.Caption = ""
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog clearSoundInfos: " & Err.Number & "  " & Err.Description & " " & playFile)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler

    Call OnTop(Me)
    ChDrive App.Path
    ChDir App.Path
    
    ''''Set Me.Icon = frmMainForm.Icon
    
    Me.Left = frm42MetaData.Left
    
    txtDivideTitle.text = defFormatFile_Title
    txtDivideVersion.text = defFormatFile_Version
    txtDivideExtID.text = defFormatFile_ExtID
    
    cmdPlay.Caption = sysCaptions_common_expression(46)
    
    chkFormatFileName.Caption = sysCaptions_common_dialog(0)
    
    lblFormatPerformer.Caption = Replace$(sysCaptions_common_dialog(1), "&", "&&")
    lblFormatTitle.Caption = Replace$(sysCaptions_common_dialog(2), "&", "&&")
    lblFormatVersion.Caption = Replace$(sysCaptions_common_dialog(3), "&", "&&")
    lblFormatExtID.Caption = sysCaptions_common_dialog(4)
    
    If defDivideCollab = 0 Then
        chkDivideCollab.value = vbUnchecked
    Else
        chkDivideCollab.value = vbChecked
    End If
    
    If defUseFormatingTitle = 0 Then
        chkFormatFileName.value = vbUnchecked
        txtDivideTitle.Enabled = False
        txtDivideVersion.Enabled = False
        txtDivideExtID.Enabled = False
        
        txtDivideTitle.backColor = &HC0C0C0
        txtDivideVersion.backColor = &HC0C0C0
        txtDivideExtID.backColor = &HC0C0C0
        
        chkDivideCollab.Enabled = False
    Else
        chkFormatFileName.value = vbChecked
        txtDivideTitle.Enabled = True
        txtDivideVersion.Enabled = True
        txtDivideExtID.Enabled = True
        
        txtDivideTitle.backColor = vbWhite
        txtDivideVersion.backColor = vbWhite
        txtDivideExtID.backColor = vbWhite
        
        chkDivideCollab.Enabled = True
    End If


    isWindowLoaded = True
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog load: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrorHandler
'    Unload Me
    'frmDialogMetaData = Nothing
    
    'Dim t As Form
    
    'For Each t In Forms
        'Unload t
    'Next
    
    frmDialogMetaData.Hide
    
    isWindowLoaded = False
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog load: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtDivideTitle_Change()
    defFormatFile_Title = txtDivideTitle.text
End Sub

Private Sub txtDivideVersion_Change()
    defFormatFile_Version = txtDivideVersion.text
End Sub

Private Sub txtDivideExtID_Change()
    defFormatFile_ExtID = txtDivideExtID.text
End Sub
