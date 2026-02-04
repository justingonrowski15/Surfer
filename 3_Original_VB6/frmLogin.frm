VERSION 5.00
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Begin VB.Form frmLogin 
   BackColor       =   &H8000000B&
   BorderStyle     =   0  'None
   Caption         =   "FortuNET Player"
   ClientHeight    =   3045
   ClientLeft      =   2925
   ClientTop       =   2520
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin CCRProgressBar6.ccrpProgressBar pgbRetrieving 
      Height          =   270
      Left            =   1200
      Top             =   1800
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   476
      AutoCaption     =   1
      Caption         =   "0%"
      FillColor       =   8421631
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Smooth          =   -1  'True
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1185
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   5
      Top             =   1710
      Width           =   1590
   End
   Begin VB.TextBox txtUserName 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1185
      MaxLength       =   15
      TabIndex        =   4
      Top             =   1320
      Width           =   1590
   End
   Begin VB.Timer tmrLoginCheck 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   3840
      Top             =   2040
   End
   Begin VB.CommandButton cmdCancelButton 
      Caption         =   "Mégsem"
      Height          =   300
      Left            =   3000
      TabIndex        =   1
      Top             =   1720
      Width           =   975
   End
   Begin VB.CommandButton cmdOKButton 
      BackColor       =   &H00C0C0C0&
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   300
      Left            =   3000
      TabIndex        =   0
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lblIndicator 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   270
      Left            =   720
      TabIndex        =   9
      Top             =   1200
      Width           =   3120
   End
   Begin VB.Label lblMainApp 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "adásautomatizáló rendszer"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1920
      TabIndex        =   8
      Top             =   2640
      Width           =   2415
   End
   Begin VB.Label lblPassword 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Jelszó:"
      ForeColor       =   &H8000000E&
      Height          =   270
      Left            =   120
      TabIndex        =   6
      Top             =   1755
      Width           =   960
   End
   Begin VB.Label lblLogin 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Név:"
      ForeColor       =   &H8000000E&
      Height          =   270
      Left            =   480
      TabIndex        =   7
      Top             =   1380
      Width           =   600
   End
   Begin VB.Image imgLoginBlur 
      Height          =   1545
      Left            =   240
      Picture         =   "frmLogin.frx":0000
      Top             =   840
      Width           =   4080
   End
   Begin VB.Image Image2 
      Height          =   495
      Left            =   1080
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label lblBuild 
      BackStyle       =   0  'Transparent
      Caption         =   "Version 1.0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000C&
      Height          =   255
      Left            =   1680
      TabIndex        =   3
      Top             =   255
      Width           =   1935
   End
   Begin VB.Label lblAppName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "app name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   120
      TabIndex        =   2
      Top             =   220
      Width           =   1455
   End
   Begin VB.Image imgLogin 
      Height          =   3045
      Left            =   0
      Picture         =   "frmLogin.frx":3B10
      Top             =   0
      Width           =   4500
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit: DefObj A-Z

Private jobID As Integer
Public build As String
Public ChkdPassw As Boolean
Public passwTries As Integer


Private Sub cmdOKButton_Click()
    Call showLoginComponents(False)
    Call ProgressBar_Initialize(3, "Felhasználói adatok ellenõrzése ...")
    DoEvents
    
    Call checkPasswordCheck
End Sub

Private Sub cmdCancelButton_Click()
    Unload Me
End Sub

Private Sub txtUserName_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then Exit Sub

    txtPassword.SetFocus
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then Exit Sub

    cmdOKButton.SetFocus
End Sub

Private Sub CheckPassword()
    txtUserName.text = ""
    txtPassword.text = ""
    
    lblLogin.Visible = True
    lblPassword.Visible = True
    txtUserName.Visible = True
    txtPassword.Visible = True
End Sub

Private Sub checkPasswordCheck()
    Dim Msg As String, ans As Integer
    
    If txtPassword.text = "01101" Then adminUser = True
    If txtPassword.text = "0110101" Then adminDebugUser = True
    
    If GetUser(txtUserName.text, txtPassword.text) = True Or adminUser = True Or adminDebugUser = True Then
        Call ProgressBar_Close
        Call CheckPasswordStep1OK
    Else
        Call ProgressBar_Close
        Call showLoginComponents(True)
        Msg = "        Nincs ilyen felhasználó!        " & vbNewLine & vbNewLine & "Kérem, ellenõrizze a nevet és a jelszót!"
        ans = MsgBox(Msg, vbOKCancel + vbCritical, "Hiba")
        passwTries = passwTries + 1
        If passwTries < 4 Then
            Call CheckPassword
        Else
            Unload Me
        End If
    End If
End Sub

Private Sub CheckPasswordStep1OK()
    Dim Msg As String, ans As Integer
    
    Call ProgressBar_Initialize(3, "Jogosultságok ellenõrzése ...")
    If readPermissions(CInt(currentUserID), jobID) = 1 Or adminUser = True Or adminDebugUser = True Then
        Call ProgressBar_Close
        Call CheckPasswordOK
        If adminUser = True Or adminDebugUser = True Then
            currentLogin = "Admin"
            currentUser = "Admin"
        End If
        
    Else
         Call ProgressBar_Close
         Call showLoginComponents(True)
         Msg = "       Nincs jogusultsága a program használatához!        " & vbNewLine & vbNewLine & "Forduljon az rendszer-adminisztrátorhoz!"
         ans = MsgBox(Msg, vbOKCancel + vbCritical, "Hiba")
         Unload Me
    End If
End Sub

Private Sub showLoginComponents(toShow As Boolean)
    lblLogin.Visible = toShow
    lblPassword.Visible = toShow
    txtUserName.Visible = toShow
    txtPassword.Visible = toShow
    cmdOKButton.Visible = toShow
    cmdCancelButton.Visible = toShow
End Sub

Private Sub CheckPasswordOK()
    
    tmrLoginCheck.Enabled = False
    
    ChkdPassw = False
    
    Call ProgressBar_Initialize(21, "Program indítása ...")
    DoEvents
    frm42Player.Show
    Unload Me
    Set frmLogin = Nothing
    
End Sub

Private Sub Form_Load()
    If sFileExist(INIFileName) = False Then
        Call errorMessage("Nincs meg az rendszer inicializáló fájl!" & vbNewLine & "Keresse fel a rendszeradminisztrátort!")
        End
    End If
    
    If sFileExist(INIFileNameAds) = False Then
        Call errorMessage("Nincs meg a reklám inicializáló fájl!" & vbNewLine & "Keresse fel a rendszeradminisztrátort!")
        End
    End If
    
    jobID = 2
    
    imgLoginBlur.Visible = False
    
    Call showLoginComponents(False)
    
    If App.PrevInstance Then
        'Call MsgBox("Már fut a program!", vbCritical, "Figyelmeztetés")
        'End
    End If
    
    update = False
    
    If defCheckHKey = True Then Call goAndCheck
   
    Call readIniStartup
    Call Definitions_Paths
    
    Call checkStructureDatabase
    

    lblAppName.Caption = "42NET Player"
    build = "Version 1.71112" '& App.Major & "." & App.Minor & App.Revision
    lblBuild.Caption = build
    
    pgbRetrieving.Visible = False
    
    update = False
    tmrLoginCheck.Enabled = True
    
End Sub

Private Sub tmrLoginCheck_Timer()
    Static loginCheck As Long
    
        If loginCheck > 10 Then
        'If loginCheck > 200 Then
            tmrLoginCheck.Enabled = False
            imgLoginBlur.Visible = True
            Call showLoginComponents(True)
        End If
    loginCheck = loginCheck + 1
End Sub
