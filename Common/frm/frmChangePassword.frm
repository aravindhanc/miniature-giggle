VERSION 5.00
Begin VB.Form frmChangePassword 
   Caption         =   "Password has Expired"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5985
   ControlBox      =   0   'False
   Icon            =   "frmChangePassword.frx":0000
   LinkTopic       =   "Form1"
   Picture         =   "frmChangePassword.frx":0442
   ScaleHeight     =   3600
   ScaleWidth      =   5985
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtUSR 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3480
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtSvr 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3120
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtDB 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   2400
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtOldPWD 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   2760
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   3120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   960
      TabIndex        =   2
      Top             =   3120
      Width           =   1335
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3960
      TabIndex        =   3
      Top             =   3120
      Width           =   1335
   End
   Begin VB.TextBox txtPwd 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   1
      Left            =   2880
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2640
      Width           =   2415
   End
   Begin VB.TextBox txtPwd 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   0
      Left            =   2880
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   2160
      Width           =   2415
   End
   Begin VB.Label Label1 
      Caption         =   "Confirm Password"
      Height          =   255
      Index           =   1
      Left            =   960
      TabIndex        =   6
      Top             =   2640
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "New Password"
      Height          =   255
      Index           =   0
      Left            =   960
      TabIndex        =   5
      Top             =   2160
      Width           =   1695
   End
   Begin VB.Label lblReset 
      Caption         =   "Label1"
      Height          =   1815
      Left            =   1080
      TabIndex        =   4
      Top             =   120
      Width           =   4215
   End
End
Attribute VB_Name = "frmChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    gChangePWD_OK = False
    Unload Me
End Sub
Private Sub cmdOk_Click()
    Dim b       As Boolean
    Dim txtSQL As String
    
    b = ValidatePassword(Me.txtOldPWD, Me.txtPwd(0), Me.txtPwd(1))
    If b Then
        'Reset password and Update the last date of password change
        txtSQL = "UPDATE dbo.users SET odyssey_password = EncryptByPassPhrase('" & gEncryptionPhrase1 & "', '" & Trim$(NullToS(Me.txtPwd(0))) & "'), pass_chg_date = '" & Format(Now, "dd mmm yyyy hh:mm:ss") & "' WHERE usr_id = '" & Trim$(FixQuote(txtUSR.Text)) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
            Call CloseDB 'Close database and reconnect with new password
            gCONNECTED = False
            MsgBox "Password Successfully Changed.", vbExclamation, GetAppTitle
            gNewPassword = Trim$(NullToS(Me.txtPwd(0)))
        End If
    
        gChangePWD_OK = True
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    Me.lblReset.Caption = _
        "Your password has expired and must be RESET!" & _
        vbCrLf & vbCrLf & passwordRules
End Sub
