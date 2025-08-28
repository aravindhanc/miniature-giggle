VERSION 5.00
Begin VB.Form frmSQLConnect 
   Caption         =   "Connect to SQL Server"
   ClientHeight    =   3225
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5250
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSQLConnect.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3225
   ScaleWidth      =   5250
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox txtSrvr 
      Height          =   285
      Left            =   1560
      TabIndex        =   8
      Top             =   360
      Width           =   3135
   End
   Begin VB.Frame frameLogon 
      Caption         =   "SQL Server account authentication"
      Height          =   1215
      Left            =   0
      TabIndex        =   3
      Top             =   1440
      Width           =   5175
      Begin VB.TextBox txtPwd 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1800
         PasswordChar    =   "*"
         TabIndex        =   5
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox txtUser 
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Top             =   360
         Width           =   3135
      End
      Begin VB.Label LabelPwd 
         Caption         =   "Password"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label LabelUser 
         Caption         =   "User Name"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "Connect"
      Height          =   375
      Left            =   3960
      TabIndex        =   2
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CheckBox chkTConn 
      Caption         =   "Use Trusted Connection?"
      Height          =   255
      Left            =   1560
      TabIndex        =   1
      Top             =   960
      Width           =   2655
   End
   Begin VB.Label Label1 
      Caption         =   "SQL Server"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   1095
   End
End
Attribute VB_Name = "frmSQLConnect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkTConn_Click()
    If Me.chkTConn = 1 Then
        EnableLogonFrame False
    Else
        EnableLogonFrame True
    End If
End Sub
Private Sub EnableLogonFrame(bVal As Boolean)
    Me.frameLogon.enabled = bVal
    Me.txtPwd.enabled = bVal
    Me.txtUser.enabled = bVal
    Me.LabelPwd.enabled = bVal
    Me.LabelUser.enabled = bVal
End Sub
Private Sub cmdOk_Click()
    gDBCopyOk = True
    gDBCopyUsr = Me.txtUser
    gDBCopyPwd = Me.txtPwd
    If Me.chkTConn = 1 Then
        gDBCopyTrusted = True
    Else
        gDBCopyTrusted = False
    End If
    Unload Me
End Sub
Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Load()

    Me.txtUser = gDBCopyUsr
    Me.txtPwd = gDBCopyPwd
    If gDBCopyTrusted Then
        Me.chkTConn = 1
        EnableLogonFrame False
    Else
        Me.chkTConn = 0
        EnableLogonFrame True
    End If
    gDBCopyOk = False
End Sub
