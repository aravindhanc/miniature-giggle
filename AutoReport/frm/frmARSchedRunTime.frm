VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARSchedRunTime 
   Caption         =   "Change Start Time"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmARSchedRunTime.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdRunNow 
      Caption         =   "Run Now"
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   3
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   2040
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtpStartTime 
      Height          =   375
      Left            =   720
      TabIndex        =   0
      Top             =   1080
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      _Version        =   393216
      Format          =   57540610
      CurrentDate     =   37728
   End
   Begin VB.Label Label1 
      Caption         =   "New Start Time"
      Height          =   375
      Left            =   720
      TabIndex        =   1
      Top             =   600
      Width           =   1695
   End
End
Attribute VB_Name = "frmARSchedRunTime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim osp     As VB6MousePointer

Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdOK_Click()
    gChgStartTime = Me.dtpStartTime.Value
    Unload Me
End Sub
Private Sub cmdRunNow_Click()
    Me.dtpStartTime.Value = Now()
End Sub
Private Sub Form_Load()
    osp = GetMousePointer
    SetMousePointer vb6Normal
    Me.dtpStartTime.Value = Now()
    If Not vb6IsNull(gChgStartTime) Then
        Me.dtpStartTime.Value = gChgStartTime
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer osp
End Sub

