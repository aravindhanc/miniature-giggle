VERSION 5.00
Begin VB.Form frmARSchedPriority 
   Caption         =   "Change Job Priority"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4740
   Icon            =   "frmARSchedPriority.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4740
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSet 
      Caption         =   "255 (lowest)"
      Height          =   375
      Index           =   2
      Left            =   3360
      TabIndex        =   3
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdSet 
      Caption         =   "127 (middle)"
      Height          =   375
      Index           =   1
      Left            =   1800
      TabIndex        =   2
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdSet 
      Caption         =   "0 (highest)"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   1680
      Width           =   1215
   End
   Begin VB.HScrollBar scrollPri 
      Height          =   255
      Left            =   120
      Max             =   255
      TabIndex        =   0
      Top             =   1320
      Width           =   4455
   End
   Begin VB.TextBox txtPri 
      Height          =   285
      Left            =   2400
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   2520
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   5
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "New Priority"
      Height          =   375
      Index           =   0
      Left            =   1200
      TabIndex        =   6
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "frmARSchedPriority"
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
    If vb6IsNull(Me.txtPri) Or Me.txtPri < 0 Or Me.txtPri > 255 Then
        MsgBox "Priority must be between 0 and 255", vbInformation, GetAppTitle
    Else
        gChgJobPriority = Me.txtPri
        Unload Me
    End If
End Sub
Private Sub cmdSet_Click(Index As Integer)
    Dim v       As Long
    v = 127
    Select Case Index
        Case 0
            v = 0
        Case 1
            v = 127
        Case 2
            v = 255
    End Select
    Me.scrollPri.Value = v
End Sub
Private Sub Form_Load()
    osp = GetMousePointer
    SetMousePointer vb6Normal
    Me.txtPri = 127
    If Not vb6IsNull(gChgJobPriority) Then
        Me.txtPri = gChgJobPriority
    End If
    Me.scrollPri.Value = Me.txtPri
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer osp
End Sub
Private Sub scrollPri_Change()
    Me.txtPri = Me.scrollPri.Value
End Sub
Private Sub txtPri_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            KeyAscii = 0
        End If
    End If
End Sub
