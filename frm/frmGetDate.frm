VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGetDate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select a Date"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   2925
   Icon            =   "frmGetDate.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   2925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComCtl2.MonthView mnthDate 
      Height          =   2370
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   58589185
      CurrentDate     =   36752
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   720
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2640
      Width           =   975
   End
End
Attribute VB_Name = "frmGetDate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvHasFocus As Boolean

Private Sub btnOK_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)

    If mvHasFocus And Me.Visible = True Then
        mvHasFocus = False
        Call btnOK_Click
    End If
End Sub

Private Sub mnthDate_GotFocus()

    mvHasFocus = True
    
End Sub

Private Sub btnCan_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If mvHasFocus Then
        mvHasFocus = False
        Call btnCan_Click
    End If
End Sub

Private Sub btnCan_Click()

    Me.Hide
    
End Sub

Private Sub btnOK_Click()

    gCHANGE = True
    'RJC Bug Fix
    Me.Visible = False
'    Me.Hide
    
End Sub

Private Sub Form_Load()
    
    gCHANGE = False
    
End Sub

Private Sub mnthDate_DateDblClick(ByVal DateDblClicked As Date)

    Call btnOK_Click
    
End Sub

Private Sub mnthDate_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        Call btnOK_Click
    End If
    
End Sub
