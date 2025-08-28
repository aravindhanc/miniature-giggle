VERSION 5.00
Begin VB.Form frmCmbSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Prompt"
   ClientHeight    =   1215
   ClientLeft      =   3645
   ClientTop       =   3885
   ClientWidth     =   5415
   ForeColor       =   &H80000008&
   Icon            =   "FrmCmbSelect.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1215
   ScaleWidth      =   5415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmb 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   3615
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Label:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3495
   End
End
Attribute VB_Name = "frmCmbSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnCan_Click()
    Me.Hide
End Sub
Private Sub btnOK_Click()
    Me.Tag = 1
    Me.Hide
End Sub
Private Sub Form_Activate()
    Call LoadBox(cmb, cmb.Tag, 0)
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If
End Sub
Private Sub Form_Load()
    Me.Tag = 0
End Sub
