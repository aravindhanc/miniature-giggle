VERSION 5.00
Begin VB.Form frmPrompt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Prompt"
   ClientHeight    =   1215
   ClientLeft      =   3645
   ClientTop       =   3885
   ClientWidth     =   5415
   ForeColor       =   &H80000008&
   Icon            =   "Frmprmpt.frx":0000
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
      BackColor       =   &H00C0C0C0&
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
Attribute VB_Name = "frmPrompt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    txtItem(0).Text = ""
    Me.Hide

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$

    txtItem(0).Text = Trim(txtItem(0).Text)
    
    If Len(txtItem(0).Text) <= 0 Then
        txtItem(0).SetFocus
        Exit Sub
    End If

    Me.Hide
    
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
Dim pasteStr$

    If Clipboard.GetFormat(1) Then
        pasteStr$ = Clipboard.GetText(1)
        
        'ctrl-v key for pasting
        If Shift = 2 Then     'ctrl key
            If KeyCode = 86 Then    'V char
                'DoEvents
                txtItem(0).Text = pasteStr$
            End If
        End If
    End If
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    btnOK.Enabled = True

End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
   If KeyAscii = 39 Then            'apostrophe
        KeyAscii = 0
    End If
    
    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If
         
End Sub

