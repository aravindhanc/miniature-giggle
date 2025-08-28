VERSION 5.00
Begin VB.Form frmAddGuest 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Guest Configuration"
   ClientHeight    =   2610
   ClientLeft      =   2460
   ClientTop       =   3015
   ClientWidth     =   4800
   ForeColor       =   &H80000008&
   Icon            =   "Addguest.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2610
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkExternal 
      Caption         =   "View External"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   2160
      Width           =   2655
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   2160
      MaxLength       =   50
      TabIndex        =   9
      Text            =   "0"
      Top             =   1680
      Width           =   585
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   7
      Text            =   "0"
      Top             =   1680
      Width           =   585
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   240
      MaxLength       =   50
      TabIndex        =   5
      Text            =   "0"
      Top             =   1680
      Width           =   585
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   40
      TabIndex        =   3
      Top             =   1080
      Width           =   2868
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   828
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "# &Child:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   2160
      TabIndex        =   8
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "# &Adult:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1200
      TabIndex        =   6
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "# &Rooms:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Guest Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddGuest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim tmpExternal As Integer

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$

    For i = 0 To 4
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    txtItem(1).Text = FixQuote(txtItem(1).Text)
    If chkExternal.Value = vbChecked Then
        tmpExternal = 1
    Else
        tmpExternal = 0
    End If
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE supplier_guest_config SET guest_desc = '" & txtItem(1).Text & "', no_room = " & txtItem(2).Text & ", no_adult = " & txtItem(3).Text & ", no_child = " & txtItem(4).Text & ", view_external = " & tmpExternal & " WHERE guest_config_id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO supplier_guest_config (guest_config_id, guest_desc, no_room, no_adult, no_child, view_external) VALUES (" & txtItem(0).Text & ",'" & txtItem(1).Text & "', " & txtItem(2).Text & ", " & txtItem(3).Text & ", " & txtItem(4).Text & ", " & tmpExternal & ")"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
    '    If gMODIFY Then
    '       For i = 1 To 4
    '            frmGuest.grdDict.col = i
    '           frmGuest.grdDict.Text = txtItem(i).Text
    '        Next i
    '        frmGuest.grdDict.col = 5
    '        frmGuest.grdDict.Text = tmpExternal
    '    End If
        gCHANGE = True
        Unload Me

    End If

End Sub



Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True

End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index).Text)
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 2 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If

End Sub

