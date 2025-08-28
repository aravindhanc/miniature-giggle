VERSION 5.00
Begin VB.Form frmAddArea 
   Caption         =   "Area"
   ClientHeight    =   1665
   ClientLeft      =   2670
   ClientTop       =   2025
   ClientWidth     =   4710
   LinkTopic       =   "Form1"
   ScaleHeight     =   1665
   ScaleWidth      =   4710
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   50
      TabIndex        =   0
      Top             =   1320
      Width           =   4305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   480
      Width           =   828
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&ID Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Area &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   1695
   End
End
Attribute VB_Name = "frmAddArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$

    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    txtItem(1).Text = txtItem(1).Text
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE area SET area_name = '" & UCase$(Trim$(txtItem(1).Text)) & "' WHERE company_code = " & gCoID & " AND area_id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO area (company_code, office_id, area_id, area_name) values (" & gCoID & ", " & gOffID & ", " & txtItem(0).Text & ",'" & UCase$(Trim$(txtItem(1).Text)) & "')"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            For i = 1 To 1
                frmArea!grdDict.col = i
                frmArea!grdDict.Text = UCase$(txtItem(i).Text)
            Next i
        End If
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub txtitem_Change(Index As Integer)
    btnOK.enabled = True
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
