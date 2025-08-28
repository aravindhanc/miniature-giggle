VERSION 5.00
Begin VB.Form frmAddState 
   Caption         =   "State"
   ClientHeight    =   2670
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   4755
   LinkTopic       =   "Form1"
   ScaleHeight     =   2670
   ScaleWidth      =   4755
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbTimeZone 
      Height          =   315
      Left            =   240
      TabIndex        =   9
      Text            =   "cmbTimeZone"
      Top             =   2280
      Width           =   2895
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   2400
      TabIndex        =   8
      Top             =   240
      Visible         =   0   'False
      Width           =   828
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   360
      Width           =   828
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   3
      Left            =   240
      MaxLength       =   40
      TabIndex        =   3
      Top             =   960
      Width           =   2868
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   50
      TabIndex        =   2
      Top             =   1560
      Width           =   2868
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Time Zone:"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Country:"
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "State &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   6
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmAddState"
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
    txtItem(1).Text = FixQuote(txtItem(1).Text)
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE state SET state_name = '" & UCase$(Trim$(txtItem(1).Text)) & "', timezone = '" & cmbTimeZone.List(cmbTimeZone.ListIndex) & "' where state_id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO state (country_id, state_id, state_name, timezone) values (" & Val(txtItem(2).Text) & ", " & txtItem(0).Text & ",'" & UCase$(Trim$(txtItem(1).Text)) & "', '" & cmbTimeZone.List(cmbTimeZone.ListIndex) & "')"
    End If
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            For i = 1 To 1
                frmState!grdDict.col = i
                frmState!grdDict.Text = UCase$(txtItem(i).Text)
            Next i
            frmState.grdDict.col = 2
            frmState.grdDict.Text = cmbTimeZone.List(cmbTimeZone.ListIndex)
        End If
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL As String

    txtSQL = "SELECT DISTINCT 0, timezone FROM timezones ORDER BY timezone"
    Call LoadBox(cmbTimeZone, txtSQL, 0)
    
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


