VERSION 5.00
Begin VB.Form frmAddTourStaff 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Tour Staff"
   ClientHeight    =   2685
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   6315
   Icon            =   "frmAddTourStaff.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2685
   ScaleWidth      =   6315
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   4920
      TabIndex        =   11
      Top             =   800
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   4920
      TabIndex        =   10
      Top             =   320
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      Height          =   705
      Index           =   2
      Left            =   1200
      TabIndex        =   9
      Top             =   1720
      Width           =   3375
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   1
      Left            =   1200
      TabIndex        =   7
      Top             =   1400
      Width           =   3375
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   1200
      TabIndex        =   5
      Top             =   1080
      Width           =   3375
   End
   Begin VB.ComboBox cmbSupp 
      Height          =   315
      Left            =   1200
      TabIndex        =   2
      Text            =   "cmbSupp"
      Top             =   700
      Width           =   3375
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1200
      TabIndex        =   1
      Text            =   "cmbType"
      Top             =   320
      Width           =   3375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Comments:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   8
      Top             =   1920
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&First Name:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   6
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Last Name:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Supplier:"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   3
      Top             =   700
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Staff &Type:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6360
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   6360
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddTourStaff"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbSupp_Click()
    
    If cmbSupp.ListIndex > 0 Then
        If cmbSupp.Tag = 3 Then
            txtItem(0).Text = mId(cmbSupp.Text, Len(Left$(cmbSupp.Text, Len(Right$(cmbSupp.Text, InStr(1, cmbSupp.Text, " "))))) + 1)
            txtItem(1).Text = Left$(cmbSupp.Text, Len(Right$(cmbSupp.Text, InStr(1, cmbSupp.Text, " "))) - 1)
        Else
            txtItem(0).Text = ""
            txtItem(1).Text = ""
        End If
    Else
        txtItem(0).Text = ""
        txtItem(1).Text = ""
    End If
    
End Sub

Private Sub cmbType_Click()
Dim txtSQL$

    If cmbType.ListIndex = 0 Then
        cmbSupp.Tag = 3
        txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE supplier_code = 3 ORDER BY name"
        Call LoadBox_wText(cmbSupp, txtSQL$, 0, "[None]")
        cmbSupp.ListIndex = 0
    Else
        cmbSupp.Tag = 4
        txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE supplier_code = 4 ORDER BY name"
        Call LoadBox_wText(cmbSupp, txtSQL$, 0, "[None]")
        cmbSupp.ListIndex = 0
    End If

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Save
        For i = 0 To 1
            If txtItem(i).Text = "" Then
                Call MsgBox("All name fields must be filled out.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
        
        frmTourStaff.grdStaff.col = 1
        frmTourStaff.grdStaff.Row = 1
        If frmTourStaff.grdStaff.Text = "" Then
            frmTourStaff.grdStaff.Rows = 1
            frmTourStaff.grdStaff.AddItem vbTab & txtItem(0) & vbTab & txtItem(1) & vbTab & txtItem(2)
            'frmTourStaff.grdStaff.RowData(frmTourStaff.grdStaff.Rows - 1) = cmbType.ItemData(cmbType.ListIndex)
        Else
            frmTourStaff.grdStaff.AddItem vbTab & txtItem(0) & vbTab & txtItem(1) & vbTab & txtItem(2)
            'frmTourStaff.grdStaff.RowData(frmTourStaff.grdStaff.Rows - 1) = cmbType.ItemData(cmbType.ListIndex)
        End If
        gCHANGE = True
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        
    Case 2:     'Close
        
    End Select
    
    Unload Me
End Sub

Private Sub Form_Load()
    cmbType.AddItem "Guide"
    cmbType.AddItem "Bus"
    cmbType.ListIndex = 0
End Sub
