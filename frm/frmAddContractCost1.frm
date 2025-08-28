VERSION 5.00
Begin VB.Form frmAddContractCost1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Contract Costing"
   ClientHeight    =   3690
   ClientLeft      =   2715
   ClientTop       =   4155
   ClientWidth     =   7185
   Icon            =   "frmAddContractCost1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   7185
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkActual 
      Caption         =   "Actual Costs"
      Height          =   255
      Left            =   3000
      TabIndex        =   26
      Top             =   240
      Value           =   1  'Checked
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      Caption         =   "&Weekend Costing"
      Height          =   975
      Left            =   2760
      TabIndex        =   16
      Top             =   1920
      Width           =   4335
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   6
         Left            =   2880
         MaxLength       =   50
         TabIndex        =   22
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   20
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   4
         Left            =   240
         MaxLength       =   50
         TabIndex        =   18
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.Label lbl 
         Caption         =   "Cost:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   17
         Top             =   240
         Width           =   375
      End
      Begin VB.Label lbl 
         Caption         =   "Tax:"
         Height          =   255
         Index           =   5
         Left            =   1560
         TabIndex        =   19
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "GST:"
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   21
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "&Costing"
      Height          =   1215
      Left            =   2760
      TabIndex        =   8
      Top             =   600
      Width           =   4335
      Begin VB.CommandButton btnDbl 
         Caption         =   "Add Twin Rate"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   3
         Left            =   2880
         MaxLength       =   50
         TabIndex        =   15
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   13
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   1
         Left            =   240
         MaxLength       =   50
         TabIndex        =   10
         Text            =   "0.00"
         Top             =   480
         Width           =   1185
      End
      Begin VB.Label lbl 
         Caption         =   "GST:"
         Height          =   255
         Index           =   4
         Left            =   2880
         TabIndex        =   14
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Tax:"
         Height          =   255
         Index           =   12
         Left            =   1560
         TabIndex        =   12
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Cost:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   9
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.ComboBox cmbDesc 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   2535
   End
   Begin VB.ComboBox cmbRate 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1800
      Width           =   2535
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   11
      Left            =   120
      MaxLength       =   3
      TabIndex        =   7
      Top             =   2400
      Width           =   585
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   120
      MaxLength       =   3
      TabIndex        =   3
      Top             =   1200
      Width           =   585
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7185
      TabIndex        =   25
      Top             =   3075
      Width           =   7185
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   2
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   4800
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Label lbl 
      Caption         =   "Cost &Description:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "&Rate Type:"
      Height          =   255
      Index           =   14
      Left            =   120
      TabIndex        =   4
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "# of Days:"
      Height          =   255
      Index           =   19
      Left            =   120
      TabIndex        =   6
      Top             =   2160
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "&Quantity:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   735
   End
End
Attribute VB_Name = "frmAddContractCost1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean


Private Sub btnDbl_Click()
Dim txtSQL$

    If frmAddContractCost.cmbRoom.ListIndex >= 0 Then
        txtSQL$ = "SELECT actual_flag, cost, wkend_cost, tax, wkend_tax, gst_net, wkend_gst FROM contract_detail WHERE contract_id = " & frmAddContractCost.Tag & " AND guest_config_id = 1 AND room_type_id = " & frmAddContractCost.cmbRoom.ItemData(frmAddContractCost.cmbRoom.ListIndex) & " AND code1 = " & frmAddContractCost.cmbBoard.ItemData(frmAddContractCost.cmbBoard.ListIndex) & " AND season_no = " & frmAddContractCost.lstSeason.ListIndex + 1 & " AND min_config = " & frmAddContractCost.txtItem(0).Text & " AND max_config = " & frmAddContractCost.txtItem(1).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            chkActual.Value = IIf(RECSET(0)("actual_flag") = 1, vbChecked, vbUnchecked)
            txtItem(1).Text = Val(txtItem(1).Text) + RECSET(0)("cost")
            txtItem(2).Text = Val(txtItem(2).Text) + RECSET(0)("tax")
            txtItem(3).Text = Val(txtItem(3).Text) + RECSET(0)("gst_net")
            txtItem(4).Text = Val(txtItem(4).Text) + RECSET(0)("wkend_cost")
            txtItem(5).Text = Val(txtItem(5).Text) + RECSET(0)("wkend_tax")
            txtItem(6).Text = Val(txtItem(6).Text) + RECSET(0)("wkend_gst")
        End If
    End If
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Select Case Index
    Case 0:         'Save Component
        If Len(Trim$(txtItem(0).Text)) < 1 Then
            Call MsgBox("You must enter a Quantity Value.", vbExclamation, GetAppTitle)
            txtItem(0).SetFocus
            Exit Sub
        End If
        gCHANGEITEM = True
        Me.Hide
        
    Case 1:         'Dash
    
    Case 2:         'Close
        Unload Me
    End Select
    
End Sub

Private Sub chkActual_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True

End Sub

Private Sub cmbDesc_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
End Sub

Private Sub cmbRate_Click()

    If Loading Then Exit Sub
    
    If Me.Tag = 5 And cmbRate.ListIndex = 1 Then
        txtItem(11).Visible = True
        txtItem(11).Text = 1
        lbl(19).Visible = True
    Else
        txtItem(11).Visible = False
        lbl(19).Visible = False
    End If
    
    btnsel(0).enabled = True
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    Select Case Me.Tag
    Case 1, 10, 12:     'Hotel, Cruise, Rail
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup WHERE lookup.type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY lookup.description"
        Call LoadBox(cmbDesc, txtSQL, 0)
        If Val(cmbDesc.Tag) > 0 Then
            Call ChooseItem(cmbDesc, cmbDesc.Tag)
        End If

    Case 8:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup WHERE lookup.type = 'FIT PRICE CATEGORY' AND id > 0 ORDER BY lookup.description"
        Call LoadBox(cmbDesc, txtSQL, 0)
        cmbDesc.ListIndex = frmAddContractCost.cmbBoard.ListIndex
        cmbDesc.enabled = False
        
    Case Else:     'Transfer, Guide, Misc.
        cmbDesc.AddItem "Per Item"
        cmbDesc.ItemData(cmbDesc.NewIndex) = 1
        cmbDesc.AddItem "Per Person", 1
        cmbDesc.ItemData(cmbDesc.NewIndex) = 2
        If frmAddContractCost!cmbGuest.ListIndex >= 0 Then
            Call ChooseItem(cmbDesc, frmAddContractCost.cmbGuest.ItemData(frmAddContractCost!cmbGuest.ListIndex))
        End If
        cmbDesc.enabled = False
    End Select
    

    If gDETAILMOD Then
        cmbRate.ListIndex = cmbRate.Tag
        If cmbRate.Tag = 1 And Me.Tag = 5 Then
            txtItem(11).Visible = True
            lbl(19).Visible = True
        End If
    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()

    Loading = True
    btnsel(0).enabled = False
    
    cmbRate.AddItem "Per Day"
    cmbRate.AddItem "Per Duration"
    cmbRate.ListIndex = 0
    
    txtItem(0).Text = "1"
    
    txtItem(11).Text = "1"
    txtItem(11).Visible = False
    lbl(19).Visible = False

End Sub

Private Sub txtitem_Change(Index As Integer)
    If Loading Then Exit Sub
    btnsel(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    If Loading Then Exit Sub
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0, 11
            If Not cv.VerifyIntChar(KeyAscii) Then KeyAscii = 0
        Case 1, 2, 3, 4, 5, 6
            If Not cv.VerifyDecimalChar(KeyAscii) Then KeyAscii = 0
    End Select
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
    If Index > 0 And Index < 11 Then
        txtItem(Index).Text = Format(txtItem(Index).Text, "0.00;-0.00")
    End If
End Sub
