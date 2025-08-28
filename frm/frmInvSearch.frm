VERSION 5.00
Begin VB.Form frmInvSearch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reference"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4155
   Icon            =   "frmInvSearch.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   4155
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   120
      ScaleHeight     =   495
      ScaleWidth      =   3975
      TabIndex        =   6
      Top             =   2280
      Width           =   3975
      Begin VB.CommandButton btnsel 
         Caption         =   "&Find"
         Height          =   312
         Index           =   0
         Left            =   1440
         TabIndex        =   8
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   312
         Index           =   1
         Left            =   2760
         TabIndex        =   7
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3975
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   240
         TabIndex        =   4
         Text            =   "cmbType"
         Top             =   1200
         Width           =   3135
      End
      Begin VB.TextBox txt 
         Height          =   285
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   3135
      End
      Begin VB.CheckBox chkAll 
         Caption         =   "&Show Closed Pools"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1680
         Width           =   3135
      End
      Begin VB.Label lbl 
         Caption         =   "Enter Allotment &Description:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3135
      End
      Begin VB.Label lbl 
         Caption         =   "&Inventory Pool:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   3
         Top             =   960
         Width           =   1815
      End
   End
End
Attribute VB_Name = "frmInvSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click(Index As Integer)

    Dim searchStr$
    Dim txtSQL$
    
    Select Case Index
    Case 0:     'Find transaction
        If Len(txt.Text) > 0 Then
            searchStr$ = "description LIKE '%" & FixQuote(txt.Text) & "%'" & _
                " AND inventory_id = " & cmbType.ItemData(cmbType.ListIndex)
        ElseIf cmbType.ListIndex <= 0 Then
            txt.SetFocus
            Exit Sub
        Else
            searchStr$ = "inventory_id = " & cmbType.ItemData(cmbType.ListIndex)
        End If
        
        txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id as allot FROM inventory WHERE " & searchStr$ & " AND allotment_id <> '0' ORDER BY allotment_id"
        frmInv.grdAllot.Tag = txtSQL$
        gCHANGEITEM = True
        
    Case 1:     'Cancel
        gCHANGEITEM = False
    End Select
    Unload Me
    
End Sub

Private Sub chkAll_Click()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0'"
    If chkAll.Value <> vbChecked Then
        txtSQL$ = txtSQL$ & " AND inv_type <> 'C'"
    End If
    txtSQL$ = txtSQL$ & " ORDER BY description"
    Call LoadBox_wText(cmbType, txtSQL$, 0, "[None]")
End Sub

Private Sub cmbType_LostFocus()
    'pgh mod1949 - Select closest match in list to typed value
    If Not ChooseText_Partial(cmbType, cmbType.Text) Then
        cmbType.ListIndex = 0
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inv_type <> 'C' ORDER BY description"
    Call LoadBox_wText(cmbType, txtSQL$, 0, "[None]")
End Sub

Private Sub txt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        btnsel_Click (0)
    End If
End Sub
