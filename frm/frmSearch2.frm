VERSION 5.00
Begin VB.Form frmInvSearch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reference"
   ClientHeight    =   2670
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4155
   Icon            =   "frmSearch2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2670
   ScaleWidth      =   4155
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   312
      Index           =   1
      Left            =   2160
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Find"
      Height          =   312
      Index           =   0
      Left            =   840
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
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
         Style           =   2  'Dropdown List
         TabIndex        =   4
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
         Caption         =   "&List All Allotments in the pool"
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
Private Sub btnsel_Click(Index As Integer)
Select Case Index
    Case 0:     'Find transaction
        Screen.MousePointer = vbHourglass
        If chkAll.Value = 0 And txt.Text = "" Then
            Screen.MousePointer = vbDefault
            txt.SetFocus
            Exit Sub
        End If
        searchStr$ = "description LIKE '%" & FixQuote(txt.Text) & "%'"
                               
        If chkAll.Value = 1 Then
            searchStr$ = "inventory_id = " & cmbType.ItemData(cmbType.ListIndex)
        Else
            If cmbType.Text <> vAll And Len(txt.Text) > 0 Then
                searchStr$ = searchStr$ & " AND inventory_id = " & cmbType.ItemData(cmbType.ListIndex)
            Else
                If Len(txt.Text) <= 0 Then
                    Screen.MousePointer = vbDefault
                    txt.SetFocus
                    Exit Sub
                End If
            End If
        End If
        txtSQL$ = "SELECT 0, allotment_id,description, begin_date, end_date, cutoff_days, release_begin_date, release_end_date, creator_id, creation_date FROM inventory WHERE " & searchStr$ & " ORDER BY allotment_id,begin_date"
        frmInv.grdAllot.Tag = txtSQL$
        Screen.MousePointer = vbDefault
     Case 2:     'Cancel
        Unload Me
    End Select
    Unload Me
End Sub

Private Sub cmb_Change()

End Sub

Private Sub Form_Load()
Dim Snap() As Recordset
Dim txtSQL$

    Call PositionForm(Me, Screen.ActiveForm, 500, 500)
    
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = 0 ORDER BY description"
    Call LoadBox(gDB(), Snap(), cmbType, txtSQL$, 0)
    
End Sub
