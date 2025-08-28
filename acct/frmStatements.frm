VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmStatements 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Statements"
   ClientHeight    =   5040
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   8775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   8775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraStat 
      Caption         =   "Statements"
      Height          =   1695
      Left            =   120
      TabIndex        =   18
      Top             =   720
      Width           =   8535
      Begin VB.CommandButton Command3 
         Caption         =   "&Modify"
         Height          =   255
         Index           =   2
         Left            =   7080
         TabIndex        =   5
         Top             =   1200
         Width           =   1215
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Delete"
         Height          =   255
         Index           =   1
         Left            =   7080
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   7080
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid grdStat 
         Height          =   1335
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   2355
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame fraDetail 
      Caption         =   "Group Details"
      Height          =   2415
      Left            =   4440
      TabIndex        =   17
      Top             =   2520
      Width           =   4215
      Begin VB.CommandButton cmdDet 
         Caption         =   "Modify Detai&l"
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   13
         Top             =   2040
         Width           =   1215
      End
      Begin VB.CommandButton cmdDet 
         Caption         =   "Delete Deta&il"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   12
         Top             =   2040
         Width           =   1215
      End
      Begin VB.CommandButton cmdDet 
         Caption         =   "Add D&etail"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   2040
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid grdDet 
         Height          =   1695
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   2990
         _Version        =   393216
         Cols            =   4
         SelectionMode   =   1
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame fraGroup 
      Caption         =   "Groups"
      Height          =   2415
      Left            =   120
      TabIndex        =   16
      Top             =   2520
      Width           =   4215
      Begin VB.CommandButton cmdGroup 
         Caption         =   "Modify Grou&p"
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   9
         Top             =   2040
         Width           =   1215
      End
      Begin VB.CommandButton cmdGroup 
         Caption         =   "Delete G&roup"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   8
         Top             =   2040
         Width           =   1215
      End
      Begin VB.CommandButton cmdGroup 
         Caption         =   "A&dd Group"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   2040
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid grdGroup 
         Height          =   1695
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   2990
         _Version        =   393216
         Cols            =   4
         SelectionMode   =   1
         AllowUserResizing=   1
      End
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   7320
      TabIndex        =   15
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Print"
      Height          =   375
      Index           =   0
      Left            =   5760
      TabIndex        =   14
      Top             =   240
      Width           =   1335
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3495
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "C&lose"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Statement"
      Index           =   1
      Begin VB.Menu statmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu statmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu statmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Group"
      Index           =   2
      Begin VB.Menu grmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu grmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu grmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "De&tail"
      Index           =   3
      Begin VB.Menu detmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu detmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu detmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmStatements"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Stat_id() As String

Dim Loading As Integer

Private Sub cmbComp_Click()
    
    If Loading Then Exit Sub
    
    grdDet.clear
    grdGroup.clear
    grdGroup.Rows = 2
    grdDet.Rows = 2
    Load_grdStat
    
    Command3(0).enabled = True
    Command3(1).enabled = False
    Command3(2).enabled = False
    
    cmdGroup(0).enabled = True
    cmdGroup(1).enabled = False
    cmdGroup(2).enabled = False
    
    cmdDet(0).enabled = False
    cmdDet(1).enabled = False
    cmdDet(2).enabled = False
    
    statmnu(0).enabled = False
    statmnu(1).enabled = False
    statmnu(2).enabled = False
    
    grmnu(0).enabled = False
    grmnu(1).enabled = False
    grmnu(2).enabled = False


    detmnu(0).enabled = False
    detmnu(1).enabled = False
    detmnu(2).enabled = False
 
End Sub

Private Sub cmd_Click(Index As Integer)

    If Index = 0 Then
        frmStatements!Label1(0).Tag = grdStat.RowData(grdStat.Row)
    End If
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmdDet_Click(Index As Integer)
detmnu_Click Index
End Sub

Private Sub cmdGroup_Click(Index As Integer)
grmnu_Click Index
End Sub

Private Sub Command3_Click(Index As Integer)
 statmnu_Click Index
End Sub

Private Sub detmnu_Click(Index As Integer)
    Dim txtSQL$
    Select Case Index
     Case 0: 'add
        gMODIFY = False
        LoadVBForm frmStatGroupDet
        frmStatGroupDet.Caption = "Add Group Detail"
        frmStatGroupDet.Tag = grdGroup.RowData(grdGroup.Row)  'group_id
        frmStatGroupDet.txtMask(0).Tag = grdStat.RowData(grdStat.Row)    'statement_id
        frmStatGroupDet.Show vbModal
        If gCHANGE Then
            Call grdGroup_Click
        End If
        
    Case 1: 'delete
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
        
        gMODIFY = False
        txtSQL$ = "DELETE FROM statement_group_detail "
        txtSQL$ = txtSQL$ & "WHERE statement_id =" & grdStat.RowData(grdStat.Row) & ""
        txtSQL$ = txtSQL$ & " AND group_id=" & grdGroup.RowData(grdGroup.Row) & ""
        txtSQL$ = txtSQL$ & " AND begin_acct_mask = '" & Trim$(grdDet.TextArray(grdDet.Row * grdDet.Cols + 1)) & "'"
        txtSQL$ = txtSQL$ & " AND end_acct_mask = '" & Trim$(grdDet.TextArray(grdDet.Row * grdDet.Cols + 2)) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        
        Call grdGroup_Click
        
    Case 2: 'modify
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmStatGroupDet
        frmStatGroupDet.Caption = "Modify Group Detail"
        frmStatGroupDet.Tag = grdGroup.RowData(grdGroup.Row) 'group_id
        frmStatGroupDet.txtMask(0).Tag = grdStat.RowData(grdStat.Row)   'statement_id
        frmStatGroupDet.txtMask(1).Tag = grdDet.TextArray(grdDet.Row * grdDet.Cols + 1)
        frmStatGroupDet.Show vbModal
        If gCHANGE Then
            Call grdGroup_Click
        End If
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim fscl$, mnth$

    Select Case Index
    Case 0: 'Print
        If Trim$(grdStat.TextArray(grdStat.Row * grdStat.Cols + 1)) <= 0 Then Exit Sub
        
        LoadVBForm frmStatementCust
        frmStatementCust.Caption = "Statement Layout"
        frmStatementCust.Tag = grdStat.RowData(grdStat.Row)
        frmStatementCust.lblStat.Caption = grdStat.TextMatrix(grdStat.Row, 1)
        frmStatementCust.Show vbModal
    Case 2: 'close
        Unload Me
    
    End Select
    
End Sub

Private Sub Form_Activate()

    If Loading Then
        Load_grdStat
        Loading = False
    End If

End Sub

Private Sub Form_Load()
    Dim txtSQL$
    Loading = True
    
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    grdStat.ColWidth(0) = 100
    grdStat.ColWidth(1) = 4000
    grdStat.ColWidth(2) = 2500
    
    grdGroup.Cols = 5
    grdGroup.ColWidth(0) = 100
    grdGroup.ColWidth(1) = 400
    grdGroup.ColWidth(2) = 1800
    grdGroup.ColWidth(3) = 1200
    grdGroup.ColWidth(4) = 500
    
    grdDet.Cols = 5
    grdDet.ColWidth(0) = 100
    grdDet.ColWidth(1) = 850
    grdDet.ColWidth(2) = 850
    grdDet.ColWidth(3) = 200
    grdDet.ColWidth(4) = 1800
    'Load_grdStat
    
    Command3(0).enabled = True
    Command3(1).enabled = False
    Command3(2).enabled = False
    
    cmdGroup(0).enabled = True
    cmdGroup(1).enabled = False
    cmdGroup(2).enabled = False
    
    cmdDet(0).enabled = False
    cmdDet(1).enabled = False
    cmdDet(2).enabled = False
    
    statmnu(0).enabled = False
    statmnu(1).enabled = False
    statmnu(2).enabled = False
    
    grmnu(0).enabled = False
    grmnu(1).enabled = False
    grmnu(2).enabled = False
    
    detmnu(0).enabled = False
    detmnu(1).enabled = False
    detmnu(2).enabled = False
    
End Sub

Private Sub grdDet_Click()
    cmdDet(0).enabled = True
    cmdDet(1).enabled = True
    cmdDet(2).enabled = True
    detmnu(0).enabled = True
    detmnu(1).enabled = True
    detmnu(2).enabled = True
    
    
End Sub

Private Sub grdDet_DblClick()
Call detmnu_Click(2)
End Sub

Private Sub grdGroup_Click()
    
    cmdGroup(0).enabled = True
    cmdGroup(1).enabled = True
    cmdGroup(2).enabled = True
    
    cmdDet(0).enabled = True
    cmdDet(1).enabled = True
    cmdDet(2).enabled = True
    
    grmnu(0).enabled = True
    grmnu(1).enabled = True
    grmnu(2).enabled = True
    
    detmnu(0).enabled = True
    detmnu(1).enabled = True
    detmnu(2).enabled = True
    
    Call Load_grdDet
    
End Sub

Private Sub grdGroup_DblClick()

    Call grmnu_Click(2)
    
End Sub

Private Sub grdStat_Click()

    grdDet.clear
    grdDet.clear
    grdGroup.clear
    grdGroup.Rows = 2
    grdDet.Rows = 2
    Load_grdGroup
    
    Command3(0).enabled = True
    Command3(1).enabled = True
    Command3(2).enabled = True
    
    cmdGroup(0).enabled = True
    cmdGroup(1).enabled = True
    cmdGroup(2).enabled = True
    
    cmdDet(0).enabled = True
    cmdDet(1).enabled = True
    cmdDet(2).enabled = True
    
    statmnu(0).enabled = True
    statmnu(1).enabled = True
    statmnu(2).enabled = True
    
    grmnu(0).enabled = True
    grmnu(1).enabled = True
    grmnu(2).enabled = True

    detmnu(0).enabled = True
    detmnu(1).enabled = True
    detmnu(2).enabled = True
    
    
End Sub

Private Sub grdStat_DblClick()

    Call statmnu_Click(2)
    
End Sub

Private Sub grmnu_Click(Index As Integer)
    Dim txtSQL$
    Select Case Index
    Case 0: 'add
        gMODIFY = False
        LoadVBForm frmStatGroupAdd
        frmStatGroupAdd.Caption = "Add Group"
        frmStatGroupAdd.Tag = grdStat.RowData(grdStat.Row)
        frmStatGroupAdd.Show vbModal
        If gCHANGE Then
            Call grdStat_Click
        End If
        
    Case 1: 'delete
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
        
        gMODIFY = False
    
        If MsgBox("Are you sure you want to DELETE Statement " & Trim$(grdGroup.TextArray(grdGroup.Row * grdGroup.Cols + 1)) & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        txtSQL$ = "DELETE FROM statement_group WHERE statement_id=" & grdStat.RowData(grdStat.Row) & " AND group_id=" & grdGroup.RowData(grdGroup.Row) '& " AND order_id ="
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
        End If
        Call grdStat_Click
        
    Case 2: 'modify
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmStatGroupAdd
        frmStatGroupAdd.Caption = "Modify Group"
        frmStatGroupAdd.Tag = grdStat.RowData(grdStat.Row)
        frmStatGroupAdd.txtDesc.Tag = grdGroup.RowData(grdGroup.Row)
        frmStatGroupAdd.Show vbModal
        If gCHANGE Then
            Call grdStat_Click
        End If
        
    End Select
    
End Sub

Private Sub Load_grdStat()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT statement_id, description, statement_desc FROM statement_view WHERE company_code=" & cmbComp.ItemData(cmbComp.ListIndex)
    Call LoadGrid(grdStat, txtSQL, "Statement" & vbTab & "Type")
 
    If grdStat.RowData(1) > 0 Then
        grdStat.Row = 1
        grdStat.col = 1
        Call grdStat_Click
    End If
   
End Sub

Private Sub statmnu_Click(Index As Integer)
Dim txtSQL$
Dim iCounter As Long

    Select Case Index
    Case 0:     'Add
        LoadVBForm frmStatAdd
        frmStatAdd.Caption = "Add " & frmStatAdd.Caption
        frmStatAdd.Tag = "Add"
        frmStatAdd.txt(1) = ""
        'frmStatAdd.txt(2) = ""
        frmStatAdd.Show vbModal
        'frmStatAdd.Tag = grdStat.RowData(grdStat.Row)
        frmStatAdd.cmbComp.Tag = frmStatements.cmbComp.Text
        Load_grdStat
    Case 1:     'Delete
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub

        If MsgBox("Are you sure you want to DELETE Statement " & Trim$(grdStat.TextArray(grdStat.Row * grdStat.Cols + 1)) & " ?", vbYesNo, GetAppTitle) = vbNo Then
           Exit Sub
        End If
        
        txtSQL = "DELETE FROM Statement WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND description = '" & Trim$(grdStat.TextArray(grdStat.Row * grdStat.Cols + 1)) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        Load_grdStat

    Case 2:     'Modify
        If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmStatAdd
        frmStatAdd.Caption = "Modify " & frmStatAdd.Caption
        frmStatAdd.cmbComp.Text = frmStatements.cmbComp.Text
        frmStatAdd.txt(1) = grdStat.TextArray(grdStat.Row * grdStat.Cols + grdStat.col)
        If grdStat.TextArray(grdStat.Row * grdStat.Cols + grdStat.col + 1) = "Income Statement" Then
            frmStatAdd.cboType.ItemData(frmStatAdd.cboType.ListIndex) = 2
        ElseIf grdStat.TextArray(grdStat.Row * grdStat.Cols + grdStat.col + 1) = "Balance Sheet" Then
            frmStatAdd.cboType.ItemData(frmStatAdd.cboType.ListIndex) = 2
        End If
        
        frmStatAdd.Tag = grdStat.RowData(grdStat.Row)
        frmStatAdd.Show vbModal
        If gCHANGE Then
            Load_grdStat
        End If
        
End Select
    
End Sub


Private Sub Load_grdGroup()
Dim txtSQL$

    If Len(grdStat.TextMatrix(grdStat.Row, 1)) <= 0 Then Exit Sub
    
    txtSQL$ = "SELECT group_id, order_id, group_description, state_loc_desc, hide_group FROM statement_view WHERE statement_id=" & grdStat.RowData(grdStat.Row)
    
    Call LoadGrid(grdGroup, txtSQL, "Ord#" & vbTab & "Group Description" & vbTab & "Location" & vbTab & "Hide Total")
    grdGroup.Row = 1
    grdGroup.col = 1
    Call grdGroup_Click
    
End Sub

Private Sub Load_grdDet()
Dim txtSQL$

    If Len(Trim$(grdGroup.TextMatrix(grdGroup.Row, 1))) <= 0 Then Exit Sub
    
    txtSQL$ = "SELECT group_id, begin_acct_mask, end_acct_mask, cons = CASE consolidation WHEN 1 THEN 'C' ELSE '' END, cons_text = CASE consolidation WHEN 1 THEN cons_description ELSE '' END FROM statement_group_detail WHERE statement_id=" & grdStat.RowData(grdStat.Row) & " AND group_id=" & grdGroup.RowData(grdGroup.Row)
    Call LoadGrid(grdDet, txtSQL, "Mask Beg" & vbTab & "Mask End" & vbTab & "Consolidate" & vbTab & " Total Description")

End Sub

