VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmOptRule 
   Caption         =   "Option Rules"
   ClientHeight    =   5655
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   10245
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   10245
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ListView lstRule 
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   9340
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmOptRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnsel_Click()
    Call flemnu_Click(0)
End Sub

Private Sub flemnu_Click(Index As Integer)
    Unload Me
End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    
    If Loading Then
        Call loadRules
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()

    Loading = True
    
    lstRule.ColumnHeaders.Add , , "Company", 1000
    lstRule.ColumnHeaders.Add , , "Cust Market", 1000
    lstRule.ColumnHeaders.Add , , "Brand", 1000
    lstRule.ColumnHeaders.Add , , "Pckg Type", 1000
    lstRule.ColumnHeaders.Add , , "Tour Market", 1000
    lstRule.ColumnHeaders.Add , , "Tour Class", 1000
    lstRule.ColumnHeaders.Add , , "Prior Cutoff", 1000
    lstRule.ColumnHeaders.Add , , "Hold Days", 1000
    lstRule.ColumnHeaders.Add , , "Seats Cutoff", 1000
    lstRule.ColumnHeaders.Add , , "Email Cutoff", 1000

End Sub

Private Sub lstRule_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub lstRule_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

    lstRule.Sorted = True        'Use default sorting to sort the
    lstRule.SortKey = 0          'items in the list
    lstRule.SortKey = ColumnHeader.SubItemIndex
    If lstRule.SortOrder = lvwAscending Then
        lstRule.SortOrder = lvwDescending
    Else
        lstRule.SortOrder = lvwAscending
    End If
        
End Sub
Private Sub lstRule_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub

Private Sub lstRule_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = False
        LoadVBForm frmAddOptRule
        frmAddOptRule.Caption = "Add Option " & frmAddRule.Caption
       
       'frmAddOptRule.lblDesc.Tag = Val(Me.tagData)
        frmAddOptRule.lbl(8).Tag = lstRule.Tag
        'frmAddOptRule.lblDesc.Visible = False
        frmAddOptRule.Show vbModal
        
        If gCHANGE Then Call loadRules
        
    Case 1:     'Delete
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        If MsgBox("Are you sure you want to DELETE this rule?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        'Delete rule NOT associated with a package/contract
        txtSQL$ = "DELETE FROM option_rule WHERE company = " & Split(lstRule.SelectedItem.Key, "-")(0) & " AND cust_market_id = " & Split(lstRule.SelectedItem.Key, "-")(1) & " AND brand_id = " & Split(lstRule.SelectedItem.Key, "-")(2) & " AND pckg_type = " & Split(lstRule.SelectedItem.Key, "-")(3) & " AND tour_market_id = " & Split(lstRule.SelectedItem.Key, "-")(4) & " AND tour_classification_id = " & Split(lstRule.SelectedItem.Key, "-")(5)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) <= 0 Then Exit Sub
        Call loadRules
        
    Case 2:     'Modify
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        LoadVBForm frmAddOptRule
        gMODIFY = True
        frmAddOptRule.Caption = "Modify Option Rule " & frmAddOptRule.Caption
        
        'frmAddOptRule.lblDesc.Tag = Val(Me.tagData)
        frmAddOptRule.lbl(8).Tag = lstRule.Tag
        'frmAddOptRule.lblDesc.Visible = False
        
        frmAddOptRule.cmbComp.Tag = Split(lstRule.SelectedItem.Key, "-")(0)
        frmAddOptRule.cmbCustMkt.Tag = Split(lstRule.SelectedItem.Key, "-")(1)
        frmAddOptRule.cmbBrand.Tag = Split(lstRule.SelectedItem.Key, "-")(2)
        frmAddOptRule.cmbPckgType.Tag = Split(lstRule.SelectedItem.Key, "-")(3)
        frmAddOptRule.cmbTourMarket.Tag = Split(lstRule.SelectedItem.Key, "-")(4)
        frmAddOptRule.cmbTourClass.Tag = Split(lstRule.SelectedItem.Key, "-")(5)
        frmAddOptRule.txtItem(0).Tag = Split(lstRule.SelectedItem.Key, "-")(6)
        frmAddOptRule.txtItem(1).Tag = Split(lstRule.SelectedItem.Key, "-")(7)
        frmAddOptRule.txtItem(2).Tag = Split(lstRule.SelectedItem.Key, "-")(8)
        frmAddOptRule.txtItem(3).Tag = Split(lstRule.SelectedItem.Key, "-")(9)
        frmAddOptRule.Show vbModal
        If gCHANGE Then
            Call loadRules
        End If
    End Select
    gCHANGE = False
    
End Sub

Private Sub loadRules()
Dim txtSQL$

    lstRule.ListItems.clear
    txtSQL$ = "SELECT company, company_desc, cust_market_id, cust_market_desc, brand_id, brand_desc, pckg_type, pckg_type_desc, tour_market_id, tour_market_desc, tour_classification_id, tour_class_desc, prior_cutoff, hold_days, seats_cutoff, email_cutoff FROM option_rule_view"

    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
         
            lstRule.ListItems.Add , RECSET(0)("company") & "-" & RECSET(0)("cust_market_id") & "-" & RECSET(0)("brand_id") & "-" & RECSET(0)("pckg_type") & "-" & RECSET(0)("tour_market_id") & "-" & RECSET(0)("tour_classification_id") & "-" & RECSET(0)("prior_cutoff") & "-" & RECSET(0)("hold_days") & "-" & RECSET(0)("seats_cutoff") & "-" & RECSET(0)("email_cutoff"), RECSET(0)("company_desc")
            
            lstRule.ListItems(lstRule.ListItems.count).subItems(1) = RECSET(0)("cust_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(2) = RECSET(0)("brand_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(3) = RECSET(0)("pckg_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(4) = RECSET(0)("tour_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(5) = RECSET(0)("tour_class_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(6) = RECSET(0)("prior_cutoff")
            lstRule.ListItems(lstRule.ListItems.count).subItems(7) = RECSET(0)("hold_days")
            lstRule.ListItems(lstRule.ListItems.count).subItems(8) = RECSET(0)("seats_cutoff")
            lstRule.ListItems(lstRule.ListItems.count).subItems(9) = RECSET(0)("email_cutoff")

            RECSET(0).MoveNext
        Loop
    End If
    
End Sub

