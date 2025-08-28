VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRule 
   Caption         =   "Cancellation/Deposit/Final Payment Rules"
   ClientHeight    =   9405
   ClientLeft      =   255
   ClientTop       =   930
   ClientWidth     =   14145
   Icon            =   "frmRule.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9405
   ScaleWidth      =   14145
   Begin MSComctlLib.ListView lstRule 
      Height          =   8055
      Left            =   240
      TabIndex        =   3
      Top             =   600
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   14208
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   14145
      TabIndex        =   0
      Top             =   8790
      Width           =   14145
      Begin VB.TextBox tagData 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   360
         TabIndex        =   7
         Top             =   120
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "&Close"
         Height          =   375
         Left            =   12480
         TabIndex        =   1
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label lblDesc 
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   6255
      End
   End
   Begin MSComctlLib.TabStrip tab1 
      Height          =   8655
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   13815
      _ExtentX        =   24368
      _ExtentY        =   15266
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Cancellation"
            Key             =   "CLX"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Deposit"
            Key             =   "DEP"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Final Payment"
            Key             =   "FIN"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lbldecr 
      Height          =   135
      Left            =   2760
      TabIndex        =   6
      Top             =   3000
      Width           =   1575
   End
   Begin VB.Label lblserv 
      Height          =   15
      Left            =   360
      TabIndex        =   5
      Top             =   3000
      Width           =   975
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
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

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
    
    Call loadRules
    
End Sub

Private Sub Form_Load()

    lstRule.ColumnHeaders.Add , , "Company", 1000
    lstRule.ColumnHeaders.Add , , "Cust Market", 1000
    lstRule.ColumnHeaders.Add , , "Cust Type", 1000
    lstRule.ColumnHeaders.Add , , "Brand", 1000
    lstRule.ColumnHeaders.Add , , "Pckg Type", 1000
    lstRule.ColumnHeaders.Add , , "Tour Market", 1000
    lstRule.ColumnHeaders.Add , , "Tour Class", 1000
    lstRule.ColumnHeaders.Add , , "Cont. Type", 1000
    lstRule.ColumnHeaders.Add , , "Misc. Type", 1000
    lstRule.ColumnHeaders.Add , , "Min Days", 1000
    lstRule.ColumnHeaders.Add , , "Max Days", 1000
    lstRule.ColumnHeaders.Add , , "Action", 1000
    lstRule.ColumnHeaders.Add , , "Item", 1000
    lstRule.ColumnHeaders.Add , , "Currency", 1000
    lstRule.ColumnHeaders.Add , , "Amount", 1000
    lstRule.ColumnHeaders.Add , , "Book From", 1300
    lstRule.ColumnHeaders.Add , , "Book To", 1300
    lstRule.ColumnHeaders.Add , , "Dept From", 1300
    lstRule.ColumnHeaders.Add , , "Dept To", 1300
    lstRule.ColumnHeaders.Add , , "Rule Date", 1300
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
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
        LoadVBForm frmAddRule
        frmAddRule.Tag = Tab1.SelectedItem.Key
        
        Select Case Tab1.SelectedItem.Index
        Case 1:     'Cancel
            frmAddRule.Caption = "Add Cancellation " & frmAddRule.Caption
            frmAddRule.optRule(0).Value = True
            frmAddRule.optRule(1).Visible = False
            frmAddRule.lblRuleDate.Visible = False
            frmAddRule.lblRuleDate.Caption = "Cxl Date"
            frmAddRule.dtRuleDate.Visible = False
        Case 2:     'Dep
            frmAddRule.Caption = "Add Deposit " & frmAddRule.Caption
            frmAddRule.optRule(0).Value = True
            frmAddRule.optRule(1).Visible = False
            frmAddRule.lblRuleDate.Visible = False
            frmAddRule.lblRuleDate.Caption = "Deposit Due Date"
            frmAddRule.dtRuleDate.Visible = False
        Case 3:     'Payment
            frmAddRule.Caption = "Add Final Payment " & frmAddRule.Caption
            frmAddRule.lblRuleDate.Caption = "Final Payment Due Date"
            frmAddRule.optRule(0).Visible = True
            frmAddRule.optRule(1).Visible = True
            frmAddRule.optRule(0).Value = True
            frmAddRule.txtItem(0).enabled = True
            frmAddRule.dtRuleDate.enabled = False
        End Select
                
        frmAddRule.lblDesc.Tag = Val(Me.tagData)
        frmAddRule.lbl(12).Tag = lstRule.Tag
        Select Case lstRule.Tag
        Case "C":
            frmAddRule.lbl(12).Caption = Split(lblDesc.Caption, ":")(0) & ":"
            frmAddRule.lblDesc.Caption = Split(lblDesc.Caption, ":")(1)
            frmAddRule.Caption = frmAddRule.Caption & " [Contract #" & frmRule.tagData & "]"
        Case "P":
            frmAddRule.lbl(12).Caption = Split(lblDesc.Caption, ":")(0) & ":"
            frmAddRule.lblDesc.Caption = Split(lblDesc.Caption, ":")(1)
            frmAddRule.Caption = frmAddRule.Caption & " [Package #" & frmRule.tagData & "]"
        Case Else:
            frmAddRule.lbl(12).Visible = False
            frmAddRule.lblDesc.Visible = False
        End Select
        frmAddRule.Show vbModal
        
        If gCHANGE Then Call loadRules
        
    Case 1:     'Delete
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        If MsgBox("Are you sure you want to DELETE this rule?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        txtSQL$ = "DELETE FROM trip_rule WHERE rule_no = " & Split(lstRule.SelectedItem.Key, "-")(0)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) <= 0 Then Exit Sub
        Call loadRules
        
    Case 2:     'Modify
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        LoadVBForm frmAddRule
        gMODIFY = True
        frmAddRule.Tag = Tab1.SelectedItem.Key
        Select Case Tab1.SelectedItem.Index
        Case 1:     'Cancel
            frmAddRule.Caption = "Modify Cancellation " & frmAddRule.Caption
        Case 2:     'Dep
            frmAddRule.Caption = "Modify Deposit " & frmAddRule.Caption
        Case 3:     'Payment
            frmAddRule.Caption = "Modify Final Payment " & frmAddRule.Caption
        End Select
        
        frmAddRule.txtRuleNo.Text = Split(lstRule.SelectedItem.Key, "-")(0)
        frmAddRule.lblDesc.Tag = Val(Me.tagData)
        frmAddRule.lbl(12).Tag = lstRule.Tag
        Select Case lstRule.Tag
        Case "C":
            frmAddRule.lbl(12).Caption = Split(lblDesc.Caption, ":")(0) & ":"
            frmAddRule.lblDesc.Caption = Split(lblDesc.Caption, ":")(1)
            frmAddRule.Caption = frmAddRule.Caption & " [Contract #" & frmRule.tagData & "]"
        Case "P":
            frmAddRule.lbl(12).Caption = Split(lblDesc.Caption, ":")(0) & ":"
            frmAddRule.lblDesc.Caption = Split(lblDesc.Caption, ":")(1)
            frmAddRule.Caption = frmAddRule.Caption & " [Package #" & frmRule.tagData & "]"
        Case Else:
            frmAddRule.lbl(12).Visible = False
            frmAddRule.lblDesc.Visible = False
        End Select
        
        frmAddRule.cmbComp.Tag = Split(lstRule.SelectedItem.Key, "-")(1)
        frmAddRule.cmbCustMkt.Tag = Split(lstRule.SelectedItem.Key, "-")(2)
        frmAddRule.cmbCustType.Tag = Split(lstRule.SelectedItem.Key, "-")(3)
        frmAddRule.cmbBrand.Tag = Split(lstRule.SelectedItem.Key, "-")(4)
        frmAddRule.cmbPckgType.Tag = Split(lstRule.SelectedItem.Key, "-")(5)
        frmAddRule.cmbTourMarket.Tag = Split(lstRule.SelectedItem.Key, "-")(6)
        frmAddRule.cmbTourClass.Tag = Split(lstRule.SelectedItem.Key, "-")(7)
        frmAddRule.cmbContType.Tag = Split(lstRule.SelectedItem.Key, "-")(8)
        frmAddRule.cmbMiscType.Tag = Split(lstRule.SelectedItem.Key, "-")(9)
        frmAddRule.txtItem(0).Tag = Split(lstRule.SelectedItem.Key, "-")(12)
        frmAddRule.txtItem(1).Tag = Split(lstRule.SelectedItem.Key, "-")(13)
        frmAddRule.cmbAction.Tag = Split(lstRule.SelectedItem.Key, "-")(14)
        frmAddRule.cmbType.Tag = Split(lstRule.SelectedItem.Key, "-")(15)
        frmAddRule.cmbCurrency.Tag = Split(lstRule.SelectedItem.Key, "-")(16)
        frmAddRule.txtItem(2).Tag = Split(lstRule.SelectedItem.Key, "-")(17)
        frmAddRule.DTPick(0).Value = Split(lstRule.SelectedItem.Key, "-")(18)
        frmAddRule.DTPick(1).Value = Split(lstRule.SelectedItem.Key, "-")(19)
        frmAddRule.DTPick(2).Value = Split(lstRule.SelectedItem.Key, "-")(20)
        frmAddRule.DTPick(3).Value = Split(lstRule.SelectedItem.Key, "-")(21)
        frmAddRule.dtRuleDate.Value = Split(lstRule.SelectedItem.Key, "-")(22)
        
        Select Case Tab1.SelectedItem.Index
        Case 1:     'Cancel
            frmAddRule.optRule(0).Value = True
            frmAddRule.optRule(1).Visible = False
            frmAddRule.lblRuleDate.Visible = False
            frmAddRule.lblRuleDate.Caption = "Cxl Date"
            frmAddRule.dtRuleDate.Visible = False
        Case 2:     'Dep
            frmAddRule.Caption = "Modify Deposit " & frmAddRule.Caption
            frmAddRule.optRule(0).Value = True
            frmAddRule.optRule(1).Visible = False
            frmAddRule.lblRuleDate.Visible = False
            frmAddRule.lblRuleDate.Caption = "Deposit Due Date"
            frmAddRule.dtRuleDate.Visible = False
        Case 3:     'Payment
            frmAddRule.Caption = "Modify Final Payment " & frmAddRule.Caption
            
            frmAddRule.lblRuleDate.Caption = "Final Payment Due Date"
            If Format(Split(lstRule.SelectedItem.Key, "-")(22), gDateFmt) = "1 Jan 2000" Then
                frmAddRule.optRule(0).Value = True
                frmAddRule.txtItem(0).enabled = True
                frmAddRule.dtRuleDate.enabled = False
            Else
                frmAddRule.optRule(1).Value = True
                frmAddRule.txtItem(0).enabled = False
                frmAddRule.dtRuleDate.enabled = True
            End If
        End Select
        
        frmAddRule.Show vbModal
        If gCHANGE Then
            Call loadRules
        End If
    End Select
    gCHANGE = False
    
End Sub
Private Sub loadRules()
Dim txtSQL$

    lstRule.ListItems.clear
    lstRule.Sorted = True        'Use default sorting to sort the
    lstRule.SortKey = 0
    Select Case lstRule.Tag
    Case "C":       'Select rules for this contract
        txtSQL$ = "SELECT rule_no, rule_type, company_code, company_desc, cust_market, cust_market_desc, cust_type, cust_type_desc, brand, ' ' AS brand_desc, pckg_type, ' ' AS pckg_type_desc, tour_market, ' ' AS tour_market_desc, tour_class, ' ' AS tour_class_desc, contract_type, ' ' AS contract_type_desc, misc_type, ' ' AS misc_type_desc, package_id, contract_id, days_min, days_max, action, item_type, sale_curr, amount, action_text, item_text, create_start_date, create_end_date, dep_start_date, dep_end_date, rule_date FROM trip_rule_view WHERE rule_type = '" & Tab1.SelectedItem.Key & "' AND contract_id = " & Me.tagData
    Case "P":       'Select rules for this package
        txtSQL$ = "SELECT rule_no, rule_type, company_code, company_desc, cust_market, cust_market_desc, cust_type, cust_type_desc, brand, ' ' AS brand_desc, pckg_type, ' ' AS pckg_type_desc, tour_market, ' ' AS tour_market_desc, tour_class, ' ' AS tour_class_desc, contract_type, ' ' AS contract_type_desc, misc_type, ' ' AS misc_type_desc, package_id, contract_id, days_min, days_max, action, item_type, sale_curr, amount, action_text, item_text, create_start_date, create_end_date, dep_start_date, dep_end_date, rule_date FROM trip_rule_view WHERE rule_type = '" & Tab1.SelectedItem.Key & "' AND package_id = " & Me.tagData
    Case Else:      'Select rules not associated to a specific package/contract
        txtSQL$ = "SELECT rule_no, rule_type, company_code, company_desc, cust_market, cust_market_desc, cust_type, cust_type_desc, brand, brand_desc, pckg_type, pckg_type_desc, tour_market, tour_market_desc, tour_class, tour_class_desc, contract_type, contract_type_desc, misc_type, misc_type_desc, package_id, contract_id, days_min, days_max, action, item_type, sale_curr, amount, action_text, item_text, create_start_date, create_end_date, dep_start_date, dep_end_date, rule_date FROM trip_rule_view WHERE rule_type = '" & Tab1.SelectedItem.Key & "' AND package_id = 0 AND contract_id = 0"
    End Select
    txtSQL$ = txtSQL$ & " ORDER BY company_code asc, cust_market asc, cust_type asc, brand asc, pckg_type asc, tour_market asc, tour_class asc " & _
                                ", contract_type asc, misc_type asc, package_id asc, contract_id asc " & _
                                ", create_start_date asc, create_end_date asc, dep_start_date asc, dep_end_date asc " & _
                                ", days_min asc, days_max asc, sale_curr asc, amount asc"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
         
            lstRule.ListItems.Add , RECSET(0)("rule_no") & "-" & RECSET(0)("company_code") & "-" & RECSET(0)("cust_market") & "-" & RECSET(0)("cust_type") & "-" & RECSET(0)("brand") & "-" & RECSET(0)("pckg_type") & "-" & RECSET(0)("tour_market") & "-" & RECSET(0)("tour_class") & "-" & RECSET(0)("contract_type") & "-" & RECSET(0)("misc_type") & "-" & RECSET(0)("package_id") & "-" & RECSET(0)("contract_id") & "-" & RECSET(0)("days_min") & "-" & RECSET(0)("days_max") & "-" & RECSET(0)("Action") & "-" & RECSET(0)("item_type") & "-" & RECSET(0)("sale_curr") & "-" & RECSET(0)("amount") & "-" & RECSET(0)("create_start_date") & "-" & RECSET(0)("create_end_date") & "-" & RECSET(0)("dep_start_date") & "-" & RECSET(0)("dep_end_date") & "-" & RECSET(0)("rule_date"), RECSET(0)("company_desc")
            
            lstRule.ListItems(lstRule.ListItems.count).subItems(1) = RECSET(0)("cust_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(2) = "" & RECSET(0)("cust_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(3) = RECSET(0)("brand_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(4) = RECSET(0)("pckg_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(5) = RECSET(0)("tour_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(6) = RECSET(0)("tour_class_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(7) = RECSET(0)("contract_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(8) = RECSET(0)("misc_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(9) = RECSET(0)("days_min")
            lstRule.ListItems(lstRule.ListItems.count).subItems(10) = RECSET(0)("days_max")
            lstRule.ListItems(lstRule.ListItems.count).subItems(11) = "" & RECSET(0)("action_text")
            lstRule.ListItems(lstRule.ListItems.count).subItems(12) = "" & Format(RECSET(0)("item_text"))
            lstRule.ListItems(lstRule.ListItems.count).subItems(13) = "" & Format(RECSET(0)("sale_curr"))
            lstRule.ListItems(lstRule.ListItems.count).subItems(14) = RECSET(0)("amount")
            lstRule.ListItems(lstRule.ListItems.count).subItems(15) = "" & Format(RECSET(0)("create_start_date"), gDateFmt)
            lstRule.ListItems(lstRule.ListItems.count).subItems(16) = "" & Format(RECSET(0)("create_end_date"), gDateFmt)
            lstRule.ListItems(lstRule.ListItems.count).subItems(17) = "" & Format(RECSET(0)("dep_start_date"), gDateFmt)
            lstRule.ListItems(lstRule.ListItems.count).subItems(18) = "" & Format(RECSET(0)("dep_end_date"), gDateFmt)
            If Format(RECSET(0)("rule_date"), gDateFmt) = "01 Jan 2000" Then
                lstRule.ListItems(lstRule.ListItems.count).subItems(19) = ""
            Else
                lstRule.ListItems(lstRule.ListItems.count).subItems(19) = "" & Format(RECSET(0)("rule_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub
Private Sub tab1_Click()
    Call loadRules
End Sub
