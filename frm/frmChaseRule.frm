VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmChaseRule 
   Caption         =   "Chase Rules"
   ClientHeight    =   5655
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   11145
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   11145
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ListView lstRule 
      Height          =   4935
      Left            =   165
      TabIndex        =   0
      Top             =   480
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   8705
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
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   5535
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   9763
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Deposit"
            Key             =   "DEP"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Final"
            Key             =   "FIN"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Second Final"
            Key             =   "SEC"
            ImageVarType    =   2
         EndProperty
      EndProperty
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
Attribute VB_Name = "frmChaseRule"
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
    
    If Loading Then
        Call loadRules
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()

    Loading = True
    
    'rule_type
    lstRule.ColumnHeaders.Add , , "Company", 1000
    lstRule.ColumnHeaders.Add , , "Cust Market", 1000
    lstRule.ColumnHeaders.Add , , "Cust Type", 1000
    lstRule.ColumnHeaders.Add , , "Agency Chain", 1000
    lstRule.ColumnHeaders.Add , , "Brand", 1000
    lstRule.ColumnHeaders.Add , , "Pckg Type", 1000
    lstRule.ColumnHeaders.Add , , "Tour Market", 1000
    lstRule.ColumnHeaders.Add , , "Tour Class", 1000
    lstRule.ColumnHeaders.Add , , "Package", 1000
    lstRule.ColumnHeaders.Add , , "Oversold Only", 1000
    lstRule.ColumnHeaders.Add , , "On Credit", 1000
    lstRule.ColumnHeaders.Add , , "Email Cutoff", 1000
    lstRule.ColumnHeaders.Add , , "Cancel Cutoff", 1000

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call InitForm(Me)
    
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
        LoadVBForm frmAddChaseRule
        frmAddChaseRule.Tag = TabStrip1.SelectedItem.Key
        
        Select Case TabStrip1.SelectedItem.Index
        Case 1:     'Deposit
            frmAddChaseRule.Caption = "Add Deposit " & frmAddChaseRule.Caption
        Case 2:     'Final Payment
            frmAddChaseRule.Caption = "Add Final Payment " & frmAddChaseRule.Caption
        Case 3:     'Second Final Payment
            frmAddChaseRule.Caption = "Add Second Final Payment " & frmAddChaseRule.Caption
        End Select
       
        frmAddChaseRule.Show vbModal
        
        If gCHANGE Then Call loadRules
        
    Case 1:     'Delete
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        If MsgBox("Are you sure you want to DELETE this rule?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        'Delete rule NOT associated with a package/contract
        txtSQL$ = "DELETE FROM chase_rule WHERE company = " & Split(lstRule.SelectedItem.Key, "-")(0) & " AND customer_market = " & Split(lstRule.SelectedItem.Key, "-")(1) & " AND customer_type = " & Split(lstRule.SelectedItem.Key, "-")(2) & "  AND agency_chain = " & Split(lstRule.SelectedItem.Key, "-")(3) & " AND brand_id = " & Split(lstRule.SelectedItem.Key, "-")(4) & " AND pckg_type = " & Split(lstRule.SelectedItem.Key, "-")(5) & " AND tour_market_id = " & Split(lstRule.SelectedItem.Key, "-")(6) & " AND tour_classification_id = " & Split(lstRule.SelectedItem.Key, "-")(7) & " AND package_id = " & Split(lstRule.SelectedItem.Key, "-")(8)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) <= 0 Then Exit Sub
        Call loadRules
        
    Case 2:     'Modify
        If lstRule.SelectedItem Is Nothing Then Exit Sub
        
        LoadVBForm frmAddChaseRule
        gMODIFY = True
        frmAddChaseRule.Caption = "Modify Chase Rule " & frmAddChaseRule.Caption
        frmAddChaseRule.Tag = TabStrip1.SelectedItem.Key
        'frmADdChaseRule.lblDesc.Tag = Val(Me.tagData)
        frmAddChaseRule.lbl(8).Tag = lstRule.Tag
        'frmADdChaseRule.lblDesc.Visible = False
        
        frmAddChaseRule.cmbComp.Tag = Split(lstRule.SelectedItem.Key, "-")(0)
        frmAddChaseRule.cmbCustMkt.Tag = Split(lstRule.SelectedItem.Key, "-")(1)
        frmAddChaseRule.cmbCustType.Tag = Split(lstRule.SelectedItem.Key, "-")(2)
        frmAddChaseRule.cmbAgChain.Tag = Split(lstRule.SelectedItem.Key, "-")(3)
        frmAddChaseRule.cmbBrand.Tag = Split(lstRule.SelectedItem.Key, "-")(4)
        frmAddChaseRule.cmbPckgType.Tag = Split(lstRule.SelectedItem.Key, "-")(5)
        frmAddChaseRule.cmbTourMarket.Tag = Split(lstRule.SelectedItem.Key, "-")(6)
        frmAddChaseRule.cmbTourClass.Tag = Split(lstRule.SelectedItem.Key, "-")(7)
        frmAddChaseRule.cmbPckg.Tag = Split(lstRule.SelectedItem.Key, "-")(8)
        frmAddChaseRule.chk(0).Tag = Split(lstRule.SelectedItem.Key, "-")(9)
        frmAddChaseRule.chk(1).Tag = Split(lstRule.SelectedItem.Key, "-")(10)
        frmAddChaseRule.txtItem(0).Tag = Split(lstRule.SelectedItem.Key, "-")(11)
        frmAddChaseRule.txtItem(1).Tag = Split(lstRule.SelectedItem.Key, "-")(12)
        frmAddChaseRule.Show vbModal
        If gCHANGE Then
            Call loadRules
        End If
    End Select
    gCHANGE = False
    
End Sub

Private Sub loadRules()
Dim txtSQL$

    lstRule.ListItems.clear
    txtSQL$ = "SELECT rule_type, company, company_desc, customer_market, cust_market_desc, agency_chain, agency_chain_desc, customer_type, cust_type_desc, brand_id, brand_desc, pckg_type, pckg_type_desc, tour_market_id, tour_market_desc, tour_classification_id, tour_class_desc, package_id, pckg_description, oversold, on_credit, email_cutoff, cancel_cutoff " & _
        "FROM chase_rule_view " & _
        "WHERE rule_type = '" & TabStrip1.SelectedItem.Key & "'"

    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
         
        Do Until RECSET(0).EOF
            lstRule.ListItems.Add , RECSET(0)("company") & "-" & RECSET(0)("customer_market") & "-" & RECSET(0)("customer_type") & "-" & RECSET(0)("agency_chain") & "-" & RECSET(0)("brand_id") & "-" & RECSET(0)("pckg_type") & "-" & RECSET(0)("tour_market_id") & "-" & RECSET(0)("tour_classification_id") & "-" & RECSET(0)("package_id") & "-" & RECSET(0)("oversold") & "-" & RECSET(0)("on_Credit") & "-" & RECSET(0)("email_cutoff") & "-" & RECSET(0)("cancel_cutoff"), RECSET(0)("company_desc")
            
            lstRule.ListItems(lstRule.ListItems.count).subItems(1) = RECSET(0)("cust_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(2) = RECSET(0)("cust_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(3) = RECSET(0)("agency_chain_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(4) = RECSET(0)("brand_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(5) = RECSET(0)("pckg_type_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(6) = RECSET(0)("tour_market_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(7) = RECSET(0)("tour_class_desc")
            lstRule.ListItems(lstRule.ListItems.count).subItems(8) = RECSET(0)("pckg_description")
            lstRule.ListItems(lstRule.ListItems.count).subItems(9) = RECSET(0)("oversold")
            lstRule.ListItems(lstRule.ListItems.count).subItems(10) = RECSET(0)("on_credit")
            lstRule.ListItems(lstRule.ListItems.count).subItems(11) = RECSET(0)("email_cutoff")
            lstRule.ListItems(lstRule.ListItems.count).subItems(12) = RECSET(0)("cancel_cutoff")

            RECSET(0).MoveNext
        Loop
    End If
    
End Sub

Private Sub TabStrip1_Click()
    Call loadRules
End Sub
