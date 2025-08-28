VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDPDynamicPricingMaintenance 
   Caption         =   "Pricing Maintenance"
   ClientHeight    =   6885
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   16905
   LinkTopic       =   "Form1"
   ScaleHeight     =   6885
   ScaleWidth      =   16905
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBatchProcess 
      Caption         =   "Process Batch"
      Height          =   375
      Left            =   15480
      TabIndex        =   14
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdBatchDelete 
      Cancel          =   -1  'True
      Caption         =   "Delete Batch"
      Height          =   375
      Left            =   14160
      TabIndex        =   13
      Top             =   840
      Width           =   1215
   End
   Begin MSComctlLib.ListView lstDynamicPrice 
      Height          =   5295
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   16695
      _ExtentX        =   29448
      _ExtentY        =   9340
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
   Begin VB.Frame fraFilterBy 
      Caption         =   "Config. Filters"
      Height          =   1095
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   11055
      Begin VB.ComboBox ccbFilterType 
         Height          =   315
         ItemData        =   "frmDPDynamicPricingMaintenance.frx":0000
         Left            =   120
         List            =   "frmDPDynamicPricingMaintenance.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   600
         Width           =   1575
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Closed"
         Height          =   375
         Left            =   9960
         TabIndex        =   9
         Top             =   600
         Width           =   975
      End
      Begin VB.ComboBox ccbFilterOption 
         Height          =   315
         ItemData        =   "frmDPDynamicPricingMaintenance.frx":0021
         Left            =   1800
         List            =   "frmDPDynamicPricingMaintenance.frx":002E
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   600
         Width           =   1695
      End
      Begin VB.CommandButton cmdApply 
         Caption         =   "Apply"
         Height          =   375
         Left            =   8760
         TabIndex        =   1
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txtFilterBy 
         Height          =   320
         Left            =   3480
         TabIndex        =   0
         Top             =   600
         Width           =   5175
      End
      Begin VB.Label Label2 
         Caption         =   "Filter By:"
         Height          =   255
         Left            =   1800
         TabIndex        =   11
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Filter Type:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   15480
      TabIndex        =   6
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdModify 
      Caption         =   "Modify"
      Height          =   375
      Left            =   14160
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   12840
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   375
      Left            =   11520
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu mnufile 
         Caption         =   "Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu mnuOptions 
         Caption         =   "Add"
         Index           =   0
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "Delete"
         Index           =   1
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "Modify"
         Index           =   2
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "Delete Batch"
         Index           =   4
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "Process Batch"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   2
      Visible         =   0   'False
      Begin VB.Menu mnuSort 
         Caption         =   "Effective Date"
         Index           =   0
      End
      Begin VB.Menu mnuSort 
         Caption         =   "Start Date"
         Index           =   1
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   3
   End
End
Attribute VB_Name = "frmDPDynamicPricingMaintenance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public lFormHeight      As Long
Public lFormWidth       As Long
Public bDataChanged     As Boolean

Dim sAccess             As String
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim bHasFutureDate      As Boolean
Dim CurrIdx             As Integer

Enum ColumnIndexEnum
    LoadType = 1
    BatchID = 2
    ConfigId = 3
    ConfigType = 4
    EffectiveDate = 5
    itemid = 6
    Name = 7
    startDate = 8
    endDate = 9
    SaleCurr = 10
    price1 = 11
    price2 = 12
    price3 = 13
    price4 = 14
    price5 = 15
    price6 = 16
    price7 = 17
    modifiedBy = 18
    modifiedDate = 19
    Status = 20
End Enum

Enum FilterTypeEnum
    contract = 0
    Package = 1
End Enum

Enum FilterOptionEnum
    batch = 0
    id = 1
    Name = 2
End Enum

Private Sub cmdAdd_Click()

    frmDPDynamicPricingMaintenance.bDataChanged = False
    
    If ccbFilterType.ListIndex = FilterTypeEnum.Package Then
        frmDPAddPackagePriceConfiguration.Show 1
    Else
        frmDPAddContractPriceConfiguration.Show 1
    End If
    
    If frmDPDynamicPricingMaintenance.bDataChanged = True Then
        CurrIdx = lstDynamicPrice.ListItems.count
        Call LoadPriceGrid
    End If
    
End Sub

Private Sub cmdApply_Click()

    Call LoadPriceGrid
    
End Sub

Private Sub cmdBatchDelete_Click()
Dim iAnswer         As Integer
Dim txtSQL          As String
 
    iAnswer = MsgBox("Are you sure you want to delete selected batch#? [" & txtFilterBy.Text & "]", vbYesNo)
    If iAnswer <> 6 Then
        Exit Sub
    Else
         Select Case ccbFilterType.ListIndex
            Case FilterTypeEnum.contract
                txtSQL = "exec dbo.usp_dp_contract_deleteConfig @batch_id = '" & FixQuote(txtFilterBy.Text) & "'"
            Case FilterTypeEnum.Package
                txtSQL = "exec dbo.usp_dp_package_deleteConfig @batch_id = '" & FixQuote(txtFilterBy.Text) & "'"
        End Select
        If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
            MsgBox "Delete batch failed!", vbCritical, GetAppTitle
            Exit Sub
        End If
        MsgBox "Delete batch completed.", vbOKOnly, GetAppTitle
        CurrIdx = 0
        Call LoadPriceGrid
    End If
    
End Sub

Private Sub cmdBatchProcess_Click()
Dim iQuestion       As String
Dim iAnswer         As Integer
Dim txtSQL          As String
 
    iQuestion = "Are you sure you want to process selected batch#? [" & txtFilterBy.Text & "]"
    If bHasFutureDate Then
        iQuestion = "** WARNING! Effective date is in the future." & vbNewLine & vbNewLine & iQuestion
    End If
    iAnswer = MsgBox(iQuestion, vbYesNo)
    If iAnswer <> 6 Then
        Exit Sub
    Else
         Select Case ccbFilterType.ListIndex
            Case FilterTypeEnum.contract
                txtSQL = "exec dbo.usp_dp_common_updateContractPrice @batch_id = '" & FixQuote(txtFilterBy.Text) & "'"
            Case FilterTypeEnum.Package
                txtSQL = "exec dbo.usp_dp_common_updatePackagePrice @batch_id = '" & FixQuote(txtFilterBy.Text) & "'"
        End Select
        If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
            MsgBox "Process batch failed!", vbCritical, GetAppTitle
            Exit Sub
        End If
        MsgBox "Process batch completed.", vbOKOnly, GetAppTitle
        CurrIdx = 0
        Call LoadPriceGrid
    End If
End Sub

Private Sub cmdClose_Click()

    Unload Me
    
End Sub

Private Sub cmdDelete_Click()
Dim iAnswer         As Integer
Dim txtSQL          As String
 
    iAnswer = MsgBox("Are you sure you want to delete selected config? [" & lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.ConfigId) & "]", vbYesNo)
    If iAnswer <> 6 Then
        Exit Sub
    Else
         Select Case ccbFilterType.ListIndex
            Case FilterTypeEnum.contract
                txtSQL = "exec dbo.usp_dp_contract_deleteConfig " & lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.ConfigId)
            Case FilterTypeEnum.Package
                txtSQL = "exec dbo.usp_dp_package_deleteConfig " & lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.ConfigId)
        End Select
        If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
            MsgBox "Delete config failed!", vbCritical, GetAppTitle
            Exit Sub
        End If
        MsgBox "Delete config completed.", vbOKOnly, GetAppTitle
        CurrIdx = 0
        Call LoadPriceGrid
    End If
    
End Sub

Private Sub cmdModify_Click()

    frmDPDynamicPricingMaintenance.bDataChanged = False
    
    If ccbFilterType.ListIndex = FilterTypeEnum.Package Then
        frmDPModifyPackagePriceConfiguration.Tag = sAccess & lstDynamicPrice.ListItems(lstDynamicPrice.SelectedItem.Index).subItems(ColumnIndexEnum.ConfigId)
        frmDPModifyPackagePriceConfiguration.Show 1
    Else
        frmDPModifyContractPriceConfiguration.Tag = sAccess & lstDynamicPrice.ListItems(lstDynamicPrice.SelectedItem.Index).subItems(ColumnIndexEnum.ConfigId)
        frmDPModifyContractPriceConfiguration.Show 1
    End If
    
    If frmDPDynamicPricingMaintenance.bDataChanged = True Then
        Call LoadPriceGrid
    End If

End Sub

Private Sub Form_Activate()

    sAccess = Me.Tag
    UnpackPrivTag sAccess, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Call lstDynamicPrice_ItemClick(Nothing)
            
End Sub

Private Sub Form_Load()

    lstDynamicPrice.Sorted = False
    lstDynamicPrice.SortKey = 0

    lstDynamicPrice.ColumnHeaders.Add , , "", 0
    lstDynamicPrice.ColumnHeaders.Add , , "Load Type", 1200
    lstDynamicPrice.ColumnHeaders.Add , , "Batch ID", 1800
    lstDynamicPrice.ColumnHeaders.Add , , "Config ID", 1000
    lstDynamicPrice.ColumnHeaders.Add , , "Config Type", 1200
    lstDynamicPrice.ColumnHeaders.Add , , "Effective Date", 2000
    lstDynamicPrice.ColumnHeaders.Add , , "Package ID", 1000
    lstDynamicPrice.ColumnHeaders.Add , , "Name", 6000
    lstDynamicPrice.ColumnHeaders.Add , , "Start Date", 1000
    lstDynamicPrice.ColumnHeaders.Add , , "End Date", 1000
    lstDynamicPrice.ColumnHeaders.Add , , "Currency", 600
    lstDynamicPrice.ColumnHeaders.Add , , "Price 1", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 2", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 3", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 4", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 5", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 6", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Price 7", 800
    lstDynamicPrice.ColumnHeaders.Add , , "Modified By", 1400
    lstDynamicPrice.ColumnHeaders.Add , , "Modified Date", 2000
    lstDynamicPrice.ColumnHeaders.Add , , "Status", 0
        
    ccbFilterType.ListIndex = FilterTypeEnum.Package
    ccbFilterOption.ListIndex = FilterOptionEnum.batch
    CurrIdx = 0

    Call InitForm(Me)
    m_FormWid = lFormWidth
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstDynamicPrice_BeforeLabelEdit(Cancel As Integer)

    Cancel = True
    
End Sub

Private Sub lstDynamicPrice_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

    lstDynamicPrice.SortKey = ColumnHeader.SubItemIndex
    If lstDynamicPrice.SortOrder = lvwAscending Then
        lstDynamicPrice.SortOrder = lvwDescending
    Else
        lstDynamicPrice.SortOrder = lvwAscending
    End If
    Call LoadPriceGrid
        
End Sub

Private Sub lstDynamicPrice_DblClick()

    Call cmdModify_Click
    
End Sub

Private Sub lstDynamicPrice_ItemClick(ByVal item As MSComctlLib.ListItem)

    'grdDynamicPrice.col = 0
    'grdDynamicPrice.ColSel = grdDynamicPrice.Cols - 1

    cmdAdd.enabled = prvModify
    cmdDelete.enabled = False
    cmdModify.enabled = False
    mnuOptions(0).enabled = prvModify
    mnuOptions(1).enabled = False
    mnuOptions(2).enabled = False
    mnu(3).enabled = False
    
    cmdBatchDelete.enabled = False
    cmdBatchProcess.enabled = False
    mnuOptions(4).enabled = False
    mnuOptions(5).enabled = False
    
    If item Is Nothing Then Exit Sub
    
    CurrIdx = item.Index
    If Val(lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.ConfigId)) > 0 Then
        If (lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.Status)) <> 1 Then
            cmdDelete.enabled = prvDelete
            cmdBatchDelete.enabled = (prvDelete And ccbFilterOption.ListIndex = FilterOptionEnum.batch And ccbFilterType.ListIndex = FilterTypeEnum.Package)
            cmdBatchProcess.enabled = cmdBatchDelete.enabled
            mnuOptions(4).enabled = cmdBatchDelete.enabled
            mnuOptions(5).enabled = cmdBatchDelete.enabled
        Else
            cmdDelete.enabled = False
            cmdBatchDelete.enabled = False
            cmdBatchProcess.enabled = False
            mnuOptions(4).enabled = False
            mnuOptions(5).enabled = False
        End If
        cmdModify.enabled = prvModify
        mnuOptions(0).enabled = prvModify
        mnuOptions(1).enabled = prvModify
        mnuOptions(2).enabled = prvDelete
        mnu(3).enabled = True
    End If

End Sub

Private Sub mnu_Click(Index As Integer)

    If Index = 3 Then
        If CurrIdx > 0 Then
            If ccbFilterType.ListIndex = FilterTypeEnum.Package Then
                frmDPExport.Tag = "P"
                frmDPExport.lblId.Caption = "Package ID"
            Else
                frmDPExport.Tag = "C"
                frmDPExport.lblId.Caption = "Contract ID"
            End If
            frmDPExport.txtId.Text = Trim(lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.itemid))
            frmDPExport.txtConfigID.Text = Trim(lstDynamicPrice.ListItems(CurrIdx).subItems(ColumnIndexEnum.ConfigId))
            frmDPExport.Show 1
        End If
    End If
    
End Sub

Private Sub mnufile_Click(Index As Integer)

    Select Case Index
        Case 0
            Unload Me
    End Select
    
End Sub

Private Sub mnuOptions_Click(Index As Integer)

    ' Pass through if we are working with Packages or contracts via the tag properity
    Select Case Index
        Case 0
            Call cmdAdd_Click
        Case 1
            Call cmdDelete_Click
        Case 2
            Call cmdModify_Click
        Case 4
            Call cmdBatchDelete_Click
        Case 5
            Call cmdBatchProcess_Click
    End Select
        
End Sub

Private Sub LoadPriceGrid()
Dim txtSQL          As String
Dim txtTableName    As String
Dim i               As Integer
        
    If chkStatus.Value = 1 And Trim(txtFilterBy.Text) = "" Then
        MsgBox "Please enter the 'Filter by:' text when 'Closed' is ticked."
        Exit Sub
    ElseIf ccbFilterOption.ListIndex = FilterOptionEnum.batch And Len(Trim(txtFilterBy.Text)) < 12 Then
        MsgBox "Please enter the 'Batch#' i.e. 123456789000 or 123456789000-001."
        Exit Sub
    ElseIf ccbFilterOption.ListIndex = FilterOptionEnum.id And Not IsNumeric(txtFilterBy.Text) Then
        MsgBox "Please enter the 'ID' i.e. 123456."
        Exit Sub
    End If
    
    lstDynamicPrice.ListItems.clear
    lstDynamicPrice.ColumnHeaders(ColumnIndexEnum.itemid + 1).Text = ccbFilterType.Text & " ID"

    txtSQL = "usp_dp_common_fetchConfigList "
    txtSQL = txtSQL & Val(ccbFilterType.ListIndex) & ","
    txtSQL = txtSQL & Val(ccbFilterOption.ListIndex) & ","
    txtSQL = txtSQL & "'" & FixQuote(txtFilterBy.Text) & "',"
    txtSQL = txtSQL & "'" & FixQuote(chkStatus.Value) & "',"
    txtSQL = txtSQL & Val(lstDynamicPrice.SortKey) & ","
    txtSQL = txtSQL & Val(lstDynamicPrice.SortOrder)
    
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        With RECSET(0)
            If Not .EOF Then
                .MoveFirst
                CurrIdx = 1
                bHasFutureDate = False
                Do Until .EOF
                    lstDynamicPrice.ListItems.Add
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.LoadType) = RECSET(0)("LoadType")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.BatchID) = RECSET(0)("batch_id")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.ConfigId) = RECSET(0)("config_id")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.ConfigType) = RECSET(0)("config_type")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.EffectiveDate) = Format(RECSET(0)("effective_date"), "DD/MM/YY HH:MM:SS AM/PM")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.itemid) = RECSET(0)("ItemID")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.Name) = RECSET(0)("Name")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.startDate) = RECSET(0)("start_date")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.endDate) = RECSET(0)("end_date")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.SaleCurr) = RECSET(0)("sale_curr")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price1) = Format(RECSET(0)("Price1"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price2) = Format(RECSET(0)("Price2"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price3) = Format(RECSET(0)("Price3"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price4) = Format(RECSET(0)("Price4"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price5) = Format(RECSET(0)("Price5"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price6) = Format(RECSET(0)("Price6"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.price7) = Format(RECSET(0)("Price7"), "0.00")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.modifiedBy) = RECSET(0)("modified_session")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.modifiedDate) = RECSET(0)("modified_datetime")
                    lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).subItems(ColumnIndexEnum.Status) = RECSET(0)("effective_status")
                    If CurrIdx = lstDynamicPrice.ListItems.count Then
                        lstDynamicPrice.ListItems(lstDynamicPrice.ListItems.count).Selected = True
                    End If
                    If bHasFutureDate = False And RECSET(0)("effective_date") > dateTime.Now Then
                        bHasFutureDate = True
                    End If
                    .MoveNext
                Loop
            End If
        End With
    End If
    
    If lstDynamicPrice.ListItems.count = 0 Then
        CurrIdx = 0
    End If
    If CurrIdx = 0 Then
        Call lstDynamicPrice_ItemClick(Nothing)
    Else
        Call lstDynamicPrice_ItemClick(lstDynamicPrice.ListItems(CurrIdx))
    End If
    
End Sub




