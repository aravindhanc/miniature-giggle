VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmContract 
   Caption         =   "Contract"
   ClientHeight    =   9180
   ClientLeft      =   930
   ClientTop       =   1275
   ClientWidth     =   13650
   ForeColor       =   &H80000008&
   Icon            =   "frmContract.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9180
   ScaleWidth      =   13650
   Tag             =   "Company"
   Begin VB.CommandButton cmdDynamicPricing 
      Caption         =   "Dynamic Pricing Maintenance"
      Height          =   375
      Left            =   1920
      TabIndex        =   8
      Top             =   3000
      Width           =   2535
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1200
      TabIndex        =   6
      Top             =   2640
      Width           =   3255
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1200
      TabIndex        =   5
      Top             =   2280
      Width           =   3255
   End
   Begin MSComctlLib.ImageList imgTrv 
      Left            =   12600
      Top             =   5280
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":0442
            Key             =   "open"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":0896
            Key             =   "close"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":0CEA
            Key             =   "sup"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":113E
            Key             =   "guest"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":1592
            Key             =   "plane"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmContract.frx":19E6
            Key             =   "special"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lstPrice 
      Height          =   3045
      Left            =   4680
      TabIndex        =   2
      Top             =   6000
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   5371
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   8388608
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.TreeView trvCon 
      Height          =   5535
      Left            =   0
      TabIndex        =   1
      Top             =   3480
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   9763
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      Style           =   4
      ImageList       =   "imgTrv"
      Appearance      =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdCnt 
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   3625
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin MSComctlLib.ListView lstDetail 
      Height          =   3645
      Left            =   4680
      TabIndex        =   7
      Top             =   2280
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   6429
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   2
      Left            =   30
      TabIndex        =   4
      Top             =   2640
      Width           =   900
   End
   Begin VB.Label lbl 
      Caption         =   "Operat. Office:"
      Height          =   255
      Index           =   0
      Left            =   30
      TabIndex        =   3
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find..."
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Import..."
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Export"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   7
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Contract..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Contract "
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Contract..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "Manage &Itineraries"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "Notations..."
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "Cancellation/Deposit/Final Payment &Rules..."
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu optmnu 
         Caption         =   "Mass Update Packages"
         Index           =   9
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Supplier"
      Index           =   2
      Begin VB.Menu supmnu 
         Caption         =   "&Add Supplier..."
         Index           =   0
      End
      Begin VB.Menu supmnu 
         Caption         =   "&Delete Supplier..."
         Index           =   1
      End
      Begin VB.Menu supmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu supmnu 
         Caption         =   "&Replace Supplier..."
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Cos&ting"
      Index           =   3
      Begin VB.Menu cstmnu 
         Caption         =   "&Add Cost Items..."
         Index           =   0
      End
      Begin VB.Menu cstmnu 
         Caption         =   "&Delete Cost Items"
         Index           =   1
      End
      Begin VB.Menu cstmnu 
         Caption         =   "&Modify Cost Items..."
         Index           =   2
      End
      Begin VB.Menu cstmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Import Contract Cost Batch"
         Index           =   4
      End
      Begin VB.Menu cstmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Contract Costs"
         Index           =   6
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Contract Pricing..."
         Index           =   7
      End
      Begin VB.Menu cstmnu 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Import Contract Price Batch"
         Index           =   10
      End
      Begin VB.Menu cstmnu 
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Delete Price Items..."
         Index           =   12
      End
      Begin VB.Menu cstmnu 
         Caption         =   "Delete ALL Contract Pricing"
         Index           =   13
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   4
      Begin VB.Menu srtmnu 
         Caption         =   "By Contract &Name"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Contract ID#"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Country"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By C&ity"
         Index           =   3
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Start Date"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   5
      Begin VB.Menu rptmnu 
         Caption         =   "Contract &Status Report..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Contract Details Report"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Contract &Activity Report..."
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Contracts with Zero Costs"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Contracts with Estimated Costs"
         Index           =   5
      End
   End
End
Attribute VB_Name = "frmContract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' kt-mod    APP-5002    2017-08-30      Bookings that contain a contract that requires a Real Cost to be entered, but Zero cost in the contract,
'                                       are having the variable Real Costs wiped out to zero due to Sunday Night cost update program.
' KT-mod    DP-48       2018-04-10      Flag on Package and Contract Admin Screens if a Dynamic Price Added
Const title             As String = "Contract"
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Dim saveFindTxt         As String
Dim bToggle             As Boolean

'Handles resizing of form and controls(class_elastic.cls)
Dim m_IsLoading As Boolean
Private El As New class_Elastic

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub cmdDynamicPricing_Click()

    frmDPDynamicPricingMaintenance.txtFilterBy.Text = grdCnt.RowData(grdCnt.row)
    frmDPDynamicPricingMaintenance.ccbFilterOption.ListIndex = 1
    frmDPDynamicPricingMaintenance.ccbFilterType.ListIndex = 0
    frmDPDynamicPricingMaintenance.Tag = Me.Tag
    frmDPDynamicPricingMaintenance.Show 1
    
End Sub

Private Sub cstmnu_Click(Index As Integer)
Dim txtSQL$, txtDisb$
Dim i As Integer
Dim itemSel As String
Dim delCosts As Boolean
Dim delPrices As Boolean

    If grdCnt.RowData(grdCnt.row) <= 0 And Index <> 4 And Index <> 10 Then Exit Sub
    
    Select Case Index
    Case 0:  'Add Costing
        LoadVBForm frmAddContractCost
        gMODIFY = False
        gCHANGE = False
        frmAddContractCost.Caption = "Add " & frmAddContractCost.Caption & " [" & grdCnt.TextMatrix(grdCnt.row, 1) & "]"
        frmAddContractCost.Tag = grdCnt.RowData(grdCnt.row)   'sets frmAddContractCost.Tag = contract_id
        If Not trvCon.SelectedItem Is Nothing Then
            If IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then
                frmAddContractCost.lstSup.AddItem trvCon.SelectedItem.Parent.Parent.Text    'Copy Supplier
                frmAddContractCost.lstSup.ItemData(frmAddContractCost.lstSup.NewIndex) = Split(trvCon.SelectedItem.Key, "&")(0)
                frmAddContractCost.cmbGuest.Tag = Split(trvCon.SelectedItem.Key, "&")(1)
                frmAddContractCost.cmbRoom.Tag = Split(trvCon.SelectedItem.Key, "&")(2)
                frmAddContractCost.cmbBoard.Tag = Split(trvCon.SelectedItem.Key, "&")(3)
            ElseIf InStr(trvCon.SelectedItem.Key, "sup=") > 0 Then
                If InStr(trvCon.SelectedItem.Key, "guest=") > 0 Then
                    frmAddContractCost.lstSup.AddItem trvCon.SelectedItem.Parent.Text    'Copy Supplier
                    frmAddContractCost.lstSup.ItemData(frmAddContractCost.lstSup.NewIndex) = Right(Split(trvCon.SelectedItem.Key, "&")(0), Len(Split(trvCon.SelectedItem.Key, "&")(0)) - InStr(Split(trvCon.SelectedItem.Key, "&")(0), "="))
                    frmAddContractCost.cmbGuest.Tag = 0
                Else
                    frmAddContractCost.lstSup.AddItem trvCon.SelectedItem.Text    'Copy Supplier
                    frmAddContractCost.lstSup.ItemData(frmAddContractCost.lstSup.NewIndex) = Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "="))
                    frmAddContractCost.cmbGuest.Tag = 0
                End If
                frmAddContractCost.cmbRoom.Tag = 0
                frmAddContractCost.cmbBoard.Tag = 0
            Else
                frmAddContractCost.cmbGuest.Tag = 0
                frmAddContractCost.cmbRoom.Tag = 0
                frmAddContractCost.cmbBoard.Tag = 0
            End If
        Else
            frmAddContractCost.cmbGuest.Tag = 0
            frmAddContractCost.cmbRoom.Tag = 0
            frmAddContractCost.cmbBoard.Tag = 0
        End If
        frmAddContractCost.Show vbModal
        If gCHANGE Then Call grdCnt_Click
        
    Case 1:  ' Delete
        delCosts = False
        delPrices = False

        If trvCon.SelectedItem Is Nothing Then Exit Sub
        
        'Mod# 2456
        'If Not IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then Exit Sub
        
        itemSel = CStr(trvCon.SelectedItem.Parent & " - " & trvCon.SelectedItem.Text)
        
        If MsgBox("Are you sure you want to delete the following COST information: " & itemSel & " ?", vbYesNo + vbQuestion, GetAppTitle) = vbNo Then
            Exit Sub
        Else
            delCosts = True
        End If
        
        If MsgBox("Are you sure you want to delete the following PRICE information: " & itemSel & " ?", vbYesNo, GetAppTitle) = vbNo Then
            delPrices = False
        Else
            delPrices = True
        End If
                
        If delCosts = True Then
            txtSQL$ = "DELETE FROM contract_detail WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
            If IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then
                txtSQL$ = txtSQL$ & " AND supplier_id = " & Split(trvCon.SelectedItem.Key, "&")(0) & " AND guest_config_id = " & Split(trvCon.SelectedItem.Key, "&")(1) & " AND room_type_id = " & Split(trvCon.SelectedItem.Key, "&")(2) & " AND code1 = " & Split(trvCon.SelectedItem.Key, "&")(3) & " AND min_config = " & Split(trvCon.SelectedItem.Key, "&")(4)
            ElseIf InStr(trvCon.SelectedItem.Key, "guest=") > 0 Then
                txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(Split(trvCon.SelectedItem.Key, "&")(0), Len(Split(trvCon.SelectedItem.Key, "&")(0)) - InStr(Split(trvCon.SelectedItem.Key, "&")(0), "=")) & " AND guest_config_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "guest=") - 5)
            ElseIf InStr(trvCon.SelectedItem.Key, "sup=") > 0 Then
                txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "="))
            End If

            If delPrices = True Then
                txtSQL$ = txtSQL$ & "; DELETE FROM contract_price WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
                If IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Split(trvCon.SelectedItem.Key, "&")(0) & " AND guest_config_id = " & Split(trvCon.SelectedItem.Key, "&")(1) & " AND room_type_id = " & Split(trvCon.SelectedItem.Key, "&")(2) & " AND code1 = " & Split(trvCon.SelectedItem.Key, "&")(3) & " AND min_config = " & Split(trvCon.SelectedItem.Key, "&")(4)
                ElseIf InStr(trvCon.SelectedItem.Key, "guest=") > 0 Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(Split(trvCon.SelectedItem.Key, "&")(0), Len(Split(trvCon.SelectedItem.Key, "&")(0)) - InStr(Split(trvCon.SelectedItem.Key, "&")(0), "=")) & " AND guest_config_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "guest=") - 5)
                ElseIf InStr(trvCon.SelectedItem.Key, "sup=") > 0 Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "="))
                End If
            End If
            Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
            trvCon.Nodes.Remove trvCon.SelectedItem.Index
        End If
        
    Case 2:  ' Modify
        If trvCon.SelectedItem Is Nothing Then Exit Sub
        
        If Not IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then Exit Sub
        
        LoadVBForm frmAddContractCost
        gMODIFY = True
        gCHANGE = False
        frmAddContractCost.Caption = "Modify " & frmAddContractCost.Caption & " [" & grdCnt.TextArray(grdCnt.row * grdCnt.Cols + 1) & "]"
        frmAddContractCost.Tag = grdCnt.RowData(grdCnt.row)   'sets frmAddContractCost.Tag = contract_id
        frmAddContractCost.lbl(0).Tag = grdCnt.TextMatrix(grdCnt.row, 9)   'sets lbl(0).tag in frmAddContractCost to status1
        
        frmAddContractCost.lstSup.AddItem trvCon.Nodes(trvCon.SelectedItem.Index).Parent.Parent.Text     'Copy Supplier
        frmAddContractCost.lstSup.ItemData(frmAddContractCost.lstSup.NewIndex) = Split(trvCon.SelectedItem.Key, "&")(0)
        frmAddContractCost.lstSup.Tag = Split(trvCon.SelectedItem.Key, "&")(0)
        frmAddContractCost.lstSup.ListIndex = 0
        frmAddContractCost.cmbGuest.Tag = Split(trvCon.SelectedItem.Key, "&")(1)
        frmAddContractCost.cmbRoom.Tag = Split(trvCon.SelectedItem.Key, "&")(2)
        frmAddContractCost.cmbBoard.Tag = Split(trvCon.SelectedItem.Key, "&")(3)
        frmAddContractCost.txtItem(0).Tag = Split(trvCon.SelectedItem.Key, "&")(4)
        frmAddContractCost.txtItem(1).Tag = Split(trvCon.SelectedItem.Key, "&")(5)
        frmAddContractCost.lstSeason.Tag = lstDetail.ListItems(lstDetail.SelectedItem.Index)
        frmAddContractCost.Show vbModal   'show frmAddContractCost
        If gCHANGE Then
            Call grdCnt_Click
        End If
        
    Case 4:     'Import Contract Cost Batch
        frmContractCostUpload.Show vbModal
        If gCHANGE Then
            Call grdCnt_Click
        End If
        
    Case 6:     'Contract Costs
    
        load frmAddContractCost3
        frmAddContractCost3.Caption = "Contract Costs [" & grdCnt.RowData(grdCnt.row) & "]"
        frmAddContractCost3.Tag = grdCnt.RowData(grdCnt.row)
        frmAddContractCost3.Show vbModal
        Call InitForm(Me)
        Call grdCnt_Click
    
    Case 7:     'Pricing
        If trvCon.SelectedItem Is Nothing Then Exit Sub
        
        If lstDetail.ListItems.count <= 0 Then
            Call MsgBox("You must first Enter Costs before Prices.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
            
        LoadVBForm frmAddContractPrice
        frmAddContractPrice.Tag = Me.Tag
        frmAddContractPrice.tagData = grdCnt.RowData(grdCnt.row)
        If IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then
            frmAddContractPrice.cmbSup.Tag = Split(trvCon.SelectedItem.Key, "&")(0)
            frmAddContractPrice.cmbGuest.Tag = Split(trvCon.SelectedItem.Key, "&")(1)
            frmAddContractPrice.cmb1.Tag = Split(trvCon.SelectedItem.Key, "&")(2)
            frmAddContractPrice.cmb2.Tag = Split(trvCon.SelectedItem.Key, "&")(3)
            frmAddContractPrice.cmbM.Tag = Split(trvCon.SelectedItem.Key, "&")(4)
            If lstPrice.ListItems.count <= 0 Then
                frmAddContractPrice.cmbCur.Tag = gCurr
            Else
                frmAddContractPrice.cmbCur.Tag = mId(lstPrice.SelectedItem.subItems(4), InStr(1, lstPrice.SelectedItem.subItems(4), "(") + 1, 3)
            End If
        End If
        frmAddContractPrice.Show vbModal
        Call InitForm(Me)
        Call grdCnt_Click

    Case 10:     'Import Contract Price Batch
        frmContractPriceUpload.Show vbModal
        If gCHANGE Then
            Call grdCnt_Click
        End If

    Case 12, 13:    'Remove Pricing
        delCosts = False
        delPrices = False

        If trvCon.SelectedItem Is Nothing Then Exit Sub
        
        If Not IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then Exit Sub
        
        itemSel = CStr(trvCon.SelectedItem.Parent & " - " & trvCon.SelectedItem.Text)
        
        If Index = 12 Then
            If MsgBox("Are you sure you want to delete the following PRICE information: " & itemSel & " ?", vbYesNo, GetAppTitle) = vbYes Then
                txtSQL$ = "DELETE FROM contract_price WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
                If IsNumeric(Left(trvCon.SelectedItem.Key, 1)) Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Split(trvCon.SelectedItem.Key, "&")(0) & " AND guest_config_id = " & Split(trvCon.SelectedItem.Key, "&")(1) & " AND room_type_id = " & Split(trvCon.SelectedItem.Key, "&")(2) & " AND code1 = " & Split(trvCon.SelectedItem.Key, "&")(3) & " AND min_config = " & Split(trvCon.SelectedItem.Key, "&")(4)
                    Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
                ElseIf InStr(trvCon.SelectedItem.Key, "guest=") > 0 Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(Split(trvCon.SelectedItem.Key, "&")(0), Len(Split(trvCon.SelectedItem.Key, "&")(0)) - InStr(Split(trvCon.SelectedItem.Key, "&")(0), "=")) & " AND guest_config_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "guest=") - 5)
                    Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
                ElseIf InStr(trvCon.SelectedItem.Key, "sup=") > 0 Then
                    txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "="))
                    Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
                End If
            End If
        End If
        
        If Index = 13 Then
            If MsgBox("Are you sure you want to delete ALL PRICE information in this contract?", vbYesNo, GetAppTitle) = vbYes Then
                txtSQL$ = "DELETE FROM contract_price WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
                Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
            End If
        End If
                    
    End Select
    
End Sub
Private Sub Form_Activate()

    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.flemnu(4).enabled = prvModify
    Me.flemnu(5).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(6).enabled = prvModify
    Me.supmnu(0).enabled = prvModify
    Me.supmnu(2).enabled = prvModify
    Me.cstmnu(0).enabled = prvModify
    Me.cstmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.supmnu(1).enabled = prvDelete
    Me.cstmnu(1).enabled = prvDelete
    Me.optmnu(4).enabled = prvModify
    Me.cstmnu(6).enabled = prvModify
    Me.cstmnu(7).enabled = prvModify
    Me.supmnu(3).enabled = prvModify
    Me.cstmnu(4).enabled = prvModify
    Me.cstmnu(12).enabled = prvDelete
    Me.cstmnu(13).enabled = prvDelete

    
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    mdiOdyssey.WindowState = 0
End Sub
Private Sub Form_Resize()

    'Handles Resizing of form and controls(class_elastic.cls)
    'If Not m_IsLoading Then El.FormResize Me
    
    Call ResizeMe(Me)
    
End Sub
Private Sub lstDetail_DblClick()
    If mnu(3).enabled = True Then
        Call cstmnu_Click(2)
    End If
End Sub
Private Sub lstPrice_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim strName As String
Dim dDate As Date
Dim lngItem As Long

    If Not prvModify Then Exit Sub
    
    'Handle User click on column header
    Select Case ColumnHeader.Index
    Case 3, 4:     'User clicked on Date header
        lstPrice.Sorted = False     'User clicked on the Date header
                                    'Use our sort routine to sort
                                    'by date
        SendMessage lstPrice.hwnd, LVM_SORTITEMS, lstPrice.hwnd, AddressOf CompareDates
        
        'Refresh the ListView before writing the data
        lstPrice.Refresh
        
        'Loop through the items in the List to print them out in
        'sorted order.
        'NOTE: You are looping through the ListView control because when _
        'sorting by date the ListItems collection won't be sorted.
        For lngItem = 0 To lstPrice.ListItems.count - 1
            ListView_GetListItem lngItem, lstPrice.hwnd, strName, dDate
        Next
        If LV_Order = 1 Then
            LV_Order = 2
        Else
            LV_Order = 1
        End If
        
    Case Else
        lstPrice.Sorted = True        'Use default sorting to sort the
        lstPrice.SortKey = 0          'items in the list
        lstPrice.SortKey = ColumnHeader.SubItemIndex
        If lstPrice.SortOrder = lvwAscending Then
            lstPrice.SortOrder = lvwDescending
        Else
            lstPrice.SortOrder = lvwAscending
        End If
        
    End Select
    
End Sub
Private Sub lstPrice_DblClick()
    If mnu(3).enabled = True Then
        If prvModify Then Call cstmnu_Click(7)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim clp$
Dim i As Integer
Dim rval%
Dim txtSQL$
Dim txtSupp$

    Select Case Index
    Case 0:   'add
        gMODIFY = False
        
        LoadVBForm frmAddContract
        frmAddContract.Caption = "Add " & frmAddContract.Caption
        frmAddContract.Show vbModal
        If gCHANGE Then
            Call LoadContract(frmAddContract.Tag, 1)
            grdCnt_Click
            Unload frmAddContract
            Set frmAddContract = Nothing
        End If
        
    Case 1:   'delete
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        txtSQL$ = "SELECT TOP 1 contract_id FROM package_detail_supplier WHERE contract_id = " & Format(grdCnt.RowData(grdCnt.row)) & " AND supplier_id > 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This contract is used in packages.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "SELECT TOP 1 contract_id FROM fit_trip_detail_supplier WHERE contract_id = " & Format(grdCnt.RowData(grdCnt.row))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This contract is used in reservations.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If MsgBox("Are you sure you want to DELETE this Contract [No " & Format(grdCnt.RowData(grdCnt.row)) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        txtSQL$ = "DELETE FROM contract WHERE contract_id = " & Format(grdCnt.RowData(grdCnt.row))   'delete SQL statement for the table contract
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        If grdCnt.Rows = grdCnt.FixedRows + 1 Then
            grdCnt.Rows = grdCnt.FixedRows + 2
        End If
        grdCnt.RemoveItem (grdCnt.row)    'removes the item from grdCnt
        grdCnt.row = 1
        grdCnt_Click
        
    Case 2:   'modify
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        gCHANGE = False
        gMODIFY = True
        LoadVBForm frmAddContract   'loads frmAddContract
        frmAddContract.Caption = "Modify " & frmAddContract.Caption & " [" & Format(grdCnt.Text) & "]"
        frmAddContract.Tag = Format(grdCnt.RowData(grdCnt.row))   'set tag property of frmAddContract to the contract_id
        frmAddContract.Show vbModal    'shows frmAddContract
        If gCHANGE Then
            If gSAVEAS Then
                Call LoadContract(frmAddContract.Tag, 1)
            Else
                For i = 1 To grdCnt.Rows - 1
                    If grdCnt.RowData(i) = Val(frmAddContract.Tag) Then
                        grdCnt.TextMatrix(grdCnt.row, 1) = frmAddContract.Tag
                        grdCnt.TextMatrix(grdCnt.row, 2) = frmAddContract.txtItem(0).Text
                        grdCnt.TextMatrix(grdCnt.row, 3) = frmAddContract.cmbType.Text
                        grdCnt.TextMatrix(grdCnt.row, 4) = frmAddContract.cmbStatus.Text
                        grdCnt.TextMatrix(grdCnt.row, 5) = Format(frmAddContract.dtItem(0).Value, gDateFmt)
                        grdCnt.TextMatrix(grdCnt.row, 6) = frmAddContract.cmbCtry.Text
                        grdCnt.TextMatrix(grdCnt.row, 7) = frmAddContract.cmbCity.Text
                        grdCnt.TextMatrix(grdCnt.row, 8) = frmAddContract.cmbType.ItemData(frmAddContract.cmbType.ListIndex)
                        grdCnt.TextMatrix(grdCnt.row, 9) = frmAddContract.btnsel(0).Tag
                        grdCnt.TextMatrix(grdCnt.row, 10) = Left(frmAddContract.cmbCur.Text, InStr(frmAddContract.cmbCur.Text, "-") - 1)
                        grdCnt.TextMatrix(grdCnt.row, 11) = IIf(frmAddContract.chkExcludeFromCostUpdate = 1, "Yes", "No") ' APP-5002
                        Call grdCnt_Click
                        Exit For
                    End If
                Next i
            End If
            Unload frmAddContract     'unloads frmAddContract
            Set frmAddContract = Nothing
        End If
    
    Case 4:   'Manage itineraries
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        LoadVBForm frmItin1
        frmItin1.Caption = frmItin1.Caption & " [" & Format(grdCnt.RowData(grdCnt.row)) & "]"
        frmItin1.Tag = grdCnt.RowData(grdCnt.row)
        frmItin1.lblContractType.Tag = grdCnt.TextMatrix(grdCnt.row, 8)
        frmItin1.lbl(0).Tag = "C"
        frmItin1.txtTourSeries = 99
        frmItin1.Show vbModal
    
    Case 5:     'notations
        If grdCnt.RowData(grdCnt.row) > 0 Then
            load frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = grdCnt.RowData(grdCnt.row)
            frmNotation.lbl(1).Tag = "C"
            frmNotation.Caption = frmNotation.Caption & " for [Contract #" & grdCnt.RowData(grdCnt.row) & "]"     'Title captions
            frmNotation.Show vbModal
        Else
            load frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = 0
            frmNotation.Show vbModal
        End If
        
    Case 7:     'Rules
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        LoadVBForm frmRule
        frmRule.Caption = frmRule.Caption & " [Contract #" & Format(grdCnt.RowData(grdCnt.row)) & "]"
        frmRule.Tag = Me.Tag
        frmRule.tagData = grdCnt.RowData(grdCnt.row)
        frmRule.lstRule.Tag = "C"
        frmRule.lblDesc.Caption = "Contract: " & grdCnt.TextMatrix(grdCnt.row, 2)
        frmRule.Show vbModal

    Case 9:     'Mass Updates
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub  'check to see if data has been loaded into grdCnt
        
        LoadVBForm frmMassUpdPckgs
        frmMassUpdPckgs.Tag = grdCnt.RowData(grdCnt.row)
        frmMassUpdPckgs.Show vbModal

    End Select
    
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim rcom$
Dim frmTxt$
Dim txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:   ' open
        With cib
            .BoxCaption = "Open Contract"
            .BoxPromptText = "Enter Contract Number:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            saveFindTxt = rcom$
            Call LoadContract(saveFindTxt, 1)
            mnu(4).enabled = False
        End If
    Case 2:   'find
        LoadVBForm frmSearch1
        frmSearch1.Tag = "C"
        frmSearch1.Show vbModal
            
        If Len(frmSearch1.Tag) > 1 Then
            saveFindTxt$ = frmSearch1.Tag
            Call LoadContract(saveFindTxt$, 2)
            mnu(4).enabled = True
            Unload frmSearch1
            Set frmSearch1 = Nothing
        End If
    Case 4:   'import
        LoadVBForm frmConImprt
        If grdCnt.RowData(grdCnt.row) > 0 Then
            If grdCnt.RowData(grdCnt.row) > 0 Then
                txtSQL$ = "SELECT contract_id, contract_id AS id, description FROM contract WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
                Call LoadGrid(frmConImprt.grdAll, txtSQL$, "Id" & vbTab & "Description")
            End If
        End If
        frmConImprt.Show vbModal
        
    Case 5:   'export
        LoadVBForm frmConExprt
        If grdCnt.RowData(grdCnt.row) > 0 Then
            frmConExprt.grdCon.TextMatrix(1, 1) = grdCnt.RowData(grdCnt.row)
            frmConExprt.grdCon.TextMatrix(1, 2) = grdCnt.TextMatrix(grdCnt.row, 2)
            frmConExprt.grdCon.RowData(1) = grdCnt.RowData(grdCnt.row)
            Call ChooseItem(frmConExprt.cmbType, Val(grdCnt.TextMatrix(grdCnt.row, 8)))
        End If
        frmConExprt.Show vbModal
        
    Case 7:   'close
        Unload Me
    
    End Select
    
End Sub
Private Sub Form_Load()
    
    grdCnt.Cols = 12      'sets grdCnt ' APP-5002
    grdCnt.ColWidth(0) = 0
    grdCnt.ColAlignment(1) = flexAlignRightCenter
    grdCnt.ColWidth(1) = 800
    grdCnt.TextArray(1) = "ID #"
    grdCnt.ColAlignment(2) = flexAlignLeftCenter
    grdCnt.ColWidth(2) = 3500
    grdCnt.TextArray(2) = "Contract Name"
    grdCnt.ColWidth(3) = 1200
    grdCnt.TextArray(3) = "Type"
    grdCnt.ColWidth(4) = 1150
    grdCnt.TextArray(4) = "Status"
    grdCnt.ColWidth(5) = 1200
    grdCnt.TextArray(5) = "Start Date"
    grdCnt.ColWidth(6) = 1700
    grdCnt.TextArray(6) = "Country"
    grdCnt.ColWidth(7) = 1700
    grdCnt.TextArray(7) = "City"
    grdCnt.ColWidth(8) = 0
    grdCnt.ColWidth(9) = 0
    grdCnt.ColWidth(10) = 750
    grdCnt.TextArray(10) = "Currency"
    grdCnt.ColWidth(11) = 1100 ' APP-5002
    grdCnt.TextArray(11) = "Exclude Cost" ' APP-5002
    
' 'Exclude Cost'
    grdCnt.row = 1
    grdCnt.col = 1
    
    lstDetail.view = lvwReport
    lstPrice.view = lvwReport
    With lstDetail.ColumnHeaders
        .clear
        .Add , , "Season", 500
        .Add , , "Pax Type", 850
        .Add , , "Share", 600
        .Add , , "Start Date", 1200, lvwColumnRight
        .Add , , "End Date", 1200, lvwColumnRight
        .Add , , "Allot", 850
        .Add , , "Days", 850
        .Add , , "Cost", 1000, lvwColumnRight
        .Add , , "GST", 750, lvwColumnRight
        .Add , , "Tax", 750, lvwColumnRight
        .Add , , "Comments", 1200
        .Add , , "Voucher Comments", 1200
        .Add , , "Voucher", 500
        .Add , , "Wknd Cost", 750, lvwColumnRight
        .Add , , "Wknd GST", 750, lvwColumnRight
        .Add , , "Wknd Tax", 750, lvwColumnRight
        .Add , , "Wknd Days", 750
        ''.Add , , "Free", 750
    End With
    
    lstPrice.ColumnHeaders.clear
    lstPrice.ColumnHeaders.Add , , "", 0
    lstPrice.ColumnHeaders.Add , , "Pax Type", 0
    lstPrice.ColumnHeaders.Add , , "Start Date", 1000, lvwColumnRight
    lstPrice.ColumnHeaders.Add , , "End Date", 1000, lvwColumnRight
    
    'Handles resizing of form and controls(class_elastic.cls)
    m_IsLoading = True
    El.Init Me
    m_IsLoading = False

    Call InitForm(Me)
    
    cmdDynamicPricing.enabled = False
    
End Sub

Private Sub grdCnt_Click()
Dim txtSQL$, lastPromo$
Dim i As Long
Dim j As Long
Dim lastSup As Long
Dim lastGuest As Integer

    trvCon.Nodes.clear
    lstDetail.ListItems.clear
    lstPrice.ListItems.clear
            
    Me.Caption = title
    
    If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub
    Me.Caption = title & " [No " & grdCnt.RowData(grdCnt.row) & "]"
    
    If grdCnt.TextMatrix(grdCnt.row, 9) = "S" Or grdCnt.TextMatrix(grdCnt.row, 9) = "I" Or grdCnt.TextMatrix(grdCnt.row, 9) = "C" Then
        mnu(2).enabled = False
        mnu(3).enabled = False
        cstmnu(12).enabled = False
        cstmnu(13).enabled = False
    Else
        mnu(2).enabled = True
        mnu(3).enabled = True
        cstmnu(12).enabled = True
        cstmnu(13).enabled = True
    End If
    
    trvCon.Nodes.Add , , "sup", "Suppliers", "open"   'Add header node
    
    If grdCnt.TextMatrix(grdCnt.row, 8) <> 9 Then
        Select Case grdCnt.TextMatrix(grdCnt.row, 8)
        Case 1:  'Hotel
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_detail, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.guest_config_id = supplier_guest_config.guest_config_id AND contract_detail.room_type_id = A.id AND A.type = 'HOTEL CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'BOARD ARRANGEMENT' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        Case 2:  'Transfer
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description as room, guest_desc = CASE contract_detail.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_detail, supplier_view, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.room_type_id = A.id AND A.type = 'TRANSFER CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        Case 3:  'Guide
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_detail.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_detail, supplier_view, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.room_type_id = A.id AND A.type = 'GUIDE CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
         Case 4:  'Bus
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_detail.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_detail, supplier_view, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.room_type_id = A.id AND A.type = 'BUS CATEGORY'  AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
         Case 5:  'Misc
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_detail.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_detail, supplier_view, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.room_type_id = A.id AND A.type = 'MISC CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        Case 6:  'Rail Seat
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_detail.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_detail, supplier_view, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.room_type_id = A.id AND A.type = 'RAIL CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
         Case 8:  'F/0
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, guest_desc, room_type_id, code1, min_config, max_config, name AS sup, B.description as code FROM contract_detail, supplier_view, supplier_guest_config, lookup as B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.guest_config_id = supplier_guest_config.guest_config_id AND contract_detail.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        Case 10:  'Cruise
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_detail, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.guest_config_id = supplier_guest_config.guest_config_id AND contract_detail.room_type_id = A.id AND A.type = 'CRUISE CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'BOARD ARRANGEMENT' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        Case 12:  'Rail
            txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_detail, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_detail.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_detail.supplier_id = supplier_view.supplier_id AND contract_detail.guest_config_id = supplier_guest_config.guest_config_id AND contract_detail.room_type_id = A.id AND A.type = 'RAIL CATEGORY' AND contract_detail.code1 = B.id AND B.type = 'MEAL ARRANGEMENT' ORDER BY contract_detail.supplier_id, contract_detail.guest_config_id, room_type_id, code1, min_config"
        End Select
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            lastSup = 0
            lastGuest = 0
            Do Until RECSET(0).EOF
                If lastSup <> RECSET(0)("supplier_id") Then
                    Call trvCon.Nodes.Add("sup", tvwChild, "sup=" & RECSET(0)("supplier_id"), "(" & RECSET(0)("supplier_id") & ") " & Format(RECSET(0)("sup")), "sup")
                    lastGuest = 0
                End If
                If lastGuest <> RECSET(0)("guest_config_id") Then
                    Call trvCon.Nodes.Add("sup=" & RECSET(0)("supplier_id"), tvwChild, "sup=" & RECSET(0)("supplier_id") & "&guest=" & RECSET(0)("guest_config_id"), Format(RECSET(0)("guest_desc")), "guest")
                End If
          
                'Added seventh value in delimited string for node click
                Select Case grdCnt.TextMatrix(grdCnt.row, 8)
                Case 1, 10, 12:
                    Call trvCon.Nodes.Add("sup=" & RECSET(0)("supplier_id") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&", RECSET(0)("room") & "-" & RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Nts"))
                Case 8:
                    Call trvCon.Nodes.Add("sup=" & RECSET(0)("supplier_id") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&", RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Pax"))
                Case Else:
                    Call trvCon.Nodes.Add("sup=" & RECSET(0)("supplier_id") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&", RECSET(0)("room") & "-" & RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Pax"))
                End Select
                
                lastSup = RECSET(0)("supplier_id"): lastGuest = RECSET(0)("guest_config_id")
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
    trvCon.Nodes.Add , , "special", "Special", "open"   'Add header node

    If grdCnt.TextMatrix(grdCnt.row, 8) <> 9 Then
    
        Select Case grdCnt.TextMatrix(grdCnt.row, 8)
    
        ' This will populate the Special Folder with promotions.
        ' may need this SQL
        ' SELECT DISTINCT start_date, end_date, sale_curr, price, wkend_price, min_comm, max_comm FROM contract_price_view WHERE contract_id = " & grdCnt.RowData(grdCnt.Row) & " AND supplier_id = " & Split(Node.key, "&")(0) & " AND guest_config_id = " & Split(Node.key, "&")(1) & " AND room_type_id = " & Split(Node.key, "&")(2) & " AND code1 = " & Split(Node.key, "&")(3) & " AND min_config = " & Split(Node.key, "&")(4) & " AND max_config = " & Split(Node.key, "&")(5) & "AND sale_code = '' ORDER BY start_date, sale_curr
    
        Case 1: 'Hotel
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_price_view, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.sale_code > ' ' AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'HOTEL CATEGORY' AND contract_price_view.code1 = B.id AND B.type = 'BOARD ARRANGEMENT' ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 2: 'Transfer
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_price_view.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_price_view, supplier_view, lookup AS A, lookup AS B WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.sale_code > '' AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' AND contract_price_view.room_type_id = A.id AND A.type = 'TRANSFER CATEGORY' AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 3: 'Guide
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_price_view.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_price_view, supplier_view, lookup AS A, lookup AS B, supplier_guest_config WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.sale_code > '' AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'GUIDE CATEGORY' ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 4: 'Bus
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_price_view.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_price_view, supplier_view, lookup AS A, lookup AS B, supplier_guest_config WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.sale_code > '' AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'BUS CATEGORY'   ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 5: 'Misc
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_price_view.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_price_view, supplier_view, lookup AS A, lookup AS B, supplier_guest_config WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.sale_code > '' AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'MISC CATEGORY'   ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 6: 'Rail Seat
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name AS sup, B.description AS code, A.description AS room, guest_desc = CASE contract_price_view.guest_config_id WHEN 1 THEN 'Per Item' ELSE 'Per Person' END FROM contract_price_view, supplier_view, lookup AS A, lookup AS B, supplier_guest_config WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.sale_code > '' AND contract_price_view.code1 = B.id AND B.type = 'FIT PRICE CATEGORY' AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'RAIL CATEGORY'   ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 8: 'F/O
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, guest_desc, room_type_id, code1, min_config, max_config, name AS sup, B.description as code FROM contract_price_view, supplier_view, supplier_guest_config, lookup as B WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.code1 = B.id AND contract_price_view.sale_code > '' AND B.type = 'FIT PRICE CATEGORY' ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        Case 10:
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_price_view, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND contract_price_view.sale_code > '' AND A.type = 'CRUISE CATEGORY' AND contract_price_view.code1 = B.id AND B.type = 'BOARD ARRANGEMENT' ORDER BY contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config"
        Case 12: 'Rail
            txtSQL$ = "SELECT DISTINCT contract_price_view.supplier_id, contract_price_view.guest_config_id, contract_price_view.sale_code, room_type_id, code1, min_config, max_config, name + ', ' + city_name AS sup, guest_desc, A.description AS room, B.description AS code FROM contract_price_view, supplier_view, supplier_guest_config, lookup AS A, lookup AS B WHERE contract_price_view.contract_id = " & grdCnt.RowData(grdCnt.row) & " AND contract_price_view.supplier_id = supplier_view.supplier_id AND contract_price_view.sale_code > ' ' AND contract_price_view.guest_config_id = supplier_guest_config.guest_config_id AND contract_price_view.room_type_id = A.id AND A.type = 'RAIL CATEGORY' AND contract_price_view.code1 = B.id AND B.type = 'MEAL ARRANGEMENT' ORDER BY contract_price_view.supplier_id, contract_price_view.sale_code, contract_price_view.guest_config_id, room_type_id, code1, min_config"
        End Select

        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            lastSup = 0
            lastGuest = 0
            lastPromo = 0
        
            Do Until RECSET(0).EOF
            If lastPromo <> RECSET(0)("sale_code") Then
                Call trvCon.Nodes.Add("special", tvwChild, "special=" & RECSET(0)("sale_code"), RECSET(0)("sale_code"), "special")
                lastPromo = RECSET(0)("sale_code")
                lastSup = 0
            End If
            If lastSup <> RECSET(0)("supplier_id") Then
            Call trvCon.Nodes.Add("special=" & RECSET(0)("sale_code"), tvwChild, "special=" & RECSET(0)("sale_code") & "&sup=" & RECSET(0)("sup"), "(" & RECSET(0)("supplier_id") & ") " & Format(RECSET(0)("sup")), "sup")
                lastGuest = 0
            End If
            If lastGuest <> RECSET(0)("guest_config_id") Then
                Call trvCon.Nodes.Add("special=" & RECSET(0)("sale_code") & "&sup=" & RECSET(0)("sup"), tvwChild, "special=" & RECSET(0)("sale_code") & "&supplier=" & RECSET(0)("sup") & "&guest=" & RECSET(0)("guest_config_id"), Format(RECSET(0)("guest_desc")), "guest")
            End If
      
            'Added seventh value in delimited string for node click
            Select Case grdCnt.TextMatrix(grdCnt.row, 8)
            Case 1, 10, 12:
                Call trvCon.Nodes.Add("special=" & RECSET(0)("sale_code") & "&supplier=" & RECSET(0)("sup") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&" & RECSET(0)("sale_code"), RECSET(0)("room") & "-" & RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Nts"))
            Case 8:
                Call trvCon.Nodes.Add("special=" & RECSET(0)("sale_code") & "&supplier=" & RECSET(0)("sup") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&" & RECSET(0)("sale_code"), RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Pax"))
            Case Else:
                Call trvCon.Nodes.Add("special=" & RECSET(0)("sale_code") & "&supplier=" & RECSET(0)("sup") & "&guest=" & RECSET(0)("guest_config_id"), tvwChild, RECSET(0)("supplier_id") & "&" & RECSET(0)("guest_config_id") & "&" & RECSET(0)("room_type_id") & "&" & RECSET(0)("code1") & "&" & RECSET(0)("min_config") & "&" & RECSET(0)("max_config") & "&" & RECSET(0)("sale_code"), RECSET(0)("room") & "-" & RECSET(0)("code") & "-" & Format(RECSET(0)("min_config") & "-" & RECSET(0)("max_config") & " Pax"))
            End Select
                
                lastSup = RECSET(0)("supplier_id"): lastGuest = RECSET(0)("guest_config_id")
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
    For i = 1 To trvCon.Nodes.count
        trvCon.Nodes.item(i).Expanded = True
    Next i
    
    For i = 1 To trvCon.Nodes.count
        If IsNumeric(Left(trvCon.Nodes(i).Key, 1)) Then
            trvCon.Nodes.item(i).Selected = True
            Call trvCon_NodeClick(trvCon.Nodes(i))
            Exit For
        End If
    Next i
    
    'LoadVBForm office and department text boxes
    txtSQL$ = "SELECT office_name, department FROM contract LEFT JOIN office ON  contract.office_id = office.office_id LEFT JOIN department on contract.department_id = department.department_id WHERE contract.contract_id = " & grdCnt.RowData(grdCnt.row)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        For i = 0 To 1
            If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                txt(i).Text = RECSET(0).fields(i).Value
            Else
                txt(i).Text = ""
            End If
        Next i
    End If
    
    rptmnu(0).enabled = True
    rptmnu(1).enabled = True
    
    ' Enable or disable the Dynamic Pricing command button if the contract has dynamic pricing

    txtSQL$ = "SELECT top 1 contract_id FROM dp_contract_price_config WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        cmdDynamicPricing.enabled = True
    Else
        cmdDynamicPricing.enabled = False
    End If
    
End Sub
Private Sub grdCnt_DblClick()
    If Len(grdCnt.Text) > 0 Then
        Call optmnu_Click(2)
    Else
        Call flemnu_Click(0)
    End If
End Sub
Private Sub grdCnt_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub LoadContract(ByVal findTxt$, ByVal srch_code As Integer)
Dim searchStr$
Dim txtSQL$, clp$
Dim rcds&

    If Len(findTxt$) = 0 Then Exit Sub
    ' APP-5002
    txtSQL$ = "SELECT contract_id, contract_id AS con_id, description, contract_type, status_text, start_date, country_name, city_name, supplier_code, status1, currency_code, isnull(ExcludeWeeklyCostUpdate, 0) as ExcludeWeeklyCostUpdate FROM contract_view WHERE "
    If srch_code = 1 Then   'searching by number
        txtSQL$ = txtSQL$ & "contract_id = " & findTxt$
    Else    'Search by Text
        txtSQL$ = txtSQL$ & findTxt$
    End If
    ' APP-5002
    clp$ = "ID #" & vbTab & "Contract Name" & vbTab & "Type" & vbTab & "Status" & vbTab & "Start Date" & vbTab & "Country" & vbTab & "City" & vbTab & "" & vbTab & "" & vbTab & "Currency" & vbTab & "Exclude Cost"  'header for grid
    If srtmnu(0).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY description"
    ElseIf srtmnu(1).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY contract_id"
    ElseIf srtmnu(2).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY country_name"
    ElseIf srtmnu(3).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY city_name"
    ElseIf srtmnu(4).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY start_date"
    End If
    Call LoadGrid(grdCnt, txtSQL$, clp$)
    
    ' APP-5002 Start
    For rcds& = 1 To grdCnt.Rows - 1
        grdCnt.TextMatrix(rcds&, 11) = IIf(grdCnt.TextMatrix(rcds&, 11) = "True", "Yes", "No")
    Next rcds&
    ' APP-5002 End
    
    grdCnt.ColAlignment(1) = 1
    grdCnt.row = grdCnt.FixedRows     'Set to first nonfixed row

    'Highlight the first row
    grdCnt.ColSel = 1
    grdCnt.ColSel = 2
    grdCnt.ColSel = 3
    grdCnt.ColSel = 4
    grdCnt.ColSel = 5
    grdCnt.ColSel = 6
    grdCnt.ColSel = 7
    grdCnt.ColSel = 8

    Call grdCnt_Click
    
End Sub
Private Sub lstDetail_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub lstDetail_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim strName As String
Dim dDate As Date
Dim lngItem As Long

    'Handle User click on column header
    Select Case ColumnHeader.Index
    Case 4, 5:      'User clicked on Date header
        lstDetail.Sorted = False     'User clicked on the Date header
                                    'Use our sort routine to sort
                                    'by date
        SendMessage lstDetail.hwnd, LVM_SORTITEMS, lstDetail.hwnd, AddressOf CompareDates
        
        'Refresh the ListView before writing the data
        lstDetail.Refresh
        
        'Loop through the items in the List to print them out in
        'sorted order.
        'NOTE: You are looping through the ListView control because when _
        'sorting by date the ListItems collection won't be sorted.
        For lngItem = 0 To lstDetail.ListItems.count - 1
            ListView_GetListItem lngItem, lstDetail.hwnd, strName, dDate
        Next
        If LV_Order = 1 Then
            LV_Order = 2
        Else
            LV_Order = 1
        End If
        
    Case Else
        lstDetail.Sorted = True        'Use default sorting to sort the
        lstDetail.SortKey = 0          'items in the list
        lstDetail.SortKey = ColumnHeader.SubItemIndex
        If lstDetail.SortOrder = lvwAscending Then
            lstDetail.SortOrder = lvwDescending
        Else
            lstDetail.SortOrder = lvwAscending
        End If
        
    End Select
    
End Sub
Private Sub lstPrice_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)
    
    Select Case Index
    Case 0:
        LoadVBForm frmRpt1
        frmRpt1.Tag = Me.Tag    'sets contract_id to frmRpt1.Tag
        frmRpt1.btnsel(0).Tag = 1   'determines which date type
        frmRpt1.Show vbModal
        
     Case 1:
        frmTxt$ = ""
        frmTxt$ = "{contract_detail.contract_id} = " & grdCnt.RowData(grdCnt.row)
        Select Case grdCnt.TextMatrix(grdCnt.row, 8)    'Case to choose right report
        Case 1:   'Hotel
            rptTitle = "Hotel Contract"
            rptName = gRPTDIR & "contract_hotel.rpt"
        Case 2:   'Transfer
            rptTitle = "Transfer Contract"
            rptName = gRPTDIR & "contract_transfer.rpt"
        Case 3:   'Guide
            rptTitle = "Guide Contract"
            rptName = gRPTDIR & "contract_guide.rpt"
        Case 4:   'Bus
            rptTitle = "Bus Contract"
            rptName = gRPTDIR & "contract_bus.rpt"
        Case 5:   'Miscellaneous
            rptTitle = "Misc. Contract"
            rptName = gRPTDIR & "contract_misc.rpt"
        Case 6:  'Rail contract
            rptTitle = "Rail Contract"
            rptName = gRPTDIR & "contract_rail.rpt"
        Case 8:   'Land contract
            rptTitle = "Land Contract"
            rptName = gRPTDIR & "contract_land.rpt"
        Case 10:  'Cruise contract
            rptTitle = "Cruise Contract"
            rptName = gRPTDIR & "contract_cruise.rpt"
        Case 12:  'Rail contract
            rptTitle = "Rail Contract"
            rptName = gRPTDIR & "contract_rail.rpt"
        Case Else:
            Call MsgBox("Report not ready.", vbExclamation, GetAppTitle)
            Exit Sub
            
        End Select
        
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 3:
        LoadVBForm frmRptCon
        frmRptCon.Caption = "Contract " & frmRptCon.Caption
        frmRptCon.Tag = 0
        frmRptCon.lbl(0).Tag = 0
        If grdCnt.RowData(grdCnt.row) > 0 Then
            frmRptCon.lbl(1).Caption = grdCnt.TextMatrix(grdCnt.row, 2)
            frmRptCon.lbl(1).Tag = grdCnt.RowData(grdCnt.row)
        Else
            frmRptCon.lbl(1).Caption = ""
            frmRptCon.lbl(1).Tag = 0
        End If
        frmRptCon.Show vbModal
     Case 4:    'Contracts with Zero Costs
        frmTxt$ = ""
        rptTitle = "Contracts with Zero Costs"
        rptName = gRPTDIR & "contracts_zero.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
     Case 5:    'Contracts with Estimated Costs
        frmEstCostsRpt.Show vbModal
    End Select
        
End Sub
Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
    
    For i = 0 To 4   'checks the right item in the sort menu
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load travel leaders
    Call LoadContract(saveFindTxt$, 2)
    Call grdCnt_Click
    
End Sub
Private Sub supmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
    
    Select Case Index
    Case 0:  'Add Pricing
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub
        
        LoadVBForm frmAddContractCost
        gMODIFY = False
        gCHANGE = False
        frmAddContractCost.Caption = "Add " & frmAddContractCost.Caption & " [" & grdCnt.TextArray(grdCnt.row * grdCnt.Cols + 1) & "]"
        frmAddContractCost.Tag = grdCnt.RowData(grdCnt.row)   'sets frmAddContractCost.Tag = contract_id
        frmAddContractCost.cmbGuest.Tag = 0
        frmAddContractCost.cmbRoom.Tag = 0
        frmAddContractCost.cmbBoard.Tag = 0
        frmAddContractCost.Show vbModal    'shows frmAddContractCost
        If gCHANGE Then         'if a change has occured Call Sub grdCnt_Click
            Call grdCnt_Click
        End If
        
    Case 1:  ' Delete
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub
        If trvCon.SelectedItem Is Nothing Then Exit Sub
        If InStr(trvCon.SelectedItem.Key, "sup=") <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to delete the following information: " & trvCon.SelectedItem.Text & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
                
        txtSQL$ = "DELETE FROM contract_detail WHERE contract_id = " & grdCnt.RowData(grdCnt.row)
        txtSQL$ = txtSQL$ & " AND supplier_id = " & Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - InStr(trvCon.SelectedItem.Key, "="))
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
        trvCon.Nodes.Remove trvCon.SelectedItem.Index
        
        Call grdCnt_Click
    
    Case 3:     'Replace
        If grdCnt.RowData(grdCnt.row) <= 0 Then Exit Sub
        If trvCon.SelectedItem Is Nothing Then Exit Sub
        If InStr(trvCon.SelectedItem.Key, "g") > 0 Then Exit Sub
        If InStr(trvCon.SelectedItem.Key, "sup=") <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to replace the following supplier: " & trvCon.SelectedItem.Text & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        LoadVBForm frmFindRefSel
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        gCHANGE = False
        frmFindRefSel.Show vbModal
        If gCHANGE = True Then
            txtSQL$ = "UPDATE contract_detail SET supplier_id = " & frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) & " WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Trim(Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - 4))
            txtSQL$ = txtSQL & "; UPDATE contract_price SET supplier_id = " & frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row) & " WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Trim(Right(trvCon.SelectedItem.Key, Len(trvCon.SelectedItem.Key) - 4))
            Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
                
        Call grdCnt_Click
        
    End Select
    
End Sub
Private Sub trvCon_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub
Private Sub trvCon_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Key = "sup" Then
        Node.Image = "close"
    End If
    Call trvCon_NodeClick(Node)
End Sub
Private Sub trvCon_DblClick()
    If mnu(3).enabled = True Then
        Call cstmnu_Click(2)
    End If
End Sub
Private Sub trvCon_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Key = "sup" Then
        Node.Image = "open"
    End If
End Sub
Private Sub trvCon_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        On Error Resume Next
        
        If grdCnt.TextMatrix(grdCnt.row, 9) = "S" Or grdCnt.TextMatrix(grdCnt.row, 9) = "I" Or grdCnt.TextMatrix(grdCnt.row, 9) = "C" Then
            cstmnu(12).enabled = False
            cstmnu(13).enabled = False
        Else
            cstmnu(12).enabled = True
            cstmnu(13).enabled = True
        End If
        
        Set trvCon.SelectedItem = trvCon.HitTest(x, Y)
        If Not trvCon.SelectedItem Is Nothing Then
            Call trvCon_NodeClick(trvCon.SelectedItem)
            If Not trvCon.SelectedItem Is Nothing Then
                If InStr(trvCon.SelectedItem.Key, "sup") > 0 And InStr(trvCon.SelectedItem.Key, "guest=") <= 0 Then
                    'Do Not display this menu for Promotional Items
                    If InStr(trvCon.SelectedItem.Key, "special=") <= 0 Then
                        If prvModify Then PopupMenu mnu(2)
                    End If
                Else
                    PopupMenu mnu(3)
                End If
            End If
        End If
    End If
End Sub
Private Sub trvCon_NodeClick(ByVal Node As MSComctlLib.Node)
Dim txtSQL$
Dim rcds&
Dim i As Integer
Dim j As Integer
Dim lstdte As Date
Dim tmpItem As ListItem
    
    lstDetail.ListItems.clear
    lstPrice.ListItems.clear
    lstDetail.Sorted = False
    
    If IsNumeric(Left(Node.Key, 1)) Then
        cstmnu(2).enabled = True
        
        Select Case Val(grdCnt.TextMatrix(grdCnt.row, 8))
        Case 10, 12:   'Cruise/Rail
            lstDetail.ColumnHeaders(2).width = 1000
            txtSQL$ = "SELECT actual_flag, comments2, voucher, comments, free_code, pool_code, wkend_def, days_of_week, wkend_GST, wkend_tax, wkend_cost, GST_net, tax, cost, end_date, start_date, share_type, season_no, lookup.description AS pax_type FROM contract_detail, lookup WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Split(Node.Key, "&")(0) & " AND guest_config_id = " & Split(Node.Key, "&")(1) & " AND room_type_id = " & Split(Node.Key, "&")(2) & " AND code1 = " & Split(Node.Key, "&")(3) & " AND min_config = " & Split(Node.Key, "&")(4) & " AND max_config = " & Split(Node.Key, "&")(5) & " AND contract_detail.price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY' ORDER BY start_date"
        Case Else:
            lstDetail.ColumnHeaders(2).width = 0
            txtSQL$ = "SELECT actual_flag, comments2, voucher, comments, free_code, pool_code, wkend_def, days_of_week, wkend_GST, wkend_tax, wkend_cost, GST_net, tax, cost, end_date, start_date, share_type, season_no, '' AS pax_type FROM contract_detail_view WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Split(Node.Key, "&")(0) & " AND guest_config_id = " & Split(Node.Key, "&")(1) & " AND room_type_id = " & Split(Node.Key, "&")(2) & " AND code1 = " & Split(Node.Key, "&")(3) & " AND min_config = " & Split(Node.Key, "&")(4) & " AND max_config = " & Split(Node.Key, "&")(5) & " ORDER BY start_date"
        End Select
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            i = 0
            Do Until RECSET(0).EOF
                i = i + 1
                lstDetail.ListItems.Add , , RECSET(0)("season_no")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(1) = RECSET(0)("pax_type")
                If RECSET(0)("share_type") = 1 Then
                    lstDetail.ListItems(lstDetail.ListItems.count).subItems(2) = "Y"
                Else
                    lstDetail.ListItems(lstDetail.ListItems.count).subItems(2) = "N"
                End If
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(3) = Format(RECSET(0)("start_date"), gDateFmt)
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(4) = Format(RECSET(0)("end_date"), gDateFmt)
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(5) = RECSET(0)("pool_code")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(6) = RECSET(0)("days_of_week")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(7) = Format(RECSET(0)("cost"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(8) = Format(RECSET(0)("GST_net"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(9) = Format(RECSET(0)("tax"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(10) = RECSET(0)("comments")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(11) = RECSET(0)("comments2")
                If RECSET(0)("voucher") = 1 Then
                    lstDetail.ListItems(lstDetail.ListItems.count).subItems(12) = "Y"
                Else
                    lstDetail.ListItems(lstDetail.ListItems.count).subItems(12) = "N"
                End If
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(13) = Format(RECSET(0)("wkend_cost"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(14) = Format(RECSET(0)("wkend_GST"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(15) = Format(RECSET(0)("wkend_tax"), "0.00;-0.00")
                lstDetail.ListItems(lstDetail.ListItems.count).subItems(16) = RECSET(0)("wkend_def")
                ''lstDetail.ListItems(lstDetail.ListItems.count).subItems(17) = RECSET(0)("free_code")
                
                Dim rowColor As Integer
                If RECSET(0)("actual_flag") = 0 Then
                    rowColor = vbRed
                Else
                    rowColor = vbBlack
                End If
                lstDetail.ListItems(lstDetail.ListItems.count).ForeColor = rowColor
                Dim k As Integer
                For k = 1 To lstDetail.ListItems(lstDetail.ListItems.count).ListSubItems.count
                   lstDetail.ListItems(lstDetail.ListItems.count).ListSubItems(k).ForeColor = rowColor
                Next
                
                RECSET(0).MoveNext
            Loop
        End If
        
        Select Case Val(grdCnt.TextMatrix(grdCnt.row, 8))
        Case 10, 12:   'Cruise/Rail
            lstPrice.ColumnHeaders(3).width = 1000
            txtSQL$ = "SELECT lookup.description AS pax_type, start_date, end_date, sale_curr, price, wkend_price, min_comm, max_comm, non_commission FROM contract_price, lookup WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Split(Node.Key, "&")(0) & " AND guest_config_id = " & Split(Node.Key, "&")(1) & " AND room_type_id = " & Split(Node.Key, "&")(2) & " AND code1 = " & Split(Node.Key, "&")(3) & " AND min_config = " & Split(Node.Key, "&")(4) & " AND contract_price.price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY' ORDER BY start_date, sale_curr"
        Case Else:
            lstPrice.ColumnHeaders(3).width = 0
            txtSQL$ = "SELECT '' AS pax_type, start_date, end_date, sale_curr, price, wkend_price, min_comm, max_comm, non_commission FROM contract_price WHERE contract_id = " & grdCnt.RowData(grdCnt.row) & " AND supplier_id = " & Split(Node.Key, "&")(0) & " AND guest_config_id = " & Split(Node.Key, "&")(1) & " AND room_type_id = " & Split(Node.Key, "&")(2) & " AND code1 = " & Split(Node.Key, "&")(3) & " AND min_config = " & Split(Node.Key, "&")(4) & " AND sale_code = '" & Split(Node.Key, "&")(6) & "' ORDER BY start_date, sale_curr"
        End Select
        
        lstPrice.ColumnHeaders.clear
        lstPrice.ColumnHeaders.Add , , "", 0
        If Val(grdCnt.TextMatrix(grdCnt.row, 8)) = 10 Or Val(grdCnt.TextMatrix(grdCnt.row, 8)) = 12 Then
            lstPrice.ColumnHeaders.Add , , "Pax Type", 1000
        Else
            lstPrice.ColumnHeaders.Add , , "Pax Type", 0
        End If
        lstPrice.ColumnHeaders.Add , , "Start Date", 1200, lvwColumnRight
        lstPrice.ColumnHeaders.Add , , "End Date", 1200, lvwColumnRight
        
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            i = 0
            j = 6
            Do Until RECSET(0).EOF
                i = i + 1
                Set tmpItem = lstPrice.ListItems.Add(, , "")
                tmpItem.subItems(1) = RECSET(0)("pax_type")
                tmpItem.subItems(2) = Format(RECSET(0)("start_date"), gDateFmt)
                tmpItem.subItems(3) = Format(RECSET(0)("end_date"), gDateFmt)
                    
                If i = 1 Then
                    lstPrice.ColumnHeaders.Add , , "Price", 1200, lvwColumnRight
                    lstPrice.ColumnHeaders.Add , , "Wkend Price", 1200, lvwColumnRight
                    lstPrice.ColumnHeaders.Add , , "Min Comm", 950, lvwColumnRight
                    lstPrice.ColumnHeaders.Add , , "Max Comm", 970, lvwColumnRight
                    lstPrice.ColumnHeaders.Add , , "Non Comm", 970, lvwColumnRight
                End If
                j = 4
                tmpItem.subItems(j) = Format(RECSET(0)("price"), "0.00;-0.00") & "(" & RECSET(0)("sale_curr") & ")"
                j = j + 1
                tmpItem.subItems(j) = Format(RECSET(0)("wkend_price"), "0.00;-0.00") & "(" & RECSET(0)("sale_curr") & ")"
                j = j + 1
                tmpItem.subItems(j) = RECSET(0)("min_comm")
                j = j + 1
                tmpItem.subItems(j) = RECSET(0)("max_comm")
                j = j + 1
                tmpItem.subItems(j) = RECSET(0)("non_commission")
                j = j + 1
                lstdte = RECSET(0)("start_date")
                RECSET(0).MoveNext
            Loop
        End If
    Else
        cstmnu(2).enabled = False
    End If
    
    If lstDetail.ListItems.count > 0 Then
        lstDetail.ListItems(1).Selected = True
        bToggle = True
    End If
    
End Sub
Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index:
    Case 0, 1:  'office or department
        KeyAscii = 0    'do not allow input
    End Select
End Sub
