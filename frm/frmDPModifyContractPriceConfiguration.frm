VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDPModifyContractPriceConfiguration 
   Caption         =   "Modify Contract Price Configuration"
   ClientHeight    =   8295
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13725
   LinkTopic       =   "Form1"
   ScaleHeight     =   8295
   ScaleWidth      =   13725
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSupplier 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1800
      TabIndex        =   7
      Top             =   2040
      Width           =   6015
   End
   Begin VB.ComboBox cboGuestConfig 
      Height          =   315
      Left            =   1800
      TabIndex        =   10
      Top             =   3000
      Width           =   2055
   End
   Begin VB.ComboBox cboCat1 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1800
      TabIndex        =   8
      Top             =   2520
      Width           =   2055
   End
   Begin VB.ComboBox cboCat2 
      Enabled         =   0   'False
      Height          =   315
      Left            =   5760
      TabIndex        =   9
      Top             =   2520
      Width           =   2055
   End
   Begin VB.TextBox txtMin 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6240
      MaxLength       =   3
      TabIndex        =   5
      Text            =   "0"
      Top             =   1560
      Width           =   615
   End
   Begin VB.TextBox txtMax 
      Enabled         =   0   'False
      Height          =   285
      Left            =   7200
      MaxLength       =   3
      TabIndex        =   6
      Text            =   "1"
      Top             =   1560
      Width           =   615
   End
   Begin MSFlexGridLib.MSFlexGrid grdPackagePrices 
      Height          =   4215
      Left            =   480
      TabIndex        =   38
      Top             =   3480
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   7435
      _Version        =   393216
      AllowUserResizing=   1
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   12120
      TabIndex        =   21
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   10800
      TabIndex        =   20
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Frame fraPrice 
      Caption         =   "Price Config"
      Height          =   975
      Left            =   8280
      TabIndex        =   32
      Top             =   2280
      Width           =   5055
      Begin VB.TextBox txtPensioner 
         Height          =   285
         Left            =   4080
         MaxLength       =   10
         TabIndex        =   19
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtChild 
         Height          =   285
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   18
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtTriple 
         Height          =   285
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   17
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtSingle 
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   16
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtTwin 
         Height          =   285
         Left            =   240
         MaxLength       =   10
         TabIndex        =   15
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label14 
         Caption         =   "Pensioner"
         Height          =   255
         Left            =   4080
         TabIndex        =   37
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label13 
         Caption         =   "Child"
         Height          =   255
         Left            =   3120
         TabIndex        =   36
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label12 
         Caption         =   "Triple"
         Height          =   255
         Left            =   2160
         TabIndex        =   35
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label11 
         Caption         =   "Single"
         Height          =   255
         Left            =   1200
         TabIndex        =   34
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label10 
         Caption         =   "Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   33
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame fraDateRange 
      Caption         =   "Date Range"
      Height          =   975
      Left            =   8280
      TabIndex        =   29
      Top             =   1200
      Width           =   5055
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   285
         Left            =   720
         TabIndex        =   13
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79364097
         CurrentDate     =   43167
      End
      Begin MSComCtl2.DTPicker dtpEndDate 
         Height          =   285
         Left            =   3120
         TabIndex        =   14
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79364097
         CurrentDate     =   43167
      End
      Begin VB.Label Label9 
         Caption         =   "Start:"
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label8 
         Caption         =   "End:"
         Height          =   255
         Left            =   2640
         TabIndex        =   30
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame fraEffectiveDate 
      Caption         =   "Effective Date and Time"
      Height          =   975
      Left            =   8280
      TabIndex        =   26
      Top             =   120
      Width           =   5055
      Begin VB.TextBox txtEDTime 
         Height          =   285
         Left            =   3120
         MaxLength       =   5
         TabIndex        =   12
         Text            =   "00:00"
         Top             =   300
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtpEffectiveDate 
         Height          =   285
         Left            =   720
         TabIndex        =   11
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   79364097
         CurrentDate     =   43167
      End
      Begin VB.Label Label7 
         Caption         =   "Time:"
         Height          =   255
         Left            =   2520
         TabIndex        =   28
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label6 
         Caption         =   "Date:"
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.TextBox txtContractName 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1800
      TabIndex        =   3
      Top             =   960
      Width           =   6015
   End
   Begin VB.TextBox txtCurrency 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1800
      TabIndex        =   4
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtContractID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   9840
      TabIndex        =   25
      Top             =   7800
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtConfigTYpe 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5160
      TabIndex        =   2
      Top             =   360
      Width           =   2655
   End
   Begin VB.TextBox txtconfigID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Label21 
      Caption         =   "Supplier:"
      Height          =   255
      Left            =   480
      TabIndex        =   44
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label19 
      Caption         =   "Category 1:"
      Height          =   255
      Left            =   480
      TabIndex        =   43
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label18 
      Caption         =   "Category 2:"
      Height          =   255
      Left            =   4680
      TabIndex        =   42
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label Label17 
      Caption         =   "Min/Max Nights:"
      Height          =   255
      Left            =   4800
      TabIndex        =   41
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label16 
      Caption         =   "-"
      Height          =   255
      Left            =   6960
      TabIndex        =   40
      Top             =   1560
      Width           =   135
   End
   Begin VB.Label Label15 
      Caption         =   "Contract Prices:"
      Height          =   255
      Left            =   480
      TabIndex        =   39
      Top             =   3000
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "Currency:"
      Height          =   255
      Left            =   480
      TabIndex        =   24
      Top             =   1620
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Contract:"
      Height          =   255
      Left            =   480
      TabIndex        =   23
      Top             =   945
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Config Type:"
      Height          =   255
      Left            =   4080
      TabIndex        =   22
      Top             =   405
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Config ID:"
      Height          =   255
      Left            =   480
      TabIndex        =   0
      Top             =   400
      Width           =   855
   End
End
Attribute VB_Name = "frmDPModifyContractPriceConfiguration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public lFormHeight             As Long
Public lFormWidth              As Long
Dim gSupplier_id               As Long
Dim gContract_id               As Long
Dim bLoading                   As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim sAccess             As String
Dim sContractID         As String


Private Sub cboGuestConfig_Click()

    If Not bLoading Then
        Call LoadGrid
    End If
    
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdSave_Click()

Dim txtSQL  As String

    dtpEffectiveDate.Value = Format(dtpEffectiveDate, "DD/MM/YY")

    If dtpEffectiveDate >= dtpEndDate Then
        MsgBox "Effictive date must be less than End date", vbOKOnly, GetAppTitle
        dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpEndDate < dtpStartDate Then
        MsgBox "End date is less than Start date", vbOKOnly, GetAppTitle
        dtpEndDate.SetFocus
        Exit Sub
    End If
    
    txtSQL = "exec dbo.usp_dp_contract_updateConfig "
    txtSQL = txtSQL & Val(sContractID) & ", "
    txtSQL = txtSQL & "'" & FixQuote(Trim(txtConfigTYpe.Text)) & "', "
    txtSQL = txtSQL & mId(Trim(txtContractName.Text), 1, InStr(1, Trim(txtContractName.Text), " - ")) & ", "
    txtSQL = txtSQL & "'" & FixQuote(mId(Trim(txtContractName.Text), InStr(1, Trim(txtContractName.Text), " - ") + 3)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEffectiveDate & " " & Trim(txtEDTime.Text))) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpStartDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEndDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(txtCurrency.Text)) & "', "
    txtSQL = txtSQL & Val(Trim(txtTwin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtSingle.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTriple.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtChild.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensioner.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtMin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtMax.Text)) & ", "
    If cboCat2.ListIndex <> -1 Then
        txtSQL = txtSQL & cboCat2.ItemData(cboCat2.ListIndex) & ", "
    Else
        txtSQL = txtSQL & "0, "
    End If
    If cboCat1.ListIndex <> -1 Then
        txtSQL = txtSQL & cboCat1.ItemData(cboCat1.ListIndex) & ", "
    Else
        txtSQL = txtSQL & "0, "
    End If
    txtSQL = txtSQL & gSupplier_id
             
    If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
        MsgBox "Update process failed!", vbCritical, GetAppTitle
        Exit Sub
    End If
    MsgBox "Update process completed", vbOKOnly, GetAppTitle
    frmDPDynamicPricingMaintenance.bDataChanged = True
    Unload Me
    
End Sub

Private Sub Form_Activate()

    sAccess = mId(Me.Tag, 1, 3)
    sContractID = mId(Me.Tag, 4, Len(Me.Tag) - 3)
    
    UnpackPrivTag sAccess, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    LoadForm


End Sub

Private Sub Form_Load()
Dim txtSQL  As String
    
    Call InitForm(Me)
        
    ' Setup the grid configuration
    With grdPackagePrices
        .Cols = 18
        .FixedCols = 0
        .row = 0
        .RowHeight(0) = 600
        .WordWrap = True
        .col = 0
        .ColWidth(0) = 1000
        .Text = "Start Date"
        .col = 1
        .ColWidth(1) = 1000
        .Text = "End Date"
        .col = 2
        .ColWidth(2) = 800
        .Text = "Pax Type"
        .col = 3
        .ColWidth(3) = 2000
        .Text = "Guest Config"
        .col = 4
        .ColWidth(4) = 850
        .Text = "Exchange"
        .col = 5
        .ColWidth(5) = 700
        .Text = "Land Markup"
        .col = 6
        .ColWidth(6) = 600
        .Text = "Cost"
        .col = 7
        .ColWidth(7) = 700
        .Text = "Price"
        .col = 8
        .ColWidth(8) = 700
        .Text = "Non Comm"
        .col = 9
        .ColWidth(9) = 700
        .Text = "Min Comm"
        .col = 10
        .ColWidth(10) = 600
        .Text = "Max Comm"
        .col = 11
        .ColWidth(11) = 800
        .Text = "GST"
        .col = 12
        .ColWidth(12) = 800
        .Text = "Wend Cost"
        .col = 13
        .ColWidth(13) = 820
        .Text = "Wend Price"
        .col = 14
        .ColWidth(14) = 800
        .Text = "Wend Non Comm"
        .col = 15
        .ColWidth(15) = 800
        .Text = "Wend GST"
        .col = 16
        .ColWidth(16) = 800
        .Text = "Extend Price"
        .col = 17
        .ColWidth(17) = 800
        .Text = "Extend GST"
    End With
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub LoadForm()

Dim txtSQL          As String
Dim txtTableName    As String
Dim i               As Integer
    
    bLoading = True
    
    txtSQL = "select pc.*, c.description from dp_contract_price_config pc join contract c on pc.contract_id = c.contract_id where pc.config_id = " & sContractID

    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        If Not RECSET(0).EOF Then
            txtConfigID.Text = sContractID
            txtConfigTYpe.Text = RECSET(0)("config_type")
            txtContractName.Text = RECSET(0)("contract_id") & " - " & RECSET(0)("description")
            txtCurrency.Text = RECSET(0)("sale_curr")
            dtpEffectiveDate.Value = RECSET(0)("effective_date")
            txtEDTime.Text = Format(dtpEffectiveDate.Value, "HH:MM")
            dtpStartDate.Value = RECSET(0)("start_date")
            dtpEndDate.Value = RECSET(0)("end_date")
            txtTwin.Text = RECSET(0)("price1")
            txtSingle.Text = RECSET(0)("price2")
            txtTriple.Text = RECSET(0)("price3")
            txtChild = RECSET(0)("price4")
            txtPensioner.Text = RECSET(0)("price5")
            txtMin.Text = RECSET(0)("min_comm")
            txtMax.Text = RECSET(0)("max_comm")
            gContract_id = RECSET(0)("contract_id")
            
            If vb6IsNull(RECSET(0)("effective_status")) Then
                cmdSave.enabled = prvModify
                fraEffectiveDate.enabled = True
                fraDateRange.enabled = True
                fraPrice.enabled = True
            Else
                cmdSave.enabled = False
                fraEffectiveDate.enabled = False
                fraDateRange.enabled = False
                fraPrice.enabled = False
            End If
            
            ' Load the cat1
            txtSQL = "usp_dp_get_dropdownlist 'C', 'category_1', " & gContract_id
            Call LoadBox_wText(cboCat1, txtSQL$, 0, "")
            
            For i = 0 To cboCat1.ListCount - 1
                'cboCat1.ListIndex = i
                If cboCat1.ItemData(i) = RECSET(0)("room_type_id") Then
                    cboCat1.ListIndex = i
                    Exit For
                End If
            Next i
            
            ' Load the cat2
            txtSQL = "usp_dp_get_dropdownlist 'C', 'category_2', " & gContract_id
            Call LoadBox_wText(cboCat2, txtSQL$, 0, "")
            
            For i = 0 To cboCat2.ListCount - 1
                'cboCat2.ListIndex = i
                If cboCat2.ItemData(i) = RECSET(0)("code1") Then
                    cboCat2.ListIndex = i
                    Exit For
                End If
            Next i
            
            ' Load the guest config
            txtSQL = "usp_dp_get_dropdownlist 'C', 'guest_config', " & gContract_id
            Call LoadBox_wText(cboGuestConfig, txtSQL$, 0, vALL)
            
            txtSQL = "SELECT DISTINCT contract_detail.supplier_id, name + ' ' + city_name as SupplierName, contract_detail.supplier_id FROM contract_detail, supplier_view WHERE contract_detail.supplier_id = supplier_view.supplier_id AND contract_id = " & mId(Trim(txtContractName.Text), 1, InStr(1, Trim(txtContractName.Text), " - "))
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                txtSupplier.Text = RECSET(0)("Supplier_id") & " - " & RECSET(0)("SupplierName")
                gSupplier_id = RECSET(0)("Supplier_id")
            Else
                txtSupplier.Text = "Invalid Supplier"
                gSupplier_id = 0
            End If
            
            ' Load grid
            
            Call LoadGrid
        End If
    End If
    
    bLoading = False
    
End Sub

Private Sub LoadGrid()

    Dim txtSQL  As String
    
'    txtSQL = "SELECT price_desc, start_date, end_date, lookup.description, exchange, markup, CONVERT(money, 0) as cost, price, non_commission, min_comm, max_comm, GST, CONVERT(money,0) as wkend_cost, wkend_price, wkend_non_comm, wkend_GST, extend_price, extend_GST, guest_config_id, price_desc "
'    txtSQL = txtSQL & " FROM dp_contract_price, lookup "
'    txtSQL = txtSQL & " WHERE contract_id = " & gContract_id & " AND supplier_id = " & gSupplier_id & " AND  price_desc = lookup.id AND lookup.type = 'FIT PRICE CATEGORY'"
                  
    txtSQL = "SELECT cp.price_desc, cp.start_date, cp.end_date, lookup.description, cp.exchange, cp.markup, CONVERT(money, 0) as cost, cp.price, cp.non_commission, cp.min_comm, cp.max_comm, cp.GST, CONVERT(money,0) as wkend_cost, cp.wkend_price, cp.wkend_non_comm, cp.wkend_GST, cp.extend_price, cp.extend_GST, cp.guest_config_id, ppcg.price_desc "
    txtSQL = txtSQL & "FROM dp_contract_price cp "
    txtSQL = txtSQL & "join lookup on lookup.type = 'FIT PRICE CATEGORY' and cp.price_desc = lookup.id "
    txtSQL = txtSQL & "join package_price_config_guest ppcg on ppcg.guest_config_id = cp.guest_config_id and ppcg.ref_config = 'EXT' "
    txtSQL = txtSQL & "WHERE contract_id = " & gContract_id & " AND supplier_id = " & gSupplier_id & " and cp.config_action = 1 and "
    txtSQL = txtSQL & " cp.start_date >= '" & dtpStartDate.Value & "' and cp.end_date <= '" & dtpEndDate & "' "
    If cboGuestConfig.ListIndex <> 0 Then
        txtSQL = txtSQL & " and ppcg.guest_config_id = " & cboGuestConfig.ItemData(cboGuestConfig.ListIndex)
    End If
                  
    ' Clear the grid
    grdPackagePrices.Rows = 2
    grdPackagePrices.row = 1

    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        With RECSET(0)
        If Not .EOF Then
            Do Until .EOF
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 0) = RECSET(0)("start_date")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 1) = RECSET(0)("end_date")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 2) = RECSET(0)("description")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 3) = RECSET(0)("price_desc")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 4) = RECSET(0)("exchange")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 5) = RECSET(0)("markup")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 6) = RECSET(0)("cost")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 7) = RECSET(0)("price")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 8) = RECSET(0)("non_commission")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 9) = RECSET(0)("min_comm")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 10) = RECSET(0)("max_comm")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 11) = RECSET(0)("gst")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 12) = RECSET(0)("wkend_cost")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 13) = RECSET(0)("wkend_price")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 14) = RECSET(0)("wkend_non_comm")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 15) = RECSET(0)("wkend_GST")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 16) = RECSET(0)("extend_price")
                grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 17) = RECSET(0)("extend_gst")
                grdPackagePrices.AddItem ""
                .MoveNext
            Loop
        End If
        End With
    End If

End Sub

Private Sub txtChild_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtChild.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0

End Sub

Private Sub txtEDTime_KeyPress(KeyAscii As Integer)

    Dim i   As Integer
    
    Select Case KeyAscii
        Case 8, 58, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
        Case Else
            KeyAscii = 0
    End Select
    
    If KeyAscii = 58 And InStr(1, txtEDTime.Text, ":") > 0 Then
        KeyAscii = 0
    End If
        
End Sub

Private Sub txtEDTime_LostFocus()

    Dim iHH As Integer
    Dim iMM As Integer
    
    If Trim$(txtEDTime.Text) <> "" Then
        If Len(Trim$(txtEDTime.Text)) <> 5 Then
            MsgBox "Time must be blank or in the format HH:MM", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        iHH = Val(mId(txtEDTime.Text, 1, 2))
        iMM = Val(mId(txtEDTime.Text, 4, 2))
        If iHH > 23 Then
            MsgBox "Invalid Hour value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        If iMM > 59 Then
            MsgBox "Invalid Minute value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
    End If
    
End Sub

Private Sub txtPensioner_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtPensioner.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtSingle_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtSingle.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTriple_Change()

    If Not IsNumeric(txtTriple.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTwin_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub
