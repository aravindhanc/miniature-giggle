VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDPAddContractPriceConfiguration 
   Caption         =   "Add Contract Price Configuration"
   ClientHeight    =   3990
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13725
   LinkTopic       =   "Form1"
   ScaleHeight     =   3990
   ScaleWidth      =   13725
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdContractId 
      Caption         =   "..."
      Height          =   255
      Left            =   7440
      TabIndex        =   5
      Top             =   840
      Width           =   375
   End
   Begin VB.TextBox txtContractName 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2880
      TabIndex        =   4
      Top             =   840
      Width           =   4455
   End
   Begin VB.TextBox txtContractId 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1920
      TabIndex        =   3
      Top             =   840
      Width           =   855
   End
   Begin VB.ComboBox cboCurrency 
      Height          =   315
      Left            =   1920
      TabIndex        =   6
      Top             =   1320
      Width           =   1695
   End
   Begin VB.ComboBox cboConfigType 
      Height          =   315
      Left            =   4800
      TabIndex        =   2
      Top             =   360
      Width           =   3015
   End
   Begin VB.TextBox txtSupplierName 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1920
      TabIndex        =   9
      Top             =   1800
      Width           =   5895
   End
   Begin VB.ComboBox cboCat2 
      Height          =   315
      Left            =   5760
      TabIndex        =   11
      Top             =   2280
      Width           =   2055
   End
   Begin VB.ComboBox cboCat1 
      Height          =   315
      Left            =   1920
      TabIndex        =   10
      Top             =   2280
      Width           =   2055
   End
   Begin VB.ComboBox cboGuestConfig 
      Height          =   315
      Left            =   1920
      TabIndex        =   12
      Top             =   2760
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtMax 
      Height          =   285
      Left            =   7200
      MaxLength       =   3
      TabIndex        =   8
      Text            =   "1"
      Top             =   1320
      Width           =   615
   End
   Begin VB.TextBox txtMin 
      Height          =   285
      Left            =   6240
      MaxLength       =   3
      TabIndex        =   7
      Text            =   "0"
      Top             =   1320
      Width           =   615
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   12120
      TabIndex        =   23
      Top             =   3480
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   10800
      TabIndex        =   22
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Price Config"
      Height          =   975
      Left            =   8280
      TabIndex        =   33
      Top             =   2280
      Width           =   5055
      Begin VB.TextBox txtPensioner 
         Height          =   285
         Left            =   4080
         MaxLength       =   10
         TabIndex        =   21
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtChild 
         Height          =   285
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   20
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtTriple 
         Height          =   285
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   19
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtSingle 
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   18
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtTwin 
         Height          =   285
         Left            =   240
         MaxLength       =   10
         TabIndex        =   17
         Text            =   "0"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label14 
         Caption         =   "Pensioner"
         Height          =   255
         Left            =   4080
         TabIndex        =   38
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label13 
         Caption         =   "Child"
         Height          =   255
         Left            =   3120
         TabIndex        =   37
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label12 
         Caption         =   "Triple"
         Height          =   255
         Left            =   2160
         TabIndex        =   36
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label11 
         Caption         =   "Single"
         Height          =   255
         Left            =   1200
         TabIndex        =   35
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label10 
         Caption         =   "Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Date Range"
      Height          =   975
      Left            =   8280
      TabIndex        =   30
      Top             =   1200
      Width           =   5055
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   285
         Left            =   720
         TabIndex        =   15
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
         TabIndex        =   16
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
         TabIndex        =   32
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label8 
         Caption         =   "End:"
         Height          =   255
         Left            =   2520
         TabIndex        =   31
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Effective Date and Time"
      Height          =   975
      Left            =   8280
      TabIndex        =   27
      Top             =   120
      Width           =   5055
      Begin VB.TextBox txtEDTime 
         Height          =   285
         Left            =   3120
         MaxLength       =   5
         TabIndex        =   14
         Text            =   "12:00"
         Top             =   300
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtpEffectiveDate 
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
      Begin VB.Label Label7 
         Caption         =   "Time:"
         Height          =   255
         Left            =   2520
         TabIndex        =   29
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label6 
         Caption         =   "Date:"
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.TextBox txtconfigID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "AUTO"
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Label18 
      Caption         =   "Category 2:"
      Height          =   255
      Left            =   4800
      TabIndex        =   44
      Top             =   2280
      Width           =   855
   End
   Begin VB.Label Label17 
      Caption         =   "Category 1:"
      Height          =   255
      Left            =   480
      TabIndex        =   43
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Label Label16 
      Caption         =   "Guest Config:"
      Height          =   255
      Left            =   480
      TabIndex        =   42
      Top             =   2760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label15 
      Caption         =   "Supplier:"
      Height          =   255
      Left            =   480
      TabIndex        =   41
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "-"
      Height          =   255
      Left            =   6960
      TabIndex        =   40
      Top             =   1320
      Width           =   135
   End
   Begin VB.Label Label3 
      Caption         =   "Min/Max Nights:"
      Height          =   255
      Left            =   4800
      TabIndex        =   39
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Currency:"
      Height          =   255
      Left            =   480
      TabIndex        =   26
      Top             =   1380
      Width           =   975
   End
   Begin VB.Label lblPackageID 
      Caption         =   "Contract:"
      Height          =   255
      Left            =   480
      TabIndex        =   25
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Config Type:"
      Height          =   255
      Left            =   3840
      TabIndex        =   24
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
Attribute VB_Name = "frmDPAddContractPriceConfiguration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public lFormHeight             As Long
Public lFormWidth              As Long
Dim gSupplier_id               As Long
Dim CMD1                       As ADODB.Command

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdContractId_Click()
    LoadVBForm frmAddLay2
    gCHANGEITEM = False
    frmAddLay2.Show vbModal
    If gCHANGEITEM Then
        txtContractID.Text = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
        txtContractName.Text = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
        
        ' Load the currencies
        txtSQL$ = "usp_dp_get_dropdownlist 'C', 'sale_curr', " & txtContractID.Text
        Call LoadBox_wText(cboCurrency, txtSQL$, 0, "")
        
        ' Load the cat1
        txtSQL$ = "usp_dp_get_dropdownlist 'C', 'category_1', " & txtContractID.Text
        Call LoadBox_wText(cboCat1, txtSQL$, 0, "")
        
        ' Load the cat2
        txtSQL$ = "usp_dp_get_dropdownlist 'C', 'category_2', " & txtContractID.Text
        Call LoadBox_wText(cboCat2, txtSQL$, 0, "")
        
        ' Load the guest config
        txtSQL$ = "usp_dp_get_dropdownlist 'C', 'guest_config', " & txtContractID.Text
        Call LoadBox_wText(cboGuestConfig, txtSQL$, 0, "")
        
        ' Set the contract supplier
        txtSQL = "SELECT DISTINCT contract_detail.supplier_id, name + ' ' + city_name as SupplierName FROM contract_detail, supplier_view WHERE contract_detail.supplier_id = supplier_view.supplier_id AND contract_id = " & Trim(txtContractID.Text)
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            txtSupplierName.Text = RECSET(0)("SupplierName")
            gSupplier_id = RECSET(0)("Supplier_ID")
        Else
            txtSupplierName.Text = "Invalid Supplier"
            gSupplier_id = 0
        End If
    End If
    
    Unload frmAddLay2
    Set frmAddLay2 = Nothing
End Sub

Private Sub cmdSave_Click()
Dim txtSQL  As String

    dtpEffectiveDate.Value = Format(dtpEffectiveDate, "DD/MM/YY")
    
    If cboConfigType.ListIndex < 1 Then
        MsgBox "Invalid Config Type", vbOKOnly, GetAppTitle
        cboConfigType.SetFocus
        Exit Sub
    End If
    
    If txtContractID.Text = "" Then
        MsgBox "Invalid Contract ID", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    If cboCurrency.ListIndex < 1 Then
        MsgBox "Invalid Currency", vbOKOnly, GetAppTitle
        cboCurrency.SetFocus
        Exit Sub
    End If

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
    
    If Val(txtMin) > Val(txtMax) Then
        MsgBox "Minimum nights must not be greater Maximum nights", vbOKOnly, GetAppTitle
        txtMin.SetFocus
        Exit Sub
    End If
    
    If Val(txtMin) > 98 Then
        MsgBox "Minimum nights must not be greater than 98", vbOKOnly, GetAppTitle
        txtMin.SetFocus
        Exit Sub
    End If
    
    If Val(txtMax) < 1 Then
        MsgBox "Maximum nights must be greater than zero", vbOKOnly, GetAppTitle
        txtMin.SetFocus
        Exit Sub
    End If
    
    If cboCat1.ListIndex < 1 Then
        MsgBox "You must select a Category 1 value", vbOKOnly, GetAppTitle
        cboCat1.SetFocus
        Exit Sub
    End If
    
    If cboCat2.ListIndex < 1 Then
        MsgBox "You must select a Category 2 value", vbOKOnly, GetAppTitle
        cboCat2.SetFocus
        Exit Sub
    End If
    
    If Val(txtTwin.Text) + Val(txtSingle.Text) + Val(txtTriple.Text) + Val(txtChild.Text) + Val(txtPensioner.Text) = 0 Then
        MsgBox "At least one Price Config must be entered", vbOKOnly, GetAppTitle
        txtSingle.SetFocus
        Exit Sub
    End If
    
    txtSQL = "exec dbo.usp_dp_contract_insertConfig "
    txtSQL = txtSQL & "'" & FixQuote(Trim(cboConfigType.Text)) & "', "
    txtSQL = txtSQL & Trim(txtContractID.Text) & ", "
    txtSQL = txtSQL & "'" & FixQuote(Trim(txtContractName.Text)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEffectiveDate & " " & Trim(txtEDTime.Text))) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpStartDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEndDate.Value)) & "', "
    txtSQL = txtSQL & "''," ' Sale_Code
    txtSQL = txtSQL & "'" & FixQuote(Trim(cboCurrency.Text)) & "', "
    txtSQL = txtSQL & Val(Trim(txtTwin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtSingle.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTriple.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtChild.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensioner.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtMin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtMax.Text)) & ", "
    txtSQL = txtSQL & cboCat2.ItemData(cboCat2.ListIndex) & ", "
    txtSQL = txtSQL & cboCat1.ItemData(cboCat1.ListIndex) & ", "
    txtSQL = txtSQL & gSupplier_id

    If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
        MsgBox "Save process failed!", vbCritical, GetAppTitle
        Exit Sub
    End If
    MsgBox "Save process completed", vbOKOnly, GetAppTitle
            
    frmDPDynamicPricingMaintenance.bDataChanged = True
    
    Unload Me
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Call InitForm(Me)
    
    ' Load the config types
    txtSQL$ = "usp_dp_get_dropdownlist 'C', 'config_type', 0"
    Call LoadBox_wText(cboConfigType, txtSQL$, 0, "")
 
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub


Private Sub txtChild_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtChild.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub


Private Sub txtEDTime_KeyPress(KeyAscii As Integer)
Dim i As Integer
    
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

Private Sub txtMax_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtMax.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtMin_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtMin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtPensioner_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtPensioner.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtSingle_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtSingle.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTriple_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTriple.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTwin_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub
