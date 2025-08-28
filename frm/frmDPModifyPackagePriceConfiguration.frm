VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDPModifyPackagePriceConfiguration 
   Caption         =   "Modify Package Price Configuration"
   ClientHeight    =   9795
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   9795
   ScaleWidth      =   13785
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraEffectiveDate 
      Caption         =   "Effective Date and Time"
      Height          =   975
      Left            =   8280
      TabIndex        =   38
      Top             =   360
      Width           =   5055
      Begin VB.TextBox txtEDTime 
         Height          =   285
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   8
         Text            =   "12:00"
         Top             =   420
         Width           =   1605
      End
      Begin MSComCtl2.DTPicker dtpEffectiveDate 
         Height          =   285
         Left            =   720
         TabIndex        =   7
         Top             =   420
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78970881
         CurrentDate     =   43167
      End
      Begin VB.Label Label18 
         Caption         =   "Date:"
         Height          =   255
         Left            =   240
         TabIndex        =   40
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label7 
         Caption         =   "Time:"
         Height          =   255
         Left            =   2760
         TabIndex        =   39
         Top             =   480
         Width           =   495
      End
   End
   Begin VB.Frame fraDateRange 
      Caption         =   "Date Range"
      Height          =   975
      Left            =   8280
      TabIndex        =   35
      Top             =   1560
      Width           =   5055
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   285
         Left            =   720
         TabIndex        =   9
         Top             =   420
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78970881
         CurrentDate     =   43167
      End
      Begin MSComCtl2.DTPicker dtpEndDate 
         Height          =   285
         Left            =   3240
         TabIndex        =   10
         Top             =   420
         Width           =   1600
         _ExtentX        =   2831
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78970881
         CurrentDate     =   43167
      End
      Begin VB.Label Label8 
         Caption         =   "End:"
         Height          =   255
         Left            =   2760
         TabIndex        =   37
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label9 
         Caption         =   "Start:"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   480
         Width           =   375
      End
   End
   Begin VB.Frame fraPrice 
      Caption         =   "Price Config"
      Height          =   1800
      Left            =   8280
      TabIndex        =   27
      Top             =   2760
      Width           =   5055
      Begin VB.TextBox txtTwin 
         Height          =   285
         Left            =   240
         TabIndex        =   11
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtSingle 
         Height          =   285
         Left            =   1200
         TabIndex        =   12
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtTriple 
         Height          =   285
         Left            =   2160
         TabIndex        =   13
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtChild 
         Height          =   285
         Left            =   3120
         TabIndex        =   14
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtPensioner 
         Height          =   285
         Left            =   4080
         TabIndex        =   15
         Text            =   "0"
         Top             =   600
         Width           =   700
      End
      Begin VB.TextBox txtTwinShare 
         Height          =   285
         Left            =   240
         TabIndex        =   16
         Text            =   "0"
         Top             =   1320
         Width           =   700
      End
      Begin VB.TextBox txtPensionerShare 
         Height          =   285
         Left            =   1200
         TabIndex        =   17
         Text            =   "0"
         Top             =   1320
         Width           =   700
      End
      Begin VB.Label Label10 
         Caption         =   "Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label11 
         Caption         =   "Single"
         Height          =   255
         Left            =   1200
         TabIndex        =   33
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label12 
         Caption         =   "Triple"
         Height          =   255
         Left            =   2160
         TabIndex        =   32
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label13 
         Caption         =   "Child"
         Height          =   255
         Left            =   3120
         TabIndex        =   31
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label14 
         Caption         =   "Pensioner"
         Height          =   255
         Left            =   4080
         TabIndex        =   30
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Share Twin"
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   1080
         Width           =   825
      End
      Begin VB.Label Label4 
         Caption         =   "Share Twin Pens"
         Height          =   255
         Left            =   1200
         TabIndex        =   28
         Top             =   1080
         Width           =   1425
      End
   End
   Begin VB.TextBox txtLoadType 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   0
      Top             =   360
      Width           =   1695
   End
   Begin VB.TextBox txtBatchID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   1
      Top             =   960
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid grdPackagePrices 
      Height          =   3975
      Left            =   360
      TabIndex        =   23
      Top             =   4800
      Width           =   13050
      _ExtentX        =   23019
      _ExtentY        =   7011
      _Version        =   393216
      AllowUserResizing=   1
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   12000
      TabIndex        =   19
      Top             =   9120
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   10560
      TabIndex        =   18
      Top             =   9120
      Width           =   1215
   End
   Begin VB.TextBox txtPackageName 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   5
      Top             =   2760
      Width           =   6225
   End
   Begin VB.TextBox txtCurrency 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   6
      Top             =   3360
      Width           =   975
   End
   Begin VB.TextBox txtConfigType 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   4
      Top             =   2160
      Width           =   2175
   End
   Begin VB.TextBox txtconfigID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label17 
      Alignment       =   1  'Right Justify
      Caption         =   "Load Type:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   405
      Width           =   1095
   End
   Begin VB.Label Label16 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   1005
      Width           =   1095
   End
   Begin VB.Label Label15 
      Caption         =   "Package Prices:"
      Height          =   255
      Left            =   480
      TabIndex        =   24
      Top             =   4440
      Width           =   1935
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency:"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   3420
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Package:"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   2865
      Width           =   1095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Type:"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   2205
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Config ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1605
      Width           =   1095
   End
End
Attribute VB_Name = "frmDPModifyPackagePriceConfiguration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public lFormHeight      As Long
Public lFormWidth       As Long

Dim gPackage_id         As Long
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim sAccess             As String
Dim sPackageID          As String

Private Sub cmdCancel_Click()

    Call Unload(Me)
    
End Sub

Private Sub cmdSave_Click()
Dim txtSQL  As String

    dtpEffectiveDate.Value = Format(dtpEffectiveDate, "DD/MM/YY")

    If dtpEffectiveDate < dateTime.Date Then
        MsgBox "Effective date must be greater than or equal to today's date", vbOKOnly, GetAppTitle
        dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpEffectiveDate > dtpEndDate Then
        MsgBox "Effective date must be less than or equal to end date", vbOKOnly, GetAppTitle
        dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpStartDate > dtpEndDate Then
        MsgBox "Start date must be less than or equal to end date", vbOKOnly, GetAppTitle
        dtpEndDate.SetFocus
        Exit Sub
    End If
    
    If Val(txtTwin.Text) + Val(txtSingle.Text) + Val(txtTriple.Text) + Val(txtChild.Text) + Val(txtPensioner.Text) + Val(txtTwinShare.Text) = 0 Then
        MsgBox "At least one Price Config must be entered", vbOKOnly, GetAppTitle
        txtSingle.SetFocus
        Exit Sub
    End If
    
    txtSQL = "exec dbo.usp_dp_package_updateConfig "
    txtSQL = txtSQL & Val(sPackageID) & ", "
    txtSQL = txtSQL & "'" & FixQuote(Trim(txtConfigTYpe.Text)) & "', "
    txtSQL = txtSQL & Trim(mId(Trim(txtPackageName.Text), 1, InStr(1, Trim(txtPackageName.Text), " - "))) & ", "
    txtSQL = txtSQL & "'" & FixQuote(mId(Trim(txtPackageName.Text), InStr(1, Trim(txtPackageName.Text), " - ") + 3)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEffectiveDate & " " & Trim(txtEDTime.Text))) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpStartDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(dtpEndDate.Value)) & "', "
    txtSQL = txtSQL & "'" & FixQuote(Trim(txtCurrency.Text)) & "', "
    'txtSQL = txtSQL & "''," ' Sale_Code
    txtSQL = txtSQL & Val(Trim(txtTwin.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtSingle.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTriple.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtChild.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensioner.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtTwinShare.Text)) & ", "
    txtSQL = txtSQL & Val(Trim(txtPensionerShare.Text))
             
    If ATTEMPT(0, STOREDPROC, txtSQL, False) < 0 Then
        MsgBox "Update config failed!", vbCritical, GetAppTitle
        Exit Sub
    End If
    MsgBox "Update config completed", vbOKOnly, GetAppTitle
    frmDPDynamicPricingMaintenance.bDataChanged = True
    Unload Me
    
End Sub

Private Sub Form_Activate()

    sAccess = mId(Me.Tag, 1, 3)
    sPackageID = mId(Me.Tag, 4, Len(Me.Tag) - 3)
    
    UnpackPrivTag sAccess, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If

    Call LoadForm

End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    
    ' Setup the grid configuration
    
    With grdPackagePrices
        .Cols = 16
        .FixedCols = 0
        .row = 0
        .RowHeight(0) = 600
        .WordWrap = True
        .col = 0
        .ColWidth(0) = 1000
        .Text = "Departure Date(s)"
        .col = 1
        .ColWidth(1) = 800
        .Text = "Pax Type"
        .col = 2
        .ColWidth(2) = 2000
        .Text = "Guest Config"
        .col = 3
        .ColWidth(3) = 500
        .Text = "Pax Qty"
        .col = 4
        .ColWidth(4) = 500
        .Text = "Land Cost"
        .col = 5
        .ColWidth(5) = 650
        .Text = "Land Markup"
        .col = 6
        .ColWidth(6) = 600
        .Text = "Land Price"
        .col = 7
        .ColWidth(7) = 600
        .Text = "Total Price"
        .col = 8
        .ColWidth(8) = 700
        .Text = "Min Comm Land "
        .col = 9
        .ColWidth(9) = 700
        .Text = "Max Comm Land"
        .col = 10
        .ColWidth(10) = 700
        .Text = "Non Comm Land"
        .col = 11
        .ColWidth(11) = 600
        .Text = "GST Land"
        .col = 12
        .ColWidth(12) = 800
        .Text = "Sell on Web"
        .col = 13
        .ColWidth(13) = 800
        .Text = "Sell on Trade"
        .col = 14
        .ColWidth(14) = 820
        .Text = "Restricted"
        .col = 15
        .ColWidth(15) = 800
        .Text = "Sale Status"

    End With
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub LoadForm()

Dim txtSQL          As String
Dim txtTableName    As String
Dim i               As Integer
    
    txtSQL = "exec dbo.usp_dp_package_fetchConfig " & sPackageID

    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        If Not RECSET(0).EOF Then
            txtLoadType.Text = RECSET(0)("source_action")
            txtBatchID.Text = RECSET(0)("batch_id")
            txtConfigID.Text = sPackageID
            txtConfigTYpe.Text = RECSET(0)("config_type")
            txtPackageName.Text = RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
            txtCurrency.Text = RECSET(0)("sale_curr")
            dtpEffectiveDate.Value = RECSET(0)("effective_date")
            txtEDTime.Text = Format(dtpEffectiveDate.Value, "HH:MM")
            dtpStartDate.Value = RECSET(0)("start_date")
            dtpEndDate.Value = RECSET(0)("end_date")
            txtTwin.Text = RECSET(0)("price_twin")
            txtSingle.Text = RECSET(0)("price_single")
            txtTriple.Text = RECSET(0)("price_triple")
            txtChild = RECSET(0)("price_child")
            txtPensioner.Text = RECSET(0)("price_pens")
            txtTwinShare.Text = RECSET(0)("price_twin_share")
            txtPensionerShare.Text = RECSET(0)("price_pens_share")
            gPackage_id = RECSET(0)("package_id")
            
            If vb6IsNull(RECSET(0)("effective_status")) Then
                cmdSave.enabled = prvModify
                fraEffectiveDate.enabled = True
                fraPrice.enabled = True
            Else
                cmdSave.enabled = False
                fraEffectiveDate.enabled = False
                fraPrice.enabled = False
            End If
            
            ' Stop editing for date range
            dtpStartDate.enabled = False
            dtpEndDate.enabled = False
            
            ' Load grid
            txtSQL = "exec dbo.usp_dp_package_fetchConfigExplode " & sPackageID
            
            ' Clear the grid
            grdPackagePrices.Rows = 2
            grdPackagePrices.row = 1
            
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                With RECSET(0)
                If Not .EOF Then
                    Do Until .EOF
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 0) = RECSET(0)("start_date")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 1) = RECSET(0)("description")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 2) = RECSET(0)("price_desc")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 3) = RECSET(0)("pax_quantity")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 4) = RECSET(0)("cost")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 5) = RECSET(0)("markup")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 6) = RECSET(0)("price")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 7) = 0 ' Have to do
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 8) = RECSET(0)("min_comm")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 9) = RECSET(0)("max_comm")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 10) = RECSET(0)("non_commission")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 11) = RECSET(0)("gst")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 12) = RECSET(0)("Price_consumer_web")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 13) = RECSET(0)("Price_travel_trade")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 14) = RECSET(0)("restricted_price")
                        grdPackagePrices.TextMatrix(grdPackagePrices.Rows - 1, 15) = RECSET(0)("sale_status")
                        grdPackagePrices.AddItem ""
                        
                        .MoveNext
                    Loop
                End If
                End With
            End If
        End If
    End If
    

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

Private Sub txtTwin_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtSingle_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtSingle.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTriple_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTriple.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtChild_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtChild.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtPensioner_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtPensioner.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0
    
End Sub

Private Sub txtTwinShare_KeyPress(KeyAscii As Integer)

    If Not IsNumeric(txtTwin.Text & Chr(KeyAscii)) And Not KeyAscii = 8 Then KeyAscii = 0

End Sub
