VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptBal 
   Caption         =   "Balance Due Report"
   ClientHeight    =   5850
   ClientLeft      =   2190
   ClientTop       =   1095
   ClientWidth     =   9195
   Icon            =   "frmRptBal.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5850
   ScaleWidth      =   9195
   Begin VB.Frame frameTabs 
      Caption         =   "0"
      Height          =   3495
      Index           =   0
      Left            =   600
      TabIndex        =   1
      Top             =   240
      Width           =   8535
      Begin VB.Frame fraStatus 
         Caption         =   "Status"
         Height          =   2175
         Left            =   6480
         TabIndex        =   30
         Top             =   240
         Width           =   1935
         Begin VB.ListBox lstStatus 
            Height          =   1410
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   32
            Top             =   240
            Width           =   1695
         End
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   31
            Tag             =   "U"
            Top             =   1680
            Width           =   1695
         End
      End
      Begin VB.Frame fraDT 
         Caption         =   "Date Type"
         Height          =   975
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   3975
         Begin VB.OptionButton optDT 
            Caption         =   "Leave Country"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   25
            Top             =   600
            Width           =   1455
         End
         Begin VB.OptionButton optDT 
            Caption         =   "Departure"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   24
            Top             =   240
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   315
            Index           =   0
            Left            =   2400
            TabIndex        =   26
            Top             =   240
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   59506691
            CurrentDate     =   36942
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   315
            Index           =   1
            Left            =   2400
            TabIndex        =   28
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   59506691
            CurrentDate     =   36942
         End
         Begin VB.Label lbl3 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   1800
            TabIndex        =   29
            Top             =   600
            Width           =   495
         End
         Begin VB.Label lbl3 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   2
            Left            =   1800
            TabIndex        =   27
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.Frame fraAgentStatus 
         Caption         =   "Agent Status"
         Height          =   1335
         Left            =   4200
         TabIndex        =   19
         Top             =   1560
         Width           =   2175
         Begin VB.OptionButton optStat 
            Caption         =   "Both"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   22
            Top             =   960
            Width           =   855
         End
         Begin VB.OptionButton optStat 
            Caption         =   "Credit"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   21
            Top             =   600
            Width           =   855
         End
         Begin VB.OptionButton optStat 
            Caption         =   "Non-Credit"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   20
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.ListBox lstCurrency 
         Height          =   1635
         ItemData        =   "frmRptBal.frx":030A
         Left            =   120
         List            =   "frmRptBal.frx":0311
         Style           =   1  'Checkbox
         TabIndex        =   10
         Top             =   1680
         Width           =   3975
      End
      Begin VB.Frame frme 
         Caption         =   "Oustanding Balances Only"
         Height          =   975
         Left            =   4200
         TabIndex        =   7
         Top             =   240
         Width           =   2175
         Begin VB.OptionButton opt 
            Caption         =   "Yes"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   615
         End
         Begin VB.OptionButton opt 
            Caption         =   "No"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   8
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.CheckBox chkTour 
         Caption         =   "Include Tour Names"
         Height          =   255
         Left            =   4320
         TabIndex        =   6
         Top             =   3000
         Width           =   2055
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Currency:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   11
         Top             =   1320
         Width           =   735
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "4"
      Height          =   4335
      Index           =   4
      Left            =   2520
      TabIndex        =   5
      Top             =   120
      Width           =   5415
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   3615
         Left            =   240
         TabIndex        =   18
         Top             =   360
         Width           =   4935
         _extentx        =   8705
         _extenty        =   6376
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "3"
      Height          =   3975
      Index           =   3
      Left            =   1800
      TabIndex        =   4
      Top             =   120
      Width           =   4935
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   3375
         Left            =   240
         TabIndex        =   17
         Top             =   360
         Width           =   4455
         _extentx        =   7858
         _extenty        =   5953
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "2"
      Height          =   3855
      Index           =   2
      Left            =   1320
      TabIndex        =   3
      Top             =   240
      Width           =   5055
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   3255
         Left            =   240
         TabIndex        =   16
         Top             =   360
         Width           =   4575
         _extentx        =   8070
         _extenty        =   5741
      End
   End
   Begin VB.PictureBox pBox 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9195
      TabIndex        =   12
      Top             =   5355
      Width           =   9195
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   375
         Left            =   5880
         TabIndex        =   14
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Report"
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   50
         Width           =   1215
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "1"
      Height          =   3855
      Index           =   1
      Left            =   960
      TabIndex        =   2
      Top             =   480
      Width           =   5775
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3495
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   5535
         _extentx        =   9763
         _extenty        =   6165
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   4335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   7646
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmRptBal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const minH          As Long = 6255
Const minW          As Long = 8700

Private Sub cmdCheck_Click(Index As Integer)
Dim i As Integer
    If cmdCheck(2).Tag = "U" Then
        For i = 0 To lstStatus.ListCount - 1
            If lstStatus.Selected(i) = False Then
               lstStatus.Selected(i) = True
            End If
        Next i
        cmdCheck(2).Caption = "Uncheck All"
        cmdCheck(2).Tag = "C"
    Else
        For i = 0 To lstStatus.ListCount - 1
            If lstStatus.Selected(i) = True Then
               lstStatus.Selected(i) = False
            End If
        Next i
        cmdCheck(2).Caption = "Check All"
        cmdCheck(2).Tag = "U"
    End If
End Sub

Private Sub cmdRpt_Click()

    Dim mTxt        As String
    Dim i           As Integer
    
    Dim offices$
    Dim departments$
    Dim brands$
    Dim packageTypes$
    Dim tourMarkets$
    Dim tourClassifications$
    Dim currencies$
    Dim frmTxt$
    Dim frmGrpTxt$
    
    Dim custTypes               As String
    Dim custMarkets             As String
    Dim rtlc                    As String
    Dim atyp                    As String
    Dim aSubTyp                 As String
    Dim indCust                 As String
    
    Dim sort()          As String
    Dim stDate          As String
    Dim endDate         As String
    Dim param()         As String
    Dim subfrmTxt()     As String
    Dim rptTitle        As String
    Dim rptName         As String
    Dim x               As String
    
    Dim limit           As Integer
    Dim status          As String
    Dim s               As String
               
    offices$ = XYZZY(Me.ctlGetOfficeDept1.GetSelectedOfficesKey)
    departments$ = XYZZY(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey)
    packageTypes$ = XYZZY(Me.ctlGetProdSelections1.GetSelectedPackageTypesKey)
    tourMarkets$ = XYZZY(Me.ctlGetProdSelections1.GetSelectedTourMarketsKey)
    tourClassifications$ = XYZZY(Me.ctlGetProdSelections1.GetSelectedTourClassesKey)
    brands$ = XYZZY(Me.ctlGetProdSelections1.GetSelectedBrandsKey)
    
    With Me.ctlGetCustSelections1
        custTypes = Replace(.GetSelectedCustomerTypeKey, vbTab, ",")
        custMarkets = Replace(.GetSelectedCustomerMarketKey, vbTab, ",")
        rtlc = Replace(.GetSelectedCustomerChainKey, vbTab, ",")
        atyp = Replace(.GetSelectedAgentTypeKey, vbTab, ",")
        aSubTyp = Replace(.GetSelectedAgentSubTypeKey, vbTab, ",")
    End With
    With Me.ctlGetIndCust1
        indCust = Replace(.GetSelectedCustomersKey, vbTab, ",")
    End With

    status = ""
    For i = 0 To lstStatus.ListCount - 1
        If i = 0 Then
            s = "'Q'"
        ElseIf i = 1 Then
            s = "'O'"
        ElseIf i = 2 Then
            s = "'X'"
        ElseIf i = 3 Then
            s = "'U'"
        ElseIf i = 4 Then
            s = "'XU'"
        End If
    
        If lstStatus.Selected(i) = True Then
            If status = "" Then
                status = s
            Else
                status = status & ", " & s
            End If
        End If
    Next i
        
    If Len(status) < 1 Then
        mTxt = "status"
        GoTo CC_ERR
    End If

    If Len(offices$) < 1 Then
        mTxt = "office"
        GoTo CC_ERR
    End If
    If Len(departments$) < 1 Then
        mTxt = "department"
        GoTo CC_ERR
    End If
    If Len(brands$) < 1 Then
        mTxt = "brand"
        GoTo CC_ERR
    End If
    If Len(packageTypes$) < 1 Then
        mTxt = "product type"
        GoTo CC_ERR
    End If
    If Len(tourMarkets$) < 1 Then
        mTxt = "tour market"
        GoTo CC_ERR
    End If
    If Len(tourClassifications$) < 1 Then
        mTxt = "tour classification"
        GoTo CC_ERR
    End If
    If lstCurrency.ListCount > 0 Then
        If lstCurrency.selCount <= 0 Then
            mTxt = "currency"
            GoTo CC_ERR
        End If
    End If

    currencies$ = ""
    If lstCurrency.Selected(0) = True Then  'All currencies are selected
    Else    'only include selected currencies
        For i = 1 To lstCurrency.ListCount - 1
            If lstCurrency.Selected(i) = True Then
                If Len(currencies$) = 0 Then
                    currencies$ = "'" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                Else
                    currencies$ = currencies$ & ", '" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                End If
            End If
        Next i
    End If
    
    stDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
    endDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
    If Me.optDT(0) Then
        x = "{trip_header_view.start_date}"
    Else
        x = "{trip_header_view.leave_date}"
    End If
    frmTxt$ = "{trip_header_view.company_code} = " & gCoID & _
        " AND " & x & " >= " & stDate & _
        " AND " & x & " <= " & endDate
            
    'Outstanding balances only
    If opt(0).Value = True Then
        frmTxt$ = frmTxt$ & " AND ROUND(({trip_header_view.totPricef} - {trip_header_view.totCommf} - {trip_header_view.totRecf}), 4) <> ROUND(0.0000, 4)"
    End If
    
    'Credit/non-credit
    If Me.optStat(0) Then
        frmTxt$ = frmTxt$ & " and {trip_header_view.agency_status_code}<>4"
    ElseIf Me.optStat(1) Then
        frmTxt$ = frmTxt$ & " and {trip_header_view.agency_status_code}=4"
    End If
    
    If Len(currencies$) > 0 Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.sale_curr} IN [" & currencies & "]"
    End If
    If Len(indCust) > 0 Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.customer_id} IN [" & indCust & "]"
    End If
    If offices$ <> "" Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.office_id} IN [" & offices$ & "]"
    End If
    If departments$ <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.department_id} IN [" & departments$ & "]"
    End If
    If status <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.status1} IN [" & status & "]"
    End If
    If brands$ <> "" Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.brand_id} IN [" & brands$ & "]"
    End If
    If packageTypes$ <> "" Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.pckg_type} IN [" & packageTypes$ & "]"
    End If
    If tourMarkets$ <> "" Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.tour_market_id} IN [" & tourMarkets$ & "]"
    End If
    If tourClassifications$ <> "" Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_detail_supplier.tour_classification_id} IN [" & tourClassifications$ & "]"
    End If
    
    IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust

    ReDim param(3)
'    param(1) = Trim$(offices$)
'    param(2) = Trim$(brands$)
'    param(3) = Trim$(packageTypes$)
'    param(4) = Trim$(tourMarkets$)
'    limit = InStrRev(Left(tourClassifications$, 255), ",")
'    param(5) = Trim$(Left(tourClassifications$, limit - 1))
'    param(6) = Trim$(indCust$)
    param(1) = Format(DTPick(0).Value, gDateFmt)
    param(2) = Format(DTPick(1).Value, gDateFmt)
'    param(9) = Trim$(currencies)
    If chkTour.Value = 1 Then
        param(3) = "Y"
    Else
        param(3) = "N"
    End If
'    param(11) = Trim$(FixQuote(gUSRName))
'    If Len(tourClassifications$) > 255 Then
'        param(12) = Trim$(Right(tourClassifications$, (Len(tourClassifications$) - limit)))
'    Else
'        param(12) = ""
'    End If
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    rptTitle = "Balance Due Report"
    If Me.optDT(0) Then
        rptTitle = rptTitle & " by Departure Date"
    Else
        rptTitle = rptTitle & " by Leave Country Date"
    End If
    If Me.optStat(0) Then
        rptTitle = rptTitle & " (Non-Credit Agents)"
    ElseIf Me.optStat(1) Then
        rptTitle = rptTitle & " (Credit Agents)"
    End If
    
    rptName = gRPTDIR & "bal_due.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    GoTo CC_END
    
CC_END:
    On Error Resume Next
    Exit Sub
CC_ERR:
    MsgBox "Please select at least one " & mTxt, vbInformation, GetAppTitle
    GoTo CC_END
End Sub
Private Sub IncludeCustomerInfo(frmTxt As String, _
                custTypes As String, custMarkets As String, _
                rtlc As String, atyp As String, _
                aSubTyp As String, indCust As String)
                
    If Me.ctlGetIndCust1.GetSelectionCount > 0 Then
        frmTxt = frmTxt & " AND {trip_header_view.customer_id} IN [" & indCust & "] "
    Else
        If Len(custTypes) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.customer_code} IN [" & custTypes & "] "
        End If
        If Len(custMarkets) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.cust_market_code} IN [" & custMarkets & "] "
        End If
        If Len(rtlc) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_chain_code} IN [" & rtlc & "] "
        End If
        If Len(atyp) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_code} IN [" & atyp & "] "
        End If
        If Len(aSubTyp) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_subtype_code} IN [" & aSubTyp & "] "
        End If
    End If
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub Form_Load()

    Dim txtSQL$
    Dim x       As String
    Dim i       As Integer
    
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "GENERAL", "General Selections"
        .tabs.Add 2, "OFFICE", "Office/Department"
        .tabs.Add 3, "CUST", "Customer"
        .tabs.Add 4, "INDCUST", "Individual Customers"
        .tabs.Add 5, "BRAND", "Product"
        .width = Me.width - 150
        .height = Me.height - (Me.pBox.height + 600)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    
    x = gDB.ConnectionString
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    
    Me.ctlGetCustSelections1.height = Me.frameTabs(0).height - 150
    Me.ctlGetCustSelections1.width = Me.frameTabs(0).width - 150
    Me.ctlGetCustSelections1.Left = 0
    Me.ctlGetCustSelections1.Top = 0
    Me.ctlGetIndCust1.height = Me.frameTabs(0).height - 150
    Me.ctlGetIndCust1.width = Me.frameTabs(0).width - 150
    Me.ctlGetIndCust1.Left = 0
    Me.ctlGetIndCust1.Top = 0
    Me.ctlGetOfficeDept1.height = Me.frameTabs(0).height - 150
    Me.ctlGetOfficeDept1.width = Me.frameTabs(0).width - 150
    Me.ctlGetOfficeDept1.Left = 0
    Me.ctlGetOfficeDept1.Top = 0
    Me.ctlGetProdSelections1.height = Me.frameTabs(0).height - 150
    Me.ctlGetProdSelections1.width = Me.frameTabs(0).width - 150
    Me.ctlGetProdSelections1.Left = 0
    Me.ctlGetProdSelections1.Top = 0
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(lstCurrency, txtSQL, 0, "All")

    lstCurrency.Selected(0) = True

    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Value = Format(Now, gDateFmt)
    Me.optStat(0) = False
    Me.optStat(1) = False
    Me.optStat(2) = True
    Me.optDT(1) = False
    Me.optDT(0) = True

    With Me.lstStatus
        .clear
        .AddItem "Confirmed" 'Q
        .ItemData(.NewIndex) = 0
        .AddItem "Operation" 'O
        .ItemData(.NewIndex) = 1
        .AddItem "Cancelled" 'X
        .ItemData(.NewIndex) = 2
        .AddItem "Option" 'U
        .ItemData(.NewIndex) = 3
        .AddItem "Cancelled Option" 'XU
        .ItemData(.NewIndex) = 4
    End With

    SetVisFrame "GENERAL"
    
End Sub
Private Sub Form_Resize()

    Dim i   As Integer
    Dim w   As Single
    Dim h   As Single
    
    On Error Resume Next
    
    If Me.width < minW Then Me.width = minW
    If Me.height < minH Then Me.height = minH
    
    With Me.TabStrip1
        .width = Me.width - 300
        .height = Me.height - (Me.pBox.height + 600)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).Top = .ClientTop
        Next i
    End With
    With Me.frameTabs(Me.frameTabs.LBound)
        w = .width - 300
        h = .height - 300
        Me.ctlGetCustSelections1.width = w
        Me.ctlGetCustSelections1.height = h
        Me.ctlGetIndCust1.width = w
        Me.ctlGetIndCust1.height = h
        Me.ctlGetOfficeDept1.height = h
        Me.ctlGetOfficeDept1.width = w
        Me.ctlGetProdSelections1.height = h
        Me.ctlGetProdSelections1.width = w
        Me.lstCurrency.height = .height - (.Top + 1200)
    End With
End Sub
Private Sub lstCurrency_Click()
    Dim i As Integer
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub SetVisFrame(siKey As String)
    Dim i As Integer
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    Select Case Me.TabStrip1.SelectedItem.Key
        Case "GENERAL"
            Me.frameTabs(0).Visible = True
        Case "OFFICE"
            Me.frameTabs(1).Visible = True
        Case "CUST"
            Me.frameTabs(2).Visible = True
        Case "INDCUST"
            Me.frameTabs(3).Visible = True
        Case "BRAND"
            Me.frameTabs(4).Visible = True
    End Select
End Sub
Private Function XYZZY(strTxt As String) As String
    XYZZY = Replace(strTxt, vbTab, ",")
End Function
