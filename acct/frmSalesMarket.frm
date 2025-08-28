VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSalesMarket 
   Caption         =   "Sales/Market Reports"
   ClientHeight    =   7035
   ClientLeft      =   1545
   ClientTop       =   690
   ClientWidth     =   8715
   LinkTopic       =   "Form1"
   ScaleHeight     =   7035
   ScaleWidth      =   8715
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 1 :"
      Height          =   6000
      Index           =   1
      Left            =   240
      TabIndex        =   13
      Top             =   120
      Width           =   8000
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3735
         Left            =   240
         TabIndex        =   29
         Top             =   720
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   6588
      End
      Begin VB.Frame fra 
         Caption         =   "Reservation Status"
         Height          =   615
         Index           =   1
         Left            =   1080
         TabIndex        =   17
         Top             =   5280
         Width           =   5295
         Begin VB.CheckBox chkStat 
            Caption         =   "On Request"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   4
            Tag             =   "R"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1215
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Cancelled"
            Height          =   255
            Index           =   3
            Left            =   4080
            TabIndex        =   7
            Tag             =   "X"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Operation"
            Height          =   255
            Index           =   2
            Left            =   1680
            TabIndex        =   5
            Tag             =   "O"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Quotation"
            Height          =   255
            Index           =   1
            Left            =   2880
            TabIndex        =   6
            Tag             =   "Q"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
      End
      Begin VB.CheckBox chkCreate 
         Caption         =   "Inc. Creation Date"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Tag             =   "X"
         Top             =   4920
         Width           =   1695
      End
      Begin VB.ComboBox cmbCompany 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4815
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   2040
         TabIndex        =   2
         Top             =   4920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   85131267
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   3720
         TabIndex        =   3
         Top             =   4920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   85131267
         CurrentDate     =   36942
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   3720
         TabIndex        =   16
         Top             =   4680
         Width           =   255
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   2040
         TabIndex        =   15
         Top             =   4680
         Width           =   495
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Company :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   720
         TabIndex        =   14
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 2 :"
      Height          =   6000
      Index           =   2
      Left            =   120
      TabIndex        =   18
      Top             =   360
      Width           =   8000
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2895
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   5106
      End
      Begin VB.CheckBox chkStart 
         Caption         =   "Inc. Departure Date :"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Tag             =   "X"
         Top             =   5520
         Width           =   1815
      End
      Begin VB.ListBox lstCurrency 
         Height          =   1635
         Left            =   840
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   3480
         Width           =   6135
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   10
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   85131267
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   3720
         TabIndex        =   11
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   85131267
         CurrentDate     =   36942
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   3720
         TabIndex        =   21
         Top             =   5280
         Width           =   255
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   2040
         TabIndex        =   20
         Top             =   5280
         Width           =   495
      End
      Begin VB.Label lbl 
         Caption         =   "Sale Currency:"
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   3480
         Width           =   735
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 3 :"
      Height          =   6000
      Index           =   3
      Left            =   360
      TabIndex        =   22
      Top             =   120
      Width           =   8000
      Begin VB.Frame fmeCust 
         Height          =   4700
         Index           =   4
         Left            =   360
         TabIndex        =   26
         Top             =   720
         Width           =   7200
         Begin Odyssey.ctlGetCtrySelections ctlGetCtrySelections1 
            Height          =   4215
            Left            =   120
            TabIndex        =   33
            Top             =   240
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   7435
         End
      End
      Begin VB.Frame fmeCust 
         Height          =   4700
         Index           =   3
         Left            =   360
         TabIndex        =   24
         Top             =   720
         Width           =   7200
         Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
            Height          =   4215
            Left            =   240
            TabIndex        =   32
            Top             =   360
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   7435
         End
      End
      Begin VB.Frame fmeCust 
         Height          =   4700
         Index           =   2
         Left            =   360
         TabIndex        =   25
         Top             =   720
         Width           =   7200
         Begin VB.ListBox lstCommissionType 
            Height          =   1860
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   41
            Top             =   600
            Width           =   6735
         End
         Begin VB.ListBox lstCustStatus 
            Height          =   1410
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   39
            Top             =   3000
            Width           =   6735
         End
         Begin VB.Label Label1 
            Caption         =   "Commission Type"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label2 
            Caption         =   "Customer Status :"
            Height          =   255
            Left            =   120
            TabIndex        =   40
            Top             =   2640
            Width           =   1215
         End
      End
      Begin VB.Frame fmeCust 
         Caption         =   "Select Individual Customer (other customer criteria will not be used):"
         Height          =   4695
         Index           =   1
         Left            =   360
         TabIndex        =   23
         Top             =   720
         Width           =   7215
         Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
            Height          =   4335
            Left            =   240
            TabIndex        =   31
            Top             =   240
            Width           =   6735
            _ExtentX        =   11880
            _ExtentY        =   7646
         End
      End
      Begin MSComctlLib.TabStrip TabStrip2 
         Height          =   5535
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   9763
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Individual Customers"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Commission/Status"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customer"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Country/State"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.PictureBox pBox1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8715
      TabIndex        =   34
      Top             =   6540
      Width           =   8715
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Report"
         Height          =   315
         Left            =   4200
         TabIndex        =   38
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   315
         Left            =   5760
         TabIndex        =   37
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "Next>>"
         Height          =   315
         Left            =   2160
         TabIndex        =   36
         Top             =   50
         Width           =   1215
      End
      Begin VB.CommandButton cmdBack 
         Caption         =   "<<Back"
         Height          =   315
         Left            =   360
         TabIndex        =   35
         Top             =   50
         Width           =   1215
      End
   End
   Begin VB.TextBox txtRptName 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   600
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtRptIdx 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   27
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   255
   End
End
Attribute VB_Name = "frmSalesMarket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub chkCreate_Click()
    If Loading Then Exit Sub
    If chkCreate.Value = vbChecked Then
        DTPick(2).enabled = True
        DTPick(3).enabled = True
    Else
        DTPick(2).enabled = False
        DTPick(3).enabled = False
    End If
End Sub
Private Sub chkStart_Click()
    If Loading Then Exit Sub
    If chkStart.Value = vbChecked Then
        DTPick(0).enabled = True
        DTPick(1).enabled = True
    Else
        DTPick(0).enabled = False
        DTPick(1).enabled = False
    End If
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdRpt_Click()

    Dim offices             As String
    Dim departments         As String
    Dim brands              As String
    Dim packageTypes        As String
    Dim tourMarkets         As String
    Dim tourClassifications As String
    Dim customerTypes       As String
    Dim customerStatus      As String
    Dim agencyChains        As String
    Dim agencyTypes         As String
    Dim agencySubTypes      As String
    Dim customerMarkets     As String
    Dim commissionTypes     As String
    Dim saleCurrency        As String
    Dim countries           As String
    Dim states              As String
    Dim indCust             As String
    
    Dim frmTxt              As String
    Dim frmGrpTxt           As String
    Dim sort()              As String
    Dim param()             As String
    Dim subfrmTxt()         As String
    Dim rptTitle            As String
    Dim rptName             As String
    Dim createFromDate      As String
    Dim createToDate        As String
    Dim startFromDate       As String
    Dim startToDate         As String
    Dim Status              As String
    Dim checked             As Boolean
    Dim i                   As Integer
    Dim mTxt                As String
    
    offices = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
    departments = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")
    brands = Replace(Me.ctlGetProdSelections1.GetSelectedBrandsKey, vbTab, ",")
    packageTypes = Replace(Me.ctlGetProdSelections1.GetSelectedPackageTypesKey, vbTab, ",")
    tourMarkets = Replace(Me.ctlGetProdSelections1.GetSelectedTourMarketsKey, vbTab, ",")
    tourClassifications = Replace(Me.ctlGetProdSelections1.GetSelectedTourClassesKey, vbTab, ",")
    customerTypes = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerTypeKey, vbTab, ",")
    agencyChains = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerChainKey, vbTab, ",")
    agencyTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentTypeKey, vbTab, ",")
    agencySubTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentSubTypeKey, vbTab, ",")
    customerMarkets = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerMarketKey, vbTab, ",")
    countries = Replace(Me.ctlGetCtrySelections1.GetSelectedCountriesKey, vbTab, ",")
    states = Replace(Me.ctlGetCtrySelections1.GetSelectedStatesKey, vbTab, ",")
    
    indCust = Replace(Me.ctlGetIndCust1.GetSelectedCustomersKey, vbTab, ",")

    checked = False
    For i = 0 To 3
        If chkStat(i).Value = vbChecked Then
            checked = True
        End If
    Next i
    If checked = False Then
        mTxt = "reservation status"
        GoTo CR_ERR
    End If
    If Len(offices) < 1 Then
        mTxt = "office"
        GoTo CR_ERR
    End If
    If Len(departments) < 1 Then
        mTxt = "department"
        GoTo CR_ERR
    End If
    If Len(brands) < 1 Then
        mTxt = "brand"
        GoTo CR_ERR
    End If
    If Len(packageTypes) < 1 Then
        mTxt = "product type"
        GoTo CR_ERR
    End If
    If Len(tourMarkets) < 1 Then
        mTxt = "tour market"
        GoTo CR_ERR
    End If
    If Len(tourClassifications) < 1 Then
        mTxt = "tour classification"
        GoTo CR_ERR
    End If
    If lstCurrency.selCount = 0 Then
        mTxt = "currency"
        GoTo CR_ERR
    End If
    If Len(customerTypes) < 1 Then
        mTxt = "customer type"
        GoTo CR_ERR
    End If
    If lstCustStatus.selCount = 0 Then
        mTxt = "customer status"
        GoTo CR_ERR
    End If
    If Len(agencyChains) < 1 Then
        mTxt = "agency chain"
        GoTo CR_ERR
    End If
    If Len(agencyTypes) < 1 Then
        mTxt = "agency type"
        GoTo CR_ERR
    End If
    If Len(agencySubTypes) = 0 Then
        mTxt = "agency sub-type"
        GoTo CR_ERR
    End If
    If Len(customerMarkets) < 1 Then
        mTxt = "customer market"
        GoTo CR_ERR
    End If
    If lstCommissionType.selCount = 0 Then
        mTxt = "commission type"
        GoTo CR_ERR
    End If
    If Len(countries) < 1 Then
        mTxt = "country"
        GoTo CR_ERR
    End If
    If chkStart.Value = vbChecked Then
        If DTPick(0).Value > DTPick(1).Value Then
            MsgBox "Departure Date criteria is invalid.", vbExclamation, GetAppTitle
            GoTo CR_END
        End If
    End If
    If chkCreate.Value = vbChecked Then
        If DTPick(2).Value > DTPick(3).Value Then
            MsgBox "Creation Date criteria is invalid.", vbExclamation, GetAppTitle
            GoTo CR_END
        End If
    End If
            
    createFromDate = ""
    createToDate = ""
    If chkCreate.Value = vbChecked Then
        createFromDate = "Date(" & Year(DTPick(2).Value) & ", " & Month(DTPick(2).Value) & ", " & day(DTPick(2).Value) & ")"
        createToDate = "Date(" & Year(DTPick(3).Value + 1) & ", " & Month(DTPick(3).Value + 1) & ", " & day(DTPick(3).Value + 1) & ")"
    End If
    startFromDate = ""
    startToDate = ""
    If chkStart.Value = vbChecked Then
        startFromDate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
        startToDate = "Date(" & Year(DTPick(1).Value + 1) & ", " & Month(DTPick(1).Value + 1) & ", " & day(DTPick(1).Value + 1) & ")"
    End If
    Status = ""
    For i = 0 To 3
        If chkStat(i).Value = vbChecked Then
            If Status = "" Then
                Status = "'" & chkStat(i).Tag & "'"
            Else
                Status = Status & ", '" & chkStat(i).Tag & "'"
            End If
        End If
    Next i
    saleCurrency = ""
    If lstCurrency.Selected(0) = False Then  'All currencies are selected
        For i = 1 To lstCurrency.ListCount - 1
            If lstCurrency.Selected(i) = True Then
                If Len(saleCurrency) = 0 Then
                    saleCurrency = "'" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                Else
                    saleCurrency = saleCurrency & ", '" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                End If
            End If
        Next i
    End If
    customerStatus = ""
    If lstCustStatus.Selected(0) = False Then  'All customer status are selected
        For i = 1 To lstCustStatus.ListCount - 1
            If lstCustStatus.Selected(i) = True Then
                If Len(customerStatus) = 0 Then
                    customerStatus = lstCustStatus.ItemData(i)
                Else
                    customerStatus = customerStatus & ", " & lstCustStatus.ItemData(i)
                End If
            End If
        Next i
    End If
    commissionTypes = ""
    If lstCommissionType.Selected(0) = False Then  'All commission types are selected
        For i = 1 To lstCommissionType.ListCount - 1
            If lstCommissionType.Selected(i) = True Then
                If Len(commissionTypes) = 0 Then
                    commissionTypes = lstCommissionType.ItemData(i)
                Else
                    commissionTypes = commissionTypes & ", " & lstCommissionType.ItemData(i)
                End If
            End If
        Next i
    End If
    
    If Me.txtRptIdx < 9 Then
        frmTxt = "{fit_trip_detail_view1.company_code} = " & cmbCompany.ItemData(cmbCompany.ListIndex)
        If offices <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.office_id} IN [" & offices & "]"
        End If
        If departments <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.department_id} IN [" & departments & "]"
        End If
        If createFromDate <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.date_entered} >= " & createFromDate & " AND {fit_trip_detail_view1.date_entered} < " & createToDate
        End If
        If startFromDate <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.start_date} >= " & startFromDate & " AND {fit_trip_detail_view1.start_date} < " & startToDate
        End If
        If Status <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.status1} IN [" & Status & "]"
        End If
        If brands <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.brand_id} IN [" & brands & "]"
        End If
        If packageTypes <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.pckg_type} IN [" & packageTypes & "]"
        End If
        If tourMarkets <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.tour_market_id} IN [" & tourMarkets & "]"
        End If
        If tourClassifications <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.tour_classification_id} IN [" & tourClassifications & "]"
        End If
        If saleCurrency <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.sale_curr} IN [" & saleCurrency & "]"
        End If
        If indCust <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_detail_view1.customer_id} IN [" & indCust & "]"
        Else
            If customerTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.customer_code} IN [" & customerTypes & "]"
            End If
            If customerStatus <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.agency_status_code} IN [" & customerStatus & "]"
            End If
            If agencyChains <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.agency_chain_code} IN [" & agencyChains & "]"
            End If
            If agencyTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.agency_code} IN [" & agencyTypes & "]"
            End If
            If agencySubTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.agency_subtype_code} IN [" & agencySubTypes & "]"
            End If
            If customerMarkets <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.market_code} IN [" & customerMarkets & "]"
            End If
            If commissionTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.commission_code} IN [" & commissionTypes & "]"
            End If
            If countries <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.country_id} IN [" & countries & "]"
            End If
            If states <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_detail_view1.state_id} IN [" & states & "]"
            End If
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(1)
        subfrmTxt(1) = "srMarketTotal-" & frmTxt
        frmGrpTxt = ""
    
    ElseIf Me.txtRptIdx = 9 Or Me.txtRptIdx = 10 Then
        frmTxt = "{trip_header_view.company_code} = " & cmbCompany.ItemData(cmbCompany.ListIndex)
        If offices <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.office_id} IN [" & offices & "]"
        End If
        If departments <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.department_id} IN [" & departments & "]"
        End If
        If createFromDate <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.date_entered} >= " & createFromDate & " AND {trip_header_view.date_entered} < " & createToDate
        End If
        If startFromDate <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.start_date} >= " & startFromDate & " AND {trip_header_view.start_date} < " & startToDate
        End If
        If Status <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.status1} IN [" & Status & "]"
        End If
        If saleCurrency <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.sale_curr} IN [" & saleCurrency & "]"
        End If
        If indCust <> "" Then
            frmTxt = frmTxt & " AND {trip_header_view.customer_id} IN [" & indCust & "]"
        Else
            If customerTypes <> "" Then
                frmTxt = frmTxt & " AND {customer.customer_code} IN [" & customerTypes & "]"
            End If
            If customerStatus <> "" Then
                frmTxt = frmTxt & " AND {customer.agency_status_code} IN [" & customerStatus & "]"
            End If
            If agencyChains <> "" Then
                frmTxt = frmTxt & " AND {customer.agency_chain_code} IN [" & agencyChains & "]"
            End If
            If agencyTypes <> "" Then
                frmTxt = frmTxt & " AND {customer.agency_code} IN [" & agencyTypes & "]"
            End If
            If agencySubTypes <> "" Then
                frmTxt = frmTxt & " AND {customer.agency_subtype_code} IN [" & agencySubTypes & "]"
            End If
            If customerMarkets <> "" Then
                frmTxt = frmTxt & " AND {customer.market_code} IN [" & customerMarkets & "]"
            End If
            If commissionTypes <> "" Then
                frmTxt = frmTxt & " AND {customer.commission_code} IN [" & commissionTypes & "]"
            End If
            If countries <> "" Then
                frmTxt = frmTxt & " AND {customer.country_id} IN [" & countries & "]"
            End If
            If states <> "" Then
                frmTxt = frmTxt & " AND {customer.state_id} IN [" & states & "]"
            End If
        End If

        'Display detailed report
        If Me.txtRptIdx = 9 Then
            ReDim param(1)
            param(1) = "1"
        Else    'display summary only report
            ReDim param(1)
            param(1) = "0"
        End If
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
    
    End If
    
    rptName = gRPTDIR & Me.txtRptName
    rptTitle = Me.Caption
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

CR_END:
    Exit Sub
CR_ERR:
    MsgBox "Please select at least one " & mTxt & ".", vbInformation, GetAppTitle
    GoTo CR_END
End Sub
Private Sub cmdBack_Click()
    If frame(2).Visible = True Then
        frame(2).Visible = False
        frame(1).Visible = True
    ElseIf frame(3).Visible = True Then
        frame(3).Visible = False
        frame(2).Visible = True
    End If
End Sub
Private Sub cmdNext_Click()
    If frame(1).Visible = True Then
        frame(1).Visible = False
        frame(2).Visible = True
    ElseIf frame(2).Visible = True Then
        frame(2).Visible = False
        frame(3).Visible = True
    End If
End Sub
Private Sub Form_Load()

    Dim txtSQL  As String
    Dim x       As String
    Dim i       As Integer

    Loading = True
    
    x = gDB.ConnectionString
    Me.ctlGetCtrySelections1.ConnectionString = x
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    
    For i = Me.frame.LBound To Me.frame.UBound
        frame(i).height = Me.height - (Me.pBox1.height + 450)
        frame(i).Left = 0
        frame(i).Top = 0
        frame(i).width = Me.width - 150
        frame(i).Visible = False
    Next i
    
    With Me.TabStrip2
        .width = Me.frame(1).width - 150
        .height = Me.frame(1).height - 300
        For i = Me.fmeCust.LBound To Me.fmeCust.UBound
            fmeCust(i).height = .ClientHeight
            fmeCust(i).Left = .ClientLeft
            fmeCust(i).Top = .ClientTop
            fmeCust(i).width = .ClientWidth
            fmeCust(i).BorderStyle = vb6BorderStyleNone
            fmeCust(i).Caption = ""
        Next i
    End With
    
    'Set date selection formats
    For i = 0 To 3
        DTPick(i).enabled = False
        DTPick(i).Format = dtpCustom
        DTPick(i).CustomFormat = gDateFmt
        DTPick(i).Value = Format(Now, gDateFmt)
    Next i
       
    txtSQL = "SELECT company_code, company_name FROM company ORDER BY company_name"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type = 'AGENT STATUS' AND id > 0 ORDER BY description"
    txtSQL = txtSQL & "; SELECT id, description FROM lookup WHERE type = 'COMMISSION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cmbCompany, txtSQL, 0)
    Call ChooseItem(cmbCompany, gCoID)
    Call LoadBox_wText2(lstCurrency, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstCustStatus, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstCommissionType, RECSET(4).NextRecordset, 0, vALL)
    lstCurrency.Selected(0) = True
    lstCustStatus.Selected(0) = True
    lstCommissionType.Selected(0) = True
    frame(1).Visible = True
    
    Loading = False

End Sub
Private Sub lstCommissionType_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstCommissionType.ListIndex = 0 Then
        For i = 1 To lstCommissionType.ListCount - 1
            lstCommissionType.Selected(i) = False
        Next i
    Else
        lstCommissionType.Selected(0) = False
    End If
End Sub
Private Sub lstCurrency_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If
End Sub
Private Sub lstCustStatus_Click()
    Dim i As Integer
    If Loading Then Exit Sub
    If lstCustStatus.ListIndex = 0 Then
        For i = 1 To lstCustStatus.ListCount - 1
            lstCustStatus.Selected(i) = False
        Next i
    Else
        lstCustStatus.Selected(0) = False
    End If
End Sub
Private Sub TabStrip2_Click()
    Dim i As Integer
    For i = Me.fmeCust.LBound To Me.fmeCust.UBound
        Me.fmeCust(i).Visible = False
    Next i
    i = Me.TabStrip2.SelectedItem.Index
    Me.fmeCust(i).Visible = True
End Sub
