VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPromotionRpts 
   Caption         =   "Promotional Reports"
   ClientHeight    =   6855
   ClientLeft      =   1020
   ClientTop       =   405
   ClientWidth     =   9150
   LinkTopic       =   "Form1"
   ScaleHeight     =   6855
   ScaleWidth      =   9150
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 3"
      Height          =   6000
      Index           =   3
      Left            =   240
      TabIndex        =   18
      Top             =   240
      Width           =   8000
      Begin VB.Frame fmeCust 
         Height          =   4695
         Index           =   0
         Left            =   360
         TabIndex        =   19
         Top             =   720
         Width           =   7200
         Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
            Height          =   4215
            Left            =   120
            TabIndex        =   25
            Top             =   240
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   7435
         End
      End
      Begin MSComctlLib.TabStrip TabStrip2 
         Height          =   5295
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   9340
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Individual Customers"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customers"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Commission Type/Status"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Country/State"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 2"
      Height          =   6000
      Index           =   2
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   8000
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   3255
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   5741
      End
      Begin VB.ListBox lstCurrency 
         Height          =   1410
         ItemData        =   "frmPromotionRpts.frx":0000
         Left            =   960
         List            =   "frmPromotionRpts.frx":0002
         Style           =   1  'Checkbox
         TabIndex        =   2
         Top             =   3720
         Width           =   6135
      End
      Begin VB.CheckBox chkStart 
         Caption         =   "Inc. Departure Date :"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Tag             =   "X"
         Top             =   5520
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   3
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   3720
         TabIndex        =   4
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36942
      End
      Begin VB.Label lbl 
         Caption         =   "Sale Currency:"
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   3720
         Width           =   735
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
         TabIndex        =   6
         Top             =   5280
         Width           =   495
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
         TabIndex        =   5
         Top             =   5280
         Width           =   255
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 1"
      Height          =   6000
      Index           =   1
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   8000
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   2655
         Left            =   240
         TabIndex        =   23
         Top             =   2400
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   4683
      End
      Begin VB.TextBox txtPromotionCode 
         Height          =   285
         Left            =   1800
         TabIndex        =   8
         Top             =   1440
         Width           =   2895
      End
      Begin VB.ListBox lstPromotionType 
         Height          =   960
         ItemData        =   "frmPromotionRpts.frx":0004
         Left            =   1800
         List            =   "frmPromotionRpts.frx":000B
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   360
         Width           =   4815
      End
      Begin VB.ComboBox cmbCompany 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1920
         Width           =   4815
      End
      Begin VB.CheckBox chkCreate 
         Caption         =   "Inc. Creation Date"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Tag             =   "X"
         Top             =   5520
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   1800
         TabIndex        =   13
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   3480
         TabIndex        =   14
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36942
      End
      Begin VB.Label Label2 
         Caption         =   "Promotion Code Like :"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   22
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Promotion Type :"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   21
         Top             =   420
         Width           =   1335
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
         TabIndex        =   17
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   1800
         TabIndex        =   16
         Top             =   5280
         Width           =   495
      End
      Begin VB.Label lbl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   15
         Top             =   5280
         Width           =   255
      End
   End
   Begin VB.PictureBox pbox1 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9150
      TabIndex        =   35
      Top             =   6360
      Width           =   9150
      Begin VB.CommandButton cmdBack 
         Caption         =   "<<Back"
         Height          =   315
         Left            =   600
         TabIndex        =   39
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "Next>>"
         Height          =   315
         Left            =   2400
         TabIndex        =   38
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Close"
         Height          =   315
         Index           =   1
         Left            =   6000
         TabIndex        =   37
         Top             =   90
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Report"
         Height          =   315
         Index           =   0
         Left            =   4440
         TabIndex        =   36
         Top             =   90
         Width           =   1215
      End
   End
   Begin VB.Frame fmeCust 
      Caption         =   "Select Commission Type :"
      Height          =   4700
      Index           =   2
      Left            =   600
      TabIndex        =   28
      Top             =   840
      Width           =   7200
      Begin VB.ListBox lstCommissionType 
         Height          =   1635
         ItemData        =   "frmPromotionRpts.frx":0021
         Left            =   240
         List            =   "frmPromotionRpts.frx":0023
         Style           =   1  'Checkbox
         TabIndex        =   30
         Top             =   2880
         Width           =   6735
      End
      Begin VB.ListBox lstCustStatus 
         Height          =   1860
         ItemData        =   "frmPromotionRpts.frx":0025
         Left            =   240
         List            =   "frmPromotionRpts.frx":002C
         Style           =   1  'Checkbox
         TabIndex        =   29
         Top             =   600
         Width           =   6735
      End
      Begin VB.Label Label1 
         Caption         =   "Customer Status"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   32
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Commission Type"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   31
         Top             =   2520
         Width           =   1575
      End
   End
   Begin VB.Frame fmeCust 
      Height          =   4700
      Index           =   3
      Left            =   600
      TabIndex        =   33
      Top             =   960
      Width           =   7200
      Begin Odyssey.ctlGetCtrySelections ctlGetCtrySelections1 
         Height          =   4215
         Left            =   120
         TabIndex        =   34
         Top             =   240
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   7435
      End
   End
   Begin VB.Frame fmeCust 
      Height          =   4700
      Index           =   1
      Left            =   600
      TabIndex        =   26
      Top             =   1320
      Width           =   7200
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   4095
         Left            =   240
         TabIndex        =   27
         Top             =   240
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   7223
      End
   End
End
Attribute VB_Name = "frmPromotionRpts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean


Private Sub chkCreate_Click()
    If Loading Then Exit Sub
    
    If chkCreate.Value = vbChecked Then
        dtPick(2).enabled = True
        dtPick(3).enabled = True
    Else
        dtPick(2).enabled = False
        dtPick(3).enabled = False
    End If
End Sub
Private Sub chkStart_Click()
    If Loading Then Exit Sub
    
    If chkStart.Value = vbChecked Then
        dtPick(0).enabled = True
        dtPick(1).enabled = True
    Else
        dtPick(0).enabled = False
        dtPick(1).enabled = False
    End If

End Sub
Private Sub cmd_Click(Index As Integer)

    Dim i   As Integer
    
    Dim offices As String
    Dim departments As String
    Dim brands As String
    Dim packageTypes As String
    Dim tourMarkets As String
    Dim tourClassifications As String
    Dim customerTypes As String
    Dim customerStatus As String
    Dim agencyChains As String
    Dim agencyTypes As String
    Dim agencySubTypes As String
    Dim customerMarkets As String
    Dim commissionTypes As String
    Dim saleCurrency As String
    Dim countries As String
    Dim states As String
    Dim indCust As String
    
    Dim frmTxt As String
    Dim frmGrpTxt As String
    Dim sort() As String
    Dim param() As String
    Dim subfrmTxt() As String
    Dim rptTitle As String
    Dim rptName As String
    Dim createFromDate As String
    Dim createToDate As String
    Dim startFromDate As String
    Dim startToDate As String
    Dim Status As String
    Dim checked As Boolean
    Dim promType As String

    With Me.ctlGetOfficeDept1
        offices = Replace(.GetSelectedOfficesKey, vbTab, ",")
        departments = Replace(.GetSelectedDepartmentsKey, vbTab, ",")
    End With
    With Me.ctlGetProdSelections1
        brands = Replace(.GetSelectedBrandsKey, vbTab, ",")
        packageTypes = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        tourClassifications = Replace(.GetSelectedTourClassesKey, vbTab, ",")
        tourMarkets = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
    End With
    With Me.ctlGetCustSelections1
        customerMarkets = Replace(.GetSelectedCustomerMarketKey, vbTab, ",")
        customerTypes = Replace(.GetSelectedCustomerTypeKey, vbTab, ",")
        agencyChains = Replace(.GetSelectedCustomerChainKey, vbTab, ",")
        agencyTypes = Replace(.GetSelectedAgentTypeKey, vbTab, ",")
        agencySubTypes = Replace(.GetSelectedAgentSubTypeKey, vbTab, ",")
    End With
    With Me.ctlGetCtrySelections1
        countries = Replace(.GetSelectedCountriesKey, vbTab, ",")
        states = Replace(.GetSelectedStatesKey, vbTab, ",")
        'Remove Duplicates from string
        states = RemoveDuplicatesFromDelimitedString(states, ",")
    End With
      
    indCust = Me.ctlGetIndCust1.GetSelectedCustomersKey
    indCust = Replace(Me.ctlGetIndCust1.GetSelectedCustomersKey, vbTab, ",")
    
    Select Case Index
    Case 0:   'Run/Print report
    
        'Validate promotion type
        If lstPromotionType.selCount = 0 Then
            Call MsgBox("Select a Promotion Type(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
                
        'Validate office
        If Len(offices) < 1 Then
            Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate department
        If Len(departments) < 1 Then
            Call MsgBox("Select a department(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate brands
        If Len(brands) < 1 Then
            Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate Product Type
        If Len(packageTypes) < 1 Then
            Call MsgBox("Select a product type(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate tour market
        If Len(tourMarkets) < 1 Then
            Call MsgBox("Select a tour market(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate tour class
        If Len(tourClassifications) < 1 Then
            Call MsgBox("Select a tour class(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate currency
        If lstCurrency.selCount = 0 Then
            Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate customer type
        If Len(customerTypes) < 1 Then
            Call MsgBox("Select a customer type(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate customer status
        If lstCustStatus.selCount = 0 Then
            Call MsgBox("Select a customer status(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate agency chain
        If Len(agencyChains) < 1 Then
            Call MsgBox("Select an agency chain(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate agency type
        If Len(agencyTypes) < 1 Then
            Call MsgBox("Select an agency type(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate agency sub-type
        If Len(agencySubTypes) < 1 Then
            Call MsgBox("Select an agencySubType(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate customer market
        If Len(customerMarkets) < 1 Then
            Call MsgBox("Select a customer market(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate commission type
        If lstCommissionType.selCount = 0 Then
            Call MsgBox("Select a commission type(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate country
        If Len(countries) < 1 Then
            Call MsgBox("Select a country(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate Start Date
        If dtPick(0).Value > dtPick(1).Value Then
            Call MsgBox("Departure Date criteria is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Validate Creation Date
        If dtPick(2).Value > dtPick(3).Value Then
            Call MsgBox("Creation Date criteria is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Creation Date Criteria
        createFromDate = ""
        createToDate = ""
        If chkCreate.Value = vbChecked Then
            createFromDate = "Date(" & Year(dtPick(2).Value) & ", " & Month(dtPick(2).Value) & ", " & day(dtPick(2).Value) & ")"
            createToDate = "Date(" & Year(dtPick(3).Value + 1) & ", " & Month(dtPick(3).Value + 1) & ", " & day(dtPick(3).Value + 1) & ")"
        End If
        
        'Start Date Criteria
        startFromDate = ""
        startToDate = ""
        If chkStart.Value = vbChecked Then
            startFromDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
            startToDate = "Date(" & Year(dtPick(1).Value + 1) & ", " & Month(dtPick(1).Value + 1) & ", " & day(dtPick(1).Value + 1) & ")"
        End If
        
        'Determine promotion type selection criteria
        promType = ""
        If lstPromotionType.Selected(0) = True Then  'All promotion types are selected
            For i = 1 To lstPromotionType.ListCount - 1
                If i = 1 Then
                    promType = lstPromotionType.ItemData(i)
                Else
                    promType = promType & ", " & lstPromotionType.ItemData(i)
                End If
            Next i
        Else    'only include selected promotion types
            For i = 1 To lstPromotionType.ListCount - 1
                If lstPromotionType.Selected(i) = True Then
                    If Len(promType) = 0 Then
                        promType = lstPromotionType.ItemData(i)
                    Else
                        promType = promType & ", " & lstPromotionType.ItemData(i)
                    End If
                End If
            Next i
        End If
        
        'Determine currency selection criteria
        saleCurrency = ""
        If lstCurrency.Selected(0) = True Then  'All currencies are selected
        Else    'only include selected currencies
            For i = 1 To lstCurrency.ListCount - 1
                If lstCurrency.Selected(i) = True Then
                    If Len(saleCurrency) = 0 Then
                        saleCurrency = "'" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                    Else
                        saleCurrency = saleCurrency & ", '" & Trim$(Left$(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                    End If
                End If
            Next i
        End If
               
        'Determine customer status selection criteria
        customerStatus = ""
        If lstCustStatus.Selected(0) = True Then  'All customer status are selected
        Else    'only include selected customer status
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
        
        'Determine commission types selection criteria
        commissionTypes = ""
        If lstCommissionType.Selected(0) = True Then  'All commission types are selected
        Else    'only include selected commission types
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
                
        frmTxt = "{fit_trip_promotion_view1.company_code} = " & cmbCompany.ItemData(cmbCompany.ListIndex)
        
        If promType <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.promotion_type} IN [" & promType & "]"
        End If
        
        If Trim$(txtPromotionCode) <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.sale_code} LIKE '" & Trim$(FixQuote(txtPromotionCode)) & "*'"
        End If
        
        If offices <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.office_id} IN [" & offices & "]"
        End If
        If departments <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.department_id} IN [" & departments & "]"
        End If
        
        If createFromDate <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.date_entered} >= " & createFromDate & " AND {fit_trip_promotion_view1.date_entered} < " & createToDate
        End If

        If startFromDate <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.start_date} >= " & startFromDate & " AND {fit_trip_promotion_view1.start_date} < " & startToDate
        End If

        If Status <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.status1} IN [" & Status & "]"
        End If
        
        'Include branding information
        If brands <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.brand_id} IN [" & brands & "]"
        End If
        If packageTypes <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.pckg_type} IN [" & packageTypes & "]"
        End If
        If tourMarkets <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.tour_market_id} IN [" & tourMarkets & "]"
        End If
        If tourClassifications <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.tour_classification_id} IN [" & tourClassifications & "]"
        End If
        
        If saleCurrency <> "" Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.sale_curr} IN [" & saleCurrency & "]"
        End If
        
        'Include explicit customers
        If Len(indCust) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_promotion_view1.customer_id} IN [" & indCust & "]"
        Else
            If customerTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.customer_code} IN [" & customerTypes & "]"
            End If
            
            If customerStatus <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.agency_status_code} IN [" & customerStatus & "]"
            End If
            
            If agencyChains <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.agency_chain_code} IN [" & agencyChains & "]"
            End If
            
            If agencyTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.agency_code} IN [" & agencyTypes & "]"
            End If
            
            If agencySubTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.agency_subtype_code} IN [" & agencySubTypes & "]"
            End If
            
            If customerMarkets <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.market_code} IN [" & customerMarkets & "]"
            End If
    
            If commissionTypes <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.commission_code} IN [" & commissionTypes & "]"
            End If
                        
            If countries <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.country_id} IN [" & countries & "]"
            End If
    
            If states <> "" Then
                frmTxt = frmTxt & " AND {fit_trip_promotion_view1.state_id} IN [" & states & "]"
            End If
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        
        rptTitle = "Reservations - Group By Customer Market"
        rptName = gRPTDIR & "Promotion1.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 1:   'close
        Unload Me
        
    End Select

End Sub
Private Sub cmdBack_Click()
Dim i As Integer
    
    For i = Me.fmeCust.LBound To Me.fmeCust.UBound
        fmeCust(i).Visible = False
    Next i
    
    If Me.frame(2).Visible Then
        Me.frame(2).Visible = False
        Me.frame(1).Visible = True
    ElseIf Me.frame(3).Visible Then
        Me.frame(2).Visible = True
        Me.frame(3).Visible = False
    ElseIf Me.frame(1).Visible Then
        Me.frame(3).Visible = True
        Me.frame(1).Visible = False
        i = TabStrip2.SelectedItem.Index - 1
        fmeCust(i).ZOrder 0
        fmeCust(i).enabled = True
        fmeCust(i).Visible = True
    End If
End Sub
Private Sub cmdNext_Click()
Dim i As Integer
    
    For i = Me.fmeCust.LBound To Me.fmeCust.UBound
        fmeCust(i).Visible = False
    Next i
    If Me.frame(2).Visible Then
        Me.frame(2).Visible = False
        Me.frame(3).Visible = True
        i = TabStrip2.SelectedItem.Index - 1
        fmeCust(i).ZOrder 0
        fmeCust(i).enabled = True
        fmeCust(i).Visible = True
    ElseIf Me.frame(1).Visible Then
        Me.frame(2).Visible = True
        Me.frame(1).Visible = False
    ElseIf Me.frame(3).Visible Then
        Me.frame(1).Visible = True
        Me.frame(3).Visible = False
    End If
End Sub

Private Sub Form_Load()

    Dim txtSQL$
    Dim i       As Integer
    Dim x       As String

    Loading = True
       
    x = gDB.ConnectionString
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetCtrySelections1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    Me.ctlGetCustSelections1.ConnectionString = x
    
    For i = 0 To 3
        dtPick(i).enabled = False
        dtPick(i).Format = dtpCustom
        dtPick(i).CustomFormat = gDateFmt
        dtPick(i).Value = Format(Now, gDateFmt)
    Next i
   
    'Load combo/list boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_name"
    txtSQL$ = txtSQL$ & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type = 'AGENT STATUS' AND id > 0 ORDER BY description"
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type = 'COMMISSION TYPE' AND id > 0 ORDER BY description"
    txtSQL$ = txtSQL$ & "; SELECT id, description from lookup where type = 'PROMOTION TYPE' AND id > 0 AND id <> 3 ORDER BY description"
    
    Call LoadBox(cmbCompany, txtSQL, 0)
    Call ChooseItem(cmbCompany, gCoID)
    Call LoadBox_wText2(lstCurrency, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstCustStatus, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstCommissionType, RECSET(4).NextRecordset, 0, vALL)
    Call LoadBox_wText2(lstPromotionType, RECSET(4).NextRecordset, 0, vALL)

    lstPromotionType.Selected(0) = True
    lstCurrency.Selected(0) = True
    lstCustStatus.Selected(0) = True
    lstCommissionType.Selected(0) = True

    For i = Me.frame.LBound To Me.frame.UBound
        Me.frame(i).Top = 0
        Me.frame(i).Left = 0
        Me.frame(i).width = Me.width - 150
        Me.frame(i).height = Me.height - (Me.pbox1.height + 400)
    Next i
    
    With Me.TabStrip2
        .Top = Me.frame(1).Top + 300
        .Left = Me.frame(1).Left + 150
        .width = Me.frame(1).width - 300
        .height = Me.frame(1).height - 450
        For i = Me.fmeCust.LBound To Me.fmeCust.UBound
            Me.fmeCust(i).Left = .ClientLeft
            Me.fmeCust(i).Top = .ClientTop
            Me.fmeCust(i).width = .ClientWidth
            Me.fmeCust(i).height = .ClientHeight
            Me.fmeCust(i).Caption = ""
            Me.fmeCust(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    With Me.fmeCust(Me.fmeCust.LBound)
        Me.ctlGetCustSelections1.Top = 0
        Me.ctlGetCustSelections1.Left = 0
        Me.ctlGetCustSelections1.width = .width
        Me.ctlGetCustSelections1.height = .height
        Me.ctlGetIndCust1.Top = 0
        Me.ctlGetIndCust1.Left = 0
        Me.ctlGetIndCust1.width = .width
        Me.ctlGetIndCust1.height = .height
        Me.ctlGetCtrySelections1.Top = 0
        Me.ctlGetCtrySelections1.Left = 0
        Me.ctlGetCtrySelections1.width = .width
        Me.ctlGetCtrySelections1.height = .height
        Me.ctlGetProdSelections1.width = .width
    End With
    
    Loading = False
    For i = Me.frame.LBound To Me.frame.UBound
        Me.frame(i).Visible = False
    Next i
    Me.frame(Me.frame.LBound).Visible = True
    
End Sub
Private Sub lstCommissionType_Click()
    Dim i As Integer
    If Not Loading Then
        If lstCommissionType.ListIndex = 0 Then
            For i = 1 To lstCommissionType.ListCount - 1
                lstCommissionType.Selected(i) = False
            Next i
        Else
            lstCommissionType.Selected(0) = False
        End If
    End If
End Sub
Private Sub lstCurrency_Click()
    Dim i As Integer
    If Not Loading Then
        If lstCurrency.ListIndex = 0 Then
            For i = 1 To lstCurrency.ListCount - 1
                lstCurrency.Selected(i) = False
            Next i
        Else
            lstCurrency.Selected(0) = False
        End If
    End If
End Sub
Private Sub lstCustStatus_Click()
    Dim i As Integer
    If Not Loading Then
        If lstCustStatus.ListIndex = 0 Then
            For i = 1 To lstCustStatus.ListCount - 1
                lstCustStatus.Selected(i) = False
            Next i
        Else
            lstCustStatus.Selected(0) = False
        End If
    End If
End Sub
Private Sub lstPromotionType_Click()
    Dim i As Integer
    If Not Loading Then
        If lstPromotionType.ListIndex = 0 Then
            For i = 1 To lstPromotionType.ListCount - 1
                lstPromotionType.Selected(i) = False
            Next i
        Else
            lstPromotionType.Selected(0) = False
        End If
    End If
End Sub

Private Sub TabStrip2_Click()
    Dim i As Integer
    For i = Me.fmeCust.LBound To Me.fmeCust.UBound
        fmeCust(i).Visible = False
    Next i
    i = TabStrip2.SelectedItem.Index - 1
    fmeCust(i).ZOrder 0
    fmeCust(i).enabled = True
    fmeCust(i).Visible = True
End Sub

