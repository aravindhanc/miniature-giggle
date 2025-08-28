VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDayCommission 
   Caption         =   "Day Tour Commission Reports"
   ClientHeight    =   6900
   ClientLeft      =   1620
   ClientTop       =   1035
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   ScaleHeight     =   6900
   ScaleWidth      =   8235
   Begin VB.PictureBox pbox1 
      Align           =   2  'Align Bottom
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   8175
      TabIndex        =   28
      Top             =   6285
      Width           =   8235
      Begin VB.CommandButton cmdBack 
         Caption         =   "<<Back"
         Height          =   375
         Left            =   480
         TabIndex        =   32
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "Next>>"
         Height          =   375
         Left            =   2280
         TabIndex        =   31
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         Height          =   375
         Left            =   6345
         TabIndex        =   30
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Report"
         Height          =   375
         Left            =   4320
         TabIndex        =   29
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 2 :"
      Height          =   6000
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8000
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   3495
         Left            =   240
         TabIndex        =   25
         Top             =   360
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   6165
      End
      Begin VB.Frame fra 
         Caption         =   "Reservation Status"
         Height          =   975
         Index           =   1
         Left            =   480
         TabIndex        =   15
         Top             =   4920
         Width           =   5415
         Begin VB.CheckBox chkStat 
            Caption         =   "Cancelled Option"
            Height          =   255
            Index           =   5
            Left            =   1440
            TabIndex        =   38
            Tag             =   "XU"
            Top             =   600
            Width           =   1575
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Option"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   37
            Tag             =   "U"
            Top             =   600
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "On Request"
            Height          =   255
            Index           =   0
            Left            =   2760
            TabIndex        =   19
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
            TabIndex        =   18
            Tag             =   "X"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Operation"
            Height          =   255
            Index           =   2
            Left            =   1440
            TabIndex        =   17
            Tag             =   "O"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox chkStat 
            Caption         =   "Confirmed"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   16
            Tag             =   "Q"
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
      End
      Begin VB.CheckBox chkCreate 
         Caption         =   "Inc. Creation Date"
         Height          =   255
         Left            =   480
         TabIndex        =   14
         Tag             =   "X"
         Top             =   4200
         Width           =   1695
      End
      Begin VB.CheckBox chkStart 
         Caption         =   "Inc. Departure Date :"
         Height          =   255
         Left            =   480
         TabIndex        =   1
         Tag             =   "X"
         Top             =   4560
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   2
         Top             =   4560
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   54591491
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   4080
         TabIndex        =   3
         Top             =   4560
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   54591491
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   2400
         TabIndex        =   20
         Top             =   4200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   54591491
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   4080
         TabIndex        =   21
         Top             =   4200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   54591491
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
         Left            =   4080
         TabIndex        =   36
         Top             =   4560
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
         Left            =   2400
         TabIndex        =   35
         Top             =   4560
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
         Left            =   4080
         TabIndex        =   23
         Top             =   3960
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
         Left            =   2400
         TabIndex        =   22
         Top             =   3960
         Width           =   495
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 1 :"
      Height          =   6000
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   8000
      Begin VB.Frame fmeCust 
         Caption         =   "Select Individual Customer (other customer criteria will not be used):"
         Height          =   4695
         Index           =   4
         Left            =   360
         TabIndex        =   13
         Top             =   720
         Width           =   7215
         Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
            Height          =   4095
            Left            =   360
            TabIndex        =   26
            Top             =   360
            Width           =   6615
            _ExtentX        =   11668
            _ExtentY        =   7223
         End
      End
      Begin VB.Frame fmeCust 
         Caption         =   "Select Commission Type :"
         Height          =   4700
         Index           =   3
         Left            =   360
         TabIndex        =   7
         Top             =   720
         Width           =   7200
         Begin VB.ListBox lstCommissionType 
            Height          =   4110
            ItemData        =   "frmDayCommission.frx":0000
            Left            =   360
            List            =   "frmDayCommission.frx":0002
            Style           =   1  'Checkbox
            TabIndex        =   8
            Top             =   360
            Width           =   6735
         End
      End
      Begin VB.Frame fmeCust 
         Height          =   4700
         Index           =   2
         Left            =   360
         TabIndex        =   24
         Top             =   720
         Width           =   7200
         Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
            Height          =   4335
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   6975
            _ExtentX        =   12303
            _ExtentY        =   7646
         End
      End
      Begin VB.Frame fmeCust 
         Height          =   4700
         Index           =   1
         Left            =   360
         TabIndex        =   10
         Top             =   720
         Width           =   7200
         Begin VB.ListBox lstState 
            Height          =   2985
            ItemData        =   "frmDayCommission.frx":0004
            Left            =   120
            List            =   "frmDayCommission.frx":0006
            Style           =   1  'Checkbox
            TabIndex        =   11
            Top             =   600
            Width           =   6735
         End
         Begin VB.Label Label6 
            Caption         =   "Select State :"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Width           =   1215
         End
      End
      Begin MSComctlLib.TabStrip TabStrip2 
         Height          =   5295
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   9340
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "State"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customer"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Commission Types"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Individual Customer"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Select Report Type"
      Height          =   6000
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   8000
      Begin VB.ListBox lstReport 
         Height          =   5325
         ItemData        =   "frmDayCommission.frx":0008
         Left            =   120
         List            =   "frmDayCommission.frx":000A
         TabIndex        =   6
         Top             =   360
         Width           =   7695
      End
   End
   Begin VB.Frame frame 
      Caption         =   "Selection Criteria 3 :"
      Height          =   6000
      Index           =   3
      Left            =   0
      TabIndex        =   33
      Top             =   120
      Width           =   8000
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3975
         Left            =   240
         TabIndex        =   34
         Top             =   480
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   7011
      End
   End
End
Attribute VB_Name = "frmDayCommission"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim loading As Boolean
Const minW  As Long = 8355
Const minH As Long = 7830

Private Sub chkCreate_Click()
    If loading Then Exit Sub
    If chkCreate.Value = vbChecked Then
        dtPick(2).enabled = True
        dtPick(3).enabled = True
    Else
        dtPick(2).enabled = False
        dtPick(3).enabled = False
    End If
End Sub
Private Sub chkStart_Click()
    If loading Then Exit Sub
    If chkStart.Value = vbChecked Then
        dtPick(0).enabled = True
        dtPick(1).enabled = True
    Else
        dtPick(0).enabled = False
        dtPick(1).enabled = False
    End If
End Sub
Private Sub cmdRpt_Click()

    Dim brands As String
    Dim packageTypes As String
    Dim tourMarkets As String
    Dim tourClassifications As String
    Dim customerTypes As String
    Dim agentChains As String
    Dim agentTypes As String
    Dim agentSubTypes As String
    Dim commissionTypes As String
    Dim indCust As String
    Dim states As String
    Dim offices As String
    Dim departments As String
    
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
    Dim status As String
    Dim checked As Boolean
    Dim i As Integer
    
    brands = Replace(Me.ctlGetProdSelections1.GetSelectedBrandsKey, vbTab, ",")
    packageTypes = Replace(Me.ctlGetProdSelections1.GetSelectedPackageTypesKey, vbTab, ",")
    tourMarkets = Replace(Me.ctlGetProdSelections1.GetSelectedTourMarketsKey, vbTab, ",")
    tourClassifications = Replace(Me.ctlGetProdSelections1.GetSelectedTourClassesKey, vbTab, ",")
    customerTypes = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerTypeKey, vbTab, ",")
    agentChains = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerChainKey, vbTab, ",")
    agentTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentTypeKey, vbTab, ",")
    agentSubTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentSubTypeKey, vbTab, ",")
    indCust = Replace(Me.ctlGetIndCust1.GetSelectedCustomersKey, vbTab, ",")
    offices = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
    departments = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")
    
    If lstReport.selCount = 0 Then
        Call MsgBox("Select a report.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    checked = False
    For i = 0 To 5
        If chkStat(i).Value = vbChecked Then
            checked = True
        End If
    Next i
    If checked = False Then
        Call MsgBox("Select a reservation status.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(brands) < 1 Then
        Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(packageTypes) < 1 Then
        Call MsgBox("Select a product type(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(tourMarkets) < 1 Then
        Call MsgBox("Select a tour market(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(tourClassifications) < 1 Then
        Call MsgBox("Select a tour class(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(customerTypes) < 1 Then
        Call MsgBox("Select a customer type(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(agentChains) < 1 Then
        Call MsgBox("Select an agency chain(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(agentTypes) < 1 Then
        Call MsgBox("Select an agency type(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(agentSubTypes) < 1 Then
        Call MsgBox("Select an agency sub-type(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(offices) < 1 Then
        Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Len(departments) < 1 Then
        Call MsgBox("Select a department(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    
    If lstCommissionType.selCount = 0 Then
        Call MsgBox("Select a commission type(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If lstState.selCount = 0 Then
        Call MsgBox("Select a state(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If chkStart.Value = vbChecked Then
        If dtPick(0).Value > dtPick(1).Value Then
            Call MsgBox("Departure Date criteria is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    If chkCreate.Value = vbChecked Then
        If dtPick(2).Value > dtPick(3).Value Then
            Call MsgBox("Creation Date criteria is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    
    createFromDate = ""
    createToDate = ""
    If chkCreate.Value = vbChecked Then
        createFromDate = "Date(" & Year(dtPick(2).Value) & ", " & Month(dtPick(2).Value) & ", " & day(dtPick(2).Value) & ")"
        createToDate = "Date(" & Year(dtPick(3).Value + 1) & ", " & Month(dtPick(3).Value + 1) & ", " & day(dtPick(3).Value + 1) & ")"
    End If
    startFromDate = ""
    startToDate = ""
    If chkStart.Value = vbChecked Then
        startFromDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
        startToDate = "Date(" & Year(dtPick(1).Value + 1) & ", " & Month(dtPick(1).Value + 1) & ", " & day(dtPick(1).Value + 1) & ")"
    End If
    status = ""
    For i = 0 To 5
        If chkStat(i).Value = vbChecked Then
            If status = "" Then
                status = "'" & chkStat(i).Tag & "'"
            Else
                status = status & ", '" & chkStat(i).Tag & "'"
            End If
        End If
    Next i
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
    states = ""
    If lstState.Selected(0) = True Then  'All states are selected
    Else    'only include selected states
        For i = 1 To lstState.ListCount - 1
            If lstState.Selected(i) = True Then
                If Len(states) = 0 Then
                    states = lstState.ItemData(i)
                Else
                    states = states & ", " & lstState.ItemData(i)
                End If
            End If
        Next i
    End If
    
    frmTxt = "{trip_header_view.status1} IN [" & status & "]"
    If createFromDate <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.date_entered} >= " & createFromDate & " AND {trip_header_view.date_entered} < " & createToDate
    End If
    If startFromDate <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.start_date} >= " & startFromDate & " AND {trip_header_view.start_date} < " & startToDate
    End If
    
    If Len(indCust) > 0 Then
        frmTxt = frmTxt & " AND {trip_header_view.customer_id} IN [" & indCust & "]"
    Else
        If customerTypes <> "" Then
            frmTxt = frmTxt & " AND {customer.customer_code} IN [" & customerTypes & "]"
        End If
        
        If agentChains <> "" Then
            frmTxt = frmTxt & " AND {customer.agency_chain_code} IN [" & agentChains & "]"
        End If
        
        If agentTypes <> "" Then
            frmTxt = frmTxt & " AND {customer.agency_code} IN [" & agentTypes & "]"
        End If
        
        If agentSubTypes <> "" Then
            frmTxt = frmTxt & " AND {customer.agency_subtype_code} IN [" & agentSubTypes & "]"
        End If
        
        If commissionTypes <> "" Then
            frmTxt = frmTxt & " AND {customer.commission_code} IN [" & commissionTypes & "]"
        End If
                    
        If states <> "" Then
            frmTxt = frmTxt & " AND {customer.state_id} IN [" & states & "]"
        End If
    End If
    
    If brands <> "" Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.brand_id} IN [" & brands & "]"
    End If
    If packageTypes <> "" Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.pckg_type} IN [" & packageTypes & "]"
    End If
    If tourMarkets <> "" Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.tour_market_id} IN [" & tourMarkets & "]"
    End If
    If tourClassifications <> "" Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.tour_classification_id} IN [" & tourClassifications & "]"
    End If
    If offices <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.office_id} IN [" & offices & "]"
    End If
    If departments <> "" Then
        frmTxt = frmTxt & " AND {trip_header_view.department_id} IN [" & departments & "]"
    End If
    
    
    If lstReport.ListIndex = 0 Then
        ReDim param(5)
        If startFromDate <> "" Then
            param(1) = CStr(Format(dtPick(0).Value, gDateFmt)) 'startFromDate
        Else
            param(1) = ""
        End If
        If startToDate <> "" Then
            param(2) = CStr(Format(dtPick(1).Value, gDateFmt)) 'startToDate
        Else
            param(2) = ""
        End If
        If createFromDate <> "" Then
            param(3) = CStr(Format(dtPick(2).Value, gDateFmt)) 'createFromDate
        Else
            param(3) = ""
        End If
        If createToDate <> "" Then
            param(4) = CStr(Format(dtPick(3).Value, gDateFmt)) 'createToDate
        Else
            param(4) = ""
        End If
        param(5) = FixQuote(gUSRID)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
    ElseIf lstReport.ListIndex = 1 Then
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
    End If
    
    Select Case lstReport.ListIndex
    Case 0
        rptTitle = "Resource Activity Report"
        rptName = gRPTDIR & "DTComm_trips.rpt"
    Case 1
        rptTitle = "Day Tour Commission Slips"
        rptName = gRPTDIR & "DTComm_Slips.rpt"
    End Select
    
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

End Sub
Private Sub cmdBack_Click()
    If frame(1).enabled = True Then
        frame(0).enabled = True
        frame(1).enabled = False
        frame(2).enabled = False
        frame(3).enabled = False
        frame(0).ZOrder 0
        cmdBack.enabled = False
        cmdNext.enabled = True
    ElseIf frame(2).enabled = True Then
        frame(1).enabled = True
        frame(2).enabled = False
        frame(3).enabled = True
        frame(1).ZOrder 0
        cmdBack.enabled = True
        cmdNext.enabled = True
    ElseIf frame(3).enabled = True Then
        frame(1).enabled = False
        frame(2).enabled = True
        frame(3).enabled = False
        frame(2).ZOrder 0
        cmdBack.enabled = True
        cmdNext.enabled = True
    End If
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdNext_Click()
    If frame(0).enabled = True Then
        frame(0).enabled = False
        frame(1).enabled = True
        frame(2).enabled = False
        frame(3).enabled = False
        frame(1).ZOrder 0
        cmdBack.enabled = True
        cmdNext.enabled = True
    ElseIf frame(1).enabled = True Then
        frame(0).enabled = False
        frame(1).enabled = False
        frame(2).enabled = True
        frame(3).enabled = False
        frame(2).ZOrder 0
        cmdBack.enabled = True
        cmdNext.enabled = True
    ElseIf frame(2).enabled = True Then
        frame(1).enabled = False
        frame(2).enabled = False
        frame(3).enabled = True
        frame(3).ZOrder 0
        cmdBack.enabled = True
        cmdNext.enabled = False
    End If
End Sub
Private Sub Form_Load()

    Dim txtSQL$
    Dim i As Integer

    loading = True
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = gDB.ConnectionString
    Me.ctlGetIndCust1.ConnectionString = gDB.ConnectionString
    Me.ctlGetCustSelections1.ConnectionString = gDB.ConnectionString
    Me.ctlGetOfficeDept1.ConnectionString = gDB.ConnectionString
    
    'Enable first frame fo main selection criteria
    frame(0).enabled = True
    frame(0).ZOrder 0
    
    'Enable first frame of customer selection screen
    fmeCust(1).ZOrder 0

    'Set date selection formats
    For i = 0 To 3
        dtPick(i).enabled = False
        dtPick(i).Format = dtpCustom
        dtPick(i).CustomFormat = gDateFmt
        dtPick(i).Value = Format(Now, gDateFmt)
    Next i
    
    'Load report list
    lstReport.clear
    lstReport.AddItem "Reservation List Report", 0
    lstReport.AddItem "Commission Slips", 1
    
    cmdBack.enabled = False
    
    'Load list boxes
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'COMMISSION TYPE' AND id > 0 AND description <> '' ORDER BY description"
    txtSQL$ = txtSQL$ & "; SELECT state_id, state_name FROM state WHERE country_id = 89 ORDER BY state_name"
    Call LoadBox_wText(lstCommissionType, txtSQL, 0, vALL)
    Call LoadBox_wText2(lstState, RECSET(4).NextRecordset, 0, vALL)
    
    lstReport.Selected(0) = True
    lstCommissionType.Selected(0) = True
    lstState.Selected(0) = True
    loading = False
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    Dim h   As Single
    Dim w   As Single
    On Error Resume Next
    
    If Me.height < minH Then Me.height = minH
    If Me.width < minW Then Me.width = minW
    
    With Me.frame(0)
        .height = Me.height - (.Top + Me.pBox1.height + 450)
        .width = Me.width - 300
        Me.frame(1).height = .height
        Me.frame(2).height = .height
        Me.frame(3).height = .height
        Me.frame(1).width = .width
        Me.frame(2).width = .width
        Me.frame(3).width = .width
        Me.TabStrip2.height = .height - (.Top + 450)
        Me.TabStrip2.width = .width - 300
    End With
    With Me.TabStrip2
        For i = Me.fmeCust.LBound To Me.fmeCust.UBound
            Me.fmeCust(i).Top = .ClientTop
            Me.fmeCust(i).height = .ClientHeight
            Me.fmeCust(i).width = .ClientWidth
            Me.fmeCust(i).Left = .ClientLeft
        Next i
    End With
    With Me.fmeCust(1)
        w = .width - 450
        h = .height - 300
        Me.ctlGetCustSelections1.width = w
        Me.ctlGetCustSelections1.height = h
        Me.ctlGetIndCust1.width = w
        Me.ctlGetIndCust1.height = h
        Me.ctlGetProdSelections1.width = w
        'Me.ctlGetProdSelections1.height = h
        Me.ctlGetOfficeDept1.width = w
        Me.ctlGetOfficeDept1.height = h
    End With
End Sub
Private Sub lstCommissionType_Click()
    Dim i As Integer
    If loading Then Exit Sub
    If lstCommissionType.ListIndex = 0 Then
        For i = 1 To lstCommissionType.ListCount - 1
            lstCommissionType.Selected(i) = False
        Next i
    Else
        lstCommissionType.Selected(0) = False
    End If
End Sub
Private Sub lstState_Click()
    Dim i As Integer
    If loading Then Exit Sub
    If lstState.ListCount = 1 Then
        lstState.Selected(0) = True
        Exit Sub
    End If
    If lstState.ListIndex = 0 Then
        For i = 1 To lstState.ListCount - 1
            lstState.Selected(i) = False
        Next i
    Else
        lstState.Selected(0) = False
    End If
End Sub
Private Sub TabStrip2_Click()
    Dim X As Integer

    fmeCust(TabStrip2.SelectedItem.Index).ZOrder 0
    For X = 1 To 4
        If X = TabStrip2.SelectedItem.Index Then
            fmeCust(X).enabled = True
            fmeCust(X).Visible = True
        Else
            fmeCust(X).enabled = False
            fmeCust(X).Visible = False
        End If
    Next X
End Sub
