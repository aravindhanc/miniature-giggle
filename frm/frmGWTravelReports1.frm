VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGWTravelReports1 
   Caption         =   "GW Travel Tour Reports"
   ClientHeight    =   7305
   ClientLeft      =   5055
   ClientTop       =   3150
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   5685
   Begin VB.Frame Frame1 
      Height          =   6855
      Left            =   240
      TabIndex        =   19
      Top             =   240
      Width           =   5295
      Begin VB.Frame frame01 
         Caption         =   "Select a Tour :"
         Height          =   2655
         Left            =   120
         TabIndex        =   21
         Top             =   3360
         Width           =   5055
         Begin VB.CheckBox chkPastDates 
            Caption         =   "Include Past Tour Series"
            Height          =   375
            Left            =   2280
            TabIndex        =   33
            Top             =   840
            Width           =   2055
         End
         Begin VB.CheckBox chkOptionBookings 
            Caption         =   "Include Option Bookings?"
            Height          =   255
            Left            =   1320
            TabIndex        =   16
            Top             =   2160
            Width           =   2535
         End
         Begin VB.CheckBox chkWaitlistPax 
            Caption         =   "Include Waitlist Passengers?"
            Height          =   255
            Left            =   1320
            TabIndex        =   15
            Top             =   1800
            Width           =   2535
         End
         Begin VB.ComboBox cmbGroup 
            Height          =   315
            Left            =   1320
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1320
            Width           =   3015
         End
         Begin VB.ComboBox cmbTour 
            Height          =   315
            Left            =   1320
            TabIndex        =   13
            Top             =   360
            Width           =   3015
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Dept. Date :"
            Height          =   255
            Left            =   240
            TabIndex        =   23
            Top             =   1350
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Tour :"
            Height          =   255
            Left            =   720
            TabIndex        =   22
            Top             =   390
            Width           =   495
         End
      End
      Begin VB.CommandButton cmdReport 
         Caption         =   "View Report"
         Height          =   375
         Left            =   240
         TabIndex        =   17
         Top             =   6240
         Width           =   1695
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "Exit"
         Height          =   375
         Left            =   2760
         TabIndex        =   18
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Frame Frame2 
         Caption         =   "Select a report :"
         Height          =   3015
         Index           =   0
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   5055
         Begin VB.OptionButton optRpt 
            Caption         =   "Additional Services"
            Height          =   195
            Index           =   12
            Left            =   120
            TabIndex        =   0
            Top             =   360
            Value           =   -1  'True
            Width           =   2415
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Tour Details"
            Height          =   195
            Index           =   11
            Left            =   3240
            TabIndex        =   12
            Top             =   2160
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Tour Status"
            Height          =   195
            Index           =   10
            Left            =   3240
            TabIndex        =   11
            Top             =   1800
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Baggage Check"
            Height          =   195
            Index           =   9
            Left            =   120
            TabIndex        =   1
            Top             =   720
            Width           =   2895
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Marketing Report"
            Height          =   195
            Index           =   8
            Left            =   3240
            TabIndex        =   10
            Top             =   1440
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Airline Seat Request"
            Height          =   195
            Index           =   7
            Left            =   3120
            TabIndex        =   9
            Top             =   1080
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Special Requirements List"
            Height          =   195
            Index           =   6
            Left            =   120
            TabIndex        =   6
            Top             =   2520
            Width           =   2895
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Address Labels"
            Height          =   195
            Index           =   5
            Left            =   3360
            TabIndex        =   8
            Top             =   720
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Passport && Immigration List"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   5
            Top             =   2160
            Width           =   2535
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Passenger List"
            Height          =   195
            Index           =   1
            Left            =   3360
            TabIndex        =   7
            Top             =   360
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Insurance List"
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   2
            Top             =   1080
            Width           =   2655
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Name Badges"
            Height          =   195
            Index           =   3
            Left            =   120
            TabIndex        =   4
            Top             =   1800
            Width           =   2415
         End
         Begin VB.OptionButton optRpt 
            Caption         =   "Master && Emergency Contact List"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   3
            Top             =   1440
            Width           =   2895
         End
      End
      Begin VB.Frame frame02 
         Caption         =   "Select a Date Range :"
         Height          =   2175
         Left            =   120
         TabIndex        =   24
         Top             =   3360
         Width           =   5055
         Begin MSComCtl2.DTPicker dtPick01 
            Height          =   300
            Left            =   2280
            TabIndex        =   27
            Top             =   360
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   49872899
            CurrentDate     =   36942
         End
         Begin MSComCtl2.DTPicker dtPick02 
            Height          =   300
            Left            =   2280
            TabIndex        =   28
            Top             =   720
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   49872899
            CurrentDate     =   36942
         End
         Begin MSComCtl2.DTPicker dtPick03 
            Height          =   300
            Left            =   2280
            TabIndex        =   29
            Top             =   1200
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   49872899
            CurrentDate     =   36942
         End
         Begin MSComCtl2.DTPicker dtPick04 
            Height          =   300
            Left            =   2280
            TabIndex        =   30
            Top             =   1560
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   49872899
            CurrentDate     =   36942
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Start Date (nett activity) :"
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   1200
            Width           =   2055
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "End Date (nett activity) :"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   1560
            Width           =   2055
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "End Date :"
            Height          =   255
            Left            =   960
            TabIndex        =   26
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Start Date :"
            Height          =   255
            Left            =   960
            TabIndex        =   25
            Top             =   390
            Width           =   1095
         End
      End
   End
End
Attribute VB_Name = "frmGWTravelReports1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub cmbTour_Click()
Dim txtSQL As String

'Load tour box
cmbGroup.clear
If Len(cmbTour.List(cmbTour.listIndex)) > 0 Then
    txtSQL = "SELECT DISTINCT group_id, group_desc FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " AND package_id > 0 "
    Call LoadBox(cmbGroup, txtSQL, 0)
End If

End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL As String

'Load tour box
If KeyAscii = vbKeyReturn Then
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If
End If

End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL As String

    'Load tour box
    If cmbTour.listIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If
End Sub


Private Sub cmdExit_Click()
    'Exit
    Unload Me

End Sub

Private Sub cmdReport_Click()
    Dim frmTxt As String
    Dim frmGrpTxt As String
    Dim sort() As String
    Dim param() As String
    Dim subfrmTxt() As String
    Dim rptTitle As String
    Dim rptName As String
    Dim Status As String
    Dim checked As Boolean
    Dim i As Integer
    
    'Validate selections
    If optRpt(0).Value = True _
        Or optRpt(1).Value = True _
        Or optRpt(2).Value = True _
        Or optRpt(3).Value = True _
        Or optRpt(4).Value = True _
        Or optRpt(5).Value = True _
        Or optRpt(6).Value = True _
        Or optRpt(7).Value = True _
        Or optRpt(8).Value = True _
        Or optRpt(9).Value = True _
        Or optRpt(11).Value = True _
        Or optRpt(12).Value = True Then
    
        If cmbTour.listIndex < 0 Or cmbGroup.listIndex < 0 Then
            Call MsgBox("Select a tour and departure date.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        ReDim param(4)
        param(1) = CStr(cmbTour.ItemData(cmbTour.listIndex))
        param(2) = CStr(cmbGroup.ItemData(cmbGroup.listIndex))
        param(3) = CStr(chkWaitlistPax.Value)
        param(4) = CStr(chkOptionBookings.Value)
    ElseIf optRpt(10).Value = True Then
        
        If CDate(dtPick01.Value) > CDate(dtPick02.Value) Then
            Call MsgBox("Start Date must be greater than End Date.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        If CDate(dtPick03.Value) > CDate(dtPick04.Value) Then
            Call MsgBox("Start Date(nett activity) must be greater than End Date(nett activity).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        ReDim param(4)
        param(1) = CStr(Format(dtPick01.Value, gDateFmt))
        param(2) = CStr(Format(dtPick02.Value, gDateFmt))
        param(3) = CStr(Format(dtPick03.Value, gDateFmt))
        param(4) = CStr(Format(dtPick04.Value, gDateFmt))
    End If
    
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""

    If optRpt(0).Value = True Then
        rptTitle = "GW Travel - Passport & Immigration List"
        rptName = gRPTDIR & "GW_PassportList.rpt"
    ElseIf optRpt(1).Value = True Then
        rptTitle = "GW Travel - Passenger List"
        rptName = gRPTDIR & "GW_Paxlist.rpt"
    ElseIf optRpt(2).Value = True Then
        rptTitle = "GW Travel - Insurance List"
        rptName = gRPTDIR & "GW_InsuranceList.rpt"
    ElseIf optRpt(3).Value = True Then
        rptTitle = "GW Travel - Name Badges & Bag Tags"
        rptName = gRPTDIR & "GW_NameBadges.rpt"
    ElseIf optRpt(4).Value = True Then
        rptTitle = "GW Travel - Master & Emergency Contact List"
        rptName = gRPTDIR & "GW_EmergencyList.rpt"
    ElseIf optRpt(5).Value = True Then
        rptTitle = "GW Travel - Address Labels"
        rptName = gRPTDIR & "GW_AddressLabels.rpt"
    ElseIf optRpt(6).Value = True Then
        rptTitle = "GW Travel - Special Requirements List"
        rptName = gRPTDIR & "GW_SpecialRequirements.rpt"
    ElseIf optRpt(7).Value = True Then
        rptTitle = "GW Travel - Airline Seat Request List"
        rptName = gRPTDIR & "GW_AirlineSeatRequest.rpt"
    ElseIf optRpt(8).Value = True Then
        rptTitle = "GW Travel - Marketing Report"
        rptName = gRPTDIR & "GW_Marketing.rpt"
    ElseIf optRpt(9).Value = True Then
        rptTitle = "GW Travel - Baggage Check List"
        rptName = gRPTDIR & "CC_BaggageCheck.rpt"
    ElseIf optRpt(10).Value = True Then
        rptTitle = "GW Travel - Tour Status List"
        rptName = gRPTDIR & "GW_TourStatus.rpt"
    ElseIf optRpt(11).Value = True Then
        rptTitle = "GW Travel - Tour Details"
        rptName = gRPTDIR & "GW_TourDetails.rpt"
    ElseIf optRpt(12).Value = True Then
        rptTitle = "GW Travel - Additional Services"
        rptName = gRPTDIR & "GW_AdditionalServices.rpt"
    End If
    
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
End Sub

Private Sub Form_Load()
    cmbTour.clear
    cmbGroup.clear
    
    dtPick01.Format = dtpCustom
    dtPick01.CustomFormat = gDateFmt
    dtPick01.Value = Format(Now, gDateFmt)
    dtPick02.Format = dtpCustom
    dtPick02.CustomFormat = gDateFmt
    dtPick02.Value = Format(Now, gDateFmt)
    dtPick03.Format = dtpCustom
    dtPick03.CustomFormat = gDateFmt
    dtPick03.Value = Format(Now, gDateFmt)
    dtPick04.Format = dtpCustom
    dtPick04.CustomFormat = gDateFmt
    dtPick04.Value = Format(Now, gDateFmt)
    
End Sub

Private Sub optRpt_Click(Index As Integer)
    If Index = 10 Then
        frame02.ZOrder 0
    Else
        frame01.ZOrder 0
    End If
End Sub
