VERSION 5.00
Begin VB.Form frmTransfer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tour Manifests"
   ClientHeight    =   7380
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   8820
   Icon            =   "frmTransfer.frx":0000
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   8820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   8820
      TabIndex        =   2
      Top             =   6885
      Width           =   8820
      Begin VB.CommandButton cmdNav 
         Caption         =   "Exit"
         Height          =   312
         Index           =   1
         Left            =   6720
         TabIndex        =   14
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "Report"
         Height          =   312
         Index           =   4
         Left            =   1440
         MaskColor       =   &H00000000&
         TabIndex        =   3
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   6675
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8640
      Begin VB.CheckBox chkWaitlist 
         Caption         =   "Include waitlist passengers"
         Height          =   375
         Left            =   4080
         TabIndex        =   15
         Top             =   3360
         Value           =   1  'Checked
         Width           =   2295
      End
      Begin VB.Frame Frame3 
         Caption         =   "Report Options"
         Height          =   5535
         Left            =   240
         TabIndex        =   12
         Top             =   720
         Width           =   3615
         Begin VB.ListBox lstReport 
            Height          =   4785
            ItemData        =   "frmTransfer.frx":000C
            Left            =   120
            List            =   "frmTransfer.frx":0013
            Style           =   1  'Checkbox
            TabIndex        =   13
            Top             =   360
            Width           =   3255
         End
      End
      Begin VB.Frame fratur 
         Height          =   1575
         Index           =   5
         Left            =   4080
         TabIndex        =   6
         Top             =   1680
         Width           =   4455
         Begin VB.CheckBox chkPastDates 
            Caption         =   "Include Past Tour Series"
            Height          =   375
            Left            =   840
            TabIndex        =   9
            Top             =   1080
            Width           =   2295
         End
         Begin VB.ComboBox cmbGroup 
            Height          =   315
            Left            =   840
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   720
            Width           =   3495
         End
         Begin VB.ComboBox cmbTour 
            Height          =   315
            Left            =   840
            TabIndex        =   7
            Text            =   "cmbTour"
            Top             =   240
            Width           =   3495
         End
         Begin VB.Label lbl 
            Caption         =   "Group:"
            Height          =   255
            Index           =   3
            Left            =   240
            TabIndex        =   11
            Top             =   720
            Width           =   495
         End
         Begin VB.Label lbl 
            Caption         =   "Tour:"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   10
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Manifest Search Criteria"
         Height          =   855
         Left            =   4080
         TabIndex        =   4
         Top             =   720
         Width           =   4455
         Begin VB.OptionButton opt 
            Caption         =   "By Tour"
            Height          =   255
            Index           =   2
            Left            =   840
            TabIndex        =   5
            Top             =   360
            Value           =   -1  'True
            Width           =   975
         End
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "Tour Manifests"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   960
         TabIndex        =   1
         Top             =   360
         Width           =   6375
      End
   End
End
Attribute VB_Name = "frmTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

Const title As String = "Transfers"
Dim Loading As Integer
Dim Step As Integer

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' dc-mod #1541
' kt-mod    APP-5727 - New Operational report for Vancouver Ops for 2018 Season
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub cmbTour_Click()
Dim txtSQL$
    cmbGroup.clear
    If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
        txtSQL$ = "SELECT DISTINCT group_id, group_desc, convert(datetime, group_desc) FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 ORDER BY convert(datetime, group_desc)"
        Call LoadBox(cmbGroup, txtSQL, 0)
    End If
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL$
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
Dim txtSQL$
    If Loading Then Exit Sub
    
    If cmbTour.ListIndex >= 0 Then Exit Sub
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

Private Sub cmdNav_Click(Index As Integer)
 
    Select Case Index
    Case 0:     'Help

    Case 1:     'Cancel
        Unload Me

    Case 4:     'Finish
        Call loadReport

    End Select
'
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    
    Call InitForm(Me)
    'load status box
    lstReport.clear
    lstReport.AddItem "All"
    lstReport.ItemData(lstReport.NewIndex) = -1
    lstReport.AddItem "Pickup"
    lstReport.ItemData(lstReport.NewIndex) = 0
    lstReport.AddItem "Dropoff"
    lstReport.ItemData(lstReport.NewIndex) = 1
    lstReport.AddItem "TD Pax Departure List"
    lstReport.ItemData(lstReport.NewIndex) = 3
    lstReport.AddItem "TD Pax Passport List"
    lstReport.ItemData(lstReport.NewIndex) = 4
    lstReport.AddItem "TD Emerg Contact List"
    lstReport.ItemData(lstReport.NewIndex) = 5
    lstReport.AddItem "TD Sail Experience List"
    lstReport.ItemData(lstReport.NewIndex) = 6
    lstReport.AddItem "TD Viamare"
    lstReport.ItemData(lstReport.NewIndex) = 7
    lstReport.AddItem "Baggage Check Report"
    lstReport.ItemData(lstReport.NewIndex) = 8
    lstReport.AddItem "Tour Departure Transfers"
    lstReport.ItemData(lstReport.NewIndex) = 9
    lstReport.AddItem "Passport List Report - Cust Details"
    lstReport.ItemData(lstReport.NewIndex) = 10
    lstReport.AddItem "Passport List Report - Pax Details"
    lstReport.ItemData(lstReport.NewIndex) = 11
    lstReport.AddItem "Customer Details By Tour"
    lstReport.ItemData(lstReport.NewIndex) = 12
    lstReport.AddItem "Passenger List For Clients"
    lstReport.ItemData(lstReport.NewIndex) = 13
    lstReport.AddItem "Passenger Supplier List"
    lstReport.ItemData(lstReport.NewIndex) = 14
    lstReport.AddItem "Pax Detail Summary"
    lstReport.ItemData(lstReport.NewIndex) = 15
    
    lstReport.ListIndex = 1
        
    cmbTour.clear
    cmbGroup.clear
    
    Loading = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub loadReport()
Dim frmTxt$, tmpVal$
Dim rcds&
Dim flag As Boolean
Dim i%, Crit%
Dim txtSQL As String
Dim param() As String
Dim SortArry() As String
Dim subfrmTxt() As String
Dim rptTitle As String, ReportTitle As String
Dim rptName As String

    ReDim SortArry(0)
    ReDim param(0)
    ReDim subfrmTxt(0)
    
    On Error GoTo LR_ERR
    
    If cmbTour.ListIndex < 0 Or cmbGroup.ListIndex < 0 Then
        Call MsgBox("Please select a Tour/Group Departure.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    frmTxt = ""
    ReDim param(4)
    'Get brand attribute of precursor package in this tour series
    txtSQL = "SELECT package_header.brand_id FROM dbo.tour (nolock) INNER JOIN dbo.package_header (nolock) ON tour.package_id = package_header.package_id WHERE tour_id = " & CDbl(cmbTour.ItemData(cmbTour.ListIndex)) & " AND group_id = " & CDbl(cmbGroup.ItemData(cmbGroup.ListIndex)) & " AND precursor = 1"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        param(1) = CStr(RECSET(0)("brand_id"))
    Else
        param(1) = "0"
    End If
    param(2) = CDbl(chkWaitlist.Value)
    param(3) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
    param(4) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))

    If lstReport.Selected(0) = True Or lstReport.Selected(1) = True Then
        rptName = "transfer_Tour_Pickup.rpt"
        Call ViewReport("Pickup Manifest", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(2) = True Then
        rptName = "transfer_Tour_DropOff.rpt"
        Call ViewReport("Dropoff Manifest", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    
    If lstReport.Selected(0) = True Or lstReport.Selected(3) = True Then
    'TD Pax departure report
        rptName = "pax_dep_list.rpt"
        Call ViewReport("Passenger Departure List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(4) = True Then
    'TD Pax passport and Insurance report
        rptName = "pax_passport_list.rpt"
        Call ViewReport("Passenger Passport and Insurance List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(5) = True Then
    'TD Pax emergency contact report
        rptName = "pax_emerg_list.rpt"
        Call ViewReport("Passenger Emergency Contact and Medical Conditions List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(6) = True Then
    'TD Pax sail exp report
        rptName = "pax_sail_exp_list.rpt"
        Call ViewReport("Passenger Sail Experience List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(7) = True Then
    'TD Pax Viamare report
        rptName = "pax_viamare_list.rpt"
        Call ViewReport("Viamare Sailing List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(8) = True Then
    'Baggage Check report
        ReDim param(2)
        param(1) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(2) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "baggagecheck.rpt"
        Call ViewReport("Baggage Check", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(9) = True Then
    'Tour Departure Transfers
        ReDim param(2)
        param(1) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(2) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "TourDepTransfer.rpt"
        Call ViewReport("Tour Departure Transfers", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(10) = True Then
    'Passport List - Cust Details
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "PassportList.rpt"
        Call ViewReport("Passport List - Cust Details", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(11) = True Then
    'Passport List - Pax Details
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "PassportList1.rpt"
        Call ViewReport("Passport List - Pax Details", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(12) = True Then
    'Customer Details By Tour
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "CustDetByTour.rpt"
        Call ViewReport("Customer Details By Tour", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(13) = True Then
    'Passenger List for Clients
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "ClientPaxList.rpt"
        Call ViewReport("Passenger List for Clients", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    If lstReport.Selected(0) = True Or lstReport.Selected(14) = True Then
    'Passenger Supplier List
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "pax_dep_list_supplier.rpt"
        Call ViewReport("Passenger Supplier List", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
    
    If lstReport.Selected(0) = True Or lstReport.Selected(15) = True Then
    'Pax Detail Summary
        ReDim param(3)
        param(1) = CDbl(chkWaitlist.Value)
        param(2) = CDbl(cmbTour.ItemData(cmbTour.ListIndex))
        param(3) = CDbl(cmbGroup.ItemData(cmbGroup.ListIndex))
        
        rptName = "PaxDetailSummaryAdmin.rpt"
        Call ViewReport("Pax Detail Summary", gRPTDIR & rptName, frmTxt, param(), SortArry(), "", subfrmTxt())
    End If
LR_END:
    Exit Sub
LR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LR_END
End Sub

Private Sub lstReport_Click()
Dim i As Integer

    If lstReport.ListIndex = 0 Then
        For i = 1 To lstReport.ListCount - 1
            lstReport.Selected(i) = False
        Next i
    ElseIf lstReport.Selected(lstReport.ListIndex) = True And lstReport.Selected(0) = True Then
        lstReport.Selected(0) = False
    End If

End Sub

