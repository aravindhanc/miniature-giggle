VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPriceBreakdown 
   Caption         =   "Price Breakdown Report"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9360
   Icon            =   "frmPriceBreakdown.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8025
   ScaleWidth      =   9360
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pbox1 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9360
      TabIndex        =   20
      Top             =   7530
      Width           =   9360
      Begin VB.CommandButton cmdRpt 
         Caption         =   "E&xport"
         Height          =   312
         Index           =   1
         Left            =   6240
         MaskColor       =   &H00000000&
         TabIndex        =   29
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Grid"
         Height          =   312
         Index           =   0
         Left            =   4560
         MaskColor       =   &H00000000&
         TabIndex        =   24
         Tag             =   "104"
         Top             =   120
         Visible         =   0   'False
         Width           =   1092
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "&Next >"
         Height          =   312
         Left            =   3000
         MaskColor       =   &H00000000&
         TabIndex        =   23
         Tag             =   "103"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdBack 
         Caption         =   "< &Back"
         Height          =   312
         Left            =   1800
         MaskColor       =   &H00000000&
         TabIndex        =   22
         Tag             =   "102"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   312
         Left            =   120
         MaskColor       =   &H00000000&
         TabIndex        =   21
         Tag             =   "101"
         Top             =   120
         Width           =   1092
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "General Selections"
      Height          =   7335
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9135
      Begin VB.Frame fraStatus 
         Caption         =   "Status"
         Height          =   2175
         Left            =   4920
         TabIndex        =   44
         Top             =   240
         Width           =   2295
         Begin VB.ListBox lstStatus 
            Height          =   1410
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   46
            Top             =   240
            Width           =   2055
         End
         Begin VB.CommandButton cmdStatusUncheck 
            Caption         =   "Check All"
            Height          =   375
            Left            =   360
            TabIndex        =   45
            Tag             =   "U"
            Top             =   1680
            Width           =   1455
         End
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Clear"
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   39
         Top             =   3720
         Width           =   1215
      End
      Begin VB.CommandButton cmdSelAll 
         Caption         =   "Select All"
         Height          =   375
         Index           =   0
         Left            =   1200
         TabIndex        =   38
         Top             =   3720
         Width           =   1215
      End
      Begin VB.Frame fraTour 
         Height          =   1215
         Left            =   120
         TabIndex        =   34
         Top             =   2400
         Width           =   7095
         Begin VB.CheckBox chkPastDates 
            Caption         =   "Include Past Tour Series"
            Height          =   375
            Left            =   3480
            TabIndex        =   47
            Top             =   240
            Width           =   2055
         End
         Begin VB.ComboBox cmbGroup 
            Height          =   315
            Index           =   1
            Left            =   2880
            TabIndex        =   41
            Top             =   720
            Width           =   1575
         End
         Begin VB.CommandButton cmdClearTour 
            Caption         =   "Clear"
            Height          =   375
            Left            =   6000
            TabIndex        =   40
            Top             =   240
            Width           =   975
         End
         Begin VB.ComboBox cmbTour 
            Height          =   315
            Left            =   600
            TabIndex        =   36
            Top             =   240
            Width           =   2775
         End
         Begin VB.ComboBox cmbGroup 
            Height          =   315
            Index           =   0
            Left            =   840
            TabIndex        =   35
            Top             =   720
            Width           =   1695
         End
         Begin VB.Label Label5 
            Caption         =   "Tour:"
            Height          =   255
            Left            =   120
            TabIndex        =   43
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label3 
            Caption         =   "to"
            Height          =   255
            Left            =   2640
            TabIndex        =   42
            Top             =   720
            Width           =   375
         End
         Begin VB.Label lblDepDate 
            Caption         =   "Depart:"
            Height          =   255
            Left            =   120
            TabIndex        =   37
            Top             =   720
            Width           =   615
         End
      End
      Begin VB.ListBox lstCurr 
         Columns         =   2
         ForeColor       =   &H00008000&
         Height          =   2760
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   27
         Top             =   4200
         Width           =   8775
      End
      Begin VB.Frame fraComp 
         Caption         =   "Company"
         Height          =   735
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   4575
         Begin VB.ListBox lstComp 
            Height          =   285
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   26
            Top             =   240
            Width           =   4335
         End
      End
      Begin VB.Frame fraOpt 
         Caption         =   "Date Type"
         Height          =   1335
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   1080
         Width           =   4575
         Begin VB.OptionButton optDType 
            Caption         =   "Booking Date"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   6
            Top             =   960
            Width           =   1455
         End
         Begin VB.OptionButton optDType 
            Caption         =   "Departure Date"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   3
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton optDType 
            Caption         =   "Return Date"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   5
            Top             =   600
            Width           =   1335
         End
         Begin MSComCtl2.DTPicker SDate 
            Height          =   315
            Left            =   2880
            TabIndex        =   2
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   49872897
            CurrentDate     =   37935
         End
         Begin MSComCtl2.DTPicker EDate 
            Height          =   315
            Left            =   2880
            TabIndex        =   4
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   49872897
            CurrentDate     =   37935
         End
         Begin VB.Label Label1 
            Caption         =   "From"
            Height          =   255
            Index           =   0
            Left            =   2160
            TabIndex        =   8
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "To"
            Height          =   255
            Index           =   1
            Left            =   2160
            TabIndex        =   7
            Top             =   600
            Width           =   495
         End
      End
      Begin VB.Label Label4 
         Caption         =   "Currency"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   28
         Top             =   3840
         Width           =   735
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Office and Department"
      Height          =   4215
      Index           =   4
      Left            =   120
      TabIndex        =   15
      Top             =   360
      Width           =   7095
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3615
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   6376
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Agency Status/Commission Types"
      Height          =   3615
      Index           =   6
      Left            =   480
      TabIndex        =   19
      Top             =   360
      Width           =   7095
      Begin VB.ListBox lstCommTypes 
         Height          =   2985
         Left            =   3000
         Style           =   1  'Checkbox
         TabIndex        =   32
         Top             =   480
         Width           =   3855
      End
      Begin VB.ListBox lstAgentStatus 
         ForeColor       =   &H00000000&
         Height          =   2760
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   30
         Top             =   480
         Width           =   2655
      End
      Begin VB.Label Label2 
         Caption         =   "Commisson Types"
         Height          =   255
         Left            =   3000
         TabIndex        =   33
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label lblAgentStatus 
         Caption         =   "Agency Status"
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Country State"
      Height          =   4095
      Index           =   5
      Left            =   720
      TabIndex        =   17
      Top             =   240
      Width           =   6615
      Begin Odyssey.ctlGetCtrySelections ctlGetCtrySelections1 
         Height          =   3495
         Left            =   240
         TabIndex        =   18
         Top             =   360
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   6165
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Product Selections"
      Height          =   3255
      Index           =   3
      Left            =   240
      TabIndex        =   13
      Top             =   360
      Width           =   7095
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2775
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   4895
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Specific Customers"
      Height          =   4215
      Index           =   2
      Left            =   120
      TabIndex        =   11
      Top             =   360
      Width           =   6615
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   3735
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   6588
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Customer Selections"
      Height          =   3255
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   720
      Width           =   7215
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   2775
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   4895
      End
   End
End
Attribute VB_Name = "frmPriceBreakdown"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

Const lcMinW    As Long = 9180
Const lcMinH    As Long = 5580

Const maxFrames                         As Integer = 7
Dim reportFrameNum(0 To maxFrames - 1)  As Integer
Dim frameCaption(0 To maxFrames - 1)    As String
Dim numFrames                           As Integer
Dim reportQry                           As String
Dim qRS                                 As ADODB.Recordset
Dim Loading                             As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub

Private Sub cmbTour_Click()
    Dim txtSQL$
    If Not Loading Then
        cmbGroup(0).clear
        cmbGroup(1).clear
        If Len(cmbTour.List(cmbTour.listIndex)) > 0 Then
            txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " AND package_id > 0 "
            Call LoadBox(cmbGroup(0), txtSQL, 0)
            Call LoadBox(cmbGroup(1), txtSQL, 0)
        End If
    End If
End Sub
Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    Dim txtSQL$
    If Not Loading Then
        If KeyAscii = 13 Then
            If cmbTour.listIndex >= 0 Then Exit Sub
            If Len(Trim$(cmbTour.Text)) <= 0 Then Exit Sub
            If IsNumeric(cmbTour.Text) = True Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
            Else
                ' dc-mod #1541
                sKeyword = cmbTour.Text
                ' end
                If chkPastDates.Value = vbChecked Then
                    txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
                Else
                    txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
                End If
            End If
            cmbTour.clear
            If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                cmbTour.clear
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
    End If
End Sub
Private Sub cmbTour_LostFocus()
    Dim txtSQL$
    If Not Loading Then
        If cmbTour.listIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbTour.Text)) <= 0 Then Exit Sub
        If IsNumeric(cmbTour.Text) = True Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
            If chkPastDates.Value = vbChecked Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
            Else
                txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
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
Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdBack_Click()

    Dim i   As Integer
    Dim j   As Integer
    Dim v   As Integer
    
    v = -1
    For i = Me.frameSel.LBound To Me.frameSel.UBound
        If Me.frameSel(i).Visible Then
            j = 0
            Do Until v > -1 Or j > numFrames - 1
                If reportFrameNum(j) = i Then
                    v = j
                Else
                    j = j + 1
                End If
            Loop
            Me.frameSel(i).Visible = False
        End If
    Next i
    v = v - 1
    If v < 0 Then v = numFrames - 1
    If v > -1 Then
        Me.frameSel(reportFrameNum(v)).Caption = _
                frameCaption(reportFrameNum(v)) & "    - Step " & v + 1 & _
                " of " & numFrames
        Me.frameSel(reportFrameNum(v)).Visible = True
    End If
    
    EnableNextBack v
    
End Sub
Private Sub cmdClearTour_Click()
    Me.cmbGroup(0).clear
    Me.cmbGroup(1).clear
    Me.cmbTour.clear
End Sub
Private Sub cmdNext_Click()
    
    Dim i   As Integer
    Dim j   As Integer
    Dim v   As Integer
    
    v = -1
    For i = Me.frameSel.LBound To Me.frameSel.UBound
        If Me.frameSel(i).Visible Then
            j = 0
            Do Until v > -1 Or j > numFrames - 1
                If reportFrameNum(j) = i Then
                    v = j
                Else
                    j = j + 1
                End If
            Loop
            Me.frameSel(i).Visible = False
        End If
    Next i
    v = v + 1
    If v > numFrames - 1 Then v = 0
    Me.frameSel(reportFrameNum(v)).Caption = _
            frameCaption(reportFrameNum(v)) & "    - Step " & v + 1 & _
            " of " & numFrames
    Me.frameSel(reportFrameNum(v)).Visible = True
    
    EnableNextBack v
    
End Sub
Private Sub cmdRpt_Click(Index As Integer)
    RunRpt Index
End Sub
Private Sub cmdSelAll_Click(Index As Integer)
    Dim b       As Boolean
    Dim i       As Integer
    If Index = 0 Then
        b = True
    Else
        b = False
    End If
    For i = 0 To Me.lstCurr.ListCount - 1
        Me.lstCurr.Selected(i) = b
    Next i
End Sub

Private Sub cmdStatusUncheck_Click()
Dim i As Integer

    If cmdStatusUncheck.Tag = "U" Then
        For i = 0 To lstStatus.ListCount - 1
            If lstStatus.Selected(i) = False Then
               lstStatus.Selected(i) = True
            End If
        Next i
        cmdStatusUncheck.Caption = "Uncheck All"
        cmdStatusUncheck.Tag = "C"
    Else
        For i = 0 To lstStatus.ListCount - 1
            If lstStatus.Selected(i) = True Then
               lstStatus.Selected(i) = False
            End If
        Next i
        cmdStatusUncheck.Caption = "Check All"
        cmdStatusUncheck.Tag = "U"
    End If
End Sub

Private Sub Form_Activate()
    Loading = False
    Form_Initialize
End Sub
Private Sub Form_Initialize()
    
    Dim x       As String
    Dim t       As Long
    Dim i       As Integer
    
    reportFrameNum(0) = 0
    reportFrameNum(1) = 1
    reportFrameNum(2) = 2
    reportFrameNum(3) = 3
    reportFrameNum(4) = 4
    reportFrameNum(5) = 5
    reportFrameNum(6) = 6
    numFrames = 7
    cmdBack_Click
    cmdNext_Click
    EnableNextBack 0
    cmdSelAll_Click 0
    reportQry = "usp_price_breakdown_rep"

End Sub
Private Sub Form_Load()
    
    Dim txtSQL      As String
    Dim i           As Integer
    Dim x           As String
    Dim d           As Date
    Dim m           As Long
    Dim Y           As Long
    
    Loading = True
    
    For i = 0 To maxFrames - 1
        frameCaption(i) = Me.frameSel(i).Caption
    Next i
    
    x = gDB.ConnectionString
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetCtrySelections1.ConnectionString = x
    
    LoadCurrencies
    LoadCompanies
    LoadAgencyStatus
    LoadCommissionTypes
    
    With Me.lstStatus
        .clear
        .AddItem "Confirmed" 'Q
        .ItemData(.NewIndex) = 0
        .AddItem "Operation" 'O
        .ItemData(.NewIndex) = 1
        .AddItem "Option" 'U
        .ItemData(.NewIndex) = 2
        'Cancelled & Cancelled Option are not applicable to this report
        '.AddItem "Cancelled" 'X
        '.ItemData(.NewIndex) = 2
        '.AddItem "Cancelled Option" 'XU
        '.ItemData(.NewIndex) = 4
    End With
    
    Me.optDType(0) = True
    m = Month(Date)
    Y = Year(Date)
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    d = DateAdd("d", -1, d)
    Me.EDate.Value = d
    
    m = m - 1
    If m < 1 Then
        m = 12
        Y = Y - 1
    End If
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    Me.SDate.Value = d
    
    For i = Me.frameSel.LBound To Me.frameSel.UBound
        Me.frameSel(i).Visible = False
    Next i
    Me.frameSel(0).Visible = True
    cmdNext_Click
    cmdBack_Click
    
    Call InitForm(Me)
    
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    
    On Error Resume Next
    
    If Me.width < lcMinW Then Me.width = lcMinW
    If Me.height < lcMinH Then Me.height = lcMinH
    
    For i = Me.frameSel.LBound To Me.frameSel.UBound
        Me.frameSel(i).Top = Me.ScaleTop
        Me.frameSel(i).Left = Me.ScaleLeft
        Me.frameSel(i).width = Me.ScaleWidth
        Me.frameSel(i).height = Me.ScaleHeight - (Me.pBox1.height + 50)
    Next i
    Me.ctlGetCustSelections1.Left = 240
    Me.ctlGetCustSelections1.Top = 360
    Me.ctlGetCustSelections1.width = Me.ScaleWidth - 500
    Me.ctlGetCustSelections1.height = Me.ScaleHeight - (Me.pBox1.height + 450)
    With Me.ctlGetCustSelections1
        Me.ctlGetIndCust1.Top = .Top
        Me.ctlGetIndCust1.Left = .Left
        Me.ctlGetIndCust1.width = .width
        Me.ctlGetIndCust1.height = .height
        Me.ctlGetOfficeDept1.Top = .Top
        Me.ctlGetOfficeDept1.Left = .Left
        Me.ctlGetOfficeDept1.width = .width
        Me.ctlGetOfficeDept1.height = .height
        Me.ctlGetProdSelections1.Top = .Top
        Me.ctlGetProdSelections1.Left = .Left
        Me.ctlGetProdSelections1.width = .width
        Me.ctlGetProdSelections1.height = .height
        Me.ctlGetCtrySelections1.Top = .Top
        Me.ctlGetCtrySelections1.Left = .Left
        Me.ctlGetCtrySelections1.width = .width
        Me.ctlGetCtrySelections1.height = .height
    End With
    With Me.frameSel(6)
        Me.lstAgentStatus.height = .height - (Me.lstAgentStatus.Top + 150)
        Me.lstCommTypes.height = Me.lstAgentStatus.height
        Me.lstCommTypes.width = .width - (Me.lstCommTypes.Left + 150)
        Me.lstCurr.height = .height - (Me.lstCurr.Top + 150)
        Me.lstCurr.width = .width - 300
    End With
End Sub
Private Sub LoadCurrencies()
    
    Dim txtSQL          As String
    
    txtSQL = "SELECT DISTINCT 0, " & _
        "currency_code + ' - ' + description " & _
        "FROM curr WHERE currency_type = 2 " & _
        "AND base_currency = '" & gCurr & _
        "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(lstCurr, txtSQL, 0)
    
End Sub
Private Sub LoadCompanies()
    Dim txtSQL  As String
    Dim i       As Integer
    txtSQL = "SELECT company_code, company_name FROM company"
    Call LoadBox(lstComp, txtSQL, 0)
    For i = 0 To lstComp.ListCount - 1
        If lstComp.ItemData(i) = gCoID Then
            lstComp.Selected(i) = True
        End If
    Next
End Sub
Private Sub LoadAgencyStatus()
    Dim txtSQL          As String
    Dim i               As Integer
    txtSQL = "select id, description from " & _
            "vwLK_AGENT_STATUS order by description"
    Call LoadBox(lstAgentStatus, txtSQL, 0)
    With Me.lstAgentStatus
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
End Sub
Private Sub LoadCommissionTypes()
    Dim txtSQL          As String
    Dim i               As Integer
    txtSQL = "select id, description from " & _
            "vwLK_COMMISSION_TYPE order by description"
    Call LoadBox(lstCommTypes, txtSQL, 0)
    With Me.lstCommTypes
        For i = 0 To .ListCount - 1
            .Selected(i) = True
        Next i
    End With
End Sub
Private Sub RunRpt(rptRunMode As Integer)
    
    Dim rs                      As ADODB.Recordset
    Dim rsOpen                  As Boolean
    Dim cmd                     As ADODB.Command
    Dim f                       As ADODB.Field
    Dim fr                      As frmQryToText
    
    Dim custTypes               As String
    Dim custMarkets             As String
    Dim rtlc                    As String
    Dim atyp                    As String
    Dim aSubTyp                 As String
    Dim indCust                 As String
    Dim brands                  As String
    Dim packageTypes            As String
    Dim tourMarkets             As String
    Dim tourClassifications     As String
    Dim pOffice                 As String
    Dim pDept                   As String
    Dim ctry                    As String
    Dim states                  As String
    Dim dTyp                    As Long
    Dim Curr                    As String
    Dim commTyp                 As String
    Dim agSts                   As String
    Dim TourID                  As Long
    Dim fgroupID                As Long
    Dim tgroupID                As Long
    
    Dim p                       As Long
    Dim x                       As String
    Dim i                       As Integer
    Dim qTxt                    As String
    Dim osp                     As VB6MousePointer
    Dim Status                  As String
    Dim s                       As String
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo RR_ERR
    
    brands = ""
    packageTypes = ""
    tourMarkets = ""
    tourClassifications = ""
    custTypes = ""
    custMarkets = ""
    rtlc = ""
    atyp = ""
    aSubTyp = ""
    pOffice = ""
    pDept = ""
    indCust = ""
    ctry = ""
    states = ""
    agSts = ""
    Curr = ""
    commTyp = ""
    TourID = 0
    fgroupID = 0
    tgroupID = 0
    Status = ""
    
    With Me.cmbTour
        If .ListCount > 0 And .listIndex > -1 Then
            TourID = .ItemData(.listIndex)
        End If
    End With
    With Me.cmbGroup(0)
        If .ListCount > 0 And .listIndex > -1 Then
            fgroupID = .ItemData(.listIndex)
        End If
    End With
    With Me.cmbGroup(1)
        If .ListCount > 0 And .listIndex > -1 Then
            tgroupID = .ItemData(.listIndex)
        End If
    End With
    
    For i = 0 To lstStatus.ListCount - 1
        If i = 0 Then
            s = "Q"
        ElseIf i = 1 Then
            s = "O"
        ElseIf i = 2 Then
            s = "U"
        End If
        
        If lstStatus.Selected(i) = True Then
            If Len(Status) = 0 Then
                Status = s
            Else
                Status = Status & "," & s
            End If
        End If
    Next i
    
    If fgroupID > 0 And tgroupID > 0 And TourID > 0 Then
        GoTo RR_PARS_SET
    End If
    
    With Me.ctlGetProdSelections1
        If .GetBrandCount <> .GetSelectedBrandCount Then
            brands = Replace(.GetSelectedBrandsKey, vbTab, ",")
        End If
        If .GetPackageCount <> .GetSelectedPackageCount Then
            packageTypes = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        End If
        If .GetMarketCount <> .GetSelectedMarketCount Then
            tourMarkets = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
        End If
        If .GetClassCount <> .GetSelectedClassCount Then
            tourClassifications = Replace(.GetSelectedTourClassesKey, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetCustSelections1
        If .GetCustTypeCount <> .GetSelectedCustTypeCount Then
            custTypes = Replace(.GetSelectedCustomerTypeKey, vbTab, ",")
        End If
        If .GetMarketCount <> .GetSelectedMarketCount Then
            custMarkets = Replace(.GetSelectedCustomerMarketKey, vbTab, ",")
        End If
        If .GetChainCount <> .GetSelectedChainCount Then
            rtlc = Replace(.GetSelectedCustomerChainKey, vbTab, ",")
        End If
        If .GetAgentTypeCount <> .GetSelectedAgentTypeCount Then
            atyp = Replace(.GetSelectedAgentTypeKey, vbTab, ",")
        End If
        If .GetSubTypeCount <> .GetSelectedSubTypeCount Then
            aSubTyp = Replace(.GetSelectedAgentSubTypeKey, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetOfficeDept1
        If .GetOfficeCount <> .GetSelectedOfficeCount Then
            pOffice = Replace(.GetSelectedOfficesKey, vbTab, ",")
        End If
        If .GetDepartmentCount <> .GetSelectedDepartmentCount Then
            pDept = Replace(.GetSelectedDepartmentsKey, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetIndCust1
        indCust = Replace(.GetSelectedCustomersKey, vbTab, ",")
    End With
    
    With Me.ctlGetCtrySelections1
        If .GetCountryCount <> .GetSelectedCountryCount Then
            ctry = Replace(.GetSelectedCountriesKey, vbTab, ",")
        End If
        If .GetStateCount <> .GetSelectedStateCount Then
            states = Replace(.GetSelectedStatesKey, vbTab, ",")
            'Remove Duplicates from string
            states = RemoveDuplicatesFromDelimitedString(states, ",")
        End If
    End With
               
    If Me.optDType(0) = True Then
        dTyp = 0
    ElseIf Me.optDType(1) = True Then
        dTyp = 1
    ElseIf Me.optDType(2) = True Then
        dTyp = 2
    End If
    
    p = 0
    If Me.lstCurr.ListCount <> Me.lstCurr.selCount Then
        For i = 0 To Me.lstCurr.ListCount - 1
            If Me.lstCurr.Selected(i) Then
                x = UnpackCurrString(Me.lstCurr.List(i))
                If Len(x) > 0 Then
                    If p > 0 Then Curr = Curr & ","
                    Curr = Curr & x
                    p = p + 1
                End If
             End If
        Next i
    End If
    p = 0
    For i = 0 To Me.lstAgentStatus.ListCount - 1
        If Me.lstAgentStatus.Selected(i) Then
            If p > 0 Then agSts = agSts & ","
            agSts = agSts & Me.lstAgentStatus.ItemData(i)
            p = p + 1
        End If
    Next i
    
    p = 0
    If Me.lstCommTypes.ListCount <> Me.lstCommTypes.selCount Then
        For i = 0 To Me.lstCommTypes.ListCount - 1
            If Me.lstCommTypes.Selected(i) Then
                If p > 0 Then commTyp = commTyp & ","
                commTyp = commTyp & Me.lstCommTypes.ItemData(i)
                p = p + 1
            End If
        Next i
    End If
        
RR_PARS_SET:
    If rptRunMode = 0 Then GoTo RR_GRID
    
RR_EXPORT:
    qTxt = "exec " & reportQry & _
        " @FromDate= '" & Format(Me.SDate, "dd mmm yyyy") & _
        "', @ToDate= '" & Format(Me.EDate, "dd mmm yyyy") & _
        "', @DateType= " & dTyp & _
        ", @Company= " & Me.lstComp.ItemData(Me.lstComp.listIndex) & _
        ", @TourCode=" & TourID & _
        ", @FromGroup=" & fgroupID & _
        ", @ToGroup=" & tgroupID & _
        ", @Office= '" & pOffice & _
        "', @Currency= '" & Curr & _
        "', @Brand= '" & brands & _
        "', @PckgType= '" & packageTypes & _
        "', @TourMarket= '" & tourMarkets & _
        "', @TourClass= '" & tourClassifications & _
        "', @Customer= '" & indCust & _
        "', @CustType= '" & custTypes & _
        "', @CustMarket= '" & custMarkets & _
        "', @AgencyChain= '" & rtlc & _
        "', @AgentType= '" & atyp & _
        "', @AgentSubType= '" & aSubTyp & _
        "', @CommType= '" & commTyp & _
        "', @AgentStatus= '" & agSts & _
        "', @Country= '" & ctry & _
        "', @State= '" & states & _
        "', @Status= '" & Status & "'"
        
    Set fr = New frmQryToText
    fr.txtQTxt = qTxt
    fr.txtQ = qTxt
    fr.Show vbModal, Me
    GoTo RR_END

RR_GRID:
    Set cmd = SetSQLStoredProc(reportQry, gDB, _
        "@FromDate", Format(Me.SDate, "dd mmm yyyy"), _
        "@ToDate", Format(Me.EDate, "dd mmm yyyy"), _
        "@DateType", dTyp, _
        "@Company", Me.lstComp.ItemData(Me.lstComp.listIndex), _
        "@TourCode", TourID, _
        "@FromGroup", fgroupID, _
        "@ToGroup", tgroupID, _
        "@Office", pOffice, _
        "@Currency", Curr, _
        "@Brand", brands, _
        "@PckgType", packageTypes, _
        "@TourMarket", tourMarkets, _
        "@TourClass", tourClassifications, _
        "@Customer", indCust, _
        "@CustTypes", custTypes, _
        "@CustMarket", custMarkets, _
        "@AgencyChain", rtlc, _
        "@AgentType", atyp, _
        "@AgentSubType", aSubTyp, _
        "@CommType", commTyp, _
        "@AgentStatus", agSts, _
        "@Country", ctry, _
        "@State", states, _
        "@Status", Status)
    
    Set rs = New ADODB.Recordset
    rsOpen = True
    SetMousePointer vb6Hourglass
    Set rs = cmd.Execute
    SetMousePointer vb6Default
    
    With rs
        If .EOF Then
            MsgBox "No records found.", vbInformation, GetAppTitle
        Else
            Set qRS = Nothing
            Set qRS = New ADODB.Recordset
            For Each f In .fields
                qRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            qRS.Open
            Do Until .EOF
                qRS.AddNew
                For Each f In .fields
                    qRS.fields(f.Name).Value = f.Value
                Next
                qRS.Update
                .MoveNext
            Loop
        End If
    End With
    
    GoTo RR_END
    
RR_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = f
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
RR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RR_END
End Sub
Private Sub EnableNextBack(frNum As Integer)
    Me.cmdNext.enabled = True
    Me.cmdBack.enabled = True
    If frNum = 0 Then
        Me.cmdBack.enabled = False
    Else
        If frNum = numFrames - 1 Then cmdNext.enabled = False
    End If
End Sub
Private Function UnpackCurrString(crStr As String) As String
    Dim i   As Long
    i = InStr(1, crStr, " -")
    If i > 0 Then
        UnpackCurrString = Left$(crStr, i)
    Else
        UnpackCurrString = ""
    End If
End Function

