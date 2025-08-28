VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGenericReport 
   Caption         =   "Generic Report"
   ClientHeight    =   7860
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7920
   Icon            =   "frmGenericReport.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7860
   ScaleWidth      =   7920
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameSel 
      Caption         =   "General Selections"
      Height          =   4335
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   6975
      Begin VB.Frame fraOpt 
         Caption         =   "Date Type"
         Height          =   1215
         Index           =   6
         Left            =   120
         TabIndex        =   54
         Top             =   240
         Width           =   6735
         Begin MSComCtl2.DTPicker dtBkDate2 
            Height          =   315
            Left            =   2040
            TabIndex        =   55
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin MSComCtl2.DTPicker dtBkDate1 
            Height          =   315
            Left            =   2040
            TabIndex        =   58
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin MSComCtl2.DTPicker dtAsAtDate2 
            Height          =   315
            Left            =   5040
            TabIndex        =   60
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin VB.Label Label1 
            Caption         =   "As at Date:"
            Height          =   255
            Index           =   10
            Left            =   4080
            TabIndex        =   61
            Top             =   270
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Departure Date :"
            Height          =   255
            Index           =   9
            Left            =   120
            TabIndex        =   59
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label1 
            Caption         =   "From"
            Height          =   255
            Index           =   8
            Left            =   1440
            TabIndex        =   57
            Top             =   270
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "To"
            Height          =   255
            Index           =   7
            Left            =   1440
            TabIndex        =   56
            Top             =   630
            Width           =   495
         End
      End
      Begin VB.Frame fraOpt 
         Caption         =   "YTD Type"
         Height          =   1095
         Index           =   1
         Left            =   4920
         TabIndex        =   38
         Top             =   240
         Width           =   1815
         Begin VB.OptionButton optYear 
            Caption         =   "April Year"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   41
            Top             =   770
            Width           =   1455
         End
         Begin VB.OptionButton optYear 
            Caption         =   "Calendar Year"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   40
            Top             =   480
            Width           =   1455
         End
         Begin VB.OptionButton optYear 
            Caption         =   "Financial Year"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   39
            Top             =   200
            Width           =   1455
         End
      End
      Begin VB.Frame fraOpt 
         Caption         =   "Date Type"
         Height          =   1095
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   4695
         Begin MSComCtl2.DTPicker SDate 
            Height          =   315
            Left            =   3000
            TabIndex        =   6
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin VB.OptionButton optDType 
            Caption         =   "Departure Date"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   5
            Top             =   600
            Width           =   1575
         End
         Begin VB.OptionButton optDType 
            Caption         =   "Booking Date"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   4
            Top             =   240
            Width           =   1575
         End
         Begin MSComCtl2.DTPicker EDate 
            Height          =   315
            Left            =   3000
            TabIndex        =   8
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin VB.Label Label1 
            Caption         =   "To"
            Height          =   255
            Index           =   1
            Left            =   2280
            TabIndex        =   9
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "From"
            Height          =   255
            Index           =   0
            Left            =   2280
            TabIndex        =   7
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.Frame fraOpt 
         Height          =   2775
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   1440
         Width           =   6615
         Begin VB.CommandButton cmdCreateFilter 
            Caption         =   "Create filter text"
            Height          =   375
            Left            =   4560
            TabIndex        =   35
            Top             =   2280
            Width           =   1935
         End
         Begin VB.TextBox txtFilters 
            Height          =   1395
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   17
            Top             =   840
            Width           =   6255
         End
         Begin VB.ComboBox cmbCurr 
            Height          =   315
            Left            =   3960
            TabIndex        =   15
            Top             =   240
            Width           =   2535
         End
         Begin VB.CheckBox chkPckg 
            Caption         =   "Include non-packaged items?"
            Height          =   255
            Left            =   240
            TabIndex        =   13
            Top             =   2400
            Width           =   2535
         End
         Begin VB.ComboBox cmbRevType 
            Height          =   315
            Left            =   1560
            TabIndex        =   12
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label Label2 
            Caption         =   "Filters"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   16
            Top             =   600
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Currency"
            Height          =   255
            Index           =   1
            Left            =   3000
            TabIndex        =   14
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Revenue Type"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   11
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame fraOpt 
         Caption         =   "Dates"
         Height          =   1215
         Index           =   3
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Width           =   6735
         Begin VB.Frame fraOpt 
            Caption         =   "Period 1:"
            Height          =   975
            Index           =   4
            Left            =   1800
            TabIndex        =   48
            Top             =   120
            Width           =   2295
            Begin MSComCtl2.DTPicker dtTo1 
               Height          =   315
               Left            =   600
               TabIndex        =   45
               Top             =   600
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               _Version        =   393216
               Format          =   78970881
               CurrentDate     =   37935
            End
            Begin MSComCtl2.DTPicker dtFrom1 
               Height          =   315
               Left            =   600
               TabIndex        =   44
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               _Version        =   393216
               Format          =   78970881
               CurrentDate     =   37935
            End
            Begin VB.Label Label1 
               Caption         =   "From"
               Height          =   255
               Index           =   3
               Left            =   120
               TabIndex        =   50
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "To"
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   49
               Top             =   600
               Width           =   495
            End
         End
         Begin VB.Frame fraOpt 
            Caption         =   "Period 2:"
            Height          =   975
            Index           =   5
            Left            =   4200
            TabIndex        =   51
            Top             =   120
            Width           =   2415
            Begin MSComCtl2.DTPicker dtFrom2 
               Height          =   315
               Left            =   600
               TabIndex        =   46
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               _Version        =   393216
               Format          =   78970881
               CurrentDate     =   37935
            End
            Begin MSComCtl2.DTPicker dtTo2 
               Height          =   315
               Left            =   600
               TabIndex        =   47
               Top             =   600
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               _Version        =   393216
               Format          =   78970881
               CurrentDate     =   37935
            End
            Begin VB.Label Label1 
               Caption         =   "From"
               Height          =   255
               Index           =   5
               Left            =   120
               TabIndex        =   53
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "To"
               Height          =   255
               Index           =   6
               Left            =   120
               TabIndex        =   52
               Top             =   600
               Width           =   495
            End
         End
         Begin MSComCtl2.DTPicker dtAsAtDate 
            Height          =   315
            Left            =   120
            TabIndex        =   43
            Top             =   480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   78970881
            CurrentDate     =   37935
         End
         Begin VB.Label Label1 
            Caption         =   "As at Date:"
            Height          =   255
            Index           =   4
            Left            =   240
            TabIndex        =   42
            Top             =   240
            Width           =   855
         End
      End
   End
   Begin VB.TextBox txtRptSQL 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   36
      Top             =   720
      Visible         =   0   'False
      Width           =   255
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
      ScaleWidth      =   7920
      TabIndex        =   22
      Top             =   7365
      Width           =   7920
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   312
         Left            =   120
         MaskColor       =   &H00000000&
         TabIndex        =   26
         Tag             =   "101"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdBack 
         Caption         =   "< &Back"
         Height          =   312
         Left            =   1800
         MaskColor       =   &H00000000&
         TabIndex        =   25
         Tag             =   "102"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "&Next >"
         Height          =   312
         Left            =   3000
         MaskColor       =   &H00000000&
         TabIndex        =   24
         Tag             =   "103"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdRpt 
         Caption         =   "&Finish"
         Height          =   312
         Left            =   6120
         MaskColor       =   &H00000000&
         TabIndex        =   23
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
   End
   Begin VB.TextBox txtRptTrigger 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Text            =   "-1"
      Top             =   360
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtRptName 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Frame frameSel 
      Caption         =   "Office and Department"
      Height          =   4215
      Index           =   4
      Left            =   120
      TabIndex        =   21
      Top             =   360
      Width           =   7095
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   3615
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   6495
         _extentx        =   11456
         _extenty        =   6376
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Office/Territory/Area"
      Height          =   3615
      Index           =   6
      Left            =   480
      TabIndex        =   33
      Top             =   360
      Width           =   7095
      Begin Odyssey.ctlGetTerrAreaSelections ctlGetTerrAreaSelections1 
         Height          =   2895
         Left            =   240
         TabIndex        =   34
         Top             =   360
         Width           =   6615
         _extentx        =   11668
         _extenty        =   5106
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Product Selections"
      Height          =   3255
      Index           =   3
      Left            =   240
      TabIndex        =   20
      Top             =   360
      Width           =   7095
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2775
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   6615
         _extentx        =   11668
         _extenty        =   4895
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Country State"
      Height          =   4095
      Index           =   5
      Left            =   720
      TabIndex        =   31
      Top             =   240
      Width           =   6615
      Begin Odyssey.ctlGetCtrySelections ctlGetCtrySelections1 
         Height          =   3495
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   6135
         _extentx        =   10821
         _extenty        =   6165
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Specific Customers"
      Height          =   4215
      Index           =   2
      Left            =   120
      TabIndex        =   19
      Top             =   360
      Width           =   6615
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   3735
         Left            =   240
         TabIndex        =   29
         Top             =   360
         Width           =   6255
         _extentx        =   11033
         _extenty        =   6588
      End
   End
   Begin VB.Frame frameSel 
      Caption         =   "Customer Selections"
      Height          =   3255
      Index           =   1
      Left            =   120
      TabIndex        =   18
      Top             =   720
      Width           =   7215
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   2775
         Left            =   240
         TabIndex        =   27
         Top             =   360
         Width           =   6855
         _extentx        =   12091
         _extenty        =   4895
      End
   End
End
Attribute VB_Name = "frmGenericReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' KT 25/5/15 APP-2453 - Sales Rep reports via User Interface to work for all currencies

Enum rptProcedure
    marketSales = 1
    salesExec = 2
    dayTours = 3
    advancedBookings = 4
    marketforecast = 5
    marketpackage = 6
End Enum
Const lcMinW    As Long = 7470
Const lcMinH    As Long = 5580


Dim rptProcedure            As Long

Dim reportMode                          As rptProcedure
Dim reportQry                           As String
Const maxFrames                         As Integer = 7
Dim reportFrameNum(0 To maxFrames - 1)  As Integer
Dim frameCaption(0 To maxFrames - 1)    As String
Dim numFrames                           As Integer


Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdCreateFilter_Click()
    CreateReportFilters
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
Private Sub cmdRpt_Click()
    RunRpt
End Sub

Private Sub Form_Activate()
    Form_Initialize
End Sub
Private Sub Form_Initialize()
    
    Dim x       As String
    Dim t       As Long
    Dim i       As Integer
    
    t = intNullToZero(Me.txtRptTrigger)
    Select Case t   'Parameters differ depending on
                    'the underlying stored procedure used by the report
        Case 1
            reportMode = marketSales
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 1
            reportFrameNum(2) = 2
            reportFrameNum(3) = 3
            reportFrameNum(4) = 4
            reportFrameNum(5) = 5
            numFrames = 6
            fraOpt(3).Visible = False
            fraOpt(6).Visible = False
        Case 2
            reportMode = salesExec
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 1
            reportFrameNum(2) = 2
            reportFrameNum(3) = 3
            reportFrameNum(4) = 4
            numFrames = 5
            fraOpt(3).Visible = False
            fraOpt(6).Visible = False
            Me.optDType(1).enabled = False
            Me.optYear(2).enabled = False
        Case 3
            reportMode = dayTours
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 3
            reportFrameNum(2) = 5
            reportFrameNum(3) = 6
            reportFrameNum(4) = 2
            numFrames = 5
            fraOpt(3).Visible = False
            fraOpt(6).Visible = False
            Me.optDType(1).enabled = False
            Me.optYear(2).enabled = False
        Case 4
            reportMode = advancedBookings
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 1
            reportFrameNum(2) = 2
            reportFrameNum(3) = 3
            reportFrameNum(4) = 4
            reportFrameNum(5) = 5
            numFrames = 6
            fraOpt(0).Visible = False
            fraOpt(1).Visible = False
            Label2(0).Visible = False
            cmbRevType.Visible = False
            Label2(1).Visible = False
            cmbCurr.Visible = False
            chkPckg.Visible = False
            fraOpt(3).Visible = True
            fraOpt(6).Visible = False
        Case 5
            reportMode = marketforecast
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 1
            reportFrameNum(2) = 2
            reportFrameNum(3) = 3
            reportFrameNum(4) = 4
            reportFrameNum(5) = 5
            numFrames = 6
            fraOpt(3).Visible = False
            fraOpt(6).Visible = True
        Case 6
            reportMode = marketpackage
            reportQry = Me.txtRptSQL
            reportFrameNum(0) = 0
            reportFrameNum(1) = 1
            reportFrameNum(2) = 2
            reportFrameNum(3) = 3
            reportFrameNum(4) = 4
            reportFrameNum(5) = 5
            numFrames = 6
            fraOpt(3).Visible = False
            fraOpt(6).Visible = False
        End Select
    
    If numFrames > 0 Then
        cmdBack_Click
        cmdNext_Click
    End If
    
    EnableNextBack 0
    
End Sub
Private Sub Form_Load()
    
    Dim txtSQL      As String
    Dim i           As Integer
    Dim x           As String
    Dim d           As Date
    Dim m           As Long
    Dim Y           As Long
    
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
    Me.ctlGetTerrAreaSelections1.ConnectionString = x
    
    With Me.cmbRevType
        .clear
        .AddItem "Gross"
        .AddItem "Nett"
        .ListIndex = 0
    End With
    
    Me.chkPckg = 1
    Me.optDType(0) = True
    Me.optYear(0) = True
    m = Month(Date)
    Y = Year(Date)
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    d = DateAdd("d", -1, d)
    Me.EDate.Value = d
    Me.dtAsAtDate.Value = Now
    Me.dtAsAtDate2.Value = Now
    Me.dtFrom1.Value = Now
    Me.dtTo1.Value = LastWorkDayOfNextMonth(Now)
    Me.dtFrom2.Value = DateAdd("d", 1, CDate(Me.dtTo1.Value))
    Me.dtTo2.Value = LastWorkDayOfNextMonth(Me.dtFrom2.Value)
    Me.dtBkDate1.Value = Now
    Me.dtBkDate2.Value = LastWorkDayOfNextMonth(Now)

    m = m - 1
    If m < 1 Then
        m = 12
        Y = Y - 1
    End If
    d = CDate(Format(Y, "0000") & "-" & Format(m, "00") & "-01")
    Me.SDate.Value = d
    
    txtSQL = "SELECT DISTINCT 0, " & _
        "currency_code + ' - ' + description " & _
        "FROM curr WHERE currency_type = 2 " & _
        "AND base_currency = '" & gCurr & _
        "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    
    For i = Me.frameSel.LBound To Me.frameSel.UBound
        Me.frameSel(i).Visible = False
    Next i

    Me.frameSel(0).Visible = True
    
    cmdNext_Click
    cmdBack_Click
    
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
        Me.ctlGetTerrAreaSelections1.Top = .Top
        Me.ctlGetTerrAreaSelections1.Left = .Left
        Me.ctlGetTerrAreaSelections1.width = .width
        Me.ctlGetTerrAreaSelections1.height = .height
    End With
End Sub
Private Sub RunRpt()
    
    Dim param()                 As String
    Dim sort()                  As String
    Dim subfrmTxt()             As String
    Dim fc                      As Long
    Dim frmTxt                  As String
    Dim frmGrpTxt               As String
    Dim rptTitle                As String
    Dim rptName                 As String
    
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
    Dim terrOffice              As String
    Dim terrTerr                As String
    Dim terrArea                As String
    
    Dim p                       As Long
    Dim x                       As String
    Dim i                       As Integer
    Dim osp                     As VB6MousePointer
    
    osp = GetMousePointer
    
    On Error GoTo RR_ERR
    
    rptTitle = Me.Caption
    rptName = gRPTDIR & Me.txtRptName
    x = UCase$(Left$(Me.txtRptName, 9))
    
    With Me.ctlGetProdSelections1
        brands = Replace(.GetSelectedBrandsKey, vbTab, ",")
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
        custMarkets = Replace(.GetSelectedCustomerMarketKey, vbTab, ",")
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
        pOffice = Replace(.GetSelectedOfficesKey, vbTab, ",")
        pDept = Replace(.GetSelectedDepartmentsKey, vbTab, ",")
    End With
    
    'Validate that only ONE office is selected for Sales Exec reports
    If reportMode = salesExec Then
        If Len(pOffice) = 0 Then
            MsgBox "An office must be selected for this report.", vbError, GetAppTitle
            Exit Sub
        ElseIf InStr(pOffice, ",") > 0 Then
            MsgBox "Only one office may be selected for this report.", vbError, GetAppTitle
            Exit Sub
        End If
    End If
    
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
    
    With Me.ctlGetTerrAreaSelections1
        If .GetOfficeCount <> .GetSelectedOfficeCount Then
            terrOffice = Replace(.GetSelectedOfficesKey, vbTab, ",")
        End If
        If .GetTerritoryCount <> .GetSelectedTerritoryCount Then
            terrTerr = Replace(.GetSelectedTerritoriesKey, vbTab, ",")
        End If
        If .GetAreaCount <> .GetSelectedAreaCount Then
            terrArea = Replace(.GetSelectedAreasKey, vbTab, ",")
        End If
    End With
           
    If CalcLen(Me.txtFilters) < 1 Then
        Me.txtFilters = Me.Caption
    End If
    
    CreateReportFilters
    
    Select Case reportMode
    
        Case marketSales, marketpackage
            If InStr(1, rptName, "_DD") > 0 Then
                ReDim param(9)
            Else
                ReDim param(8)
            End If
            
            param(1) = Me.txtFilters
            param(2) = CStr(Format(Me.SDate.Value, gDateFmt))
            If Me.optYear(0) Then
                param(3) = "0"
            ElseIf Me.optYear(1) Then
                param(3) = "1"
            ElseIf Me.optYear(2) Then
                param(3) = "2"
            End If
            If Me.optDType(0) Then
                param(4) = "0"
            Else
                param(4) = "1"
            End If
            x = Me.cmbCurr
            p = InStr(x, " -") - 1
            x = Left$(x, p)
            param(5) = x
            param(6) = CStr(Me.cmbRevType.ListIndex)
            If Me.chkPckg = 1 Then
                param(7) = "0"
            Else
                param(7) = "1"
            End If
            param(8) = CStr(Format(Me.EDate.Value, gDateFmt))
            If InStr(1, rptName, "_DD") > 0 Then param(9) = "1"
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            
        Case salesExec, dayTours
            If reportMode = dayTours Then
                ReDim param(4)
            Else
                ' KT 25/5/15 APP-2453 - Sales Rep reports via User Interface to work for all currencies
                ReDim param(6)
            End If
            param(1) = Me.txtFilters
            param(2) = CStr(Format(Me.SDate.Value, gDateFmt))
            If Me.optYear(0) Then
                param(3) = "0"
            ElseIf Me.optYear(1) Then
                param(3) = "1"
            ElseIf Me.optYear(2) Then
                param(3) = "2"
            End If
            param(4) = CStr(Format(Me.EDate.Value, gDateFmt))
            If reportMode = salesExec Then
                param(5) = CStr(pOffice)
                ' KT 25/5/15 APP-2453 - Sales Rep reports via User Interface to work for all currencies
                x = Me.cmbCurr
                p = InStr(x, " -") - 1
                x = Left$(x, p)
                param(6) = x
            End If
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
        
        Case advancedBookings
            ReDim param(6)
            param(1) = Me.txtFilters
            param(2) = CStr(Format(Me.dtAsAtDate.Value, gDateFmt))
            param(3) = CStr(Format(Me.dtFrom1.Value, gDateFmt))
            param(4) = CStr(Format(Me.dtTo1.Value, gDateFmt))
            param(5) = CStr(Format(Me.dtFrom2.Value, gDateFmt))
            param(6) = CStr(Format(Me.dtTo2.Value, gDateFmt))
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            
        Case marketforecast
            If InStr(1, rptName, "_DD") > 0 Then
                ReDim param(8)
            Else
                ReDim param(7)
            End If
           
            param(1) = Me.txtFilters
            param(2) = CStr(Format(Me.dtBkDate1.Value, gDateFmt))
            x = Me.cmbCurr
            p = InStr(x, " -") - 1
            x = Left$(x, p)
            param(3) = x
            param(4) = CStr(Me.cmbRevType.ListIndex)
            If Me.chkPckg = 1 Then
                param(5) = "0"
            Else
                param(5) = "1"
            End If
            param(6) = CStr(Format(Me.dtBkDate2.Value, gDateFmt))
            param(7) = CStr(Format(Me.dtAsAtDate2.Value, gDateFmt))
            If InStr(1, rptName, "_DD") > 0 Then param(8) = "1"
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            
    End Select
    
'   Build the selection formula

    frmTxt = ""
    fc = 0
    Select Case reportMode
        Case marketSales, advancedBookings, marketforecast, marketpackage
            BuildSelFormula reportQry, "brand_id", brands, fc, frmTxt
            BuildSelFormula reportQry, "pckg_type", packageTypes, fc, frmTxt
            BuildSelFormula reportQry, "tour_market_id", tourMarkets, fc, frmTxt
            BuildSelFormula reportQry, "tour_classification_id", tourClassifications, fc, frmTxt
            BuildSelFormula reportQry, "customer_code", custTypes, fc, frmTxt
            BuildSelFormula reportQry, "market_code", custMarkets, fc, frmTxt
            BuildSelFormula reportQry, "agency_chain_code", rtlc, fc, frmTxt
            BuildSelFormula reportQry, "agency_code", atyp, fc, frmTxt
            BuildSelFormula reportQry, "agency_subtype_code", aSubTyp, fc, frmTxt
            BuildSelFormula reportQry, "customer_id", indCust, fc, frmTxt
            BuildSelFormula reportQry, "BkngOfficeID", pOffice, fc, frmTxt
            BuildSelFormula reportQry, "department_id", pDept, fc, frmTxt
            BuildSelFormula reportQry, "country_id", ctry, fc, frmTxt
            BuildSelFormula reportQry, "state_id", states, fc, frmTxt
        Case salesExec
            BuildSelFormula reportQry, "brand_id", brands, fc, frmTxt
            BuildSelFormula reportQry, "pckg_type", packageTypes, fc, frmTxt
            BuildSelFormula reportQry, "tour_market_id", tourMarkets, fc, frmTxt
            BuildSelFormula reportQry, "tour_classification_id", tourClassifications, fc, frmTxt
            BuildSelFormula reportQry, "customer_code", custTypes, fc, frmTxt
            BuildSelFormula reportQry, "market_code", custMarkets, fc, frmTxt
            BuildSelFormula reportQry, "agency_chain_code", rtlc, fc, frmTxt
            BuildSelFormula reportQry, "agency_code", atyp, fc, frmTxt
            BuildSelFormula reportQry, "agency_subtype_code", aSubTyp, fc, frmTxt
            BuildSelFormula reportQry, "customer_id", indCust, fc, frmTxt
        Case dayTours
            BuildSelFormula reportQry, "brand_id", brands, fc, frmTxt
            BuildSelFormula reportQry, "pckg_type", packageTypes, fc, frmTxt
            BuildSelFormula reportQry, "tour_market_id", tourMarkets, fc, frmTxt
            BuildSelFormula reportQry, "tour_classification_id", tourClassifications, fc, frmTxt
            BuildSelFormula reportQry, "country_id", ctry, fc, frmTxt
            BuildSelFormula reportQry, "state_id", states, fc, frmTxt
            BuildSelFormula reportQry, "area_id", terrArea, fc, frmTxt
            BuildSelFormula reportQry, "territory_id", terrTerr, fc, frmTxt
            BuildSelFormula reportQry, "customer_id", indCust, fc, frmTxt
    End Select
    
    Call ViewReport(rptTitle, rptName, frmTxt, _
            param(), sort(), frmGrpTxt, subfrmTxt())

RR_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
RR_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RR_END
End Sub
Private Sub BuildSelFormula(report_qry As String, _
                            FldName As String, _
                            fldSelections As String, _
                            selCount As Long, _
                            SelFormula As String)
                            
    If fldSelections <> "" Then
        If selCount > 0 Then SelFormula = SelFormula & " AND "
        SelFormula = SelFormula & "{" & _
                    report_qry & ";1." & _
                    FldName & "} in [" & _
                    fldSelections & "]"
        selCount = selCount + 1
    End If

End Sub
Private Sub CreateReportFilters()

    Dim fltrs                   As String
    Dim fc                      As Long
    Dim ic                      As Long
    Dim sc                      As Long
    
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
    Dim terrOffice              As String
    Dim terrTerr                As String
    Dim terrArea                As String
    
    custTypes = ""
    custMarkets = ""
    rtlc = ""
    atyp = ""
    aSubTyp = ""
    indCust = ""
    brands = ""
    packageTypes = ""
    tourMarkets = ""
    tourClassifications = ""
    pOffice = ""
    pDept = ""
    ctry = ""
    states = ""
    terrOffice = ""
    terrTerr = ""
    terrArea = ""
         
    With Me.ctlGetProdSelections1
        If .GetBrandCount <> .GetSelectedBrandCount Then
            brands = Replace(.GetSelectedBrands, vbTab, ",")
        End If
        If .GetPackageCount <> .GetSelectedPackageCount Then
            packageTypes = Replace(.GetSelectedPackageTypes, vbTab, ",")
        End If
        If .GetMarketCount <> .GetSelectedMarketCount Then
            tourMarkets = Replace(.GetSelectedTourMarkets, vbTab, ",")
        End If
        If .GetClassCount <> .GetSelectedClassCount Then
            tourClassifications = Replace(.GetSelectedTourClasses, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetCustSelections1
        If .GetCustTypeCount <> .GetSelectedCustTypeCount Then
            custTypes = Replace(.GetSelectedCustomerType, vbTab, ",")
        End If
        If .GetMarketCount <> .GetSelectedMarketCount Then
            custMarkets = Replace(.GetSelectedCustomerMarket, vbTab, ",")
        End If
        If .GetChainCount <> .GetSelectedChainCount Then
            rtlc = Replace(.GetSelectedCustomerChain, vbTab, ",")
        End If
        If .GetAgentTypeCount <> .GetSelectedAgentTypeCount Then
            atyp = Replace(.GetSelectedAgentType, vbTab, ",")
        End If
        If .GetSubTypeCount <> .GetSelectedSubTypeCount Then
            aSubTyp = Replace(.GetSelectedAgentSubType, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetOfficeDept1
        If .GetOfficeCount <> .GetSelectedOfficeCount Then
            pOffice = Replace(.GetSelectedOffices, vbTab, ",")
        End If
        If .GetDepartmentCount <> .GetSelectedDepartmentCount Then
            pDept = Replace(.GetSelectedDepartments, vbTab, ",")
        End If
    End With
    
    With Me.ctlGetIndCust1
        indCust = Replace(.GetSelectedCustomers, vbTab, ",")
    End With
    
    With Me.ctlGetCtrySelections1
        If .GetCountryCount <> .GetSelectedCountryCount Then
            ctry = Replace(.GetSelectedCountries, vbTab, ",")
        End If
        If .GetSelectedStateCount <> .GetSelectedStateCount Then
            states = Replace(.GetSelectedStates, vbTab, ",")
            'Remove Duplicates from string
            states = RemoveDuplicatesFromDelimitedString(states, ",")
        End If
    End With
    
    With Me.ctlGetTerrAreaSelections1
        If .GetOfficeCount <> .GetSelectedOfficeCount Then
            terrOffice = Replace(.GetSelectedOffices, vbTab, ",")
        End If
        If .GetTerritoryCount <> .GetSelectedTerritoryCount Then
            terrTerr = Replace(.GetSelectedTerritories, vbTab, ",")
        End If
        If .GetAreaCount <> .GetSelectedAreaCount Then
            terrArea = Replace(.GetSelectedAreas, vbTab, ",")
        End If
    End With
    
    fltrs = ""
    fc = 0
    
    If Len(indCust) > 0 Then
        AddFltrText fc, "Customers: ", indCust, fltrs
    Else
        AddFltrText fc, "Customer Types: ", custTypes, fltrs
        AddFltrText fc, "Customer Markets: ", custMarkets, fltrs
        AddFltrText fc, "Retail Chains: ", rtlc, fltrs
        AddFltrText fc, "Agency Types: ", atyp, fltrs
        AddFltrText fc, "Agency Sub-types: ", aSubTyp, fltrs
    End If
    
    AddFltrText fc, "Brands: ", brands, fltrs
    AddFltrText fc, "Tour Markets: ", tourMarkets, fltrs
    AddFltrText fc, "Tour Classes: ", tourClassifications, fltrs
    AddFltrText fc, "Package Types: ", packageTypes, fltrs
    AddFltrText fc, "Offices: ", pOffice, fltrs
    AddFltrText fc, "Departments: ", pDept, fltrs
    AddFltrText fc, "Countries: ", ctry, fltrs
    AddFltrText fc, "States: ", states, fltrs
    AddFltrText fc, "Sales Office: ", terrOffice, fltrs
    AddFltrText fc, "Sales Territories: ", terrTerr, fltrs
    AddFltrText fc, "Sales Areas: ", terrArea, fltrs

    If Len(fltrs) > 267 Then
        MsgBox "Warning : Maximum length of parameter string for a " & _
            vbCrLf & "Crystal Report is 267 characters. Filter string has been truncated.", vbExclamation, GetAppTitle
        fltrs = Left$(fltrs, 267)
    Else
        If Len(fltrs) < 1 Then
            fltrs = Me.Caption & " - All options selected."
        End If
    End If
    Me.txtFilters = fltrs
    
End Sub
Private Sub AddFltrText(fc As Long, fHdr As String, _
                        fTxt As String, fltrs As String)
    If Len(fTxt) > 0 Then
        If fc > 0 Then fltrs = fltrs & vbCrLf
        fltrs = fltrs & fHdr & fTxt
        fc = fc + 1
    End If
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

