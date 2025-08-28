VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRefundRpt 
   Caption         =   "Refunds"
   ClientHeight    =   10380
   ClientLeft      =   1425
   ClientTop       =   615
   ClientWidth     =   12480
   LinkTopic       =   "Form1"
   ScaleHeight     =   10380
   ScaleWidth      =   12480
   Begin VB.CheckBox chkIncDetail 
      Caption         =   "Include Refund Notes"
      Height          =   255
      Left            =   1800
      TabIndex        =   15
      Top             =   9900
      Width           =   2055
   End
   Begin VB.Frame Frame5 
      Caption         =   "Enter Reservation# :"
      Height          =   855
      Left            =   240
      TabIndex        =   28
      Top             =   120
      Width           =   2415
      Begin VB.TextBox txtResNo 
         Height          =   285
         Left            =   360
         MaxLength       =   9
         TabIndex        =   0
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "Report"
      Height          =   375
      Left            =   4080
      TabIndex        =   16
      Top             =   9840
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   10080
      TabIndex        =   17
      Top             =   9840
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Enter General Selection Criteria :"
      Height          =   7935
      Left            =   240
      TabIndex        =   18
      Top             =   1560
      Width           =   12135
      Begin VB.Frame Frame7 
         Caption         =   "Brand"
         Height          =   4575
         Left            =   9120
         TabIndex        =   34
         Top             =   3000
         Width           =   2775
         Begin VB.ListBox lstBrand 
            Height          =   4110
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   35
            Top             =   240
            Width           =   2535
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Department Grouping"
         Height          =   2535
         Left            =   9000
         TabIndex        =   30
         Top             =   360
         Width           =   2895
         Begin VB.OptionButton optDG 
            Caption         =   "Group by Approving Department"
            Height          =   495
            Index           =   1
            Left            =   120
            TabIndex        =   32
            Top             =   720
            Width           =   2655
         End
         Begin VB.OptionButton optDG 
            Caption         =   "Group by Booking Department"
            Height          =   495
            Index           =   0
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   2655
         End
         Begin VB.Label Label2 
            Caption         =   "This option will reorganize the report either by the department who created the booking, or department who approved the refund."
            ForeColor       =   &H00FF0000&
            Height          =   1215
            Left            =   120
            TabIndex        =   33
            Top             =   1200
            Width           =   2655
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Departure Date :"
         Height          =   2535
         Left            =   6120
         TabIndex        =   25
         Top             =   360
         Width           =   2775
         Begin VB.CheckBox chkDepDate 
            Caption         =   "Include Departure Date"
            Height          =   495
            Left            =   120
            TabIndex        =   10
            Top             =   240
            Width           =   2295
         End
         Begin MSComCtl2.DTPicker dtDepStart 
            Height          =   300
            Left            =   600
            TabIndex        =   11
            Top             =   960
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin MSComCtl2.DTPicker dtDepEnd 
            Height          =   300
            Left            =   600
            TabIndex        =   12
            Top             =   1440
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   5
            Left            =   0
            TabIndex        =   27
            Top             =   960
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   4
            Left            =   0
            TabIndex        =   26
            Top             =   1440
            Width           =   375
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Booking Date :"
         Height          =   2535
         Left            =   3360
         TabIndex        =   22
         Top             =   360
         Width           =   2655
         Begin VB.CheckBox chkBookDate 
            Caption         =   "Include Booking Date"
            Height          =   495
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   2295
         End
         Begin MSComCtl2.DTPicker dtBookStart 
            Height          =   300
            Left            =   600
            TabIndex        =   8
            Top             =   960
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin MSComCtl2.DTPicker dtBookEnd 
            Height          =   300
            Left            =   600
            TabIndex        =   9
            Top             =   1440
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   0
            TabIndex        =   24
            Top             =   960
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   23
            Top             =   1440
            Width           =   375
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Refund Step :"
         Height          =   2535
         Left            =   120
         TabIndex        =   19
         Top             =   360
         Width           =   3135
         Begin VB.OptionButton optRefType 
            Caption         =   "Refunds Declined"
            Height          =   375
            Index           =   3
            Left            =   720
            TabIndex        =   4
            Top             =   1320
            Width           =   1935
         End
         Begin VB.OptionButton optRefType 
            Caption         =   "Refunds Processed"
            Height          =   375
            Index           =   2
            Left            =   720
            TabIndex        =   3
            Top             =   960
            Width           =   1935
         End
         Begin VB.OptionButton optRefType 
            Caption         =   "Refunds Approved"
            Height          =   375
            Index           =   1
            Left            =   720
            TabIndex        =   2
            Top             =   600
            Width           =   2055
         End
         Begin VB.OptionButton optRefType 
            Caption         =   "Refunds Requested"
            Height          =   375
            Index           =   0
            Left            =   720
            TabIndex        =   1
            Top             =   240
            Value           =   -1  'True
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker dtRefStart 
            Height          =   300
            Left            =   720
            TabIndex        =   5
            Top             =   1680
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin MSComCtl2.DTPicker dtRefEnd 
            Height          =   300
            Left            =   720
            TabIndex        =   6
            Top             =   2040
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   77398019
            CurrentDate     =   36867
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   21
            Top             =   1710
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   20
            Top             =   2070
            Width           =   375
         End
      End
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   4575
         Left            =   120
         TabIndex        =   13
         Top             =   3000
         Width           =   3615
         _extentx        =   6165
         _extenty        =   8070
      End
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   4575
         Left            =   3720
         TabIndex        =   14
         Top             =   3000
         Width           =   5295
         _extentx        =   9340
         _extenty        =   8070
      End
   End
   Begin VB.Label Label1 
      Caption         =   "OR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   29
      Top             =   1080
      Width           =   615
   End
End
Attribute VB_Name = "frmRefundRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
' KT 25092014 - APP-503 - Changes to Odyssey Customer Refund Report
' KT 16122016 - APP-4470 - Refund Report for APT Includes Captain Choice Refunds
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub dtBookStart_Change()
    dtBookEnd.Value = dtBookStart.Value
End Sub

Private Sub dtDepStart_Change()
    dtDepEnd.Value = dtDepStart.Value
End Sub

Private Sub dtRefStart_Change()
    dtRefEnd.Value = dtRefStart.Value
End Sub

Private Sub Form_Load()

    Dim txtSQL As String
    Dim x As Integer
    
    dtBookStart.Value = Format(Now, gDateFmt)
    dtBookEnd.Value = Format(Now, gDateFmt)
    dtRefStart.Value = Format(Now, gDateFmt)
    dtRefEnd.Value = Format(Now, gDateFmt)
    dtDepStart.Value = Format(Now, gDateFmt)
    dtDepEnd.Value = Format(Now, gDateFmt)
        
    Me.ctlGetOfficeDept1.ConnectionString = gDB.ConnectionString
    Me.ctlGetCustSelections1.ConnectionString = gDB.ConnectionString
    Me.optDG(0).Value = True
    Call InitForm(Me)
    
    ' APP-4470 Start
    txtSQL$ = "select id, description from lookup where type like '%brand%' and id > 0 and programmer_comments = '' ORDER BY description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, "[All]")
    For x = 1 To lstBrand.ListCount
        lstBrand.Selected(x - 1) = True
    Next
    ' APP-4470 End
    
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()

Dim stDate As String
Dim endDate As String
Dim frmGrpTxt As String
Dim Office As String
Dim dept As String

Dim customerTypes       As String
Dim customerStatus      As String
Dim agencyChains        As String
Dim agencyTypes         As String
Dim agencySubTypes      As String
Dim customerMarkets     As String
Dim commissionTypes     As String
Dim brands              As String
Dim x                   As Integer

Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim frmTxt As String
Dim mTxt As String

    If txtResNo.Text <> "" Then
        If (Val(txtResNo.Text) <= 0) Then
            MsgBox "Reservation# must be greater than zero.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'rptTitle = "Adjustment Note"
        rptTitle = ""
        
        ReDim param(29)
        param(1) = CStr(chkIncDetail.Value)
        param(2) = CStr(Val(txtResNo.Text))
        param(3) = ""
        param(4) = ""
        param(5) = ""
        param(6) = "0"
        param(7) = ""
        param(8) = ""
        param(9) = "0"
        param(10) = ""
        param(11) = ""
        param(12) = "0"
        param(13) = ""
        param(14) = ""
        param(15) = ""
        param(16) = ""
        param(17) = ""
        param(18) = ""
        param(19) = ""
        param(20) = ""
        param(21) = ""
        param(22) = ""
        param(23) = ""
        param(24) = ""
        param(25) = ""
        param(26) = ""
        param(27) = ""
        param(28) = ""
        param(29) = ""
'        ' APP-4470 Start
'        brands = ""
'        For x = 0 To lstBrand.ListCount - 1
'            If lstBrand.Selected(x) Then
'                brands = brands & CStr(lstBrand.ItemData(x)) & ","
'            End If
'        Next
'        brands = mId(brands, 1, Len(brands) - 1)
'        param(29) = Trim(brands)
'        ' APP-4470 End
    Else
        Office = Replace(Me.ctlGetOfficeDept1.GetSelectedOfficesKey, vbTab, ",")
        dept = Replace(Me.ctlGetOfficeDept1.GetSelectedDepartmentsKey, vbTab, ",")
        
        customerTypes = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerTypeKey, vbTab, ",")
        agencyChains = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerChainKey, vbTab, ",")
        agencyTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentTypeKey, vbTab, ",")
        agencySubTypes = Replace(Me.ctlGetCustSelections1.GetSelectedAgentSubTypeKey, vbTab, ",")
        customerMarkets = Replace(Me.ctlGetCustSelections1.GetSelectedCustomerMarketKey, vbTab, ",")
        
        If Len(Office) < 1 Then
            mTxt = "office"
            GoTo CR_ERR
        End If
        If Len(dept) < 1 Then
            mTxt = "department"
            GoTo CR_ERR
        End If
        If Len(customerTypes) < 1 Then
            mTxt = "customer type"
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
        
        If dtRefStart.Value > dtRefEnd.Value Then
            MsgBox "Refund From Date Can not be Greater than To Date.", vbInformation, GetAppTitle: Exit Sub
        End If
               
        If chkBookDate.Value = True Then
            If dtBookStart.Value > dtBookEnd.Value Then
                MsgBox "Booking From Date Can not be Greater than To Date.", vbInformation, GetAppTitle: Exit Sub
            End If
        End If
               
        If chkDepDate.Value = True Then
            If dtDepStart.Value > dtDepEnd.Value Then
                MsgBox "Departure From Date Can not be Greater than To Date.", vbInformation, GetAppTitle: Exit Sub
            End If
        End If
               
        rptTitle = "Refunds Requested"
        
        ReDim param(29) ' APP-4470
        param(1) = CStr(chkIncDetail.Value)
        param(2) = "0"
        param(3) = CStr(Office)
        param(4) = Left(dept, 254)
        param(5) = mId(dept, 255, 254)
        param(6) = "14"
        If optRefType(0).Value = True Then
            param(6) = "14"
            rptTitle = "Refunds Requested"
        ElseIf optRefType(1).Value = True Then
            param(6) = "15"
            rptTitle = "Refunds Approved"
        ElseIf optRefType(2).Value = True Then
            param(6) = "16"
            rptTitle = "Refunds Processed"
        ElseIf optRefType(3).Value = True Then
            param(6) = "17"
            rptTitle = "Refunds Declined"
        End If
        param(7) = CStr(Format(dtRefStart.Value, gDateFmt))
        param(8) = CStr(Format(dtRefEnd.Value, gDateFmt))
        param(9) = CStr(chkBookDate.Value)
        param(10) = CStr(Format(dtBookStart.Value, gDateFmt))
        param(11) = CStr(Format(dtBookEnd.Value, gDateFmt))
        param(12) = CStr(chkDepDate.Value)
        param(13) = CStr(Format(dtDepStart.Value, gDateFmt))
        param(14) = CStr(Format(dtDepEnd.Value, gDateFmt))
        param(15) = Trim(customerTypes)
        param(16) = Left(agencyChains, 254)
        param(17) = mId(agencyChains, 255, 254)
        param(18) = mId(agencyChains, 509, 254)
        param(19) = mId(agencyChains, 763, 254)
        param(20) = Left(agencyTypes, 254)
        param(21) = mId(agencyTypes, 255, 254)
        param(22) = mId(agencyTypes, 509, 254)
        param(23) = mId(agencyTypes, 763, 254)
        param(24) = Left(agencySubTypes, 254)
        param(25) = mId(agencySubTypes, 255, 254)
        param(26) = mId(agencySubTypes, 509, 254)
        param(27) = mId(agencySubTypes, 763, 254)
        param(28) = Trim(customerMarkets)
        ' APP-4470 Start
        brands = ""
        For x = 0 To lstBrand.ListCount - 1
            If lstBrand.Selected(x) Then
                brands = brands & CStr(lstBrand.ItemData(x)) & ","
            End If
        Next
        If Len(brands) = 0 Then
            MsgBox "You have to select at least one Brand", vbInformation, GetAppTitle: Exit Sub
        Else
            brands = mId(brands, 1, Len(brands) - 1)
        End If
        
        param(29) = Trim(brands)
        ' APP-4470 End
    End If
    
    frmTxt = ""
    frmGrpTxt = ""
    ReDim sort(0)
    ReDim subfrmTxt(0)

    ' KT 25092014 - APP-503 - Changes to Odyssey Customer Refund Report, decide what report to run depending on the radio button selected
    If optDG(0).Value = True Then
        rptName = gRPTDIR & "res_refunds.rpt"
    Else
        rptName = gRPTDIR & "res_refunds2.rpt"
    End If
    
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
CR_END:
    Exit Sub
CR_ERR:
    MsgBox "Please select at least one " & mTxt & ".", vbInformation, GetAppTitle
    GoTo CR_END

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
End Sub



Private Sub lstBrand_Click()

Dim x As Integer


    If lstBrand.ListIndex = 0 Then
        For x = 1 To lstBrand.ListCount
            lstBrand.Selected(x - 1) = lstBrand.Selected(0)
        Next x
    End If
    
    
End Sub

Private Sub optRefType_Click(Index As Integer)

    ' KT 25092014 - APP-503 - If user does not select "Refunds Approved" then "Group by approving department" is not valid
    If Index <> 1 Then
        optDG(0).Value = True
    End If
    
End Sub
