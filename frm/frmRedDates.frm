VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRedDates 
   Caption         =   "Red Dates/Items Unavailable for Sale Report"
   ClientHeight    =   8175
   ClientLeft      =   555
   ClientTop       =   840
   ClientWidth     =   8490
   Icon            =   "frmRedDates.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   8490
   Begin VB.CheckBox chkPrice 
      Caption         =   "Exclude packages where Price not created."
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   2400
      Width           =   5655
   End
   Begin VB.Frame fmeDateRange 
      Height          =   1815
      Left            =   4800
      TabIndex        =   13
      Top             =   120
      Width           =   3135
      Begin VB.ComboBox cmbPckg 
         Height          =   315
         Left            =   1320
         TabIndex        =   17
         Text            =   "cmbPckg"
         Top             =   1320
         Width           =   1635
      End
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Departure Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   1320
         TabIndex        =   5
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Format          =   64946177
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   1320
         TabIndex        =   6
         Top             =   960
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Format          =   64946177
         CurrentDate     =   36804
      End
      Begin VB.Label Label1 
         Caption         =   "Package:"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1350
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   15
         Top             =   983
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "F&rom:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   0
         TabIndex        =   14
         Top             =   623
         Width           =   495
      End
   End
   Begin VB.Frame fmeTour 
      Height          =   2175
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox chkPastDates 
         Caption         =   "Include Past Tour Series"
         Height          =   375
         Left            =   2280
         TabIndex        =   21
         Top             =   960
         Width           =   2055
      End
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Tour Information"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox cmbGroupFrom 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1440
         Width           =   2295
      End
      Begin VB.ComboBox cmbGroupTo 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1800
         Width           =   2295
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   2775
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (From) :"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   12
         Top             =   1470
         Width           =   1815
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (To) :"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   11
         Top             =   1830
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Precursor Tour :"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   10
         Top             =   630
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Height          =   375
      Index           =   1
      Left            =   6840
      TabIndex        =   8
      Top             =   7680
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "View Report"
      Height          =   375
      Index           =   0
      Left            =   5040
      TabIndex        =   7
      Top             =   7680
      Width           =   1215
   End
   Begin VB.Frame frameProd 
      Height          =   4815
      Left            =   120
      TabIndex        =   19
      Top             =   2760
      Width           =   8055
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   4455
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   7858
      End
   End
End
Attribute VB_Name = "frmRedDates"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading         As Boolean
Dim txtSQL          As String
Dim activate_flag   As Boolean

Private Sub chkSearch_Click(Index As Integer)
    Select Case Index
        Case 1:
            If chkSearch(1).Value = vbChecked Then
                DTPick(0).enabled = True
                DTPick(1).enabled = True
                chkSearch(2).Value = vbUnchecked
            Else
                DTPick(0).enabled = False
                DTPick(1).enabled = False
            End If
        Case 2:
            If chkSearch(2).Value = vbChecked Then
                cmbTour.enabled = True
                cmbGroupFrom.enabled = True
                cmbGroupTo.enabled = True
                chkSearch(1).Value = vbUnchecked
            Else
                cmbTour.enabled = False
                cmbGroupFrom.enabled = False
                cmbGroupTo.enabled = False
            End If
    End Select
End Sub
Private Sub cmbGroupFrom_LostFocus()
    If cmbGroupFrom.ListCount > 0 And cmbGroupTo.ListCount > 0 Then
        If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
            cmbGroupTo.ListIndex = cmbGroupFrom.ListIndex
        End If
    End If
End Sub
Private Sub cmbGroupTo_LostFocus()
    If cmbGroupFrom.ListCount > 0 And cmbGroupTo.ListCount > 0 Then
        If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
            cmbGroupTo.ListIndex = cmbGroupFrom.ListIndex
        End If
    End If
End Sub
Private Sub cmbPckg_LostFocus()
    If cmbPckg.ListIndex < 0 Then
        If Len(Trim(cmbPckg.Text)) > 0 Then
            If IsNumeric(cmbPckg.Text) Then
                txtSQL$ = "SELECT DISTINCT package_id, CONVERT(varchar(5), package_id) + ' - ' + left(pckg_description, charindex('-', pckg_description)- 2) FROM package_header WHERE package_id = " & cmbPckg.Text
            Else
                txtSQL$ = "SELECT DISTINCT package_id, CONVERT(varchar(5), package_id) + ' - ' + left(pckg_description, charindex('-', pckg_description)- 2) FROM package_header WHERE pckg_description LIKE '" & FixQuote(cmbPckg.Text) & "%'"
            End If
            Call LoadBox(cmbPckg, txtSQL$, 0)
        End If
    End If
End Sub
Private Sub cmbTour_Click()
    txtSQL = "SELECT DISTINCT group_id, CONVERT(varchar(5),group_id) + ' - ' + group_desc"
    txtSQL = txtSQL$ & " FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id > 0 ORDER BY group_id"
    Call LoadBox(cmbGroupTo, txtSQL, 0)
    Call LoadBox(cmbGroupFrom, txtSQL, 0)
End Sub
Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmbTour_LostFocus
End Sub
Private Sub cmbTour_LostFocus()
    If cmbTour.ListIndex < 0 Then
        If Len(Trim(cmbTour.Text)) > 0 Then
            If IsNumeric(cmbTour.Text) Then
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.Text
            Else
                If chkPastDates.Value = vbChecked Then
                    txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM dbo.tour (nolock) WHERE description LIKE '" & FixQuote(cmbTour.Text) & "%' ORDER BY description, tour_id"
                Else
                    txtSQL$ = "SELECT DISTINCT tour_id, max(CONVERT(varchar(5), tour_id) + ' - ' + description) as description FROM dbo.tour (nolock) WHERE description LIKE '" & FixQuote(cmbTour.Text) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
                End If
            End If
            Call LoadBox(cmbTour, txtSQL$, 0)
        End If
    End If
End Sub
Private Sub cmd_Click(Index As Integer)
Dim i As Integer
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim companies As String
Dim offices As String
Dim contractTypes As String
Dim currencytypes As String
Dim Suppliers As String
Dim brands As String
Dim packageTypes As String
Dim tourMarkets As String
Dim tourClassifications As String
Dim stDate As String
Dim endDate As String
Dim rpt_criteria As String

    If Index = 1 Then
        Unload Me
        GoTo CC_END
    End If
    
    If Not ValidateParams Then GoTo CC_END
    
    rpt_criteria = ""
    ReDim param(15)
    param(1) = ""
    param(2) = ""
    param(3) = ""
    param(4) = ""
    If chkSearch(2).Value = vbChecked Then
        param(8) = CStr(cmbTour.ItemData(cmbTour.ListIndex))
        param(9) = CStr(cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex))
        param(10) = CStr(cmbGroupTo.ItemData(cmbGroupTo.ListIndex))
        rpt_criteria = "Tour = " & Trim(cmbTour.List(cmbTour.ListIndex)) & "^"
        rpt_criteria = rpt_criteria & "Tour Dept From = " & Trim(cmbGroupFrom.List(cmbGroupFrom.ListIndex)) & "^"
        rpt_criteria = rpt_criteria & "Tour Dept To = " & Trim(cmbGroupTo.List(cmbGroupTo.ListIndex)) & "^"
    Else
        param(8) = "0"
        param(9) = "0"
        param(10) = "0"
    End If
    If chkSearch(1).Value = vbChecked Then
        param(5) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(6) = CStr(Format(DTPick(1).Value, gDateFmt))
        If cmbPckg.ListIndex > -1 Then
            param(7) = CStr(cmbPckg.ItemData(cmbPckg.ListIndex))
        Else
            param(7) = ""
        End If
        rpt_criteria = rpt_criteria & "Dept From = " & Trim(param(5)) & "^"
        rpt_criteria = rpt_criteria & "Dept To = " & Trim(param(6)) & "^"
        rpt_criteria = rpt_criteria & "Package = " & Trim(cmbPckg.List(cmbPckg.ListIndex)) & "^"
    Else
        param(5) = "01 Jan 1900"
        param(6) = "01 Jan 1900"
        param(7) = ""
    End If
    
    'Determine selection criteria
    With Me.ctlGetProdSelections1
        param(14) = ""
        param(13) = ""
        param(12) = ""
        param(11) = ""
        If .GetBrandCount <> .GetSelectedBrandCount Then
            rpt_criteria = rpt_criteria & _
                "Brands = " & Replace(.GetSelectedBrands, vbTab, ",")
            param(14) = Replace(.GetSelectedBrandsKey, vbTab, ",")
        Else
            rpt_criteria = rpt_criteria & "^"
        End If
        If .GetPackageCount <> .GetSelectedPackageCount Then
            rpt_criteria = rpt_criteria & _
                "Package Types = " & Replace(.GetSelectedPackageTypes, vbTab, ",")
            param(13) = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        Else
            rpt_criteria = rpt_criteria & "^"
        End If
        If .GetMarketCount <> .GetSelectedMarketCount Then
            rpt_criteria = rpt_criteria & _
                "Tour Markets = " & Replace(.GetSelectedTourMarkets, vbTab, ",")
            param(11) = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
        Else
            rpt_criteria = rpt_criteria & "^"
        End If
        If .GetClassCount <> .GetSelectedClassCount Then
            rpt_criteria = rpt_criteria & _
                "Tour Classifications = " & Replace(.GetSelectedTourClasses, vbTab, ",")
            param(12) = Replace(.GetSelectedTourClassesKey, vbTab, ",")
        Else
            rpt_criteria = rpt_criteria & "^"
        End If
    End With
    
    param(15) = chkPrice.Value
    param(1) = Left(rpt_criteria, 254)
    param(2) = mId(rpt_criteria, 255, 254)
    param(3) = mId(rpt_criteria, 509, 254)
    param(4) = mId(rpt_criteria, 763, 254)

    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    frmTxt = ""
    rptTitle = "Red Dates"
    rptName = gRPTDIR & "RedDates.rpt"

    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

CC_END:
    Exit Sub
    
End Sub
Private Function ValidateParams() As Boolean

    Dim eTXT        As String
    Dim b           As Boolean
    
    b = True
    
    If chkSearch(1).Value = vbUnchecked And chkSearch(2).Value = vbUnchecked Then
        eTXT = "Select a Precursor Tour or Departure Date range"
        GoTo VP_ERR
    End If

    'Validate search criteria - Tour Information
    If chkSearch(2).Value = vbChecked Then
        If cmbTour.ListCount <= 0 Then
            eTXT = "Select a precursor tour"
            GoTo VP_ERR
        End If
        If cmbGroupFrom.ListCount <= 0 Then
            eTXT = "Select a From departure date"
            GoTo VP_ERR
        End If
        If cmbGroupTo.ListCount <= 0 Then
            eTXT = "Select a To departure date"
            GoTo VP_ERR
        End If
        If cmbGroupTo.ItemData(cmbGroupTo.ListIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.ListIndex) Then
            eTXT = "To departure date must be greater than or equal to From departure date"
            GoTo VP_ERR
        End If
    End If
        
    'Validate search criteria - Service/Departure Date
    If chkSearch(1).Value = vbChecked Then
        If CDate(DTPick(0).Value) > CDate(DTPick(1).Value) Then
            eTXT = "Starting date cannot be greater than ending date."
            GoTo VP_ERR
        End If
    End If

    With Me.ctlGetProdSelections1
        If .GetSelectedBrandCount < 1 Then
            eTXT = "Select one or more brands."
            GoTo VP_ERR
        End If
        If .GetSelectedPackageCount < 1 Then
            eTXT = "Select one or more product types."
            GoTo VP_ERR
        End If
        If .GetSelectedMarketCount < 1 Then
            eTXT = "Select one or more tour markets."
            GoTo VP_ERR
        End If
        If .GetSelectedClassCount < 1 Then
            eTXT = "Select one or more tour classes."
            GoTo VP_ERR
        End If
    End With

    b = True
    GoTo VP_END
    
VP_END:
    ValidateParams = b
    Exit Function
VP_ERR:
    MsgBox eTXT, vbExclamation, GetAppTitle
    b = False
    GoTo VP_END
    
End Function
Private Sub Form_Activate()
    If activate_flag = True Then
        chkSearch(1).Value = 0
        chkSearch(2).Value = 1
        activate_flag = False
    End If
End Sub
Private Sub Form_Load()

    Loading = True
        
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = gDB.ConnectionString
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(1).Value = Format(Now, gDateFmt)
    cmbPckg.clear
    activate_flag = True
    Loading = False
    
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    If Me.width < 8610 Then Me.width = 8610
    If Me.height < 6975 Then Me.height = 6975
    With Me.frameProd
        .height = Me.height - (.Top + Me.cmd(1).height + 600)
        .width = Me.width - (.Left + 150)
        Me.cmd(0).Top = .Top + .height + 150
        Me.cmd(1).Top = Me.cmd(0).Top
        Me.ctlGetProdSelections1.height = .height - 300
        Me.ctlGetProdSelections1.width = .width - 300
    End With
End Sub
