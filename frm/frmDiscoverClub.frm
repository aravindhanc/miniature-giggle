VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDiscoverClub 
   Caption         =   "APT Club"
   ClientHeight    =   8580
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8340
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   8340
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "View Report"
      Height          =   375
      Index           =   0
      Left            =   5160
      TabIndex        =   19
      Top             =   8040
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Height          =   375
      Index           =   1
      Left            =   6840
      TabIndex        =   18
      Top             =   8040
      Width           =   1215
   End
   Begin VB.Frame fmeTour 
      Height          =   2295
      Left            =   120
      TabIndex        =   10
      Top             =   120
      Width           =   4455
      Begin VB.CheckBox chkPastDates 
         Caption         =   "Include Past Tour Series"
         Height          =   375
         Left            =   2280
         TabIndex        =   20
         Top             =   960
         Width           =   2055
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1680
         TabIndex        =   14
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox cmbGroupTo 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1800
         Width           =   2295
      End
      Begin VB.ComboBox cmbGroupFrom 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1440
         Width           =   2295
      End
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Tour Information"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label lbl 
         Caption         =   "Precursor Tour :"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   17
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (To) :"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   16
         Top             =   1830
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Date (From) :"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   15
         Top             =   1470
         Width           =   1815
      End
   End
   Begin VB.Frame fmeDateRange 
      Height          =   1815
      Left            =   4800
      TabIndex        =   2
      Top             =   120
      Width           =   3135
      Begin VB.CheckBox chkSearch 
         Caption         =   "Search by Departure Date"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox cmbPckg 
         Height          =   315
         Left            =   1320
         TabIndex        =   3
         Text            =   "cmbPckg"
         Top             =   1320
         Width           =   1635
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
         Format          =   49872897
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
         Format          =   49872897
         CurrentDate     =   36804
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
         TabIndex        =   9
         Top             =   623
         Width           =   495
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
         TabIndex        =   8
         Top             =   983
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Package:"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   1350
         Width           =   975
      End
   End
   Begin VB.Frame frameProd 
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   2640
      Width           =   8055
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   4935
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   8705
      End
   End
End
Attribute VB_Name = "frmDiscoverClub"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

Dim Loading         As Boolean
Dim txtSQL          As String
Dim activate_flag   As Boolean

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub

Private Sub chkSearch_Click(Index As Integer)
    Select Case Index
        Case 1:
            If chkSearch(1).Value = vbChecked Then
                DTPick(0).enabled = True
                DTPick(1).enabled = True
                cmbPckg.enabled = True
                chkSearch(2).Value = vbUnchecked
            Else
                DTPick(0).enabled = False
                DTPick(1).enabled = False
                cmbPckg.enabled = False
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
        If cmbGroupTo.ItemData(cmbGroupTo.listIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.listIndex) Then
            cmbGroupTo.listIndex = cmbGroupFrom.listIndex
        End If
    End If
End Sub
Private Sub cmbGroupTo_LostFocus()
    If cmbGroupFrom.ListCount > 0 And cmbGroupTo.ListCount > 0 Then
        If cmbGroupTo.ItemData(cmbGroupTo.listIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.listIndex) Then
            cmbGroupTo.listIndex = cmbGroupFrom.listIndex
        End If
    End If
End Sub
Private Sub cmbPckg_LostFocus()
    If cmbPckg.listIndex < 0 Then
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
    txtSQL = txtSQL$ & " FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " AND group_id > 0 ORDER BY group_id"
    Call LoadBox(cmbGroupTo, txtSQL, 0)
    Call LoadBox(cmbGroupFrom, txtSQL, 0)
End Sub
Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmbTour_LostFocus
End Sub

Private Sub cmbTour_LostFocus()
    If cmbTour.listIndex < 0 Then
        If Len(Trim(cmbTour.Text)) > 0 Then
             ' dc-mod #1541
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
            'Call LoadBox(cmbTour, txtSQL$, 0)
            ' end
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
Dim tmpTourClass As String

    If Index = 1 Then
        Unload Me
        GoTo CC_END
    End If
    
    If Not ValidateParams Then GoTo CC_END
    
    ReDim param(11)
    If chkSearch(2).Value = vbChecked Then
        param(1) = "01 Jan 1900"
        param(2) = "01 Jan 1900"
        param(3) = ""
        param(4) = CStr(cmbTour.ItemData(cmbTour.listIndex))
        param(5) = CStr(cmbGroupFrom.ItemData(cmbGroupFrom.listIndex))
        param(6) = CStr(cmbGroupTo.ItemData(cmbGroupTo.listIndex))
    Else
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        If cmbPckg.listIndex > -1 Then
            param(3) = CStr(cmbPckg.ItemData(cmbPckg.listIndex))
        Else
            param(3) = ""
        End If
        param(4) = "0"
        param(5) = "0"
        param(6) = "0"
    End If
    
    'Determine selection criteria
    With Me.ctlGetProdSelections1
        param(7) = ""
        param(8) = ""
        param(9) = ""
        param(10) = ""
        param(7) = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
        tmpTourClass = Replace(.GetSelectedTourClassesKey, vbTab, ",")
        param(8) = mId(tmpTourClass, 1, 254)
        param(9) = mId(tmpTourClass, 255, 254)
        param(10) = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        param(11) = Replace(.GetSelectedBrandsKey, vbTab, ",")
    End With
    
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    frmTxt = ""
    rptTitle = "APT Club"
    rptName = gRPTDIR & "dcForm.rpt"
    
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
        If cmbGroupTo.ItemData(cmbGroupTo.listIndex) < cmbGroupFrom.ItemData(cmbGroupFrom.listIndex) Then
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
