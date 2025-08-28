VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptPckgDef 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tour Definitions"
   ClientHeight    =   9450
   ClientLeft      =   4275
   ClientTop       =   1110
   ClientWidth     =   7575
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9450
   ScaleWidth      =   7575
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Caption         =   "Departure Date Range"
      Height          =   1335
      Left            =   240
      TabIndex        =   11
      Top             =   1200
      Width           =   6135
      Begin VB.CheckBox chkDateRange 
         Caption         =   "Include Date Range"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Value           =   1  'Checked
         Width           =   1935
      End
      Begin MSComCtl2.DTPicker dtDateRange 
         Height          =   315
         Index           =   0
         Left            =   3480
         TabIndex        =   6
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75169793
         CurrentDate     =   37957
      End
      Begin MSComCtl2.DTPicker dtDateRange 
         Height          =   315
         Index           =   1
         Left            =   3480
         TabIndex        =   7
         Top             =   840
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75169793
         CurrentDate     =   37957
      End
      Begin VB.Label Label1 
         Caption         =   "End Date"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   13
         Top             =   870
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Start Date"
         Height          =   255
         Index           =   0
         Left            =   2520
         TabIndex        =   12
         Top             =   390
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Package Status"
      Height          =   855
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   6120
      Begin VB.CheckBox chkStatus 
         Caption         =   "Closed"
         Height          =   195
         Index           =   3
         Left            =   4560
         TabIndex        =   4
         Tag             =   "C"
         Top             =   360
         Value           =   1  'Checked
         Width           =   1020
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Pending"
         Height          =   195
         Index           =   2
         Left            =   1800
         TabIndex        =   2
         Tag             =   "P"
         Top             =   360
         Value           =   1  'Checked
         Width           =   1140
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "On Sale"
         Height          =   195
         Index           =   4
         Left            =   3120
         TabIndex        =   3
         Tag             =   "S"
         Top             =   360
         Value           =   1  'Checked
         Width           =   1140
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Loading"
         Height          =   195
         Index           =   1
         Left            =   375
         TabIndex        =   1
         Tag             =   "L"
         Top             =   330
         Value           =   1  'Checked
         Width           =   1140
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Run Report"
      Height          =   375
      Index           =   1
      Left            =   720
      TabIndex        =   9
      Top             =   8880
      Width           =   1095
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   0
      Left            =   5400
      TabIndex        =   10
      Top             =   8880
      Width           =   1095
   End
   Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
      Height          =   5775
      Left            =   240
      TabIndex        =   8
      Top             =   2760
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   10186
   End
End
Attribute VB_Name = "frmRptPckgDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer
Dim status As String
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim brands As String
Dim packageTypes As String
Dim tourMarkets As String
Dim tourClassifications As String
Dim startDate As String
Dim endDate As String
    
    Select Case Index
    Case 0:     'Cancel
        Unload Me
    Case 1:     'Run Report
        brands = Replace(Me.ctlGetProdSelections1.GetSelectedBrandsKey, vbTab, ",")
        packageTypes = Replace(Me.ctlGetProdSelections1.GetSelectedPackageTypesKey, vbTab, ",")
        tourMarkets = Replace(Me.ctlGetProdSelections1.GetSelectedTourMarketsKey, vbTab, ",")
        tourClassifications = Replace(Me.ctlGetProdSelections1.GetSelectedTourClassesKey, vbTab, ",")
        
        'Validate Status
        status = ""
        For i = 1 To chkStatus.count
            If chkStatus(i).Value = 1 Then
                status = status & ", '" & chkStatus(i).Tag & "'"
            End If
        Next i
        If Len(status) < 1 Then
            mTxt = "status"
            GoTo CR_ERR
        End If
        
        'Validate search criteria - Departure Date
        If chkDateRange.Value = vbChecked Then
            If CDate(dtDateRange(0).Value) > CDate(dtDateRange(1).Value) Then
                Call MsgBox("Starting date cannot be greater than ending date.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        'Validate Branding Criteria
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
        
        frmTxt$ = ""
        frmGrpTxt = ""
        ReDim sort(0)
        ReDim subfrmTxt(0)
        ReDim param(2)
        param(1) = ""
        param(2) = ""
                
        If chkDateRange.Value = vbChecked Then
            param(1) = Format(dtDateRange(0).Value, gDateFmt)
            param(2) = Format(dtDateRange(1).Value, gDateFmt)
        End If
        
        frmTxt$ = "{package_header_view.status1} IN [" & Right(status, Len(status) - 2) & "]"
        
        If brands <> "" Then
            frmTxt = frmTxt & " AND {package_header_view.brand_id} IN [" & brands & "]"
        End If
        If packageTypes <> "" Then
            frmTxt = frmTxt & " AND {package_header_view.pckg_type} IN [" & packageTypes & "]"
        End If
        If tourMarkets <> "" Then
            frmTxt = frmTxt & " AND {package_header_view.tour_market_id} IN [" & tourMarkets & "]"
        End If
        If tourClassifications <> "" Then
            frmTxt = frmTxt & " AND {package_header_view.tour_classification_id} IN [" & tourClassifications & "]"
        End If
        
        If chkDateRange.Value = vbChecked Then
            startDate = "Date(" & Year(dtDateRange(0).Value) & ", " & Month(dtDateRange(0).Value) & ", " & day(dtDateRange(0).Value) & ")"
            endDate = "Date(" & Year(dtDateRange(1).Value) & ", " & Month(dtDateRange(1).Value) & ", " & day(dtDateRange(1).Value) & ")"
            frmTxt = frmTxt & " AND (({package_price.start_date} in " & startDate & " to " & endDate & ") or ({package_price.end_date} in " & startDate & " to " & endDate & ") or (" & startDate & " in {package_price.start_date} to {package_price.end_date}) or (" & endDate & " in {package_price.start_date} to {package_price.end_date}))"
        End If
        
        rptTitle = "Package Definition"
        rptName = gRPTDIR & "pckg_info.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    End Select

CR_END:
    Exit Sub
CR_ERR:
    MsgBox "Please select at least one " & mTxt & ".", vbInformation, GetAppTitle
    GoTo CR_END
    
End Sub

Private Sub Form_Load()
Dim x As String
    x = gDB.ConnectionString
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    dtDateRange(0).Format = dtpCustom
    dtDateRange(0).CustomFormat = gDateFmt
    dtDateRange(1).Format = dtpCustom
    dtDateRange(1).CustomFormat = gDateFmt
    dtDateRange(0).Value = Format(Now, gDateFmt)
    dtDateRange(1).Value = Format(Now, gDateFmt)

End Sub
