VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDayManifests 
   Caption         =   "Day Tour Reports"
   ClientHeight    =   5370
   ClientLeft      =   1875
   ClientTop       =   1470
   ClientWidth     =   7650
   LinkTopic       =   "Form1"
   ScaleHeight     =   5370
   ScaleWidth      =   7650
   Visible         =   0   'False
   Begin VB.Frame fme 
      Caption         =   "Day Tour Office Manifests Selection :"
      Height          =   4935
      Index           =   0
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   6015
      Begin VB.CheckBox chkShowFName 
         Caption         =   "Show Pax First Name"
         Height          =   255
         Left            =   3000
         TabIndex        =   3
         Top             =   650
         Width           =   2175
      End
      Begin VB.CheckBox chkPaxOrder 
         Caption         =   "Sort by Pax Name (SYD/MEL only)"
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   960
         Width           =   2775
      End
      Begin VB.CheckBox chkCust 
         Caption         =   "Show Customer Details"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   2
         Top             =   360
         Width           =   2055
      End
      Begin VB.ListBox lstResource 
         Height          =   2760
         Index           =   0
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   1920
         Width           =   5535
      End
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Index           =   0
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1320
         Width           =   5415
      End
      Begin MSComCtl2.DTPicker dtPickDay1 
         Height          =   300
         Left            =   720
         TabIndex        =   0
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPickDay2 
         Height          =   300
         Left            =   720
         TabIndex        =   1
         Top             =   720
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   34
         Top             =   720
         Width           =   375
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "From :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   28
         Top             =   405
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "City :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   26
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label6 
         Caption         =   "Resource :"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   25
         Top             =   1680
         Width           =   975
      End
   End
   Begin VB.TextBox txtRptName 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   6360
      TabIndex        =   40
      Text            =   "Text1"
      Top             =   2640
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtRptIdx 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   6360
      TabIndex        =   39
      Text            =   "0"
      Top             =   3360
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Default         =   -1  'True
      Height          =   375
      Index           =   1
      Left            =   6360
      TabIndex        =   20
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "View Report"
      Height          =   375
      Index           =   0
      Left            =   6360
      TabIndex        =   19
      Top             =   360
      Width           =   1095
   End
   Begin VB.Frame fme 
      Caption         =   "Day Tour Pickup Selection :"
      Height          =   4935
      Index           =   3
      Left            =   120
      TabIndex        =   29
      Top             =   120
      Width           =   6015
      Begin VB.CheckBox chkPckg 
         Caption         =   "Show Package Code"
         Height          =   255
         Index           =   3
         Left            =   3720
         TabIndex        =   16
         Top             =   600
         Width           =   2055
      End
      Begin VB.CheckBox chkCust 
         Caption         =   "Show Customer Details"
         Height          =   255
         Index           =   3
         Left            =   3720
         TabIndex        =   15
         Top             =   240
         Width           =   2055
      End
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Index           =   3
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   960
         Width           =   5415
      End
      Begin VB.ListBox lstResource 
         Height          =   2985
         Index           =   3
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   18
         Top             =   1680
         Width           =   5535
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   3
         Left            =   2040
         TabIndex        =   14
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin VB.Label Label6 
         Caption         =   "Resource :"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   32
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "City :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   31
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tour Departure Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   30
         Top             =   405
         Width           =   1695
      End
   End
   Begin VB.Frame fme 
      Caption         =   "National Park Fees Selection :"
      Height          =   4935
      Index           =   2
      Left            =   120
      TabIndex        =   27
      Top             =   120
      Width           =   6015
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   2
         Left            =   2280
         TabIndex        =   13
         Top             =   675
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tour Departure Date :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   480
         TabIndex        =   33
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Other Day Tour Manifests Selection :"
      Height          =   4935
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   120
      Width           =   6015
      Begin VB.Frame Frame1 
         Height          =   615
         Left            =   3600
         TabIndex        =   12
         Top             =   240
         Width           =   2175
         Begin VB.OptionButton optPreFin 
            Caption         =   "Preliminary"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optPreFin 
            Caption         =   "Final"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   10
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.ListBox lstCity 
         Height          =   3435
         Index           =   1
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   1080
         Width           =   5535
      End
      Begin MSComCtl2.DTPicker dtPickDayOther1 
         Height          =   300
         Left            =   240
         TabIndex        =   7
         Top             =   480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPickDayOther2 
         Height          =   300
         Left            =   1920
         TabIndex        =   8
         Top             =   480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   16515073
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "To :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   1920
         TabIndex        =   35
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label6 
         Caption         =   "City :"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   23
         Top             =   840
         Width           =   495
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "From :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   22
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame fme 
      Caption         =   "VIP Touring Charter Summary/Detail Selection :"
      Height          =   4935
      Index           =   4
      Left            =   120
      TabIndex        =   36
      Top             =   120
      Width           =   6015
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   240
         TabIndex        =   51
         Top             =   3600
         Width           =   5535
         Begin VB.TextBox txtRes 
            Height          =   285
            Left            =   840
            MaxLength       =   15
            TabIndex        =   49
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Res#"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   11
            Left            =   120
            TabIndex        =   52
            Top             =   360
            Width           =   495
         End
      End
      Begin VB.Frame Frame2 
         Height          =   2535
         Left            =   240
         TabIndex        =   53
         Top             =   960
         Width           =   5535
         Begin VB.ListBox lstTourCodes 
            Height          =   1035
            Left            =   120
            TabIndex        =   44
            Top             =   600
            Width           =   3975
         End
         Begin VB.CommandButton cmdAddTourCode 
            Caption         =   "Add"
            Height          =   285
            Left            =   4320
            TabIndex        =   43
            Top             =   240
            Width           =   975
         End
         Begin VB.CommandButton cmdRemoveTourCode 
            Caption         =   "Remove"
            Height          =   285
            Left            =   4320
            TabIndex        =   45
            Top             =   600
            Width           =   975
         End
         Begin VB.TextBox txtTourCode 
            Height          =   285
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   41
            Top             =   240
            Width           =   2535
         End
         Begin MSComCtl2.DTPicker dtPickVIPCharter1 
            Height          =   300
            Left            =   1800
            TabIndex        =   46
            Top             =   1680
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            Format          =   16515073
            CurrentDate     =   36804
         End
         Begin MSComCtl2.DTPicker dtPickVIPCharter2 
            Height          =   300
            Left            =   1800
            TabIndex        =   48
            Top             =   2040
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            Format          =   16515073
            CurrentDate     =   36804
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Service Date To :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   50
            Top             =   2160
            Width           =   1335
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Service Date From :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   10
            Left            =   120
            TabIndex        =   47
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Tour Code Like :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   42
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame fmeVIP 
         Height          =   615
         Left            =   240
         TabIndex        =   37
         Top             =   240
         Width           =   2535
         Begin VB.OptionButton optDetail 
            Caption         =   "Detail"
            Height          =   255
            Left            =   1440
            TabIndex        =   54
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optSummary 
            Caption         =   "Summary"
            Height          =   255
            Left            =   120
            TabIndex        =   38
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
      End
   End
End
Attribute VB_Name = "frmDayManifests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL As String

Private Sub cmbCity_Click(Index As Integer)
    If cmbCity(Index).ListIndex > -1 Then
        Select Case Me.txtRptIdx
        Case 0, 1, 2, 3, 12, 13:
            txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE city_id = " & cmbCity(0).ItemData(cmbCity(0).ListIndex) & " AND name LIKE 'DCOACH%' AND inactive = 0 ORDER BY name"
            Call LoadBox_wText(lstResource(0), txtSQL$, 0, "All")
            lstResource(0).Selected(0) = True
        Case 6:
            txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE city_id = " & cmbCity(3).ItemData(cmbCity(3).ListIndex) & " AND name LIKE '%RUN %' AND inactive = 0 ORDER BY name"
            Call LoadBox_wText(lstResource(3), txtSQL$, 0, "All")
            lstResource(3).Selected(0) = True
        Case 7:
            txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE city_id = " & cmbCity(3).ItemData(cmbCity(3).ListIndex) & " AND name LIKE '%dropoffs%' AND inactive = 0 ORDER BY name"
            Call LoadBox_wText(lstResource(3), txtSQL$, 0, "All")
            lstResource(3).Selected(0) = True
        End Select
    End If
End Sub
Private Sub cmd_Click(Index As Integer)

    Dim frmTxt$
    Dim frmGrpTxt$
    Dim sort() As String
    Dim param() As String
    Dim subfrmTxt() As String
    Dim rptTitle As String
    Dim rptName As String
    Dim i As Integer
    Dim fromDate As String
    Dim toDate As String

    rptTitle = Me.Caption
    rptName = gRPTDIR & Me.txtRptName
    
    Select Case Index
    Case 0: 'View Report
        Select Case CInt(Me.txtRptIdx)
        Case 0: 'Day Tour Office Manifest
            'Validate City selection
            If Trim(cmbCity(0).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(0).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour Manifest"
            'If the city selected is Kangaroo Island then run a different report
            If cmbCity(0).ItemData(cmbCity(0).ListIndex) = 1441 Then
                rptName = gRPTDIR & "dtManifestKI.rpt"
            Else
                If chkPaxOrder.Value = vbChecked Then
                    rptName = gRPTDIR & "dtManifest_SortByPaxName.rpt"
                Else
                    rptName = gRPTDIR & "dtManifest.rpt"
                End If
            End If
            If lstResource(0).Selected(0) = True Then
                For i = 1 To lstResource(0).ListCount - 1
                    ReDim param(6)
                    param(1) = FixQuote(gUSRID)
                    param(2) = chkCust(0).Value
                    param(3) = chkShowFName.Value
                    param(4) = Format(dtPickDay1.Value, gDateFmt)
                    param(5) = lstResource(0).ItemData(i)
                    param(6) = Format(dtPickDay2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(0).ListCount - 1
                    If lstResource(0).Selected(i) = True Then
                        ReDim param(6)
                        param(1) = FixQuote(gUSRID)
                        param(2) = chkCust(0).Value
                        param(3) = chkShowFName.Value
                        param(4) = Format(dtPickDay1.Value, gDateFmt)
                        param(5) = lstResource(0).ItemData(i)
                        param(6) = Format(dtPickDay2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        Case 1, 2: 'Sahara/VIP Office Manifest
            
            'Validate City selection
            If Trim(cmbCity(0).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(0).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            If Me.txtRptIdx = 1 Then
                rptTitle = "Connections Tour Manifest"
                rptName = gRPTDIR & "DTManifestSahara.rpt"
            ElseIf Me.txtRptIdx = 2 Then
                rptTitle = "VIP Tour Manifest"
                rptName = gRPTDIR & "DTManifestVIP.rpt"
            Else
                rptTitle = "Connections Tour Manifest"
                rptName = gRPTDIR & "DTManifestSahara.rpt"
            End If
            
            'rptName = gRPTDIR & "dtManifestSaharaVIP.rpt"
            If lstResource(0).Selected(0) = True Then
                For i = 1 To lstResource(0).ListCount - 1
                    ReDim param(6)
                    param(1) = FixQuote(gUSRID)
                    param(2) = chkCust(0).Value
                    If Me.txtRptIdx = 1 Then 'Sahara
                        param(3) = "3"
                    ElseIf Me.txtRptIdx = 2 Then 'VIP
                        param(3) = "2"
                    Else
                        param(3) = "3"
                    End If
                    param(4) = Format(dtPickDay1.Value, gDateFmt)
                    param(5) = lstResource(0).ItemData(i)
                    param(6) = Format(dtPickDay2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(0).ListCount - 1
                    If lstResource(0).Selected(i) = True Then
                        ReDim param(6)
                        param(1) = FixQuote(gUSRID)
                        param(2) = chkCust(0).Value
                        If Me.txtRptIdx = 1 Then 'Sahara
                            param(3) = "3"
                        ElseIf Me.txtRptIdx = 2 Then 'VIP
                            param(3) = "2"
                        Else
                            param(3) = "3"
                        End If
                        param(4) = Format(dtPickDay1.Value, gDateFmt)
                        param(5) = lstResource(0).ItemData(i)
                        param(6) = Format(dtPickDay2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        
        Case 3: 'VIP JPN Office Manifest
            
            'Validate City selection
            If Trim(cmbCity(0).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(0).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "VIP Tour Manifest"
            
            rptName = gRPTDIR & "DTManifestVIP.rpt"
            If lstResource(0).Selected(0) = True Then
                For i = 1 To lstResource(0).ListCount - 1
                    ReDim param(6)
                    param(1) = FixQuote(gUSRID)
                    param(2) = chkCust(0).Value
                    param(3) = "3"
                    param(4) = Format(dtPickDay1.Value, gDateFmt)
                    param(5) = lstResource(0).ItemData(i)
                    param(6) = Format(dtPickDay2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(0).ListCount - 1
                    If lstResource(0).Selected(i) = True Then
                        ReDim param(6)
                        param(1) = FixQuote(gUSRID)
                        param(2) = chkCust(0).Value
                        param(3) = "3"
                        param(4) = Format(dtPickDay1.Value, gDateFmt)
                        param(5) = lstResource(0).ItemData(i)
                        param(6) = Format(dtPickDay2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        
        Case 4: 'Other Day Tour Office Manifest
            'Validate City selection
            If lstCity(1).selCount <= 0 Then
                Call MsgBox("Select a city(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour Manifest - Other Office"
            rptName = gRPTDIR & "dtManifestOther.rpt"
            If lstCity(1).Selected(0) = True Then
                For i = 1 To lstCity(1).ListCount - 1
                    ReDim param(5)
                    param(1) = Format(dtPickDayOther1.Value, gDateFmt)
                    param(2) = lstCity(1).ItemData(i)
                    param(3) = FixQuote(gUSRID)
                    If optPreFin(0).Value = True Then
                        param(4) = 1
                    Else
                        param(4) = 2
                    End If
                    param(5) = Format(dtPickDayOther2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstCity(1).ListCount - 1
                    If lstCity(1).Selected(i) = True Then
                        ReDim param(5)
                        param(1) = Format(dtPickDayOther1.Value, gDateFmt)
                        param(2) = lstCity(1).ItemData(i)
                        param(3) = FixQuote(gUSRID)
                        If optPreFin(0).Value = True Then
                            param(4) = 1
                        Else
                            param(4) = 2
                        End If
                        param(5) = Format(dtPickDayOther2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        Case 5: 'National Park Fees
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "National Park Fees"
            rptName = gRPTDIR & "natParkFee.rpt"
            ReDim param(2)
            param(1) = Format(DTPick(2).Value, gDateFmt)
            param(2) = FixQuote(gUSRID)
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Case 6: 'Day Tour Pickup
            'Validate City selection
            If Trim(cmbCity(3).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(3).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour Pickup"
            rptName = gRPTDIR & "dtPickup.rpt"
            If lstResource(3).Selected(0) = True Then
                For i = 1 To lstResource(3).ListCount - 1
                    ReDim param(5)
                    param(1) = Format(DTPick(3).Value, gDateFmt)
                    param(2) = lstResource(3).ItemData(i)
                    param(3) = FixQuote(gUSRID)
                    param(4) = chkCust(3).Value
                    param(5) = chkPckg(3).Value
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(3).ListCount - 1
                    If lstResource(3).Selected(i) = True Then
                        ReDim param(5)
                        param(1) = Format(DTPick(3).Value, gDateFmt)
                        param(2) = lstResource(3).ItemData(i)
                        param(3) = FixQuote(gUSRID)
                        param(4) = chkCust(3).Value
                        param(5) = chkPckg(3).Value
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        Case 7: 'Day Tour Dropoff
            'Validate City selection
            If Trim(cmbCity(3).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(3).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour Pickup"
            rptName = gRPTDIR & "dtDropoff.rpt"
            If lstResource(3).Selected(0) = True Then
                For i = 1 To lstResource(3).ListCount - 1
                    ReDim param(5)
                    param(1) = Format(DTPick(3).Value, gDateFmt)
                    param(2) = lstResource(3).ItemData(i)
                    param(3) = FixQuote(gUSRID)
                    param(4) = chkCust(3).Value
                    param(5) = chkPckg(3).Value
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(3).ListCount - 1
                    If lstResource(3).Selected(i) = True Then
                        ReDim param(5)
                        param(1) = Format(DTPick(3).Value, gDateFmt)
                        param(2) = lstResource(3).ItemData(i)
                        param(3) = FixQuote(gUSRID)
                        param(4) = chkCust(3).Value
                        param(5) = chkPckg(3).Value
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        Case 8, 9, 10: 'VIP Touring Charters, VIP Touring Resrevation Details, Sahara Touring Charters
            'Validate Tour Codes selection
            If txtRes.Text = "" Then
                If lstTourCodes.ListCount <= 0 Then
                    Call MsgBox("Please enter Tour Code(s).", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
                
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            ReDim param(4)
            param(1) = FixQuote(gUSRID)
            param(2) = Format(dtPickVIPCharter1.Value, gDateFmt)
            param(3) = Format(dtPickVIPCharter2.Value, gDateFmt)
            param(4) = "0"
            If Me.txtRptIdx = 9 Then
                param(4) = "1"
            End If
            
            fromDate = "Date(" & Year(dtPickVIPCharter1.Value) & ", " & Month(dtPickVIPCharter1.Value) & ", " & day(dtPickVIPCharter1.Value) & ")"
            toDate = "Date(" & Year(dtPickVIPCharter2.Value + 1) & ", " & Month(dtPickVIPCharter2.Value + 1) & ", " & day(dtPickVIPCharter2.Value + 1) & ")"
            
            frmTxt = ""
            If txtRes.Text <> "" Then
                frmTxt = " {fit_trip_detail_supplier.trip_id} = " & txtRes
            Else
                frmTxt = "{fit_trip_detail_supplier.detail_date} >= " & fromDate & " AND {fit_trip_detail_supplier.detail_date} < " & toDate
                For i = 0 To lstTourCodes.ListCount - 1
                    If i = 0 Then
                        frmTxt = frmTxt & " AND ({package_header.pckg_description} like '" & Trim(FixQuote(lstTourCodes.List(i))) & "*'"
                    Else
                        frmTxt = frmTxt & " or {package_header.pckg_description} like '" & Trim(FixQuote(lstTourCodes.List(i))) & "*'"
                    End If
                Next i
                If frmTxt <> "" Then
                    frmTxt = frmTxt + ")"
                End If
            End If
            
            frmGrpTxt = ""
            If Me.txtRptIdx = 8 Then
                If optSummary.Value = True Then
                    rptTitle = "VIP Touring Summary Charter"
                    rptName = gRPTDIR & "VIPCharterSumm.rpt"
                Else
                    rptTitle = "VIP Touring Detail Charter"
                    rptName = gRPTDIR & "VIPCharterDet.rpt"
                End If
            ElseIf Me.txtRptIdx = 9 Then
                rptTitle = "VIP Touring Reservation Details"
                rptName = gRPTDIR & "VIPCharterDet.rpt"
            ElseIf Me.txtRptIdx = 10 Then
                If optSummary.Value = True Then
                    rptTitle = "Connections Touring Summary Charter"
                    rptName = gRPTDIR & "VIPCharterSumm.rpt"
                Else
                    rptTitle = "Connections Touring Detail Charter"
                    rptName = gRPTDIR & "VIPCharterDet.rpt"
                End If
            End If
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Case 11: 'Japanese Arrival Report
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Japanese Arrival"
            rptName = gRPTDIR & "japansearr.rpt"
            ReDim param(1)
            param(1) = Format(DTPick(2).Value, gDateFmt)
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Case 12: 'Day Tour NT Office Manifest
            'Validate City selection
            If Trim(cmbCity(0).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(0).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour NT Manifest"
            rptName = gRPTDIR & "dtManifestNT.rpt"
            If lstResource(0).Selected(0) = True Then
                For i = 1 To lstResource(0).ListCount - 1
                    ReDim param(6)
                    param(1) = FixQuote(gUSRID)
                    param(2) = chkCust(0).Value
                    param(3) = chkShowFName.Value
                    param(4) = Format(dtPickDay1.Value, gDateFmt)
                    param(5) = lstResource(0).ItemData(i)
                    param(6) = Format(dtPickDay2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(0).ListCount - 1
                    If lstResource(0).Selected(i) = True Then
                        ReDim param(6)
                        param(1) = FixQuote(gUSRID)
                        param(2) = chkCust(0).Value
                        param(3) = chkShowFName.Value
                        param(4) = Format(dtPickDay1.Value, gDateFmt)
                        param(5) = lstResource(0).ItemData(i)
                        param(6) = Format(dtPickDay2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        Case 13: 'Day Tour KI Office Manifest
            'Validate City selection
            If Trim(cmbCity(0).Text) = "" Then
                Call MsgBox("Select a city.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Resource selection
            If lstResource(0).selCount <= 0 Then
                Call MsgBox("Select a resource(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'View Report(s)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt = ""
            frmGrpTxt = ""
            rptTitle = "Day Tour Manifest"
            'If the city selected is Kangaroo Island then run a different report
            If cmbCity(0).ItemData(cmbCity(0).ListIndex) = 1441 Then
                rptName = gRPTDIR & "dtManifestKI.rpt"
            Else
                If chkPaxOrder.Value = vbChecked Then
                    rptName = gRPTDIR & "dtManifest_SortByPaxName.rpt"
                Else
                    rptName = gRPTDIR & "dtManifest.rpt"
                End If
            End If
            If lstResource(0).Selected(0) = True Then
                For i = 1 To lstResource(0).ListCount - 1
                    ReDim param(6)
                    param(1) = FixQuote(gUSRID)
                    param(2) = chkCust(0).Value
                    param(3) = chkShowFName.Value
                    param(4) = Format(dtPickDay1.Value, gDateFmt)
                    param(5) = lstResource(0).ItemData(i)
                    param(6) = Format(dtPickDay2.Value, gDateFmt)
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Next i
            Else
                For i = 1 To lstResource(0).ListCount - 1
                    If lstResource(0).Selected(i) = True Then
                        ReDim param(6)
                        param(1) = FixQuote(gUSRID)
                        param(2) = chkCust(0).Value
                        param(3) = chkShowFName.Value
                        param(4) = Format(dtPickDay1.Value, gDateFmt)
                        param(5) = lstResource(0).ItemData(i)
                        param(6) = Format(dtPickDay2.Value, gDateFmt)
                        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    End If
                Next i
            End If
        End Select
    Case 1: 'Close
        Unload Me
    End Select
End Sub

Private Sub cmdAddTourCode_Click()
    If txtTourCode.Text <> "" Then
        lstTourCodes.AddItem FixQuote(txtTourCode.Text)
    End If
End Sub

Private Sub cmdRemoveTourCode_Click()
Dim i As Integer
    For i = 0 To lstTourCodes.ListCount - 1
        If i > lstTourCodes.ListCount - 1 Then Exit For
        If lstTourCodes.Selected(i) = True Then
            lstTourCodes.RemoveItem (i)
            i = i - 1
        End If
    Next i
End Sub

Private Sub dtPickDay1_LostFocus()
    dtPickDay2.Value = Format(dtPickDay1.Value, gDateFmt)
End Sub

Private Sub dtPickDayOther1_LostFocus()
    dtPickDayOther2.Value = Format(dtPickDayOther1.Value, gDateFmt)
End Sub

Private Sub dtPickVIPCharter1_LostFocus()
    dtPickVIPCharter2.Value = Format(dtPickVIPCharter1.Value, gDateFmt)
End Sub

Private Sub Form_Load()

    Dim i   As Integer
    
    For i = Me.fme.LBound + 1 To Me.fme.UBound
        Me.fme(i).Top = Me.fme(0).Top
        Me.fme(i).width = Me.fme(0).width
        Me.fme(i).height = Me.fme(0).height
        Me.fme(i).Left = Me.fme(0).Left
    Next i
    
    Loading = True
    
    dtPickDay1.Format = dtpCustom
    dtPickDay1.CustomFormat = gDateFmt
    dtPickDay1.Value = Format(Now, gDateFmt)
    dtPickDay2.Format = dtpCustom
    dtPickDay2.CustomFormat = gDateFmt
    dtPickDay2.Value = Format(Now, gDateFmt)
    dtPickDayOther1.Format = dtpCustom
    dtPickDayOther1.CustomFormat = gDateFmt
    dtPickDayOther1.Value = Format(Now, gDateFmt)
    dtPickDayOther2.Format = dtpCustom
    dtPickDayOther2.CustomFormat = gDateFmt
    dtPickDayOther2.Value = Format(Now, gDateFmt)
    DTPick(2).Format = dtpCustom
    DTPick(2).CustomFormat = gDateFmt
    DTPick(2).Value = Format(Now, gDateFmt)
    DTPick(3).Format = dtpCustom
    DTPick(3).CustomFormat = gDateFmt
    DTPick(3).Value = Format(Now, gDateFmt)
    
    dtPickVIPCharter1.Format = dtpCustom
    dtPickVIPCharter1.CustomFormat = gDateFmt
    dtPickVIPCharter1.Value = Format(Now, gDateFmt)
    dtPickVIPCharter2.Format = dtpCustom
    dtPickVIPCharter2.CustomFormat = gDateFmt
    dtPickVIPCharter2.Value = Format(Now, gDateFmt)
    SetFrames
    Loading = False

End Sub
Private Sub lstCity_Click(Index As Integer)
    Dim i As Integer
    If lstCity(Index).ListIndex = 0 Then
        For i = 1 To lstCity(Index).ListCount - 1
            lstCity(Index).Selected(i) = False
        Next i
    Else
        lstCity(Index).Selected(0) = False
    End If
End Sub
Private Sub SetFrames()

    Dim i   As Integer
    
    For i = Me.fme.LBound To Me.fme.UBound
        Me.fme(i).Visible = False
    Next i
    
    Select Case Me.txtRptIdx
        Case 0: 'Day Tour Office
            fme(0).Visible = True
            fme(0).Caption = "Day Tour Office Manifests Selection :"
            
            lstResource(0).clear
            
            'Load cities combo(only suppliers whose name is like DCOACH)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE 'DCOACH%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(0), txtSQL$, 0)
            
        Case 1: 'Sahara Office
            fme(0).Visible = True
            fme(0).Caption = "Connections Office Manifests Selection :"
            
            lstResource(0).clear
            
            'Load cities combo(only suppliers whose name is like DCOACH)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE 'DCOACH%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(0), txtSQL$, 0)
            
        Case 2, 3: 'VIP Office
            fme(0).Visible = True
            If Me.txtRptIdx = 2 Then
                fme(0).Caption = "VIP Office Manifests Selection :"
            Else
                fme(0).Caption = "VIP JPN Office Manifests Selection :"
            End If
            
            lstResource(0).clear
            
            'Load cities combo(only suppliers whose name is like DCOACH)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE 'DCOACH%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(0), txtSQL$, 0)
            
        Case 4: 'Other Office
            fme(1).Visible = True
            'Load city/supplier listbox (specific suppliers only)
            ' Kevin Thomas 29/11/2011 - Featute 1227 - Added supplier code 7572 to list
            txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE supplier_id IN (714, 1424, 1437, 1620, 2400, 4870, 5043, 7572) AND inactive = 0 ORDER BY name"
            Call LoadBox_wText(lstCity(1), txtSQL$, 0, "All")
            lstCity(1).Selected(0) = True
        
        Case 5: 'National Park Fees
            fme(2).Visible = True
            fme(2).Caption = "National Park Fees Selection :"
            lbl(5).Caption = "Tour Departure Date"
        
        Case 6: 'Day Tour Pickup
            fme(3).Visible = True
            fme(3).Caption = "Day Tour Pickup Selection"
            lstResource(3).clear
            
            'Load cities combo(only suppliers whose name is like RUN)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE '%RUN %' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(3), txtSQL$, 0)
    
        Case 7: 'Day Tour Dropoff
            fme(3).Visible = True
            fme(3).Caption = "Day Tour DropOff Selection"
            lstResource(3).clear
            
            'Load cities combo(only suppliers whose name is like Dropoffs)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE '%dropoffs%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(3), txtSQL$, 0)
    
        Case 8: 'VIP Charter Summary/Detail
            fme(4).Visible = True
            fme(4).Caption = "VIP Charter Summary/Detail Selection"
            optSummary.enabled = True
        
        Case 9: 'VIP Touring Reservation Details
            fme(4).Visible = True
            fme(4).Caption = "VIP Touring Reservation Details Selection"
            optSummary.enabled = False
            optDetail.Value = True

        Case 10: 'Sahara Charter Summary/Detail
            fme(4).Visible = True
            fme(4).Caption = "Connections Charter Summary/Detail Selection"
            optSummary.enabled = True

        Case 11: 'Japanese Arrival Report
            fme(2).Visible = True
            fme(2).Caption = "Japanese Arrival Report Selection :"
            lbl(5).Caption = "Arrival Date"
            
        Case 12: 'Day Tour Office(NT)
            chkShowFName.Value = vbChecked
            fme(0).Visible = True
            fme(0).Caption = "Day Tour NT Office Manifests Selection :"
            
            lstResource(0).clear
            
            'Load cities combo(only suppliers whose name is like DCOACH)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE 'DCOACH%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(0), txtSQL$, 0)
        
        Case 13: 'Day Tour KI Office
            fme(0).Visible = True
            fme(0).Caption = "Day Tour KI Office Manifests Selection :"
            
            lstResource(0).clear
            
            'Load cities combo(only suppliers whose name is like DCOACH)
            txtSQL$ = "SELECT DISTINCT city_id, city_name FROM supplier_view WHERE name LIKE 'DCOACH%' AND inactive = 0 ORDER BY city_name"
            Call LoadBox(cmbCity(0), txtSQL$, 0)
            'Preselect Kangaroo Island
            Call ChooseText_Partial(cmbCity(0), "Kangaroo Island")
    End Select
End Sub
Private Sub lstResource_Click(Index As Integer)
    Dim i As Integer
    If lstResource(Index).ListIndex = 0 Then
        For i = 1 To lstResource(Index).ListCount - 1
            lstResource(Index).Selected(i) = False
        Next i
    Else
        lstResource(Index).Selected(0) = False
    End If
End Sub
Private Sub txtRptIdx_Change()
    SetFrames
End Sub
Private Sub txtRes_KeyPress(KeyAscii As Integer)
    KeyAscii = NumericOnly(KeyAscii)
End Sub

