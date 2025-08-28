VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmMktAnalysis 
   Caption         =   "Market Analysis"
   ClientHeight    =   6735
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8790
   Icon            =   "frmMktAnalysis.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   8790
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "customer market"
      Height          =   2295
      Index           =   4
      Left            =   1560
      TabIndex        =   48
      Top             =   3360
      Width           =   7335
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   1695
         Left            =   240
         TabIndex        =   49
         Top             =   240
         Width           =   6255
         _extentx        =   11033
         _extenty        =   2990
      End
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "customer market"
      Height          =   2295
      Index           =   0
      Left            =   1200
      TabIndex        =   1
      Top             =   2880
      Width           =   7335
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   1935
         Left            =   120
         TabIndex        =   46
         Top             =   240
         Width           =   6975
         _extentx        =   12303
         _extenty        =   3413
      End
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "other"
      Height          =   3855
      Index           =   3
      Left            =   120
      TabIndex        =   3
      Top             =   3000
      Width           =   8415
      Begin VB.Frame frameOth 
         Caption         =   "Other Options"
         Height          =   2295
         Left            =   6000
         TabIndex        =   34
         Top             =   240
         Width           =   1575
         Begin VB.TextBox txtODBC 
            Height          =   285
            Left            =   240
            TabIndex        =   36
            Text            =   "60"
            Top             =   480
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "Timeout (sec)"
            Height          =   255
            Index           =   8
            Left            =   120
            TabIndex        =   35
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.CheckBox chkUsedSaved 
         Caption         =   $"frmMktAnalysis.frx":0442
         Height          =   855
         Left            =   240
         TabIndex        =   12
         Top             =   2760
         Width           =   7935
      End
      Begin VB.Frame framePageOri 
         Caption         =   "Page Setup"
         Height          =   2295
         Left            =   3960
         TabIndex        =   8
         Top             =   240
         Width           =   1935
         Begin VB.TextBox txtZoom 
            Height          =   285
            Left            =   240
            Locked          =   -1  'True
            TabIndex        =   31
            Text            =   "100"
            Top             =   1920
            Width           =   495
         End
         Begin VB.CheckBox chkFitToPage 
            Caption         =   "Fit to Page"
            Height          =   255
            Left            =   240
            TabIndex        =   30
            Top             =   1560
            Width           =   1335
         End
         Begin VB.CheckBox chkGridLines 
            Caption         =   "Gridlines"
            Height          =   255
            Left            =   240
            TabIndex        =   11
            Top             =   1200
            Width           =   1095
         End
         Begin VB.OptionButton optPageOrient 
            Caption         =   "Landscape"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   10
            Top             =   720
            Width           =   1455
         End
         Begin VB.OptionButton optPageOrient 
            Caption         =   "Portrait"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   9
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label lblZoom 
            Caption         =   "Zoom%"
            Height          =   255
            Left            =   1200
            TabIndex        =   33
            Top             =   1920
            Width           =   615
         End
         Begin MSForms.SpinButton spinZoom 
            Height          =   255
            Left            =   720
            TabIndex        =   32
            Top             =   1920
            Width           =   375
            Size            =   "661;450"
            Min             =   10
            Max             =   200
            Position        =   100
         End
         Begin VB.Line Line1 
            BorderColor     =   &H00808080&
            X1              =   120
            X2              =   1800
            Y1              =   1080
            Y2              =   1080
         End
      End
      Begin VB.ListBox lstColHead 
         Height          =   2205
         Left            =   2040
         TabIndex        =   5
         Top             =   360
         Width           =   1815
      End
      Begin VB.ListBox lstRowHead 
         Height          =   2205
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Column"
         Height          =   255
         Index           =   7
         Left            =   2040
         TabIndex        =   7
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Row"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   6
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "state"
      Height          =   3375
      Index           =   2
      Left            =   840
      TabIndex        =   39
      Top             =   2520
      Width           =   7695
      Begin Odyssey.ctlGetCtrySelections ctlGetCtryStateSelections1 
         Height          =   2535
         Left            =   120
         TabIndex        =   47
         Top             =   240
         Width           =   7335
         _extentx        =   12938
         _extenty        =   4471
      End
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "brands"
      Height          =   2415
      Index           =   1
      Left            =   720
      TabIndex        =   2
      Top             =   3720
      Width           =   5775
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2055
         Left            =   240
         TabIndex        =   45
         Top             =   240
         Width           =   5415
         _extentx        =   9551
         _extenty        =   3625
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   4320
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox pboxTop 
      Align           =   1  'Align Top
      Height          =   2415
      Left            =   0
      ScaleHeight     =   2355
      ScaleWidth      =   8730
      TabIndex        =   13
      Top             =   0
      Width           =   8790
      Begin VB.Frame frameDates 
         Caption         =   "Dates"
         Height          =   1335
         Left            =   3960
         TabIndex        =   40
         Top             =   120
         Width           =   1935
         Begin VB.OptionButton optDType 
            Caption         =   "Departure Date"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   43
            Top             =   600
            Width           =   1455
         End
         Begin VB.OptionButton optDType 
            Caption         =   "Booking Date"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   42
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cmbDatePrd 
            Height          =   315
            Left            =   720
            TabIndex        =   41
            Top             =   960
            Width           =   975
         End
         Begin VB.Label Label1 
            Caption         =   "Period"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   44
            Top             =   960
            Width           =   615
         End
      End
      Begin VB.CheckBox chkDelExisting 
         Caption         =   "Delete existing output file?"
         Height          =   255
         Left            =   120
         TabIndex        =   38
         Top             =   1920
         Width           =   2415
      End
      Begin VB.CommandButton cmdViewFlex 
         Caption         =   "View Data"
         Height          =   375
         Left            =   6000
         TabIndex        =   37
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox txtOfile 
         Height          =   285
         Left            =   1080
         TabIndex        =   17
         ToolTipText     =   "Double-click to open Excel workbook"
         Top             =   1560
         Width           =   6255
      End
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "..."
         Height          =   255
         Left            =   7440
         TabIndex        =   16
         ToolTipText     =   "Browse"
         Top             =   1560
         Width           =   255
      End
      Begin VB.CommandButton cmdCreateIt 
         Caption         =   "Create Workbook"
         Height          =   375
         Left            =   6000
         TabIndex        =   15
         Top             =   360
         Width           =   1695
      End
      Begin VB.TextBox StatMsg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   2520
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   14
         Text            =   "frmMktAnalysis.frx":0522
         Top             =   1920
         Width           =   5175
      End
      Begin MSComCtl2.DTPicker P1ST 
         Height          =   315
         Left            =   1200
         TabIndex        =   18
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin MSComCtl2.DTPicker P1EN 
         Height          =   315
         Left            =   2520
         TabIndex        =   19
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin MSComCtl2.DTPicker P2ST 
         Height          =   315
         Left            =   1200
         TabIndex        =   20
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin MSComCtl2.DTPicker P2EN 
         Height          =   315
         Left            =   2520
         TabIndex        =   21
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin MSComCtl2.DTPicker P3ST 
         Height          =   315
         Left            =   1200
         TabIndex        =   22
         Top             =   1080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin MSComCtl2.DTPicker P3EN 
         Height          =   315
         Left            =   2520
         TabIndex        =   23
         Top             =   1080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65994753
         CurrentDate     =   37768
      End
      Begin VB.Label Label1 
         Caption         =   "This Period"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "From"
         Height          =   255
         Left            =   1200
         TabIndex        =   28
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "To"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   27
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Prior"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Prior 2"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   25
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Save as"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   24
         Top             =   1560
         Width           =   735
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   2055
      Left            =   0
      TabIndex        =   0
      Top             =   2520
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   3625
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmMktAnalysis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

    Dim saveRS                  As ADODB.Recordset
    Dim saveRSDType             As Boolean
    Dim saveP1ST                As Date
    Dim saveP1EN                As Date
    Dim saveP2ST                As Date
    Dim saveP2EN                As Date
    Dim saveP3ST                As Date
    Dim saveP3EN                As Date
    
    Dim rowHeadName             As String
    Dim rowHeadField            As String
    Dim colHeadName             As String
    Dim colHeadField            As String
    
    Const maxProd               As Long = 512
    Const maxMkt                As Long = 512
    Const maxLev                As Long = maxProd
    
    Dim numProd                 As Long
    Dim prodIdx                 As Long
    Dim prodName(0 To maxProd)  As String
    
    Dim numMkt                  As Long
    Dim mktIdx                  As Long
    Dim mktName(0 To maxMkt)    As String
    
    Dim numLev                  As Long
    Dim levIdx                  As Long
    Dim P1Rev(0 To maxLev, 0 To maxMkt)    As Double
    Dim P2Rev(0 To maxLev, 0 To maxMkt)    As Double
    Dim P3Rev(0 To maxLev, 0 To maxMkt)    As Double
    Dim P1Pax(0 To maxLev, 0 To maxMkt)    As Long
    Dim P2Pax(0 To maxLev, 0 To maxMkt)    As Long
    Dim P3Pax(0 To maxLev, 0 To maxMkt)    As Long
    
    Const maxCollections        As Long = 14
    Dim lcSelections(0 To maxCollections - 1) As Collection
    
    Const lcMktAnalMinWidth     As Long = 7965
    Const lcMktAnalMinHeight    As Long = 7350
'
'
'
'=================================================================
Private Sub LoadSelectionCollections()

    Dim x           As String
    Dim i           As Long
    Dim cidx        As Long
    
    For cidx = 0 To maxCollections - 1
        Set lcSelections(cidx) = New Collection
    Next cidx
    
    x = Me.ctlGetCtryStateSelections1.GetSelectedCountries
    LoadCollection x, 0
    x = Me.ctlGetCtryStateSelections1.GetSelectedStates
    LoadCollection x, 1
    x = Me.ctlGetCustSelections1.GetSelectedCustomerType
    LoadCollection x, 2
    x = Me.ctlGetCustSelections1.GetSelectedCustomerMarket
    LoadCollection x, 3
    x = Me.ctlGetCustSelections1.GetSelectedCustomerChain
    LoadCollection x, 4
    x = Me.ctlGetCustSelections1.GetSelectedAgentType
    LoadCollection x, 5
    x = Me.ctlGetCustSelections1.GetSelectedAgentSubType
    LoadCollection x, 6
    x = Me.ctlGetProdSelections1.GetSelectedBrands
    LoadCollection x, 7
    x = Me.ctlGetProdSelections1.GetSelectedTourMarkets
    LoadCollection x, 8
    x = Me.ctlGetProdSelections1.GetSelectedTourClasses
    LoadCollection x, 9
    x = Me.ctlGetProdSelections1.GetSelectedPackageTypes
    LoadCollection x, 10
    x = Me.ctlGetProdSelections1.GetSelectedTours
    LoadCollection x, 11
    x = Me.ctlGetOfficeDept1.GetSelectedOffices
    LoadCollection x, 12
    x = Me.ctlGetOfficeDept1.GetSelectedDepartments
    LoadCollection x, 13
    
End Sub
Private Function MatchToSelections(ParamArray keyArray() As Variant) As Boolean

    Dim noMatch     As Boolean
    Dim cidx        As Long
    Dim c           As Long
    Dim i           As Long
    Dim kIdx        As Long
    Dim b           As Boolean
    Dim aST         As Long
    Dim aEN         As Long
    Dim k           As String
    Dim t           As String
    
    noMatch = False
    cidx = 0
    aST = LBound(keyArray)
    aEN = UBound(keyArray)
    kIdx = aST
    
    On Error Resume Next
    
    Do Until noMatch Or cidx > maxCollections - 1
        b = False
        i = 1
        k = Trim$(NullToS(keyArray(kIdx)))
        t = lcSelections(cidx).item(k)
        If Err.Number = 0 Then
            If t = k Then b = True
        Else
            b = False
        End If
        If Not b Then
            noMatch = True
        End If
        cidx = cidx + 1
        kIdx = kIdx + 1
    Loop
    
    MatchToSelections = Not (noMatch)

End Function
Private Sub LoadCollection(txtSelString As String, cidx As Long)
    Dim l           As Long
    Dim x           As String
    Dim i           As Long
    Dim t           As String
    
    On Error GoTo LC_ERR
    
    l = Len(txtSelString)
    x = ""
    i = 1
    Do Until i > l
        t = mId$(txtSelString, i, 1)
        If t = vbTab Then
            lcSelections(cidx).Add Trim$(x), Trim$(x)
            x = ""
        Else
            x = x & t
        End If
        i = i + 1
    Loop
    If Len(x) > 0 Then lcSelections(cidx).Add Trim$(x), Trim$(x)
LC_END:
    Exit Sub
LC_ERR:
    If Err.Number <> 457 Then
        Ehandler Err.Number, Err.Description
    Else
        Resume Next
    End If
    GoTo LC_END
End Sub
Private Sub chkFitToPage_Click()
    EnabZoom
End Sub
Private Sub EnabZoom()
    Dim b   As Boolean
    If Me.chkFitToPage = 1 Then
        b = False
    Else
        b = True
    End If
    Me.spinZoom.enabled = b
    Me.lblZoom.enabled = b
    Me.txtZoom.enabled = b
End Sub
Private Sub cmbDatePrd_Click()
    P1ST_Click
End Sub
Private Sub cmdBack_Click(Index As Integer)
    Select Case Index
        Case 0
            ShowFrameByKey "CMKT"
        Case 1
            ShowFrameByKey "BRAND"
        Case 2
            ShowFrameByKey "TMKT"
        Case 3
            ShowFrameByKey "PCKG"
        Case 4
            ShowFrameByKey "TCLASS"
        Case 5
            ShowFrameByKey "STATE"
        Case 6
            ShowFrameByKey "OPTIONS"
    End Select
End Sub
Private Sub cmdBrowse_Click()
    On Error GoTo CB_END
    
    With Me.CommonDialog1
        .DialogTitle = "Save Report as"
        .DefaultExt = ".XLS"
        .CancelError = True
        .Filename = NullToS(Me.txtOfile)
        .Filter = CreateFilterString( _
                "Excel Files", "*.XLS", _
                "All Files", "*.*")
        .ShowOpen
        Me.txtOfile = .Filename
    End With
CB_END:
    Exit Sub
End Sub
Private Sub cmdCreateIt_Click()
    
    Dim mResp       As Integer
    Dim mTxt        As String
    Dim mSfx        As String
    Dim x           As String
    
    On Error GoTo CI_ERR
    Me.StatMsg = ""
    
    mSfx = vbCrLf & "This will return an empty recordset." & _
        vbCrLf & vbCrLf & "Turn these options on?"
        
    If CalcLen(Me.txtOfile) < 1 Then
        mTxt = "Please select an output file name."
        GoTo CI_MSG
    End If
    
    x = Me.ctlGetCustSelections1.WhereClause
    If Len(x) < 1 Then
        mTxt = "No customers have been selected."
        GoTo CI_MSG
    End If
    x = Me.ctlGetProdSelections1.WhereClause
    If Len(x) < 1 Then
        mTxt = "No product information has been selected."
        GoTo CI_MSG
    End If
    
    If Len(Dir(Me.txtOfile)) > 0 Then
        If Me.chkDelExisting = 1 Then
            mResp = vbYes
        Else
            mTxt = Me.txtOfile & vbCrLf & "already exists." & _
                vbCrLf & vbCrLf & "Delete first?"
            mResp = MsgBox(mTxt, vbYesNo + vbDefaultButton2 + vbQuestion, GetAppTitle)
        End If
        If mResp = vbNo Then
            Me.StatMsg = "File already exists."
            GoTo CI_END
        End If
        Kill Me.txtOfile
    End If
    
    MktRpt
    
    GoTo CI_END
    
CI_MSG:
    Me.StatMsg = mTxt
    MsgBox mTxt, vbInformation, GetAppTitle
    GoTo CI_END
CI_END:
    Exit Sub
CI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CI_END
End Sub
Private Sub cmdViewFlex_Click()
    Me.StatMsg = ""
    ShowFlexForm
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set saveRS = Nothing
End Sub
Private Sub lstRowHead_Click()
    Dim b       As Boolean
    Dim i       As Integer
    Dim j       As Integer
    j = -20
    With Me.lstRowHead
        If .ListIndex > -1 Then
            If .Selected(.ListIndex) Then
                j = .ListIndex
            End If
        End If
    End With
    With Me.lstColHead
        If .selCount > 0 Then
            i = 0
            b = False
            Do Until b Or i > .ListCount - 1
                If .Selected(i) And i = j Then
                    b = True
                Else
                    i = i + 1
                End If
            Loop
            If b Then .Selected(i) = False
        End If
    End With
End Sub
Private Sub lstColHead_Click()
    Dim b       As Boolean
    Dim i       As Integer
    Dim j       As Integer
    j = -20
    With Me.lstColHead
        If .ListIndex > -1 Then
            If .Selected(.ListIndex) Then
                j = .ListIndex
            End If
        End If
    End With
    With Me.lstRowHead
        If .selCount > 0 Then
            i = 0
            b = False
            Do Until b Or i > .ListCount - 1
                If .Selected(i) And i = j Then
                    b = True
                Else
                    i = i + 1
                End If
            Loop
            If b Then .Selected(i) = False
        End If
    End With
End Sub
Private Sub spinZoom_Change()
    Me.txtZoom = Me.spinZoom.Value
End Sub
Private Sub TabStrip1_Click()
    ShowFrameByKey Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub Form_Load()

    Dim i       As Integer
    Dim x       As String
    
    Me.StatMsg = ""
    Me.optDType(0) = True
    Me.optPageOrient(1) = True
    Me.chkGridLines = 0
    Me.chkUsedSaved = 0
    Me.width = lcMktAnalMinWidth
    Me.height = lcMktAnalMinHeight
    Me.txtODBC = 600    '10 minutes
    Me.chkFitToPage = 1
    Me.txtZoom = 100
    Me.spinZoom.Value = 100
    Me.P1ST = Date - 7
    Me.chkDelExisting = 0
    
    x = gDB.ConnectionString
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = False
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetCtryStateSelections1.ConnectionString = x
    Me.ctlGetOfficeDept1.ConnectionString = x
    
    EnabZoom
    Me.txtOfile = CurDir() & "\MarketAnalysis.XLS"
    
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "CMKT", "Customer"
        .tabs.Add 2, "BRAND", "Product"
        .tabs.Add 3, "STATE", "Country/State"
        .tabs.Add 4, "OFFICE", "Office/Department"
        .tabs.Add 5, "OPTIONS", "Options"
    End With
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Caption = ""
    Next i
    
    With Me.cmbDatePrd
        .clear
        .AddItem "Week"
        .AddItem "Month"
        .AddItem "Year"
        .ListIndex = 0
    End With
    
    With Me.lstRowHead
        .clear
        Me.lstColHead.clear
        .AddItem "Customer Market"
        .AddItem "Brand"
        .AddItem "Tour Market"
        .AddItem "Package Type"
        .AddItem "Tour Classification"
        .AddItem "State Name"
        .AddItem "Office"
        .AddItem "Department"
        .ListIndex = 0
        For i = 0 To .ListCount - 1
            Me.lstColHead.AddItem .List(i)
        Next i
        Me.lstColHead.ListIndex = 1
    End With
    
    ShowFrameByKey "CMKT"
    
End Sub
Private Sub Form_Resize()
    Dim i       As Integer
    
    On Error Resume Next
    
    If Me.width < lcMktAnalMinWidth Then Me.width = lcMktAnalMinWidth
    If Me.height < lcMktAnalMinHeight Then Me.height = lcMktAnalMinHeight
    
    With Me.TabStrip1
        .Left = Me.ScaleLeft
        .Top = Me.ScaleTop + Me.pboxTop.height + 150
        .width = Me.ScaleWidth
        .height = Me.ScaleHeight - (.Top + 50)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
        Next i
    End With
    With Me.frameTabs(0)
        Me.ctlGetProdSelections1.height = .height - 300
        Me.ctlGetProdSelections1.width = .width - 300
    End With
    With Me.ctlGetProdSelections1
        Me.ctlGetCtryStateSelections1.height = .height
        Me.ctlGetCtryStateSelections1.width = .width
        Me.ctlGetCtryStateSelections1.Left = .Left
        Me.ctlGetCustSelections1.height = .height
        Me.ctlGetCustSelections1.width = .width
        Me.ctlGetCustSelections1.Left = .Left
        Me.ctlGetOfficeDept1.height = .height
        Me.ctlGetOfficeDept1.width = .width
        Me.ctlGetOfficeDept1.Left = .Left
    End With
    Me.StatMsg.width = Me.width - (Me.StatMsg.Left + 300)
End Sub
Private Sub P1ST_Change()
    P1ST_Click
End Sub
Private Sub P2ST_Change()
    P2ST_Click
End Sub
Private Sub P3ST_Change()
    P3ST_Click
End Sub
Private Sub P1ST_Click()
    On Error Resume Next
    
    Select Case Me.cmbDatePrd
        Case "Week"
            Me.P1EN = Me.P1ST + 6
            Me.P2ST = DateAdd("yyyy", -1, Me.P1ST)
            Me.P2EN = Me.P2ST + 6
            Me.P3ST = DateAdd("yyyy", -2, Me.P1ST)
            Me.P3EN = Me.P3ST + 6
        Case "Month"
            Me.P1EN = DateAdd("m", 1, Me.P1ST) - 1
            Me.P2ST = DateAdd("yyyy", -1, Me.P1ST)
            Me.P2EN = DateAdd("m", 1, Me.P2ST) - 1
            Me.P3ST = DateAdd("yyyy", -2, Me.P1ST)
            Me.P3EN = DateAdd("m", 1, Me.P3ST) - 1
        Case "Year"
            Me.P1EN = DateAdd("yyyy", 1, Me.P1ST) - 1
            Me.P2ST = DateAdd("yyyy", -1, Me.P1ST)
            Me.P2EN = DateAdd("yyyy", -1, Me.P1EN)
            Me.P3ST = DateAdd("yyyy", -2, Me.P1ST)
            Me.P3EN = DateAdd("yyyy", -2, Me.P1EN)
    End Select
 
End Sub
Private Sub P2ST_Click()
    If Me.cmbDatePrd = "Week" Then
        Me.P2EN = Me.P2ST + 6
    Else
        Me.P2EN = DateAdd("m", 1, Me.P2ST) - 1
    End If
End Sub
Private Sub P3ST_Click()
    If Me.cmbDatePrd = "Week" Then
        Me.P3EN = Me.P3ST + 6
    Else
        Me.P3EN = DateAdd("m", 1, Me.P3ST) - 1
    End If
End Sub
Private Sub ShowFrameByKey(strK As String)
    Dim i       As Integer
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    Select Case strK
        Case "CMKT"
            Me.frameTabs(0).Visible = True
        Case "BRAND"
            Me.frameTabs(1).Visible = True
        Case "STATE"
            Me.frameTabs(2).Visible = True
        Case "OPTIONS"
            Me.frameTabs(3).Visible = True
        Case "OFFICE"
            Me.frameTabs(4).Visible = True
    End Select
End Sub
Private Sub MktRpt()

    Dim mySet                   As ADODB.Recordset
    Dim mySetOpen               As Boolean
    Dim mySQL                   As String
    Dim cmd                     As ADODB.Command
    Dim tRS                     As ADODB.Recordset
    Dim f                       As ADODB.Field
    Dim wbOpen                  As Boolean
    Dim reportMode              As Long
    
    Dim tmpS                    As String
    Dim tmpB                    As Boolean
    Dim iDx                     As Long
    Dim i                       As Integer
    Dim j                       As Integer
    Dim k                       As Integer
    Dim rw                      As Long
    Dim cl                      As Long
    Dim r                       As Long
    Dim c                       As Long
    Dim useRec                  As Boolean
    Dim rSelType                As Long
    Dim ss1                     As String
    Dim ss2                     As String
    Dim lastRow                 As Long
    Dim lastRowUsed             As Long
    Dim lastCol                 As Long
    Dim pageOrient              As Long
    Dim nIn                     As Long
    Dim nOut                    As Long
    
    Dim dataHead(1 To 6)        As String
    Dim dataIdx(1 To 6)         As Integer
    Dim numOpt                  As Integer
    Dim optIdx                  As Integer
    Dim fldVal                  As Integer
    
    Dim lHdr                    As String
    Dim cHdr                    As String
    Dim rHdr                    As String
    Dim lFtr                    As String
    Dim cFtr                    As String
    Dim rFtr                    As String
    
    Dim m1004Reported           As Boolean
    
    Dim osp                     As VB6MousePointer
    
'====================================================================

    osp = GetMousePointer
    m1004Reported = False
    wbOpen = False
    mySetOpen = False
    numOpt = 0

    On Error GoTo MktRpt_Err
    
    LoadSelectionCollections
    
    numOpt = numOpt + 1
    dataHead(numOpt) = "Pax This Prd"
    dataIdx(numOpt) = 1
    numOpt = numOpt + 1
    dataHead(numOpt) = "Pax Last Prd"
    dataIdx(numOpt) = 2
    numOpt = numOpt + 1
    dataHead(numOpt) = "Pax Last2 Prd"
    dataIdx(numOpt) = 3
    numOpt = numOpt + 1
    dataHead(numOpt) = "$Rev This Prd"
    dataIdx(numOpt) = 4
    numOpt = numOpt + 1
    dataHead(numOpt) = "$Rev Last Prd"
    dataIdx(numOpt) = 5
    numOpt = numOpt + 1
    dataHead(numOpt) = "$Rev Last2 Prd"
    dataIdx(numOpt) = 6
    
    If Me.optPageOrient(0) Then
        pageOrient = xlPortrait
    Else
        pageOrient = xlLandscape
    End If
    
    If Me.optDType(0) Then
        reportMode = 0
        mySQL = "usp_MarketAnalysis"
        cHdr = "Customer Market Summary (BkngDate)"
    Else
        reportMode = 1
        mySQL = "usp_MarketAnalysisDD"
        cHdr = "Customer Market Summary (Departure Date)"
    End If
    rHdr = ""
    
    lHdr = ""
    lFtr = Me.txtOfile
    cFtr = "Currency = $AUD"
    rFtr = "Page &P of &N"
    rowHeadName = Me.lstRowHead
    colHeadName = Me.lstColHead
    rowHeadField = SetColRowHeadField(CLng(Me.lstRowHead.ListIndex))
    colHeadField = SetColRowHeadField(CLng(Me.lstColHead.ListIndex))
    
    Set tRS = New ADODB.Recordset
    SetMousePointer vb6Hourglass
'xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
'    rSelType = 1    'Testing
    rSelType = 2    'Live
    If Me.chkUsedSaved = 1 Then
        If Me.P1EN = saveP1EN _
            And Me.P1ST = saveP1ST _
            And Me.P2EN = saveP2EN _
            And Me.P2ST = saveP2ST _
            And Me.P3EN = saveP3EN _
            And Me.P3ST = saveP3ST _
            And Me.optDType(0) = saveRSDType Then
            rSelType = 0
        Else
            Me.chkUsedSaved = 0
        End If
    End If
    
    Me.StatMsg = "Processing query..."
    Me.Refresh
    
    Select Case rSelType
        Case 0
            Set tRS = saveRS.Clone
        Case 1
            mySQL = "select * from mkt1 order by " & _
                "CustomerMarket,BrandType,TourMarket," & _
                "PackageType,TourClassification"
            tRS.Open mySQL, gDB, adOpenForwardOnly, adLockReadOnly
        Case 2
            Set cmd = SetSQLStoredProc(mySQL, gDB, _
                "@P1ST", Format(Me.P1ST, "yyyy-mm-dd"), "@P1EN", Format(Me.P1EN, "yyyy-mm-dd"), _
                "@P2ST", Format(Me.P2ST, "yyyy-mm-dd"), "@P2EN", Format(Me.P2EN, "yyyy-mm-dd"), _
                "@P3ST", Format(Me.P3ST, "yyyy-mm-dd"), "@P3EN", Format(Me.P3EN, "yyyy-mm-dd"))
            cmd.CommandTimeout = CLng(Me.txtODBC)
            Set tRS = cmd.Execute
    End Select
    Set mySet = New ADODB.Recordset
    
    nIn = 0
    nOut = 0
    If Me.chkUsedSaved <> 1 Then Set saveRS = New ADODB.Recordset
    
    With tRS
        If .EOF Then
            MsgBox "No data found.", vbInformation, GetAppTitle
            GoTo MktRpt_End
        End If
        For Each f In .Fields
            mySet.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            If Me.chkUsedSaved <> 1 Then
                saveRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            End If
        Next
        mySet.Open
        If Me.chkUsedSaved <> 1 Then
            saveRS.Open
            saveP1EN = Me.P1EN
            saveP1ST = Me.P1ST
            saveP2EN = Me.P2EN
            saveP2ST = Me.P2ST
            saveP3EN = Me.P3EN
            saveP3ST = Me.P3ST
            saveRSDType = Me.optDType(0)
        End If
        Do Until .EOF
            If Me.chkUsedSaved <> 1 Then
                saveRS.AddNew
                For Each f In .Fields
                    saveRS.Fields(f.Name) = f.Value
                Next
                saveRS.Update
            End If
            nIn = nIn + 1
            useRec = MatchToSelections( _
                    ![CountryName], ![StateName], _
                    ![CustomerType], ![CustomerMarket], _
                    ![RetailChain], ![AgencyType], ![AgencySubType], _
                    ![BrandType], ![tourMarket], ![TourClassification], _
                    ![PackageType], ![TourCode], _
                    ![office], Trim$(![office]) & " / " & Trim$(![department]))
            If useRec Then
                mySet.AddNew
                For Each f In .Fields
                    mySet.Fields(f.Name) = f.Value
                Next
                nOut = nOut + 1
                mySet.Update
            End If
            .MoveNext
        Loop
        .Close
        Set tRS = Nothing
    End With
    Set cmd = Nothing
    If nIn > 0 Then Me.chkUsedSaved = 1
    If nOut = 0 Then
        SetMousePointer vb6Normal
        MsgBox "Records found=" & nIn & " Records selected=" & nOut & _
            vbCrLf & vbCrLf & "Nothing to print!", vbInformation, GetAppTitle
        Me.StatMsg = "Nothing found."
        GoTo MktRpt_End
    End If
    
    numLev = 0
    numMkt = 0
    numProd = 0
    
    'Old code 1 goes here
    
    For levIdx = 1 To maxProd
        For mktIdx = 1 To maxMkt
            P1Rev(levIdx, mktIdx) = 0#
            P2Rev(levIdx, mktIdx) = 0#
            P3Rev(levIdx, mktIdx) = 0#
            P1Pax(levIdx, mktIdx) = 0
            P2Pax(levIdx, mktIdx) = 0
            P3Pax(levIdx, mktIdx) = 0
        Next mktIdx
    Next levIdx
    
    SetMousePointer vb6Hourglass
    mySet.MoveFirst
    
MktRpt_LOOP:
               
    iDx = 1
    levIdx = 0
    Do Until levIdx > 0 Or iDx > numProd
        If mySet.Fields(colHeadField).Value = prodName(iDx) Then
            levIdx = iDx
        Else
            iDx = iDx + 1
        End If
    Loop
    
    If levIdx = 0 Then
        If numProd < maxProd Then
            numProd = numProd + 1
            prodName(numProd) = mySet.Fields(colHeadField).Value
            levIdx = numProd
        Else
            SetMousePointer vb6Normal
            MsgBox "Column table count of " & maxProd & " exceeded.", _
                vbCritical, GetAppTitle
            GoTo MktRpt_End
        End If
    End If
    
    iDx = 1
    mktIdx = 0
    Do Until mktIdx > 0 Or iDx > numMkt
        If mySet.Fields(rowHeadField).Value = mktName(iDx) Then
            mktIdx = iDx
        Else
            iDx = iDx + 1
        End If
    Loop
    If mktIdx = 0 Then
        If numMkt < maxMkt Then
            numMkt = numMkt + 1
            mktName(numMkt) = mySet.Fields(rowHeadField).Value
            mktIdx = numMkt
        Else
            SetMousePointer vb6Normal
            MsgBox "Row table count of " & maxMkt & " exceeded.", _
                vbCritical, GetAppTitle
            GoTo MktRpt_End
        End If
    End If
       
    P1Rev(levIdx, mktIdx) = P1Rev(levIdx, mktIdx) + mySet![P1Rev]
    P2Rev(levIdx, mktIdx) = P2Rev(levIdx, mktIdx) + mySet![P2Rev]
    P3Rev(levIdx, mktIdx) = P3Rev(levIdx, mktIdx) + mySet![P3Rev]
    P1Pax(levIdx, mktIdx) = P1Pax(levIdx, mktIdx) + mySet![P1Pax]
    P2Pax(levIdx, mktIdx) = P2Pax(levIdx, mktIdx) + mySet![P2Pax]
    P3Pax(levIdx, mktIdx) = P3Pax(levIdx, mktIdx) + mySet![P3Pax]
        
MktRpt_NEXT:
    mySet.MoveNext
    If Not mySet.EOF Then GoTo MktRpt_LOOP
    
    mySet.Close
    mySetOpen = False
    Set mySet = Nothing
    
    SetMousePointer vb6Hourglass
    Me.StatMsg = "Starting Excel Application..."
    Me.Refresh
    
    DetectExcelApplication
    gExcelApp.Visible = False
    gExcelApp.Workbooks.Add
    wbOpen = True
    
    Me.StatMsg = "Creating workbook..."
    Me.Refresh
    
'   LoadVBForm column and row headings

    rw = 2
    gExcelApp.Cells(1, 3).Value = rowHeadName
    For iDx = 1 To numMkt
        cl = iDx + 2
        gExcelApp.Cells(rw, cl).Value = mktName(iDx)
    Next iDx
    gExcelApp.Cells(rw, cl + 1).Value = "Grand Total"
    gExcelApp.Cells(rw, cl + 2).Value = "% Change"
    
    cl = 1
    gExcelApp.Cells(2, cl).Value = colHeadName
    For iDx = 1 To numProd
        rw = 4 + (numOpt * (iDx - 1))
        With gExcelApp
            .Cells(rw, cl).Value = prodName(iDx)
            For j = 1 To numOpt
                .Cells(rw, cl + 1).Value = dataHead(j)
                rw = rw + 1
            Next j
        End With
    Next iDx
    
    rw = 4 + numOpt * numProd
    For i = 1 To numOpt
        gExcelApp.Cells(rw, 1).Value = "Total " & dataHead(i)
        rw = rw + 1
    Next i
    With gExcelApp
        .Cells(rw + 1, 1).Value = "Pax-1 %Change"
        .Cells(rw + 2, 1).Value = "Pax-2 %Change"
        .Cells(rw + 3, 1).Value = "$Revenue-1 % Change"
        .Cells(rw + 4, 1).Value = "$Revenue-2 % Change"
    End With
    lastRow = rw + 4
    
'====================================================================================

    For levIdx = 1 To numProd
    
        For optIdx = 1 To numOpt
            
            rw = 4 + (numOpt * (levIdx - 1))
            rw = rw + optIdx - 1
            ss1 = ""
            fldVal = dataIdx(optIdx)
            
            For mktIdx = 1 To numMkt
            
                cl = 2 + mktIdx
                BuildSumString ss1, rw, cl
                
                Select Case fldVal
                    Case 1
                        gExcelApp.Cells(rw, cl).Value = P1Pax(levIdx, mktIdx)
                    Case Is = 2
                        gExcelApp.Cells(rw, cl).Value = P2Pax(levIdx, mktIdx)
                    Case 3
                        gExcelApp.Cells(rw, cl).Value = P3Pax(levIdx, mktIdx)
                    Case 4
                        gExcelApp.Cells(rw, cl).Value = P1Rev(levIdx, mktIdx)
                        gExcelApp.Cells(rw, cl).NumberFormat = "$#,##0"
                    Case 5
                        gExcelApp.Cells(rw, cl).Value = P2Rev(levIdx, mktIdx)
                        gExcelApp.Cells(rw, cl).NumberFormat = "$#,##0"
                    Case 6
                        gExcelApp.Cells(rw, cl).Value = P3Rev(levIdx, mktIdx)
                        gExcelApp.Cells(rw, cl).NumberFormat = "$#,##0"
                End Select
                
            Next mktIdx
            
            cl = 3 + numMkt
            gExcelApp.Cells(rw, cl).Formula = "=SUM(" & ss1 & ")"
            Select Case fldVal
                Case Is > 3
                    gExcelApp.Cells(rw, cl).NumberFormat = "$#,##0"
            End Select
                        
        Next optIdx
        
    Next levIdx
    
    For mktIdx = 1 To numMkt + 1  'Extra col for grand totals
        cl = 2 + mktIdx
        For optIdx = 1 To numOpt
            ss1 = ""
            For levIdx = 1 To numProd
                rw = 4 + (numOpt * (levIdx - 1)) + optIdx - 1
                BuildSumString ss1, rw, cl
            Next levIdx
            rw = 4 + (numProd * numOpt) + optIdx - 1
            gExcelApp.Cells(rw, cl).Formula = "=SUM(" & ss1 & ")"
            If dataIdx(optIdx) > 3 Then
                gExcelApp.Cells(rw, cl).NumberFormat = "$#,##0"
            End If
        Next optIdx
    Next mktIdx
    
    cl = 4 + numMkt
    For levIdx = 1 To numProd + 1
            For iDx = 0 To 1
                ss1 = ""
                ss2 = ""
                rw = 4 + ((levIdx - 1) * numOpt) + iDx * 3
                BuildSumString ss1, rw, cl - 1
                
                BuildSumString ss2, rw + 1, cl - 1
                gExcelApp.Cells(rw + 1, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
                gExcelApp.Cells(rw + 1, cl).NumberFormat = "0.00%"
                SetErrCondition gExcelApp, rw + 1, cl
                ss2 = ""
                BuildSumString ss2, rw + 2, cl - 1
                gExcelApp.Cells(rw + 2, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
                gExcelApp.Cells(rw + 2, cl).NumberFormat = "0.00%"
                SetErrCondition gExcelApp, rw + 2, cl
            Next iDx
    Next levIdx
    
    For mktIdx = 1 To numMkt + 1
        cl = 2 + mktIdx
        ss1 = ""
        BuildSumString ss1, lastRow - 10, cl
        
        ss2 = ""
        BuildSumString ss2, lastRow - 9, cl
        gExcelApp.Cells(lastRow - 3, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
        gExcelApp.Cells(lastRow - 3, cl).NumberFormat = "0.00%"
        SetErrCondition gExcelApp, lastRow - 3, cl
        ss2 = ""
        BuildSumString ss2, lastRow - 8, cl
        gExcelApp.Cells(lastRow - 2, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
        gExcelApp.Cells(lastRow - 2, cl).NumberFormat = "0.00%"
        SetErrCondition gExcelApp, lastRow - 2, cl
            
            
        ss1 = ""
        BuildSumString ss1, lastRow - 7, cl
        
        ss2 = ""
        BuildSumString ss2, lastRow - 6, cl
        gExcelApp.Cells(lastRow - 1, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
        gExcelApp.Cells(lastRow - 1, cl).NumberFormat = "0.00%"
        SetErrCondition gExcelApp, lastRow - 1, cl
        ss2 = ""
        BuildSumString ss2, lastRow - 5, cl
        gExcelApp.Cells(lastRow, cl).Formula = "=SUM((" & ss1 & "-" & ss2 & ")/" & ss2 & ")"
        gExcelApp.Cells(lastRow, cl).NumberFormat = "0.00%"
        SetErrCondition gExcelApp, lastRow, cl
            
    Next mktIdx
    
'============================================================================
'   Workbook formatting
'============================================================================

    SetMousePointer vb6Hourglass
    Me.StatMsg = "Formatting workbook..."
    Me.Refresh
    
    gExcelApp.Cells.Select
    With gExcelApp.Selection.Font
        .Name = "Arial"
        .FontStyle = "Regular"
        .Size = 9
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
    End With
    
    For iDx = 1 To numMkt + 2
        cl = iDx + 1
        tmpS = ColNumToCol(cl)
        With gExcelApp
            .Columns(tmpS & ":" & tmpS).Select
            .Selection.ColumnWidth = 11.71
        End With
    Next iDx
    
    With gExcelApp
        .Rows("2:2").RowHeight = 39
        .Rows("2:2").Select
    End With
    With gExcelApp.Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = True
        .Orientation = 0
        .ShrinkToFit = False
        .MergeCells = False
        .Font.Bold = True
    End With
    
    With gExcelApp      'Set col 1 attributes
        .Columns("A:A").Select
        .Selection.ColumnWidth = 17.14
        .Selection.Font.Bold = True
    End With
    With gExcelApp      'Set col 2 attributes
        .Columns("B:B").Select
        .Selection.ColumnWidth = 13.71
        .Selection.Font.Bold = False
        .Selection.Font.Size = 8
    End With
    
    With gExcelApp.ActiveSheet.PageSetup
        .PrintTitleRows = ""
        .PrintTitleColumns = ""
    End With
    gExcelApp.ActiveSheet.PageSetup.PrintArea = ""
    With gExcelApp.ActiveSheet.PageSetup
        .LeftHeader = lHdr
        .CenterHeader = cHdr
        .RightHeader = rHdr
        .LeftFooter = lFtr
        .CenterFooter = cFtr
        .RightFooter = rFtr
        .LeftMargin = gExcelApp.application.InchesToPoints(0.748031496062992)
        .RightMargin = gExcelApp.application.InchesToPoints(0.748031496062992)
        .TopMargin = gExcelApp.application.InchesToPoints(0.78740157480315)
        .BottomMargin = gExcelApp.application.InchesToPoints(0.78740157480315)
        .HeaderMargin = gExcelApp.application.InchesToPoints(0.511811023622047)
        .FooterMargin = gExcelApp.application.InchesToPoints(0.511811023622047)
        .PrintHeadings = False
        .PrintGridlines = intNullToZero(Me.chkGridLines)
        .CenterHorizontally = False
        .CenterVertically = False
        .Orientation = pageOrient
        .Draft = False
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .BlackAndWhite = False
        If Me.chkFitToPage = 1 Then
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
        Else
            .Zoom = Me.txtZoom
        End If
    End With
    
'===========================================================================
'   Format borders
'===========================================================================

'Thin borders around each Refl Column and totals (overwrite totals later)
    For iDx = 1 To numMkt + 2
        c = iDx + 2
        tmpS = ColNumToCol(c) & ":" & ColNumToCol(c)
        DrawXLBorders gExcelApp, "C", tmpS, xlThin
    Next iDx
    
'Medium for cols 1 and 2
    tmpS = ColNumToCol(1) & ":" & ColNumToCol(2)
    DrawXLBorders gExcelApp, "C", tmpS, xlMedium

'Medium for total cols
    r = numMkt + 3
    tmpS = ColNumToCol(r) & ":" & ColNumToCol(r + 1)
    DrawXLBorders gExcelApp, "C", tmpS, xlMedium

'Medium for header rows
    tmpS = "1:2"
    DrawXLBorders gExcelApp, "R", tmpS, xlMedium

'Thin borders around each Refl section
    For iDx = 2 To numProd + 1
        r = 4 + (iDx - 1) * 6
        tmpS = r & ":" & r + 6
        DrawXLBorders gExcelApp, "R", tmpS, xlThin
    Next iDx

'Medium for total rows
    tmpS = lastRow - 4 & ":" & lastRow
    DrawXLBorders gExcelApp, "R", tmpS, xlMedium
    
'Put in the report legend
    OutputRunOptions lastRow + 3, 5, lastRowUsed, tmpS, True
    gExcelApp.Range("F" & lastRow + 3 & ":F" & lastRowUsed).Select

    With gExcelApp.Selection
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlTop
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .ShrinkToFit = False
        .MergeCells = False
    End With
    With gExcelApp.Selection.Font
        .Name = "Arial"
        .FontStyle = "Regular"
        .Size = 8
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ColorIndex = xlAutomatic
    End With
'===========================================================================

    SetMousePointer vb6Normal
    Me.StatMsg = Me.txtOfile & " created."
    GoTo MktRpt_End
    
MktRpt_End:
    On Error Resume Next
    SetMousePointer osp
    If wbOpen Then
        With gExcelApp
            .ActiveWorkbook.SaveAs Filename:=Me.txtOfile _
            , FileFormat:=xlNormal, Password:="", WriteResPassword:="", _
            ReadOnlyRecommended:=False, CreateBackup:=False
            .Quit
        End With
        wbOpen = False
    End If
    
    If mySetOpen Then
        mySetOpen = False
        mySet.Close
    End If
    Set mySet = Nothing
    Set tRS = Nothing
    Set cmd = Nothing
    KillExcelApplication
    
    Exit Sub
    
MktRpt_Err:
    If Err.Number = 1004 Then
        If Not m1004Reported Then
            MsgBox "Cell formula cannot be calculated. " & _
                vbCrLf & "Formula string is too long for Excel to process." & _
                vbCrLf & vbCrLf & "Continuing without final totals...", vbExclamation, GetAppTitle
            m1004Reported = True
        End If
        Resume Next
    Else
        Ehandler Err.Number, Err.Description
    End If
    GoTo MktRpt_End
    
End Sub
Private Sub DetectExcelApplication()
    If Not gExcelApp_Set Then
        Set gExcelApp = CreateObject("Excel.Application")
        gExcelApp_Set = True
    End If
End Sub
Private Sub KillExcelApplication()
    On Error Resume Next
    
    If gExcelApp_Set Then
        gExcelApp_Set = False
        Set gExcelApp = Nothing
    End If
End Sub
Private Sub txtODBC_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 47 Or KeyAscii > 58 Then KeyAscii = 0
    End If
End Sub
Private Sub OutputRunOptions( _
                                stRow As Long, _
                                colNum As Long, _
                                lastRowUsed As Long, _
                                fullSelectText As String, _
                                useExcel As Boolean)
    
    Dim x           As String
    Dim i           As Integer
    Dim t1          As String
    Dim t2          As String
    Dim c           As Long
    Dim rw          As Long
    Dim allOpt      As String
    
    allOpt = ""
    fullSelectText = ""
    lastRowUsed = stRow
    On Error Resume Next
    rw = stRow
    
    With gExcelApp
        x = "Period-1 from " & Format(Me.P1ST, "ddmmmyy") & " to " & Format(Me.P1EN, "ddmmmyy")
        If useExcel Then .Cells(rw, colNum).Value = x
        allOpt = allOpt & x
        rw = rw + 1
        
        x = "Period-2 from " & Format(Me.P2ST, "ddmmmyy") & " to " & Format(Me.P2EN, "ddmmmyy")
        If useExcel Then .Cells(rw, colNum).Value = x
        allOpt = allOpt & vbCrLf & x
        rw = rw + 1
        
        x = "Period-3 from " & Format(Me.P3ST, "ddmmmyy") & " to " & Format(Me.P3EN, "ddmmmyy")
        If useExcel Then .Cells(rw, colNum).Value = x
        allOpt = allOpt & vbCrLf & x
        rw = rw + 1
    End With
    
    t1 = "Brands: "
    t2 = Me.ctlGetProdSelections1.GetSelectedBrands
    t2 = Replace(t2, vbTab, ", ")
    t1 = t1 & t2
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Tour Markets: "
    If Me.ctlGetProdSelections1.GetMarketCount = Me.ctlGetProdSelections1.GetSelectedMarketCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetProdSelections1.GetSelectedTourMarkets
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Package Types: "
    If Me.ctlGetProdSelections1.GetPackageCount = Me.ctlGetProdSelections1.GetSelectedPackageTypes Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetProdSelections1.GetSelectedPackageTypes
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Tour Classifications: "
    If Me.ctlGetProdSelections1.GetClassCount = Me.ctlGetProdSelections1.GetSelectedClassCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetProdSelections1.GetSelectedTourClasses
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Customer Markets: "
    t2 = Me.ctlGetCustSelections1.GetSelectedCustomerMarket
    t2 = Replace(t2, vbTab, ", ")
    t1 = t1 & t2
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Customer Type: "
    If Me.ctlGetCustSelections1.GetCustTypeCount = Me.ctlGetCustSelections1.GetSelectedCustTypeCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCustSelections1.GetSelectedCustomerType
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Retail Chains: "
    If Me.ctlGetCustSelections1.GetChainCount = Me.ctlGetCustSelections1.GetSelectedChainCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCustSelections1.GetSelectedCustomerChain
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Agency Type: "
    If Me.ctlGetCustSelections1.GetAgentTypeCount = Me.ctlGetCustSelections1.GetSelectedAgentTypeCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCustSelections1.GetSelectedAgentType
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Agency Sub-Type: "
    If Me.ctlGetCustSelections1.GetSubTypeCount = Me.ctlGetCustSelections1.GetSelectedSubTypeCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCustSelections1.GetSelectedAgentSubType
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    rw = rw + 1
    
    t1 = "Country Names: "
    If Me.ctlGetCtryStateSelections1.GetCountryCount = Me.ctlGetCtryStateSelections1.GetSelectedCountryCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCtryStateSelections1.GetSelectedCountries
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    fullSelectText = allOpt
    rw = rw + 1
    
    t1 = "State Names: "
    If Me.ctlGetCtryStateSelections1.GetStateCount = Me.ctlGetCtryStateSelections1.GetSelectedStateCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetCtryStateSelections1.GetSelectedStates
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    fullSelectText = allOpt
    rw = rw + 1
    
    t1 = "Offices: "
    If Me.ctlGetOfficeDept1.GetOfficeCount = Me.ctlGetOfficeDept1.GetSelectedOfficeCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetOfficeDept1.GetSelectedOffices
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    fullSelectText = allOpt
    rw = rw + 1
    
    t1 = "Departments: "
    If Me.ctlGetOfficeDept1.GetDepartmentCount = Me.ctlGetOfficeDept1.GetSelectedDepartmentCount Then
        t1 = t1 & "ALL"
    Else
        t2 = Me.ctlGetOfficeDept1.GetSelectedDepartments
        t2 = Replace(t2, vbTab, ", ")
        t1 = t1 & t2
    End If
    If useExcel Then gExcelApp.Cells(rw, colNum) = t1
    allOpt = allOpt & vbCrLf & t1
    fullSelectText = allOpt
    rw = rw + 1
        
    lastRowUsed = rw - 1
    
End Sub
Private Sub ShowFlexForm()

    Dim frm         As frmMktAnalysisHFlex
    Dim rs          As ADODB.Recordset
    Dim f           As ADODB.Field
    Dim nIn         As Long
    Dim nOut        As Long
    Dim nMatch      As Long
    Dim newRec      As Boolean
    Dim x           As String
    Dim i           As Long
    Dim iLoop       As Integer
    Dim runOpts     As String
    Dim useRec      As Boolean
    Dim lastK1      As String
    Dim lastK2      As String
    Dim osp         As VB6MousePointer
    
    On Error GoTo SFF_ERR
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    LoadSelectionCollections
    
    If Me.chkUsedSaved <> 1 _
        Or Me.P1EN <> saveP1EN _
        Or Me.P1ST <> saveP1ST _
        Or Me.P2EN <> saveP2EN _
        Or Me.P2ST <> saveP2ST _
        Or Me.P3EN <> saveP3EN _
        Or Me.P3ST <> saveP3ST _
        Or Me.optDType(0) <> saveRSDType Then
        GoTo SFF_MSG
    End If
    
    OutputRunOptions 0, 0, i, runOpts, False
    
    rowHeadField = SetColRowHeadField(CLng(Me.lstRowHead.ListIndex))
    colHeadField = SetColRowHeadField(CLng(Me.lstColHead.ListIndex))
    Set rs = New ADODB.Recordset
    With rs
        .Fields.Append rowHeadField, adVarChar, 255, adFldMayBeNull
        .Fields.Append colHeadField, adVarChar, 255, adFldMayBeNull
        .Fields.Append "P1Pax", adInteger, 4, adFldMayBeNull
        .Fields.Append "P2Pax", adInteger, 4, adFldMayBeNull
        .Fields.Append "P3Pax", adInteger, 4, adFldMayBeNull
        .Fields.Append "P1Rev", adInteger, 4, adFldMayBeNull
        .Fields.Append "P2Rev", adInteger, 4, adFldMayBeNull
        .Fields.Append "P3Rev", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    nIn = 0
    nOut = 0
    nMatch = 0
    newRec = False
    
    With saveRS
        .sort = rowHeadField & ", " & colHeadField
        .MoveFirst
        lastK1 = "dklj890u09uijlkm.l"
        lastK2 = "jiou890890ijkl;qazxyzzy"
        Do Until .EOF
            nIn = nIn + 1
            useRec = MatchToSelections( _
                    ![CountryName], ![StateName], _
                    ![CustomerType], ![CustomerMarket], _
                    ![RetailChain], ![AgencyType], ![AgencySubType], _
                    ![BrandType], ![tourMarket], ![TourClassification], _
                    ![PackageType], ![TourCode], _
                    ![office], Trim$(![office]) & " / " & Trim$(![department]))
            If useRec Then
                If .Fields(colHeadField).Value <> lastK1 _
                    Or .Fields(rowHeadField).Value <> lastK2 Then
                    If nMatch > 0 Then
                        rs.Update
                        nOut = nOut + 1
                    End If
                    rs.AddNew
                    rs.Fields(colHeadField) = .Fields(colHeadField).Value
                    rs.Fields(rowHeadField) = .Fields(rowHeadField).Value
                    lastK1 = .Fields(colHeadField).Value
                    lastK2 = .Fields(rowHeadField).Value
                    rs.Fields("P1Pax").Value = 0
                    rs.Fields("P1Rev").Value = 0#
                    rs.Fields("P2Pax").Value = 0
                    rs.Fields("P2Rev").Value = 0#
                    rs.Fields("P3Pax").Value = 0
                    rs.Fields("P3Rev").Value = 0#
                    newRec = True
                End If
                For Each f In .Fields
                    x = Left$(UCase$(f.Name), 2)
                    If x = "P1" Or x = "P2" Or x = "P3" Then
                        rs.Fields(f.Name) = rs.Fields(f.Name) + f.Value
                    End If
                Next
                nMatch = nMatch + 1
            End If
            .MoveNext
            If newRec Then
                rs.Update
                nOut = nOut + 1
            End If
        Loop
    End With

    If nOut = 0 Then
        SetMousePointer vb6Normal
        MsgBox "Records found=" & nIn & " Records selected=" & nOut & _
            vbCrLf & vbCrLf & "Nothing to view.", vbInformation, GetAppTitle
        Me.StatMsg = "Nothing to view."
        GoTo SFF_END
    End If
    
    SetMousePointer osp
    
    Set frm = New frmMktAnalysisHFlex
    rs.MoveFirst
    With frm.MSHFlexGrid1
        Set .DataSource = rs
        .Refresh
        .Redraw = True
        If 1 = 2 Then 'shading does not work for some reason
            For iLoop = .FixedCols To .Cols() - 1
                Select Case iLoop
                    Case 1, 5, 6, 7
                        .col = iLoop
                        .Row = .FixedRows
                        .rowsel = .Rows - 1
                        .CellBackColor = &HC0C0C0   ' light grey
                End Select
            Next iLoop
        End If
    End With
    With frm
        .txtRunOpt = runOpts
        .WindowState = 0
        .Show vbModal, Me
    End With
    
    GoTo SFF_END
    
SFF_MSG:
    MsgBox "Data has changed since last load, or has not been loaded." & _
        vbCrLf & vbCrLf & "Create a wookbook first, then try this option again.", _
        vbInformation, GetAppTitle
    GoTo SFF_END
SFF_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
SFF_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SFF_END
End Sub
Private Function SetColRowHeadField(lstIndex As Long) As String
    Dim x       As String
    x = ""
    Select Case lstIndex
        Case 0
            x = "CustomerMarket"
        Case 1
            x = "BrandType"
        Case 2
            x = "TourMarket"
        Case 3
            x = "PackageType"
        Case 4
            x = "TourClassification"
        Case 5
            x = "StateName"
        Case 6
            x = "Office"
        Case 7
            x = "Department"
    End Select
    SetColRowHeadField = x
End Function
Private Sub OpenWB()
    If Len(Dir(Me.txtOfile)) > 0 Then
        If Not gOpenExcelApp_Set Then
            Set gOpenExcelApp = CreateObject("Excel.Application")
            gOpenExcelApp_Set = True
            gOpenExcelApp.application.Visible = True
        End If
        gOpenExcelApp.application.Workbooks.Open _
                Filename:=Me.txtOfile
        gOpenExcelApp.Visible = True
    Else
        MsgBox "File does not exist.", vbInformation, GetAppTitle
    End If
End Sub
Private Sub txtOfile_DblClick()
    OpenWB
End Sub
