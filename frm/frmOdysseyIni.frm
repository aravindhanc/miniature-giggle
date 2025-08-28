VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmOdysseyIni 
   Caption         =   "Odyssey Program Initialisation File Setup"
   ClientHeight    =   7170
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   8535
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmOdysseyIni.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7170
   ScaleWidth      =   8535
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frameTabs 
      Caption         =   "Other Settings"
      Height          =   3015
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   3480
      Width           =   8295
      Begin VB.Frame Frame2 
         Caption         =   "Air Server Addresses"
         Height          =   2055
         Left            =   4920
         TabIndex        =   20
         Top             =   720
         Width           =   3255
         Begin VB.TextBox txtAirPort 
            Height          =   285
            Left            =   1800
            TabIndex        =   28
            Top             =   1560
            Width           =   1335
         End
         Begin VB.TextBox txtAirDev 
            Height          =   285
            Left            =   1200
            TabIndex        =   26
            Top             =   960
            Width           =   1935
         End
         Begin VB.TextBox txtAirTest 
            Height          =   285
            Left            =   1200
            TabIndex        =   24
            Top             =   600
            Width           =   1935
         End
         Begin VB.TextBox txtAirLive 
            Height          =   285
            Left            =   1200
            TabIndex        =   22
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label Label1 
            Caption         =   "Port Number"
            Height          =   255
            Index           =   18
            Left            =   120
            TabIndex        =   27
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label Label1 
            Caption         =   "Dev"
            Height          =   255
            Index           =   17
            Left            =   120
            TabIndex        =   25
            Top             =   960
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Test"
            Height          =   255
            Index           =   16
            Left            =   120
            TabIndex        =   23
            Top             =   600
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Live"
            Height          =   255
            Index           =   15
            Left            =   120
            TabIndex        =   21
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.TextBox txtIcons 
         Height          =   285
         Left            =   1680
         TabIndex        =   19
         Top             =   2160
         Width           =   3135
      End
      Begin VB.TextBox txtWeb 
         Height          =   285
         Left            =   1680
         TabIndex        =   17
         Top             =   1800
         Width           =   3135
      End
      Begin VB.TextBox txtWork 
         Height          =   285
         Left            =   1680
         TabIndex        =   15
         Top             =   1440
         Width           =   3135
      End
      Begin VB.TextBox txtLogo 
         Height          =   285
         Left            =   1680
         TabIndex        =   13
         Top             =   2520
         Width           =   3135
      End
      Begin VB.TextBox txtDocs 
         Height          =   285
         Left            =   1680
         TabIndex        =   11
         Top             =   1080
         Width           =   3135
      End
      Begin VB.TextBox txtReports 
         Height          =   285
         Left            =   1680
         TabIndex        =   9
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox txtHlpFile 
         Height          =   285
         Left            =   6120
         TabIndex        =   7
         Top             =   360
         Width           =   2055
      End
      Begin VB.TextBox txtHlpDir 
         Height          =   285
         Left            =   1680
         TabIndex        =   5
         Top             =   360
         Width           =   3135
      End
      Begin VB.Label Label1 
         Caption         =   "Icons/Graphics"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   18
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Web Directory"
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   16
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Work Directory"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   14
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Company Logo"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   12
         Top             =   2520
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Docs Directory"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Reports Directory"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Help Filename"
         Height          =   255
         Index           =   5
         Left            =   4920
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Help Directory"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "Database Connection Strings"
      Height          =   2655
      Index           =   0
      Left            =   120
      TabIndex        =   33
      Top             =   2640
      Width           =   8295
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   5
         Left            =   1440
         TabIndex        =   45
         Top             =   2160
         Width           =   6615
      End
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   4
         Left            =   1440
         TabIndex        =   44
         Top             =   1800
         Width           =   6615
      End
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   3
         Left            =   1440
         TabIndex        =   43
         Top             =   1440
         Width           =   6615
      End
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   2
         Left            =   1440
         TabIndex        =   39
         Top             =   1080
         Width           =   6615
      End
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   38
         Top             =   720
         Width           =   6615
      End
      Begin VB.TextBox txtConnString 
         Height          =   285
         Index           =   0
         Left            =   1440
         TabIndex        =   37
         Top             =   360
         Width           =   6615
      End
      Begin VB.Label Label1 
         Caption         =   "Warehouse"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   42
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Scheduler"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   41
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Spacetrack"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   40
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Live"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   36
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Test"
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   35
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Development"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   34
         Top             =   1080
         Width           =   1095
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "odbc"
      Height          =   2775
      Index           =   1
      Left            =   960
      TabIndex        =   47
      Top             =   840
      Width           =   6975
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   5
         Left            =   1800
         TabIndex        =   59
         Top             =   2160
         Width           =   4815
      End
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   4
         Left            =   1800
         TabIndex        =   58
         Top             =   1800
         Width           =   4815
      End
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   3
         Left            =   1800
         TabIndex        =   57
         Top             =   1440
         Width           =   4815
      End
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   2
         Left            =   1800
         TabIndex        =   56
         Top             =   1080
         Width           =   4815
      End
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   1
         Left            =   1800
         TabIndex        =   55
         Top             =   720
         Width           =   4815
      End
      Begin VB.ComboBox cmbODBC 
         Height          =   315
         Index           =   0
         Left            =   1800
         TabIndex        =   54
         Top             =   360
         Width           =   4815
      End
      Begin VB.Label Label1 
         Caption         =   "Development"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   53
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Test"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   52
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Live"
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   51
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Spacetrack"
         Height          =   255
         Index           =   20
         Left            =   240
         TabIndex        =   50
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Scheduler"
         Height          =   255
         Index           =   19
         Left            =   240
         TabIndex        =   49
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Warehouse"
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   48
         Top             =   1440
         Width           =   975
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   1815
      Left            =   0
      TabIndex        =   46
      Top             =   720
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   3201
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pBox 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   8535
      TabIndex        =   29
      Top             =   6555
      Width           =   8535
      Begin VB.CommandButton cmdSave 
         Caption         =   "Apply"
         Height          =   375
         Left            =   120
         TabIndex        =   32
         Top             =   120
         Width           =   1455
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Current Settings"
         Height          =   375
         Left            =   2040
         TabIndex        =   31
         Top             =   120
         Width           =   1695
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   375
         Left            =   6960
         TabIndex        =   30
         Top             =   120
         Width           =   1335
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   2880
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame frameHDR 
      Caption         =   """.INI"" Filename path"
      Height          =   612
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   8295
      Begin VB.CommandButton cmdSearch 
         Caption         =   "..."
         Height          =   255
         Left            =   7800
         TabIndex        =   3
         ToolTipText     =   "Browse"
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtIniPath 
         Height          =   285
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   7335
      End
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileNew 
         Caption         =   "&New"
      End
      Begin VB.Menu menFileOpen 
         Caption         =   "&Open"
      End
      Begin VB.Menu menFileSave 
         Caption         =   "&Save"
      End
      Begin VB.Menu mnFileB1 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmOdysseyIni"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SQLDataSources _
        Lib "ODBC32.DLL" _
        (ByVal henv&, ByVal fDirection%, ByVal szDSN$, _
        ByVal cbDSNMax%, pcbDSN%, ByVal szDescription$, _
        ByVal cbDescriptionMax%, pcbDescription%) As Integer
Private Declare Function SQLAllocEnv% _
        Lib "ODBC32.DLL" (env&)

Const SQL_SUCCESS       As Long = 0
Const SQL_FETCH_NEXT    As Long = 1
Const lcMinW            As Long = 8655
Const lcMinH            As Long = 5595

Private Sub cmdCancel_Click()
    LoadCurrent
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdSave_Click()
    SaveIniFile
End Sub
Private Sub cmdSearch_Click()
    SelectFName
End Sub
Private Sub SelectFName()

    Dim tmpS        As String
    
    On Error Resume Next
    
    Me.CommonDialog1.CancelError = True
    Me.CommonDialog1.DialogTitle = "File Pathname"
    Me.CommonDialog1.Filter = CreateFilterString( _
            "INI Files", "*.INI", _
            "All Files", "*.*")
    Me.CommonDialog1.Filename = NullToS(Me.txtIniPath)
    
    On Error GoTo BrowseDB_End
    
    Me.CommonDialog1.ShowOpen
    tmpS = Me.CommonDialog1.Filename
    Me.txtIniPath = tmpS

BrowseDB_End:
    Exit Sub

End Sub
Private Sub Form_Load()
    Dim i   As Integer
    Me.height = lcMinH
    Me.width = lcMinW
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "STRINGS", "Database Connection Strings"
        .tabs.Add 2, "ODBC", "Database ODBC Connections"
        .tabs.Add 3, "OTHER", "Other Settings"
    End With
    With Me.TabStrip1
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
            Me.frameTabs(i).Visible = False
        Next i
    End With
    GetDSNsAndDrivers
    Me.txtIniPath = gIniFilePath
    LoadCurrent
    SetVisFrame "STRINGS"
End Sub
Private Sub LoadCurrent()
    
    Dim i           As Integer
    
    For i = 0 To gcMaxDB - 1
        Me.txtConnString(i) = gDBConnString(i)
        Me.cmbODBC(i) = gDBODBC(i)
    Next i
    
    Me.txtHlpDir = gHLPDIR
    Me.txtHlpFile = gHLPFLE
    Me.txtAirDev = gAIRServer_DEV
    Me.txtAirLive = gAIRServer_LIVE
    Me.txtAirTest = gAIRServer_TEST
    Me.txtAirPort = gAIRServerPort
    Me.txtDocs = gDOCDIR
    Me.txtIcons = gGraphicsFolder
    Me.txtIniPath = gIniFilePath
    Me.txtLogo = gCoLOGO
    Me.txtReports = gRPTDIR
    Me.txtWeb = gWEBDIR
    Me.txtWork = gWORKDIR

End Sub
Private Function UnpackODBCString(strODBC As String) As String
    Dim i       As Long
    Dim o       As String
    
    o = ""
    i = InStr(1, UCase$(strODBC), "DSN=")
    If i > 0 Then
        o = Right$(strODBC, Len(strODBC) - i - 3)
    End If
    UnpackODBCString = o
End Function
Private Sub LoadIniSettings()

    Const maxArgs               As Long = 128
    Dim numArgs                 As Long
    Dim cmdArg(0 To maxArgs)    As String
    Dim cidx                    As Long
    Dim argSwitch               As String
    Dim x                       As String
    
    LoadIniFile Me.txtIniPath, maxArgs, numArgs, cmdArg()
    For cidx = 1 To numArgs Step 2
        argSwitch = UCase$(CStr(cmdArg(cidx)))
        x = CStr(cmdArg(cidx + 1))
        Select Case argSwitch
            Case "-LIVE"
                Me.txtConnString(0) = x
            Case "-TEST"
                Me.txtConnString(1) = x
            Case "-DEV"
                Me.txtConnString(2) = x
            Case "-WAREHOUSE"
                Me.txtConnString(3) = x
            Case "-SCHEDULER"
                Me.txtConnString(4) = x
            Case "-SPACETRACK"
                Me.txtConnString(5) = x
            Case "-ODBCLIVE"
                Me.cmbODBC(0) = x
            Case "-ODBCTEST"
                Me.cmbODBC(1) = x
            Case "-ODBCDEV"
                Me.cmbODBC(2) = x
            Case "-ODBCWAREHOUSE"
                Me.cmbODBC(3) = x
            Case "-ODBCSCHEDULER"
                Me.cmbODBC(4) = x
            Case "-ODBCSPACETRACK"
                Me.cmbODBC(5) = x
            Case "-AIRIPLIVE"
                Me.txtAirLive = x
            Case "-AIRIPTEST"
                Me.txtAirTest = x
            Case "-AIRIPDEV"
                Me.txtAirDev = x
            Case "-AIRPORT"
                Me.txtAirPort = x
            Case "-DIRHELP"
                Me.txtHlpDir = x
            Case "-HELPFILE"
                Me.txtHlpFile = x
            Case "-DIRREPORT"
                Me.txtReports = x
            Case "-DIRDOCS"
                Me.txtDocs = x
            Case "-DIRWORK"
                Me.txtWork = x
            Case "-DIRWEB"
                Me.txtWeb = x
            Case "-DIRGRAPHICS"
                Me.txtIcons = x
            Case "-COYLOGO"
                Me.txtLogo = x
        End Select
    Next cidx
    
End Sub
Private Sub SaveIniFile()

    Dim m       As String
    Dim f       As Long
    Dim fOpen   As Boolean
    Dim i       As Long
    
    Const pvdr As String = "Provider=MSDASQL.1;DSN="
    
    fOpen = False
    m = ""
    On Error GoTo SV_ERR
    
    If CalcLen(Me.txtConnString(0)) < 1 Then
        m = "Blank Odyssey live connection name"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtConnString(1)) < 1 Then
        m = "Blank Odyssey test connection name"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtConnString(2)) < 1 Then
        m = "Blank Odyssey development connection name"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtConnString(3)) < 1 Then
        m = "Blank Odyssey Warehouse ODBC connection"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtConnString(4)) < 1 Then
        m = "Blank Odyssey Job Scheduler ODBC connection"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtConnString(5)) < 1 Then
        m = "Blank Odyssey Spacetrack ODBC connection"
        GoTo SV_SERR
    End If
    If CalcLen(Me.txtIniPath) < 1 Then
        m = "Missing INI file name"
        GoTo SV_SERR
    End If
    
    f = FreeFile()
    Open Me.txtIniPath For Output As #f
    fOpen = True
    Print #f, "Odyssey initialisation file created " & _
            Format(Now, "d mmmm yyyy, hh:mm:ss")
    Print #f, " "
    Print #f, "Database Connection Strings"
    Print #f, " "
    Print #f, "OdysseyLive=" & Me.txtConnString(0)
    Print #f, "OdysseyTest=" & Me.txtConnString(1)
    Print #f, "OdysseyDev=" & Me.txtConnString(2)
    Print #f, "Warehouse=" & Me.txtConnString(3)
    Print #f, "JobScheduler=" & Me.txtConnString(4)
    Print #f, "Spacetrack=" & Me.txtConnString(5)
    Print #f, " "
    Print #f, "ODBC Connections"
    Print #f, " "
    Print #f, "LIVEODBC=" & NullToS(Me.cmbODBC(0))
    Print #f, "TESTODBC=" & NullToS(Me.cmbODBC(1))
    Print #f, "DEVODBC=" & NullToS(Me.cmbODBC(2))
    Print #f, "WAREHOUSEODBC=" & NullToS(Me.cmbODBC(3))
    Print #f, "SCHEDULERODBC=" & NullToS(Me.cmbODBC(4))
    Print #f, "SPACETRACKODBC=" & NullToS(Me.cmbODBC(5))
    Print #f, " "
    Print #f, "Air Server"
    Print #f, " "
    Print #f, "AirIPLive=" & Me.txtAirLive
    Print #f, "AirIPTest=" & Me.txtAirTest
    Print #f, "AirIPDev=" & Me.txtAirDev
    Print #f, "AirPort=" & Me.txtAirPort
    Print #f, " "
    Print #f, "Directory paths"
    Print #f, " "
    Print #f, "DIRHelp=" & Me.txtHlpDir
    Print #f, "HelpFile=" & Me.txtHlpFile
    Print #f, "DIRReport=" & Me.txtReports
    Print #f, "DIRDocs=" & Me.txtDocs
    Print #f, "DIRWork=" & Me.txtWork
    Print #f, "DIRWeb=" & Me.txtWeb
    Print #f, "DIRGraphics=" & Me.txtIcons
    Print #f, "CoyLogo=" & Me.txtLogo
    Print #f, " "
    Print #f, "End of initialisation file."
    Close #f
    fOpen = False
    MsgBox "Options saved.", vbInformation, GetAppTitle
    
SV_END:
    On Error Resume Next
    If fOpen Then
        fOpen = False
        Close #f
    End If
    Exit Sub
    
SV_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SV_END
    
SV_SERR:
    MsgBox "Cannot save: " & m, vbInformation, GetAppTitle
    GoTo SV_END
    
End Sub
Private Sub GetDSNsAndDrivers()
    Dim i                   As Integer
    Dim j                   As Integer
    Dim sDSNItem            As String * 1024
    Dim sDRVItem            As String * 1024
    Dim sDSN                As String
    Dim sDRV                As String
    Dim iDSNLen             As Integer
    Dim iDRVLen             As Integer
    Dim lHenv               As Long 'handle to the environment

    On Error Resume Next
    For i = Me.cmbODBC.LBound To Me.cmbODBC.UBound
        Me.cmbODBC(i).clear
        Me.cmbODBC(i).AddItem "(None)"
    Next i
    i = 0
    'get the DSNs
    If SQLAllocEnv(lHenv) <> -1 Then
        Do Until i <> SQL_SUCCESS
            sDSNItem = Space$(1024)
            sDRVItem = Space$(1024)
            i = SQLDataSources(lHenv, SQL_FETCH_NEXT, _
                    sDSNItem, 1024, iDSNLen, _
                    sDRVItem, 1024, iDRVLen)
            sDSN = Left$(sDSNItem, iDSNLen)
            sDRV = Left$(sDRVItem, iDRVLen)
                
            If sDSN <> Space(iDSNLen) Then
                For j = Me.cmbODBC.LBound To Me.cmbODBC.UBound
                    Me.cmbODBC(j).AddItem sDSN
                Next j
            End If
        Loop
    End If
    For i = Me.cmbODBC.LBound To Me.cmbODBC.UBound
        Me.cmbODBC(i).ListIndex = 0
    Next i
End Sub
Private Sub Form_Resize()
    Dim i       As Integer
    
    On Error Resume Next
    
    If Me.height < lcMinH Then Me.height = lcMinH
    If Me.width < lcMinW Then Me.width = lcMinW
    
    With Me.TabStrip1
        .width = Me.width - 150
        .height = Me.height - _
        (Me.frameHDR.Top + Me.frameHDR.height + Me.pBox.height + 800)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).height = .ClientHeight
        Next i
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If Len(Dir(Me.txtIniPath)) > 0 Then gIniFilePath = Me.txtIniPath
End Sub
Private Sub menFileExit_Click()
    Unload Me
End Sub
Private Sub menFileNew_Click()
    Dim i       As Long
    Me.txtIniPath = "ODYSSEY.INI"
    For i = Me.cmbODBC.LBound To Me.cmbODBC.UBound
        Me.cmbODBC(i) = ""
    Next i
End Sub
Private Sub menFileOpen_Click()
    SelectFName
    If CalcLen(Me.txtIniPath) > 0 Then
        LoadIniSettings
    End If
End Sub
Private Sub menFileSave_Click()
    SaveIniFile
End Sub
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub txtAirPort_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 47 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub
Private Sub SetVisFrame(tKey As String)
    Dim i   As Integer
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    Select Case tKey
        Case "STRINGS"
            Me.frameTabs(0).Visible = True
        Case "ODBC"
            Me.frameTabs(1).Visible = True
        Case "OTHER"
            Me.frameTabs(2).Visible = True
    End Select
End Sub
