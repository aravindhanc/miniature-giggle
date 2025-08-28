VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmARApps 
   Caption         =   "Applications"
   ClientHeight    =   6210
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11070
   Icon            =   "frmARApps.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6210
   ScaleWidth      =   11070
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTJob 
      Caption         =   "Application Definition"
      Height          =   3375
      Index           =   0
      Left            =   3720
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      Begin VB.CommandButton cmdClearAppHist 
         Caption         =   "Clear History"
         Height          =   315
         Left            =   120
         TabIndex        =   27
         Top             =   2880
         Width           =   1335
      End
      Begin VB.CommandButton cmdRefreshAppHist 
         Caption         =   "Refresh History"
         Height          =   315
         Left            =   1560
         TabIndex        =   26
         Top             =   2880
         Width           =   1455
      End
      Begin VB.ComboBox cmbAppType 
         Height          =   315
         Left            =   2880
         TabIndex        =   11
         Top             =   240
         Width           =   2295
      End
      Begin VB.CommandButton cmdAddApp 
         Caption         =   "Add"
         Height          =   315
         Left            =   4800
         TabIndex        =   10
         Top             =   2880
         Width           =   1095
      End
      Begin VB.TextBox txtAppId 
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtAppDesc 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         TabIndex        =   8
         Top             =   600
         Width           =   5775
      End
      Begin VB.CheckBox chkAppDisabled 
         Alignment       =   1  'Right Justify
         Caption         =   "Disabled?"
         Height          =   255
         Left            =   6000
         TabIndex        =   7
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtAppType 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3000
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1680
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRunOptions 
         Height          =   765
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   5
         Top             =   2040
         Width           =   6975
      End
      Begin VB.TextBox txtAppFolder 
         Height          =   285
         Left            =   1320
         TabIndex        =   4
         Top             =   960
         Width           =   5775
      End
      Begin VB.TextBox txtAppFilename 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   1320
         Width           =   5295
      End
      Begin VB.CommandButton cmdSaveApp 
         Caption         =   "Save"
         Height          =   315
         Left            =   6000
         TabIndex        =   2
         Top             =   2880
         Width           =   1095
      End
      Begin VB.CommandButton cmdBrowseAppFile 
         Caption         =   "..."
         Height          =   255
         Left            =   6720
         TabIndex        =   1
         Top             =   1320
         Width           =   375
      End
      Begin VB.Label lblLabels 
         Caption         =   "Type"
         Height          =   255
         Index           =   8
         Left            =   2280
         TabIndex        =   17
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "App ID"
         Height          =   255
         Index           =   21
         Left            =   120
         TabIndex        =   16
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Description"
         Height          =   255
         Index           =   22
         Left            =   120
         TabIndex        =   15
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Command line options:"
         Height          =   255
         Index           =   23
         Left            =   120
         TabIndex        =   14
         Top             =   1680
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Folder path name"
         Height          =   255
         Index           =   24
         Left            =   120
         TabIndex        =   13
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "File name"
         Height          =   255
         Index           =   25
         Left            =   120
         TabIndex        =   12
         Top             =   1320
         Width           =   975
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "Application History"
      Height          =   2655
      Index           =   1
      Left            =   3720
      TabIndex        =   23
      Top             =   3360
      Width           =   7215
      Begin VB.ListBox lstAppHist 
         ForeColor       =   &H00800000&
         Height          =   2205
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox txtAppHist 
         Height          =   2175
         Left            =   2520
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   24
         Text            =   "frmARApps.frx":0442
         Top             =   240
         Width           =   4575
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "Defined Applications"
      Height          =   6015
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   3615
      Begin VB.CommandButton cmdTVCollapse 
         Height          =   375
         Index           =   2
         Left            =   1320
         Picture         =   "frmARApps.frx":0448
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Collapse all nodes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdTVExpand 
         Height          =   375
         Index           =   2
         Left            =   720
         Picture         =   "frmARApps.frx":054A
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Expand all nodes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdTVRefresh 
         Height          =   375
         Index           =   2
         Left            =   120
         Picture         =   "frmARApps.frx":0A7C
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Refresh tree"
         Top             =   240
         Width           =   375
      End
      Begin MSComctlLib.TreeView tvAps 
         Height          =   5175
         Left            =   120
         TabIndex        =   22
         Top             =   720
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   9128
         _Version        =   393217
         Indentation     =   529
         LineStyle       =   1
         Style           =   7
         ImageList       =   "imlSmallIcons"
         Appearance      =   1
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   2280
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList imlSmallIcons 
      Left            =   2760
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   13
      ImageHeight     =   13
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":0BC6
            Key             =   "check"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":0F1C
            Key             =   "clock2"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":11AE
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":12A8
            Key             =   "open"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":17EA
            Key             =   "document"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":1D2C
            Key             =   "reportnote"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":217E
            Key             =   "clock"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":2318
            Key             =   "disabled"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":27AA
            Key             =   "inactive"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":2BFC
            Key             =   "enabled"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARApps.frx":308E
            Key             =   "report"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmARApps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim appRS           As ADODB.Recordset  'applications
Dim jobTypeRS       As ADODB.Recordset  'job types
Dim rptAppRs        As ADODB.Recordset  'defined apps

Const c_frmMinWIdth     As Long = 11190 'Min form width
Const c_frmMinHeight    As Long = 6615  'and height
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmdTVCollapse_Click(Index As Integer)
    ExpandAll False
End Sub
Private Sub cmdTVExpand_Click(Index As Integer)
    ExpandAll True
End Sub
Private Sub cmdTVRefresh_Click(Index As Integer)
    LoadAppTree
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()

    Dim i       As Integer
    Dim j       As Integer
    Dim k       As Integer
    Dim t       As MSComctlLib.Tab
    
    On Error Resume Next
    
    'Me.width = c_frmMinWIdth
    'Me.height = c_frmMinHeight
    Me.txtAppHist = ""

    LoadApps
    LoadJobTypes
    LoadAppTree
    ClearAppFields
    
    Call InitForm(Me)
    
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    
    Call ResizeMe(Me)
    
'    If Me.width < c_frmMinWIdth Then Me.width = c_frmMinWIdth
'    If Me.height < c_frmMinHeight Then Me.height = c_frmMinHeight
'    With Me.frameTabs
'        .height = Me.height - (.Top + 450)
'        .width = Me.width - (Me.frameTJob(0).width + 300)
'        Me.tvAps.height = .height - (Me.tvAps.Top + 150)
'        Me.tvAps.width = .width - 300
'    End With
'    With Me.frameTJob(0)
'        .Left = Me.frameTabs.Left + Me.frameTabs.width + 50
'        Me.frameTJob(1).Left = .Left
'        Me.frameTJob(1).height = Me.height - (Me.frameTJob(1).Top + 450)
'    End With
'    Me.lstAppHist.height = Me.frameTJob(1).height - 300
'    Me.txtAppHist.height = Me.lstAppHist.height
End Sub
Private Sub tvAps_Click()
    Dim x           As String
    Dim rNum        As Long
    
    ClearAppFields
    
    x = Me.tvAps.SelectedItem.Key
    If Len(x) > 2 Then
        If Right$(x, 2) = "-2" Then
            rNum = CLng(Left$(x, Len(x) - 2))
            GetAppInfo rNum
            LoadAppHistory rNum
        End If
    End If
End Sub
Private Sub tvAps_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "closed"
End Sub
Private Sub tvAps_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "open"
    Node.Sorted = False
End Sub
Private Sub cmbAppType_Click()
    SetCmbAppType
End Sub
Private Sub cmdBrowseAppFile_Click()

    Dim x       As String
    Dim f       As String
    Dim d       As String
    Dim s       As String
    
    x = NullToS(Me.txtAppFolder)
    If Len(x) > 0 Then
        If Right$(x, 1) <> "\" Then x = x & "\"
    End If
    x = x & Me.txtAppFilename

    On Error GoTo CB_END
    
    With Me.CommonDialog1
        .DialogTitle = "Search for Application"
        .DefaultExt = ".EXE"
        .fileName = x
        .Filter = CreateFilterString( _
                "Executables", "*.EXE", _
                "SQL Text", "*.SQL", _
                "All Files", "*.*")
        .ShowOpen
        x = .fileName
        UnpackFilePath x, f, d, s
        Me.txtAppFolder = d
        Me.txtAppFilename = f & "." & s
    End With
    
CB_END:
    Exit Sub
End Sub
Private Sub cmdAddApp_Click()
    ClearAppFields
End Sub
Private Sub cmdClearAppHist_Click()
    Dim x       As String
    Dim mResp   As String
    Dim osp     As VB6MousePointer
    
    On Error Resume Next
    osp = GetMousePointer
    mResp = MsgBox("Clear application run history?", vbQuestion + vbYesNo + vbDefaultButton1, GetAppTitle)
    If mResp = vbYes Then
        SetMousePointer vb6Hourglass
        x = "delete from auto_report_apps_hist where ara_id=" & Me.txtAppID
        gJSDB.Execute x
        LoadAppHistory intNullToZero(Me.txtAppID)
    End If
    SetMousePointer osp
End Sub
Private Sub cmdRefreshAppHist_Click()
    LoadAppHistory intNullToZero(Me.txtAppID)
End Sub
Private Sub cmdSaveApp_Click()
    SaveApp
End Sub
Private Sub lstAppHist_Click()
    Dim x       As String
    Dim t       As String
    Dim i       As Long
    
    Me.txtAppHist = ""
    If Me.lstAppHist.ListIndex > -1 Then
        t = Me.lstAppHist.List(Me.lstAppHist.ListIndex)
        i = InStr(1, t, " - ")
        If i > 0 Then
            i = i + 2
            x = Right$(t, Len(t) - i)
            ShowAppHistItem CLng(x)
        End If
    End If
        
End Sub
Private Sub ShowAppHistItem(ahID As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo SAHI_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select arah_run_msg from auto_report_apps_hist " & _
        "where arah_id=" & ahID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            Me.txtAppHist = ![arah_run_msg]
        End If
    End With
    
SAHI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SAHI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SAHI_END
End Sub
Private Sub LoadJobTypes()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LAM_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select * from auto_report_job_types " & _
            "order by arjt_id"
    
    Set rs = New ADODB.Recordset
    Set jobTypeRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbAppType.clear
    With rs
        If Not .EOF Then
            For Each f In .fields
                jobTypeRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            jobTypeRS.Open
            Do Until .EOF
                jobTypeRS.AddNew
                For Each f In .fields
                    jobTypeRS.fields(f.Name) = f.Value
                Next
                Me.cmbAppType.AddItem ![arjt_desc]
                jobTypeRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtAppType) > 0 Then
        SetAppJobType
    End If
    
LAM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAM_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAM_END
End Sub
Private Sub LoadAppTree()

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim f               As ADODB.Field
    Dim i               As Integer
    Dim osp             As VB6MousePointer
    Dim b               As Boolean
    
    Dim nNum            As Long
    Dim hdIdx           As Integer
    Dim rhIdx           As Integer
    Dim qtIdx           As Integer
    Dim mNode           As MSComctlLib.Node
    Dim sNode           As MSComctlLib.Node
    Dim lnde            As String
    Dim tnde            As String
    Dim lsnde           As String
    
    On Error GoTo LAP_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select * from vw_AR_Apps_Explode order by ara_desc"
    
    Me.tvAps.Nodes.clear
    Set rs = New ADODB.Recordset
    Set appRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LAP_END
        For Each f In .fields
            appRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        appRS.Open
        Do Until .EOF
            appRS.AddNew
            For Each f In .fields
                appRS.fields(f.Name) = f.Value
            Next
            appRS.Update
            .MoveNext
        Loop
    End With
    
    With Me.tvAps
        appRS.MoveFirst
        lnde = "shkjhixyzzy^&867"
        tnde = lnde
        lsnde = lnde
        nNum = 0
        Set mNode = .Nodes.Add(, tvwChild)
        mNode.Text = "Defined Applications"
        mNode.Tag = "0"
        mNode.Image = "closed"
        rhIdx = mNode.Index
        Do Until appRS.EOF
            nNum = nNum + 1
            tnde = "Applications"
            If lnde <> tnde Then
                lnde = tnde
                Set mNode = .Nodes.Add(rhIdx, tvwChild)
                mNode.Text = lnde
                mNode.Tag = lnde
                mNode.Key = nNum & "-0"
                mNode.Image = "closed"
                qtIdx = mNode.Index
            End If
            Set sNode = .Nodes.Add(qtIdx, tvwChild)
            If intNullToZero(appRS![ara_id]) <> 0 Then
                sNode.Key = appRS![ara_id] & "-2"
                sNode.Text = appRS![ara_desc]
                If appRS![ara_disabled] = 0 Then
                    sNode.Image = "enabled"
                Else
                    sNode.Image = "disabled"
                End If
            Else
                sNode.Key = nNum & "-Z"
                sNode.Text = "{No items}"
            End If
            appRS.MoveNext
        Loop
    End With
    
LAP_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAP_END
End Sub
Private Sub LoadAppHistory(appId As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim x           As String
    
    On Error GoTo LAH_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select * from auto_report_apps_hist " & _
        "where ara_id=" & appId & _
        " order by arah_rundate"
    Me.lstAppHist.clear
    Me.txtAppHist = ""
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    With rs
        Do Until .EOF
            x = ![arah_rundate] & " - " & ![arah_id]
            Me.lstAppHist.AddItem x
            .MoveNext
        Loop
    End With
    
    If Me.lstAppHist.ListCount > 0 Then
        Me.lstAppHist.ListIndex = 0
        lstAppHist_Click
    End If
        
LAH_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAH_END
End Sub
Public Sub ExpandAll(onOrOff As Boolean)
    Dim i       As Long
    With Me.tvAps
        For i = 1 To .Nodes.count
            .Nodes(i).Expanded = onOrOff
        Next i
    End With
End Sub
Private Sub ClearAppFields()
    Me.txtAppDesc = ""
    Me.txtAppID = ""
    Me.txtRunOptions = ""
    Me.txtAppFilename = ""
    Me.txtAppFolder = ""
    Me.txtAppType = 1
    Me.cmbAppType.ListIndex = 1
    Me.chkAppDisabled = False
End Sub
Private Sub LoadApps()

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LRPT_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select  ara_id, ara_desc " & _
        "from auto_report_apps Order By ara_desc"
    
    Set rs = New ADODB.Recordset
    Set rptAppRs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True

    With rs
        If Not .EOF Then
            For Each f In .fields
                rptAppRs.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            rptAppRs.Open
            Do Until .EOF
                rptAppRs.AddNew
                For Each f In .fields
                    rptAppRs.fields(f.Name) = f.Value
                Next
                rptAppRs.Update
                .MoveNext
            Loop
        End If
    End With
    
LRPT_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRPT_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LRPT_END
End Sub
Private Sub GetAppInfo(appId As Long)

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim i                   As Integer
    Dim x                   As String
    Dim b                   As Boolean
    Dim rID                 As Long
    
    Dim dTxt                As String
    
    Dim osp                 As VB6MousePointer
    
    On Error GoTo GAI_ERR
    osp = GetMousePointer
    rsOpen = False
    dTxt = ""
    ClearAppFields
    
    rsSQL = "select * from vw_AR_Apps_Explode where ara_id=" & appId
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        If Not .EOF Then
            Me.txtAppDesc = ![ara_desc]
            If ![ara_disabled] Then
                Me.chkAppDisabled = 1
            Else
                Me.chkAppDisabled = 0
            End If
            Me.txtAppID = ![ara_id]
            Me.txtAppType = ![arjt_id]
            Me.txtRunOptions = ![ara_run_options]
            Me.txtAppFilename = ![ara_filename]
            Me.txtAppFolder = ![ara_folder]
            SetAppJobType
        End If
    End With
    
GAI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
GAI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GAI_END
End Sub
Private Sub SaveApp()

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim jKey                As Long
    Dim i                   As Integer
    Dim b                   As Boolean
    Dim x                   As String
    Dim d                   As Date
    Dim mResp               As Integer
    Dim osp                 As VB6MousePointer
    
    On Error GoTo SA_ERR
    osp = GetMousePointer
    rsOpen = False
    
    If intNullToZero(Me.txtAppType) = 0 Or Me.cmbAppType.ListIndex < 1 Then
        MsgBox "Application type cannot be 'Crystal Report'", vbInformation, GetAppTitle
        GoTo SA_END
    End If
    If CalcLen(Me.txtAppDesc) < 1 Then
        MsgBox "Description not entered", vbInformation, GetAppTitle
        GoTo SA_END
    End If
    x = Me.txtAppFolder & "\" & Me.txtAppFilename
    If Len(Dir(x)) < 1 Then
        mResp = MsgBox("Application/Path not found." & _
                vbCrLf & vbCrLf & "Save anyway?", _
                vbExclamation + vbYesNo + vbDefaultButton2, GetAppTitle)
        If mResp = vbNo Then GoTo SA_END
    End If
    
    SetMousePointer vb6Hourglass
    jKey = intNullToZero(Me.txtAppID)
    rsSQL = "select * from auto_report_apps where ara_id="
    If jKey = 0 Then
        rsSQL = rsSQL & "-1"
    Else
        rsSQL = rsSQL & jKey
    End If
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If jKey = 0 Then .AddNew
        ![ara_desc] = Me.txtAppDesc
        If Me.chkAppDisabled = 0 Then
            ![ara_disabled] = 0
        Else
            ![ara_disabled] = 1
        End If
        ![ara_filename] = Me.txtAppFilename
        ![ara_folder] = Me.txtAppFolder
        ![ara_run_options] = Me.txtRunOptions
        ![arjt_id] = Me.txtAppType
        .Update
    End With
    
SA_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
SA_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SA_END
End Sub
Private Sub SetCmbAppType()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With jobTypeRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbAppType = ![arjt_desc] Then
                b = True
                Me.txtAppType = ![arjt_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub SetAppJobType()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With jobTypeRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtAppType = ![arjt_id] Then
                b = True
                Me.cmbAppType = ![arjt_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbAppType = ""
End Sub
