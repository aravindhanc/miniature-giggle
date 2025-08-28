VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmARReport 
   Caption         =   "Reports"
   ClientHeight    =   7290
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9390
   Icon            =   "frmARReport.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   9390
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTJob 
      Caption         =   "field edit"
      Height          =   2895
      Index           =   0
      Left            =   480
      TabIndex        =   15
      Top             =   3720
      Width           =   9495
      Begin VB.CommandButton cmdBrowseReportFile 
         Caption         =   "..."
         Height          =   255
         Left            =   6960
         TabIndex        =   31
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdCat 
         Caption         =   "Refresh Categories"
         Height          =   615
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Modify Categories"
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtRptID 
         Height          =   285
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtRptDesc 
         Height          =   285
         Left            =   2040
         TabIndex        =   28
         Top             =   600
         Width           =   4815
      End
      Begin VB.TextBox txtRptFolder 
         Height          =   285
         Left            =   2040
         TabIndex        =   27
         Top             =   960
         Width           =   4815
      End
      Begin VB.TextBox txtRptName 
         Height          =   285
         Left            =   2040
         TabIndex        =   26
         Top             =   1320
         Width           =   4815
      End
      Begin VB.TextBox txtSubCatID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3120
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbArCat 
         Height          =   315
         Left            =   2040
         TabIndex        =   24
         Top             =   1680
         Width           =   4815
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   6960
         TabIndex        =   23
         Top             =   600
         Width           =   1215
      End
      Begin VB.CheckBox chkInactive 
         Caption         =   "Inactive?"
         Height          =   255
         Left            =   3600
         TabIndex        =   22
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox cmbPaperOrientation 
         Height          =   315
         Left            =   2040
         TabIndex        =   21
         Top             =   2040
         Width           =   2055
      End
      Begin VB.ComboBox cmbPaperSize 
         Height          =   315
         Left            =   2040
         TabIndex        =   20
         Top             =   2400
         Width           =   2055
      End
      Begin VB.ComboBox cmbPaperSource 
         Height          =   315
         Left            =   5520
         TabIndex        =   19
         Top             =   2400
         Width           =   2055
      End
      Begin VB.TextBox txtPaperOrientation 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   4800
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtPaperSize 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   5280
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtPaperSource 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   5760
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "Report ID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Description"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   39
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Folder Path"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   38
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "File Name"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   37
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label lblLabels 
         Caption         =   "Report Category"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   36
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label lblNewOld 
         Alignment       =   1  'Right Justify
         Caption         =   "Label4"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   5280
         TabIndex        =   35
         Top             =   240
         Width           =   2895
      End
      Begin VB.Label lblLabels 
         Caption         =   "Page Orientation"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   34
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label lblLabels 
         Caption         =   "Paper Size"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   33
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label lblLabels 
         Caption         =   "Paper Source"
         Height          =   255
         Index           =   6
         Left            =   4200
         TabIndex        =   32
         Top             =   2400
         Width           =   1095
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "history"
      Height          =   2535
      Index           =   1
      Left            =   120
      TabIndex        =   41
      Top             =   4560
      Width           =   8295
      Begin VB.CommandButton cmdClearHist 
         Caption         =   "Clear History"
         Height          =   375
         Left            =   120
         TabIndex        =   43
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdRefreshHist 
         Caption         =   "Refresh"
         Height          =   375
         Left            =   1680
         TabIndex        =   42
         Top             =   240
         Width           =   1455
      End
      Begin MSDataGridLib.DataGrid grdRunHist 
         Height          =   1335
         Left            =   120
         TabIndex        =   44
         Top             =   720
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   2355
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3081
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.TabStrip tabStripJobs 
      Height          =   1095
      Left            =   0
      TabIndex        =   45
      Top             =   3720
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1931
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "tabStripJobs"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "tree view"
      Height          =   3135
      Index           =   1
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   7815
      Begin VB.CommandButton cmdTVCollapse 
         Height          =   375
         Index           =   0
         Left            =   1560
         Picture         =   "frmARReport.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdTVExpand 
         Height          =   375
         Index           =   0
         Left            =   840
         Picture         =   "frmARReport.frx":0544
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   495
      End
      Begin VB.CommandButton cmdTVRefresh 
         Height          =   375
         Index           =   0
         Left            =   120
         Picture         =   "frmARReport.frx":0A76
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Refresh Display"
         Top             =   120
         Width           =   495
      End
      Begin VB.ListBox lstJobs 
         ForeColor       =   &H00800000&
         Height          =   2400
         Left            =   4680
         TabIndex        =   2
         Top             =   600
         Width           =   3135
      End
      Begin VB.ListBox lstRptNodes 
         ForeColor       =   &H00800000&
         Height          =   450
         Left            =   2400
         TabIndex        =   1
         Top             =   120
         Width           =   2175
      End
      Begin MSComctlLib.TreeView tvReports 
         Height          =   2415
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   4260
         _Version        =   393217
         Indentation     =   529
         LineStyle       =   1
         Style           =   7
         ImageList       =   "imlSmallIcons"
         Appearance      =   1
      End
      Begin VB.Label Label3 
         Caption         =   "Defined Jobs"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4680
         TabIndex        =   7
         Top             =   240
         Width           =   2655
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "file search"
      Height          =   3255
      Index           =   0
      Left            =   960
      TabIndex        =   8
      Top             =   120
      Width           =   7815
      Begin VB.DirListBox Dir1 
         Height          =   2340
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   3495
      End
      Begin VB.FileListBox File1 
         Height          =   2040
         Left            =   3600
         TabIndex        =   10
         Top             =   900
         Width           =   4095
      End
      Begin VB.TextBox txtDrive 
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         Top             =   240
         Width           =   5175
      End
      Begin VB.Label lblDirPath 
         Caption         =   "Reports found"
         Height          =   255
         Left            =   3720
         TabIndex        =   13
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label Label2 
         Caption         =   "Network Share or Path"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   2055
      End
   End
   Begin MSComctlLib.TabStrip tabStrip 
      Height          =   1455
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   2566
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "tabStrip"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlSmallIcons 
      Left            =   0
      Top             =   2400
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
            Picture         =   "frmARReport.frx":0BC0
            Key             =   "check"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":0F16
            Key             =   "clock2"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":11A8
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":12A2
            Key             =   "open"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":17E4
            Key             =   "document"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":1D26
            Key             =   "reportnote"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":2178
            Key             =   "clock"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":2312
            Key             =   "disabled"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":27A4
            Key             =   "inactive"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":2BF6
            Key             =   "enabled"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARReport.frx":3088
            Key             =   "report"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmARReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim catRS           As ADODB.Recordset  'report categories
Dim tvRS            As ADODB.Recordset  'tree view recordset to match control
Dim rptRS           As ADODB.Recordset  'defined reports
Dim psRS            As ADODB.Recordset  'Paper sizes
Dim hstRS           As ADODB.Recordset  'Run history
Dim crpParRS        As ADODB.Recordset  'Pars from report

Dim pMenVal         As String           'Value from pop-up menu

Const c_frmMinWIdth     As Long = 10335 'Min form width
Const c_frmMinHeight    As Long = 7770  'and height
Const c_frmBFrameHeight As Long = 3750  'Height of bottom tab frame





Private Sub cmbArCat_Click()
    SetCmbCat
End Sub
Private Sub cmbPaperOrientation_Click()
    Me.txtPaperOrientation = Me.cmbPaperOrientation.ListIndex + 1
End Sub
Private Sub cmbPaperSize_Click()
    With psRS
        .MoveFirst
        .Move Me.cmbPaperSize.ListIndex
        Me.txtPaperSize = ![PSID]
    End With
End Sub
Private Sub cmdBrowseReportFile_Click()
    
    Dim x       As String
    Dim f       As String
    Dim d       As String
    Dim s       As String
    
    x = NullToS(Me.txtRptFolder)
    If Len(x) > 0 Then
        If Right$(x, 1) <> "\" Then x = x & "\"
    End If
    x = x & Me.txtRptName
    
    On Error GoTo CB_END
    
    With Me.CommonDialog1
        .DialogTitle = "Search for Crystal Report"
        .DefaultExt = ".RPT"
        .Filename = x
        .Filter = CreateFilterString( _
                "Crystal Reports", "*.RPT", _
                "All Files", "*.*")
        .ShowOpen
        x = .Filename
        UnpackFilePath x, f, d, s
        Me.txtRptFolder = d
        Me.txtRptName = f & "." & s
    End With
    
CB_END:
    Exit Sub
End Sub
Private Sub cmdCat_Click()
    LoadRptCategory
End Sub
Private Sub cmdRefreshHist_Click()
    If Trim(Me.txtRptID) <> "" Then
        LoadRunHistory CLng(Me.txtRptID)
    End If
End Sub
Private Sub cmdSave_Click()
    If intNullToZero(Me.txtSubCatID) = 0 Then
        MsgBox "Select a category.", vbInformation, GetAppTitle
    Else
        If Len(NullToS(Me.txtRptDesc)) = 0 Then
            MsgBox "A description is required.", vbInformation, GetAppTitle
        Else
            SaveReportItem
        End If
    End If
End Sub
Private Sub cmdTVRefresh_Click(Index As Integer)
    LoadRptTree
End Sub
Private Sub cmdTVCollapse_Click(Index As Integer)
    ExpandAll False
End Sub
Private Sub cmdTVExpand_Click(Index As Integer)
    ExpandAll True
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub lstRptNodes_Click()
    LoadRptTree
End Sub
Private Sub tvReports_Click()
    Dim x           As String
    Dim rNum        As Long
    Dim rID         As Long
    x = Me.tvReports.SelectedItem.Key
    Me.lstJobs.clear
    Me.lblNewOld.Caption = ""
    If Len(x) > 2 Then
        If Right$(x, 2) = "-2" Then
            rNum = CLng(Left$(x, Len(x) - 2))
            With tvRS
                .MoveFirst
                .Move rNum - 1
                rID = ![arpt_id]
            End With
            GetReportByID rID
            LoadJobList rID
            LoadRunHistory rID
        End If
    End If
End Sub
Private Sub tvReports_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "closed"
End Sub
Private Sub tvReports_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "open"
    Node.Sorted = False
End Sub
Private Sub tabStrip_Click()
    ShowFrameByKey Me.tabStrip.SelectedItem.Key
End Sub
Private Sub tabStripJobs_Click()
    ShowJobTabFrame Me.tabStripJobs.SelectedItem.Key
End Sub
Private Sub txtDrive_Change()
    On Error Resume Next
    Me.Dir1.Path = Me.txtDrive
End Sub
Private Sub Dir1_Change()
    Me.File1.Path = Me.Dir1.Path
    Me.lblDirPath = Me.Dir1.Path
End Sub
Private Sub Dir1_Click()
    Me.File1.Path = Me.Dir1.Path
    Me.lblDirPath = Me.Dir1.Path
End Sub
Private Sub File1_Click()
    GetReportInfo
End Sub
Private Sub Form_Load()

    Dim i       As Integer
    Dim j       As Integer
    Dim k       As Integer
    Dim t       As MSComctlLib.Tab
    
    On Error Resume Next
    
    Me.width = c_frmMinWIdth
    Me.height = c_frmMinHeight
    With Me.tabStrip
        .tabs.clear
        
        .tabs.Add 1, "TREEVIEW", "Report Definitions"
        .tabs.Add 2, "FILEVIEW", "Locate Reports"
        .tabs(1).ToolTipText = "Defined Crystal Reports"
        .tabs(2).ToolTipText = "Find a new report or database reference by file location and name"
        
    End With
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Caption = ""
        Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
    Next i
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Caption = ""
        Me.frameTJob(i).BorderStyle = vb6BorderStyleNone
    Next i
                  
    With Me.cmbPaperOrientation
        .clear
        .AddItem "Portrait"
        .AddItem "Landscape"
    End With
    With Me.lstRptNodes
        .clear
        .AddItem "All Nodes"
        .AddItem "Allocated Nodes"
        .ListIndex = 0
    End With
           
    LoadPaperList
    LoadRptCategory
    LoadReports
    LoadRptTree

    ShowFrameByKey "TREEVIEW"
    Me.lblNewOld.Caption = ""
    Me.txtDrive = gJSReportPath
    
    Me.Dir1.Path = Me.txtDrive
    Me.File1.Pattern = "*.rpt"
    
    
End Sub
Private Sub Form_Resize()

    Dim i       As Integer
    Dim w       As Long
            
    On Error Resume Next
    
    
    
    If Me.width < c_frmMinWIdth Then Me.width = c_frmMinWIdth
    If Me.height < c_frmMinHeight Then Me.height = c_frmMinHeight

    With Me.tabStrip
        .width = Me.width - 150
        .height = Me.height - (c_frmBFrameHeight + 300)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).height = .ClientHeight
        Next i
    End With

    With Me.tabStripJobs
        .Top = Me.tabStrip.height + Me.tabStrip.Top + 150
        .height = Me.height - (.Top + 450)
        .Left = 0
        .width = Me.tabStrip.width
        For i = Me.frameTJob.LBound To Me.frameTJob.UBound
            Me.frameTJob(i).Top = .ClientTop
            Me.frameTJob(i).width = .ClientWidth
            Me.frameTJob(i).Left = .ClientLeft
            Me.frameTJob(i).height = .ClientHeight
        Next i
    End With

    With Me.grdRunHist
        .width = Me.frameTJob(0).width - (.Left + 150)
        .height = Me.frameTJob(0).height - (.Top + 300)
        .Top = Me.cmdClearHist.height + Me.cmdClearHist.Top + 50
        .height = Me.frameTJob(1).height - (.Top + 150)
    End With

    With Me.txtDrive
        Me.Dir1.height = Me.frameTabs(0).height - (.Top + .height + 150)
        Me.File1.height = Me.frameTabs(0).height - (Me.File1.Top + 150)
        Me.tvReports.height = Me.frameTabs(0).height - (Me.cmdTVRefresh(0).Top + Me.cmdTVRefresh(0).height + 150)
        Me.lstJobs.height = Me.tvReports.height
        Me.lstJobs.width = Me.frameTabs(0).width - (Me.lstJobs.Left + 50)
        .width = Me.frameTabs(0).width - (.Left + 150)
    End With

    w = (Me.frameTabs(0).width - 300) / 2
    Me.Dir1.width = w
    Me.File1.width = w
    Me.File1.Left = w + 150
    Me.lblDirPath.Left = w + 150
    
End Sub
Public Sub ExpandAll(onOrOff As Boolean)
    Dim i       As Long
    With Me.tvReports
        For i = 1 To .Nodes.count
            .Nodes(i).Expanded = onOrOff
        Next i
    End With
End Sub
Private Sub GetReportInfo()

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim crxReport           As CRAXDRT.Report
    Dim crxApplication      As CRAXDRT.application
    Dim x                   As String
    Dim osp                 As VB6MousePointer
    
    On Error GoTo GRI_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    ClearReportFields
    
    Me.txtRptName = Me.File1
    Me.txtRptFolder = Me.File1.Path
    Set rs = New ADODB.Recordset
    rsSQL = "select * from auto_report_names " & _
        "where arpt_folder='" & Me.txtRptFolder & _
        "' and arpt_filename='" & Me.txtRptName & "'"
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    
    If rs.EOF Then
        Me.lblNewOld.Caption = "New Entry"
        x = Me.txtRptFolder
        If Right$(x, 1) <> "\" Then x = x & "\"
        x = x & Me.txtRptName
        Set crxApplication = New CRAXDRT.application
        Set crxReport = New CRAXDRT.Report
        Set crxReport = crxApplication.OpenReport(x, 1)
        Me.txtRptDesc = crxReport.ReportTitle
        Me.txtPaperOrientation = crxReport.PaperOrientation
        Me.txtPaperSize = crxReport.PaperSize
        Me.txtPaperSource = crxReport.PaperSource
        Me.txtRptID = ""
        Me.txtSubCatID = ""
        Me.cmbArCat = ""
        Me.chkInactive = 0
    Else
        Me.lblNewOld.Caption = "Existing Entry"
        Me.txtRptDesc = rs![arpt_desc]
        Me.txtRptID = rs![arpt_id]
        Me.txtSubCatID = rs![arsubcat_id]
        Me.txtPaperSize = intNullToZero(rs![arpt_papersize])
        Me.txtPaperOrientation = intNullToZero(rs![arpt_paperorientation])
        Me.txtPaperSource = intNullToZero(rs![arpt_papersource])
        If rs![arpt_inactive] Then
            Me.chkInactive = 1
        Else
            Me.chkInactive = 0
        End If
        SetCat
        SetPageOrientation
        SetPaperSize
    End If

GRI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set crxReport = Nothing
    Set crxApplication = Nothing
    Set rs = Nothing
    Exit Sub
GRI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GRI_END
End Sub
Private Sub GetReportByID(rID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim osp             As VB6MousePointer
    
    On Error GoTo GRB_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    ClearReportFields
    
    rsSQL = "select * from auto_report_names where arpt_id=" & rID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            Me.txtRptID = rID
            Me.txtRptDesc = ![arpt_desc]
            Me.txtRptFolder = ![arpt_folder]
            Me.txtRptName = ![arpt_filename]
            Me.txtSubCatID = ![arsubcat_id]
            If ![arpt_inactive] Then
                Me.chkInactive = 1
            Else
                Me.chkInactive = 0
            End If
            Me.txtPaperSize = intNullToZero(![arpt_papersize])
            Me.txtPaperOrientation = intNullToZero(![arpt_paperorientation])
            Me.txtPaperSource = intNullToZero(![arpt_papersource])
            SetCat
            SetPageOrientation
            SetPaperSize
        End If
    End With
    
GRB_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
GRB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GRB_END
End Sub
Private Sub LoadJobList(rID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim x               As String
    Dim osp             As VB6MousePointer
    
    On Error GoTo LJL_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    Me.lstJobs.clear
    
    rsSQL = "select arjobcat_desc, arjob_id, arjob_desc, arjob_disabled" & _
            " from auto_report_jobs inner join " & _
            "auto_report_job_cat on " & _
            "auto_report_jobs.arjobcat_id = " & _
            "auto_report_job_cat.arjobcat_id " & _
            "where arpt_id=" & rID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            x = ![arjobcat_desc] & " - (" & _
                ![arjob_id] & ") " & ![arjob_desc]
            If ![arjob_disabled] = 1 Then x = x & "     (Disabled)"
            Me.lstJobs.AddItem x
            .MoveNext
        Loop
    End With
LJL_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LJL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LJL_END
End Sub
Private Sub ClearReportFields()
    Me.txtRptDesc = ""
    Me.txtRptID = ""
    Me.txtSubCatID = ""
    Me.txtRptFolder = ""
    Me.txtRptName = ""
    Me.cmbArCat = ""
    Me.chkInactive = 0
    Me.lblNewOld.Caption = ""
End Sub
Private Sub SetPageOrientation()
    If Me.txtPaperOrientation = 0 Or Me.txtPaperOrientation = 1 Then
        Me.cmbPaperOrientation.ListIndex = 0
    Else
        Me.cmbPaperOrientation.ListIndex = 1
    End If
End Sub
Private Sub SetPaperSize()
    Dim f       As Boolean
    Dim i       As Long
    With psRS
        .MoveFirst
        f = False
        i = 0
        Do Until f Or .EOF
            If ![PSID] = Me.txtPaperSize Then
                f = True
                Me.cmbPaperSize = ![PSDesc]
                Me.cmbPaperSize.ListIndex = i
            End If
            i = i + 1
            .MoveNext
        Loop
    End With
    If Not f Then Me.cmbPaperSize = "A4"
End Sub
Private Sub ShowFrameByKey(selKey As String)
    
    Dim i       As Integer
    Dim s       As Integer
    Dim e       As Integer
    
    With Me.tabStripJobs.tabs
        .clear
        .Add 1, "REPORT", "Report Info"
        .Add 2, "HISTORY", "History"
    End With
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
      
    s = Me.frameTJob.LBound
    
    Select Case selKey
        Case "TREEVIEW"
            Me.frameTabs(1).Visible = True
            ShowJobTabFrame "REPORT"
            e = Me.frameTJob.LBound
        Case "FILEVIEW"
            Me.frameTabs(0).Visible = True
            ShowJobTabFrame "REPORT"
            e = Me.frameTJob.LBound
    End Select
    
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        If i < s Or i > e Then
            Me.frameTJob(i).Visible = False
        Else
            Me.frameTJob(i).enabled = True
            Me.frameTJob(i).Visible = True
        End If
    Next i
    
End Sub
Private Sub ShowJobTabFrame(selKey As String)
    Dim i           As Integer
    Dim f           As Integer
    Dim t           As Integer
    
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Visible = False
    Next i
    Select Case selKey
        Case "REPORT"
            Me.frameTJob(0).Visible = True
        Case "HISTORY"
            Me.frameTJob(1).Visible = True
    End Select
End Sub
Private Sub LoadRptTree()

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim f               As ADODB.Field
    Dim i               As Integer
    Dim b               As Boolean
    Dim osp             As VB6MousePointer
    
    Dim nNum            As Long
    Dim hdIdx           As Integer
    Dim rhIdx           As Integer
    Dim qtIdx           As Integer
    Dim mNode           As MSComctlLib.Node
    Dim sNode           As MSComctlLib.Node
    Dim lnde            As String
    Dim lsnde           As String
    
    On Error GoTo LRT_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select  cat.arCat_id,cat.arcat_desc," & _
        "subcat.arsubcat_id,subcat.arsubcat_desc," & _
        "IsNull(rpt.arpt_id,0) as arpt_id,rpt.arpt_desc,rpt.arpt_inactive " & _
        "from auto_report_category as cat inner join " & _
        "auto_report_subcategory as subcat on " & _
        "cat.arcat_id=subcat.arcat_id left join " & _
        "auto_report_names as rpt on " & _
        "subcat.arsubcat_id=rpt.arsubcat_id " & _
        "order by cat.arcat_desc,subcat.arsubcat_desc,arpt_desc"

    Me.tvReports.Nodes.clear
    Set rs = New ADODB.Recordset
    Set tvRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LRT_END
        For Each f In .fields
            tvRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        tvRS.Open
        Do Until .EOF
            b = True
            If Me.lstRptNodes.ListIndex = 1 Then
                If intNullToZero(![arpt_id]) = 0 Then b = False
            End If
            If b Then
                tvRS.AddNew
                For Each f In .fields
                    tvRS.fields(f.Name) = f.Value
                Next
                tvRS.Update
            End If
            .MoveNext
        Loop
    End With
    
    With Me.tvReports
        tvRS.MoveFirst
        lnde = "shkjhixyzzy^&867"
        lsnde = lnde
        nNum = 0
        Set mNode = .Nodes.Add(, tvwChild)
        mNode.Text = "Report Definitions"
        mNode.Tag = "0"
        mNode.Image = "closed"
        rhIdx = mNode.Index
        Do Until tvRS.EOF
            nNum = nNum + 1
            If lnde <> tvRS![arcat_desc] Then
                lnde = tvRS![arcat_desc]
                Set mNode = .Nodes.Add(rhIdx, tvwChild)
                mNode.Text = lnde
                mNode.Tag = lnde
                mNode.Key = nNum & "-0"
                mNode.Image = "closed"
                qtIdx = mNode.Index
            End If
            If lsnde <> tvRS![arsubcat_desc] Then
                lsnde = tvRS![arsubcat_desc]
                Set mNode = .Nodes.Add(qtIdx, tvwChild)
                mNode.Text = lsnde
                mNode.Tag = lsnde & "-1"
                mNode.Key = nNum & "-1"
                mNode.Image = "closed"
                hdIdx = mNode.Index
            End If
            Set sNode = .Nodes.Add(hdIdx, tvwChild)
            If tvRS![arpt_id] <> 0 Then
                sNode.Key = nNum & "-2"
                sNode.Text = tvRS![arpt_desc]
                If tvRS![arpt_inactive] Then
                    sNode.Image = "inactive"
                Else
                    sNode.Image = "report"
                End If
            Else
                sNode.Key = nNum & "-Z"
                sNode.Text = "{No items}"
            End If
            tvRS.MoveNext
        Loop
    End With
    
LRT_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRT_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LRT_END
End Sub
Private Sub LoadPaperList()

    Set psRS = New ADODB.Recordset
    With psRS
        .fields.Append "PSID", adInteger, 4, adFldMayBeNull
        .fields.Append "PSDesc", adVarChar, 50, adFldMayBeNull
        .Open
    End With
    Me.cmbPaperSize.clear
    Add2PaperList "Letter", "1"
    Add2PaperList "Letter Small", "2"
    Add2PaperList "Tabloid", "3"
    Add2PaperList "Ledger", "4"
    Add2PaperList "Legal", "5"
    Add2PaperList "Statement", "6"
    Add2PaperList "Executive", "7"
    Add2PaperList "A3", "8"
    Add2PaperList "A4", "9"
    Add2PaperList "A4 Small", "10"
    Add2PaperList "A5", "11"
    Add2PaperList "B4", "12"
    Add2PaperList "B5", "13"
    Add2PaperList "Folio", "14"
    Add2PaperList "Quarto", "15"
    Add2PaperList "10 x 14 in", "16"
    Add2PaperList "11 x 17 in", "17"
    Add2PaperList "Note", "18"
    Add2PaperList "Envelope # 9", "19"
    Add2PaperList "Envelope # 10", "20"
    Add2PaperList "Envelope # 11", "21"
    Add2PaperList "Envelope # 12", "22"
    Add2PaperList "Envelope # 14", "23"
    Add2PaperList "C size sheet", "24"
    Add2PaperList "D size sheet", "25"
    Add2PaperList "E size sheet", "26"
    Add2PaperList "Envelope DL", "27"
    Add2PaperList "Envelope C5", "28"
    Add2PaperList "Envelope C3", "29"
    Add2PaperList "Envelope C4", "30"
    Add2PaperList "Envelope C6", "31"
    Add2PaperList "Envelope C65", "32"
    Add2PaperList "Envelope B4", "33"
    Add2PaperList "Envelope B5", "34"
    Add2PaperList "Envelope B6", "35"
    Add2PaperList "Envelope", "36"
    Add2PaperList "Envelope Monarch", "37"
    Add2PaperList "6 3/4 Envelope", "38"
    Add2PaperList "U.S. Standard Fanfold", "39"
    Add2PaperList "German Standard Fanfold", "40"
    Add2PaperList "German Legal Fanfold", "41"
    Add2PaperList "User-defined", "256"

End Sub
Private Sub Add2PaperList(pDesc As String, pID As String)
    With psRS
        .AddNew
        .fields(0).Value = CLng(pID)
        .fields(1).Value = pDesc
        Me.cmbPaperSize.AddItem pDesc
        .Update
    End With
End Sub
Private Sub cmdClearHist_Click()
    PurgeHistory
End Sub
Private Sub PurgeHistory()

    Dim cmd         As ADODB.Command
    Dim rsSQL       As String
    Dim rTyp        As String
    Dim rKey        As Long
    Dim mResp       As Integer
    Dim i           As Long
    Dim omp         As VB6MousePointer
    
    On Error GoTo PH_ERR
    omp = GetMousePointer
    rsSQL = "usp_AR_PurgeHistoryByRPT"
    rTyp = "R"
    rKey = intNullToZero(Me.txtRptID)
    
    If rKey > 0 Then
        mResp = MsgBox("Clear history?", vbYesNo + vbQuestion + vbDefaultButton1, GetAppTitle)
        If mResp = vbYes Then
            SetMousePointer vb6Hourglass
            Set cmd = SetSQLStoredProc(rsSQL, gJSDB, "@pKey", rKey)
            cmd.Execute i
            LoadRunHistory rKey
        End If
    End If
    
PH_END:
    On Error Resume Next
    SetMousePointer omp
    Set cmd = Nothing
    Exit Sub
PH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo PH_END
End Sub
Private Sub LoadRunHistory(keyID As Long)

    Dim rsSQL               As String
    Dim i                   As Integer
    Dim osp                 As VB6MousePointer
    
    On Error GoTo LRH_ERR
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    Set hstRS = New ADODB.Recordset

    rsSQL = "select arjob_desc as Job, " & _
            "RptApp as ReportApp, " & _
            "arhst_run_date as RunDate, " & _
            "Run_status as RunStatus, " & _
            "RunTime, " & _
            "arhst_run_msg as Messages " & _
            "from vw_AR_ExplodeRunHist " & _
            "where arpt_id=" & keyID & _
            " order by arhst_run_date"
    
    hstRS.Open rsSQL, gJSDB, adOpenDynamic, adLockReadOnly
    Set Me.grdRunHist.DataSource = hstRS

LRH_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
    
LRH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LRH_END
End Sub
Private Sub LoadRptCategory()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LAM_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select  arcat_desc + ' - ' + arsubcat_desc " & _
        "as CatDesc, arsubcat_id " & _
        "from auto_report_category as arc inner join " & _
        "auto_report_subcategory as arsc on " & _
        "arc.arcat_id=arsc.arcat_id " & _
        "Order By arcat_desc , arsubcat_desc"
    
    Set rs = New ADODB.Recordset
    Set catRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbArCat.clear
    With rs
        If Not .EOF Then
            For Each f In .fields
                catRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            catRS.Open
            Do Until .EOF
                catRS.AddNew
                For Each f In .fields
                    catRS.fields(f.Name) = f.Value
                Next
                Me.cmbArCat.AddItem ![CatDesc]
                catRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtRptID) > 0 Then
        SetCat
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
Private Sub SaveReportItem()
    
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    On Error GoTo SRI_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select * from auto_report_names where arpt_id="
    If intNullToZero(Me.txtRptID) = 0 Then
        rsSQL = rsSQL & "-1"
    Else
        rsSQL = rsSQL & Me.txtRptID
    End If
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If intNullToZero(Me.txtRptID) = 0 Then
            .AddNew
        End If
        ![arpt_desc] = Me.txtRptDesc
        ![arpt_folder] = Me.txtRptFolder
        ![arpt_filename] = Me.txtRptName
        ![arsubcat_id] = Me.txtSubCatID
        ![arpt_inactive] = Me.chkInactive
        ![arpt_papersize] = Me.txtPaperSize
        ![arpt_paperorientation] = Me.txtPaperOrientation
        ![arpt_papersource] = Me.txtPaperSource
        .Update
        Me.txtRptID = ![arpt_id]
        Me.lblNewOld.Caption = "Existing Entry"
    End With
    
    LoadReports
    
SRI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SRI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SRI_END
End Sub
Private Sub LoadReports()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LRPT_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select  arpt_id, arpt_desc " & _
        "from auto_report_names " & _
        "Order By arpt_desc"
    
    Set rs = New ADODB.Recordset
    Set rptRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True

    With rs
        If Not .EOF Then
            For Each f In .fields
                rptRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            rptRS.Open
            Do Until .EOF
                rptRS.AddNew
                For Each f In .fields
                    rptRS.fields(f.Name) = f.Value
                Next
                rptRS.Update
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
Private Sub SetCat()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With catRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtSubCatID = ![arsubcat_id] Then
                b = True
                Me.cmbArCat = ![CatDesc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbArCat = ""
End Sub
Private Sub SetCmbCat()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With catRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbArCat = ![CatDesc] Then
                b = True
                Me.txtSubCatID = ![arsubcat_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub

