VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.Form frmARRptDefs 
   Caption         =   "Report Definitions"
   ClientHeight    =   7155
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10335
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   7155
   ScaleWidth      =   10335
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTJob 
      Caption         =   "schedule"
      Height          =   3015
      Index           =   2
      Left            =   5880
      TabIndex        =   63
      Top             =   4320
      Width           =   9255
      Begin VB.Frame frameRunWhen 
         Caption         =   "spec when"
         Height          =   2655
         Index           =   2
         Left            =   3840
         TabIndex        =   64
         Top             =   240
         Width           =   5415
         Begin MSACAL.Calendar Calendar1 
            Height          =   2295
            Left            =   120
            TabIndex        =   65
            Top             =   240
            Width           =   4095
            _Version        =   524288
            _ExtentX        =   7223
            _ExtentY        =   4048
            _StockProps     =   1
            BackColor       =   -2147483633
            Year            =   2003
            Month           =   4
            Day             =   7
            DayLength       =   0
            MonthLength     =   0
            DayFontColor    =   0
            FirstDay        =   1
            GridCellEffect  =   1
            GridFontColor   =   10485760
            GridLinesColor  =   -2147483632
            ShowDateSelectors=   -1  'True
            ShowDays        =   -1  'True
            ShowHorizontalGrid=   -1  'True
            ShowTitle       =   -1  'True
            ShowVerticalGrid=   -1  'True
            TitleFontColor  =   10485760
            ValueIsNull     =   0   'False
            BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Frame frameRunWhen 
         Caption         =   "month"
         Height          =   1935
         Index           =   1
         Left            =   2400
         TabIndex        =   75
         Top             =   480
         Width           =   6495
         Begin VB.ComboBox cmbRunWhen 
            Height          =   315
            Left            =   1080
            TabIndex        =   93
            Top             =   600
            Width           =   1695
         End
         Begin VB.ComboBox cmbRunDay 
            Height          =   315
            Left            =   2880
            TabIndex        =   92
            Top             =   600
            Width           =   1695
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jan"
            Height          =   255
            Index           =   0
            Left            =   1680
            TabIndex        =   91
            Top             =   960
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Feb"
            Height          =   255
            Index           =   1
            Left            =   1680
            TabIndex        =   90
            Top             =   1200
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Mar"
            Height          =   255
            Index           =   2
            Left            =   1680
            TabIndex        =   89
            Top             =   1440
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Apr"
            Height          =   255
            Index           =   3
            Left            =   2640
            TabIndex        =   88
            Top             =   960
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "May"
            Height          =   255
            Index           =   4
            Left            =   2640
            TabIndex        =   87
            Top             =   1200
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jun"
            Height          =   255
            Index           =   5
            Left            =   2640
            TabIndex        =   86
            Top             =   1440
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jul"
            Height          =   255
            Index           =   6
            Left            =   3960
            TabIndex        =   85
            Top             =   960
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Aug"
            Height          =   255
            Index           =   7
            Left            =   3720
            TabIndex        =   84
            Top             =   1200
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Sep"
            Height          =   255
            Index           =   8
            Left            =   3720
            TabIndex        =   83
            Top             =   1440
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Oct"
            Height          =   255
            Index           =   9
            Left            =   4680
            TabIndex        =   82
            Top             =   960
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Nov"
            Height          =   255
            Index           =   10
            Left            =   4680
            TabIndex        =   81
            Top             =   1200
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Dec"
            Height          =   255
            Index           =   11
            Left            =   4680
            TabIndex        =   80
            Top             =   1440
            Width           =   1095
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "All"
            Height          =   255
            Index           =   12
            Left            =   5640
            TabIndex        =   79
            Top             =   1200
            Width           =   735
         End
         Begin VB.OptionButton optRunWhen 
            Caption         =   "Day"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   78
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optRunWhen 
            Caption         =   "The"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   77
            Top             =   600
            Width           =   735
         End
         Begin VB.ComboBox cmbRunOnDay 
            Height          =   315
            Left            =   1080
            TabIndex        =   76
            Text            =   "Combo1"
            Top             =   240
            Width           =   735
         End
         Begin VB.Label lblRunWhen 
            Caption         =   "Of the month(s)"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   94
            Top             =   960
            Width           =   1215
         End
      End
      Begin VB.TextBox txtRunDays 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   1920
         TabIndex        =   101
         TabStop         =   0   'False
         Top             =   120
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbRunHr 
         Height          =   315
         Left            =   1080
         TabIndex        =   100
         Text            =   "Combo1"
         Top             =   1680
         Width           =   615
      End
      Begin VB.ComboBox cmbRunMin 
         Height          =   315
         Left            =   1680
         TabIndex        =   99
         Text            =   "Combo1"
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtRunMth 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   1920
         TabIndex        =   98
         TabStop         =   0   'False
         Top             =   360
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.OptionButton optRunEvery 
         Caption         =   "Day"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   97
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton optRunEvery 
         Caption         =   "Month"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   96
         Top             =   840
         Width           =   1215
      End
      Begin VB.OptionButton optRunEvery 
         Caption         =   "Specify when"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   95
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Frame frameRunWhen 
         Caption         =   "day"
         Height          =   1935
         Index           =   0
         Left            =   2400
         TabIndex        =   66
         Top             =   360
         Width           =   6015
         Begin VB.CheckBox DayOpt 
            Caption         =   "All"
            Height          =   255
            Index           =   7
            Left            =   5160
            TabIndex        =   74
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Sat"
            Height          =   255
            Index           =   6
            Left            =   4560
            TabIndex        =   73
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Fri"
            Height          =   255
            Index           =   5
            Left            =   3840
            TabIndex        =   72
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Thu"
            Height          =   255
            Index           =   4
            Left            =   3120
            TabIndex        =   71
            Top             =   360
            Width           =   735
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Wed"
            Height          =   255
            Index           =   3
            Left            =   2280
            TabIndex        =   70
            Top             =   360
            Width           =   735
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Tue"
            Height          =   255
            Index           =   2
            Left            =   1560
            TabIndex        =   69
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Mon"
            Height          =   255
            Index           =   1
            Left            =   840
            TabIndex        =   68
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Sun"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   67
            Top             =   360
            Width           =   615
         End
      End
      Begin VB.Label Label4 
         Caption         =   "Run Every"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   103
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "After time"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   102
         Top             =   1680
         Width           =   855
      End
   End
   Begin VB.Frame frameTabs 
      BorderStyle     =   0  'None
      Caption         =   "tree view"
      Height          =   3135
      Index           =   1
      Left            =   360
      TabIndex        =   2
      Top             =   240
      Width           =   7815
      Begin VB.CommandButton cmdTVCollapse 
         Caption         =   "Collapse All"
         Height          =   375
         Index           =   0
         Left            =   3120
         TabIndex        =   13
         Top             =   120
         Width           =   1455
      End
      Begin VB.CommandButton cmdTVExpand 
         Caption         =   "Expand All"
         Height          =   375
         Index           =   0
         Left            =   1680
         TabIndex        =   12
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdTVRefresh 
         Caption         =   "Refresh Display"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   120
         Width           =   1335
      End
      Begin VB.ListBox lstJobs 
         ForeColor       =   &H00800000&
         Height          =   2400
         Left            =   4680
         TabIndex        =   10
         Top             =   600
         Width           =   3135
      End
      Begin MSComctlLib.TreeView tvReports 
         Height          =   2415
         Left            =   120
         TabIndex        =   8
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
         TabIndex        =   14
         Top             =   240
         Width           =   2655
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9120
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame frameTabs 
      Caption         =   "job defs"
      Height          =   3135
      Index           =   2
      Left            =   600
      TabIndex        =   32
      Top             =   600
      Width           =   9495
      Begin VB.Frame frameJobdef 
         Caption         =   "Job Definition"
         Height          =   2655
         Left            =   3000
         TabIndex        =   37
         Top             =   240
         Width           =   6975
         Begin VB.ComboBox cmbDatabase 
            Height          =   315
            Left            =   1320
            TabIndex        =   58
            Top             =   2160
            Width           =   3735
         End
         Begin VB.CommandButton cmdJobAdd 
            Caption         =   "Add"
            Height          =   375
            Left            =   6000
            TabIndex        =   56
            Top             =   1200
            Width           =   855
         End
         Begin VB.TextBox txtJobID 
            Height          =   285
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   48
            Top             =   360
            Width           =   855
         End
         Begin VB.TextBox txtJobDesc 
            Height          =   285
            Left            =   1320
            TabIndex        =   47
            Top             =   720
            Width           =   5535
         End
         Begin VB.TextBox txtJobCatID 
            BackColor       =   &H0000FFFF&
            Height          =   285
            Left            =   480
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   1200
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.ComboBox cmbJobCat 
            Height          =   315
            Left            =   1320
            TabIndex        =   45
            Top             =   1080
            Width           =   2655
         End
         Begin VB.CheckBox chkJobDisabled 
            Caption         =   "Disabled?"
            Height          =   255
            Left            =   4320
            TabIndex        =   44
            Top             =   1080
            Width           =   1215
         End
         Begin VB.ComboBox cmbJobRpt 
            Height          =   315
            Left            =   3000
            TabIndex        =   43
            Top             =   360
            Width           =   3855
         End
         Begin VB.TextBox txtJobRptID 
            BackColor       =   &H0000FFFF&
            Height          =   285
            Left            =   120
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   1200
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.ComboBox cmbJobDestType 
            Height          =   315
            Left            =   1320
            TabIndex        =   41
            Top             =   1440
            Width           =   2655
         End
         Begin VB.TextBox txtJobDest 
            Height          =   285
            Left            =   1320
            TabIndex        =   40
            Top             =   1800
            Width           =   3735
         End
         Begin VB.CommandButton cmdBrowseDest 
            Height          =   375
            Left            =   5160
            Picture         =   "frmARRptDefs.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   1680
            Width           =   375
         End
         Begin VB.CommandButton cmdJobSave 
            Caption         =   "Save"
            Height          =   375
            Left            =   6000
            TabIndex        =   38
            Top             =   1680
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Database"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   57
            Top             =   2160
            Width           =   975
         End
         Begin VB.Label Label1 
            Caption         =   "Job ID"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   54
            Top             =   360
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "Description"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   53
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblLabels 
            Caption         =   "Job Category"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   52
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label lblLabels 
            Caption         =   "Report"
            Height          =   255
            Index           =   1
            Left            =   2280
            TabIndex        =   51
            Top             =   360
            Width           =   735
         End
         Begin VB.Label lblLabels 
            Caption         =   "Output to"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   50
            Top             =   1440
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Destination"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   49
            Top             =   1800
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdTVRefresh 
         Caption         =   "Refresh Display"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   36
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdTVExpand 
         Height          =   375
         Index           =   1
         Left            =   1680
         Picture         =   "frmARRptDefs.frx":0102
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Expand all nodes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdTVCollapse 
         Height          =   375
         Index           =   1
         Left            =   2160
         Picture         =   "frmARRptDefs.frx":0634
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Collapse all nodes"
         Top             =   240
         Width           =   375
      End
      Begin MSComctlLib.TreeView tvJobs 
         Height          =   2175
         Left            =   120
         TabIndex        =   33
         Top             =   720
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   3836
         _Version        =   393217
         Indentation     =   529
         LineStyle       =   1
         Style           =   7
         ImageList       =   "imlSmallIcons"
         Appearance      =   1
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "file search"
      Height          =   3255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   7815
      Begin VB.DirListBox Dir1 
         Height          =   2340
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   3495
      End
      Begin VB.FileListBox File1 
         Height          =   2040
         Left            =   3600
         TabIndex        =   4
         Top             =   900
         Width           =   4095
      End
      Begin VB.TextBox txtDrive 
         Height          =   285
         Left            =   2400
         TabIndex        =   3
         Text            =   "Text1"
         Top             =   240
         Width           =   5175
      End
      Begin VB.Label lblDirPath 
         Caption         =   "Reports found"
         Height          =   255
         Left            =   3720
         TabIndex        =   9
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label Label2 
         Caption         =   "Network Share or Path"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   2055
      End
   End
   Begin MSComctlLib.ImageList imlSmallIcons 
      Left            =   8520
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   13
      ImageHeight     =   13
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":0736
            Key             =   "check"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":0A8C
            Key             =   "clock"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":0D1E
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":0E18
            Key             =   "open"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":135A
            Key             =   "document"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmARRptDefs.frx":189C
            Key             =   "report"
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pboxEdit 
      Align           =   2  'Align Bottom
      Height          =   3240
      Left            =   0
      ScaleHeight     =   3180
      ScaleWidth      =   10275
      TabIndex        =   7
      Top             =   3915
      Width           =   10335
      Begin VB.Frame framePBox 
         Caption         =   "field edit"
         Height          =   2415
         Index           =   0
         Left            =   120
         TabIndex        =   15
         Top             =   960
         Width           =   8775
         Begin VB.CommandButton cmdBrowseReportFile 
            Caption         =   "..."
            Height          =   255
            Left            =   6960
            TabIndex        =   104
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdCat 
            Height          =   375
            Left            =   6960
            Style           =   1  'Graphical
            TabIndex        =   25
            ToolTipText     =   "Modify Categories"
            Top             =   1680
            Width           =   495
         End
         Begin VB.CommandButton cmdSubCat 
            Height          =   375
            Left            =   7560
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Modify Sub-Categories"
            Top             =   1680
            Width           =   495
         End
         Begin VB.TextBox txtRptID 
            Height          =   285
            Left            =   2040
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txtRptDesc 
            Height          =   285
            Left            =   2040
            TabIndex        =   22
            Top             =   600
            Width           =   4815
         End
         Begin VB.TextBox txtRptFolder 
            Height          =   285
            Left            =   2040
            TabIndex        =   21
            Top             =   960
            Width           =   4815
         End
         Begin VB.TextBox txtRptName 
            Height          =   285
            Left            =   2040
            TabIndex        =   20
            Top             =   1320
            Width           =   4815
         End
         Begin VB.TextBox txtSubCatID 
            BackColor       =   &H0000FFFF&
            Height          =   285
            Left            =   3120
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   240
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.ComboBox cmbArCat 
            Height          =   315
            Left            =   2040
            TabIndex        =   18
            Top             =   1680
            Width           =   4815
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "Save"
            Height          =   375
            Left            =   6960
            TabIndex        =   17
            Top             =   600
            Width           =   1215
         End
         Begin VB.CheckBox chkInactive 
            Caption         =   "Inactive?"
            Height          =   255
            Left            =   2040
            TabIndex        =   16
            Top             =   2040
            Width           =   1935
         End
         Begin VB.Label Label1 
            Caption         =   "Report ID"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label1 
            Caption         =   "Description"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   30
            Top             =   600
            Width           =   1575
         End
         Begin VB.Label Label1 
            Caption         =   "Folder Path"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   29
            Top             =   960
            Width           =   1575
         End
         Begin VB.Label Label1 
            Caption         =   "File Name"
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   28
            Top             =   1320
            Width           =   1575
         End
         Begin VB.Label lblLabels 
            Caption         =   "Report Category"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   27
            Top             =   1680
            Width           =   1695
         End
         Begin VB.Label lblNewOld 
            Alignment       =   2  'Center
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
            Left            =   3960
            TabIndex        =   26
            Top             =   240
            Width           =   2895
         End
      End
      Begin VB.Frame framePBox 
         Caption         =   "sched"
         Height          =   2295
         Index           =   1
         Left            =   120
         TabIndex        =   55
         Top             =   240
         Width           =   9615
         Begin VB.Frame frameTJob 
            Caption         =   "formula"
            Height          =   2055
            Index           =   1
            Left            =   600
            TabIndex        =   61
            Top             =   -120
            Width           =   6015
            Begin VB.TextBox txtJobFormula 
               ForeColor       =   &H00800000&
               Height          =   1695
               Left            =   120
               MultiLine       =   -1  'True
               ScrollBars      =   3  'Both
               TabIndex        =   62
               Top             =   120
               Width           =   4335
            End
         End
         Begin VB.Frame frameTJob 
            Caption         =   "pars"
            Height          =   1695
            Index           =   0
            Left            =   240
            TabIndex        =   59
            Top             =   120
            Width           =   4935
            Begin MSDataGridLib.DataGrid grdRptPars 
               Height          =   1215
               Left            =   120
               TabIndex        =   60
               Top             =   240
               Width           =   4455
               _ExtentX        =   7858
               _ExtentY        =   2143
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
      End
   End
   Begin MSComctlLib.TabStrip tabStrip 
      Height          =   3855
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   6800
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Locate by File"
            Key             =   "FILEVIEW"
            Object.ToolTipText     =   "Find database reference by file location and name"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tree view"
            Key             =   "TREEVIEW"
            Object.ToolTipText     =   "Defined Crystal Reports"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Job Definitions"
            Key             =   "JOBDEFS"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmARRptDefs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim catRS           As ADODB.Recordset
Dim tvRS            As ADODB.Recordset
Dim jcRS            As ADODB.Recordset
Dim jobRS           As ADODB.Recordset
Dim rptRS           As ADODB.Recordset

Dim crpParRS        As ADODB.Recordset  'Pars from report
Dim jcrpParRS       As ADODB.Recordset  'Defined pars from database

Private Declare Function SQLDataSources Lib "ODBC32.DLL" (ByVal henv&, ByVal fDirection%, ByVal szDSN$, ByVal cbDSNMax%, pcbDSN%, ByVal szDescription$, ByVal cbDescriptionMax%, pcbDescription%) As Integer
Private Declare Function SQLAllocEnv% Lib "ODBC32.DLL" (env&)
Const SQL_SUCCESS As Long = 0
Const SQL_FETCH_NEXT As Long = 1

Private Sub cmbArCat_Click()
    SetCmbCat
End Sub
Private Sub cmbJobRpt_Click()
    SetCmbRpt
    GetCrystalReportProperties CLng(NullToZero(Me.txtJobRptID))
End Sub
Private Sub cmbJobCat_Click()
    SetCmbJobCat
End Sub
Private Sub ShowRunWhen(lIdx As Long)
            
    Dim i           As Integer
    For i = Me.frameRunWhen.LBound To Me.frameRunWhen.UBound
        Me.frameRunWhen(i).Visible = False
    Next i
    Select Case lIdx
        Case 0  'Day
            Me.frameRunWhen(0).Visible = True
        Case 1  'Month
            Me.frameRunWhen(1).Visible = True
        Case 2  'Specify when
            Me.frameRunWhen(2).Visible = True
    End Select
End Sub
Private Sub cmdBrowseDest_Click()
    SetPrinter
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
        .FileName = x
        .Filter = CreateFilterString( _
                "Crystal Reports", "*.RPT", _
                "All Files", "*.*")
        .ShowOpen
        x = .FileName
        UnpackFilePath x, f, d, s
        Me.txtRptFolder = d
        Me.txtRptName = f & "." & s
    End With
    
CB_END:
    Exit Sub
End Sub
Private Sub cmdCat_Click()
    frmAutoRptCategories.Show vbModal, Me
    LoadRptCategory
End Sub

Private Sub cmdJobAdd_Click()
    ClearJobFields
End Sub
Private Sub cmdJobSave_Click()
    SaveJob
End Sub
Private Sub cmdSave_Click()
    If NullToZero(Me.txtSubCatID) = 0 Then
        MsgBox "Select a category.", vbInformation, App.Title
    Else
        If Len(NullToS(Me.txtRptDesc)) = 0 Then
            MsgBox "Description is required", vbInformation, App.Title
        Else
            SaveReportItem
        End If
    End If
End Sub
Private Sub cmdSubCat_Click()
    frmAutoRptSubCat.Show vbModal, Me
    LoadRptCategory
End Sub
Private Sub cmdTVCollapse_Click(Index As Integer)
    ExpandAll Index, False
End Sub
Private Sub cmdTVExpand_Click(Index As Integer)
    ExpandAll Index, True
End Sub
Private Sub cmdTVRefresh_Click(Index As Integer)
    Select Case Index
        Case 0
            LoadRptTree
        Case 1
            LoadJobTree
    End Select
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
    
    On Error Resume Next
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Caption = ""
        Me.frameTabs(i).BorderStyle = 0
    Next i
    For i = Me.framePBox.LBound To Me.framePBox.UBound
        Me.framePBox(i).Caption = ""
        Me.framePBox(i).BorderStyle = 0
    Next i
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Caption = ""
        Me.frameTJob(i).BorderStyle = 0
    Next i
    For i = Me.frameRunWhen.LBound To Me.frameRunWhen.UBound
        Me.frameRunWhen(i).Caption = ""
'        Me.frameRunWhen(i).BorderStyle = 0
    Next i
    
    With Me.cmbJobDestType
        .Clear
        .AddItem "Printer"
        .AddItem "Fax"
        .AddItem "E-Mail"
        .AddItem "Disk"
    End With
    With Me.cmbRunHr
        .Clear
        For i = 0 To 23
            .AddItem Format(i, "00")
        Next i
    End With
    With Me.cmbRunMin
        .Clear
        For i = 0 To 59
            .AddItem Format(i, "00")
        Next i
    End With
    With Me.cmbRunDay
        .Clear
        .AddItem "Sunday"
        .AddItem "Monday"
        .AddItem "Tuesday"
        .AddItem "Wednesday"
        .AddItem "Thursday"
        .AddItem "Friday"
        .AddItem "Saturday"
    End With
    With Me.cmbRunWhen
        .Clear
        .AddItem "First"
        .AddItem "Second"
        .AddItem "Third"
        .AddItem "Fourth"
        .AddItem "Last"
    End With
    With Me.cmbRunOnDay
        .Clear
        For i = 1 To 31
            .AddItem Format(i, "00")
        Next i
        .ListIndex = 0
    End With
    
    LoadRptCategory
    LoadJobCategories
    GetDSNsAndDrivers
    LoadReports
    LoadRptTree
    LoadJobTree
    ShowFrameByKey 0, "TREEVIEW"
    ShowJobTabFrame "PARS"
    Me.optRunEvery(0) = True
    ShowRunWhen 0
    Me.optRunWhen(0) = True
    optRunWhen_Click CInt(0)
    
    Me.lblNewOld.Caption = ""
    
'Test stuff
    Me.txtDrive = "\\HAMDC2\LIVE$"
'    Me.txtDrive = "D:\DATA\APT\Odyssey"
    Me.Dir1.Path = Me.txtDrive
    Me.File1.Pattern = "*.rpt"
    
End Sub
Private Sub LoadRptCategory()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As Integer
    Dim f           As ADODB.Field
    
    On Error GoTo LAM_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    rsSQL = "select  arcat_desc + ' - ' + arsubcat_desc " & _
        "as CatDesc, arsubcat_id " & _
        "from auto_report_category as arc inner join " & _
        "auto_report_subcategory as arsc on " & _
        "arc.arcat_id=arsc.arcat_id " & _
        "Order By arcat_desc , arsubcat_desc"
    
    Set rs = New ADODB.Recordset
    Set catRS = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbArCat.Clear
    With rs
        If Not .EOF Then
            For Each f In .Fields
                catRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            catRS.Open
            Do Until .EOF
                catRS.AddNew
                For Each f In .Fields
                    catRS.Fields(f.Name) = f.Value
                Next
                Me.cmbArCat.AddItem ![CatDesc]
                catRS.Update
                .MoveNext
            Loop
        End If
    End With
    If NullToZero(Me.txtRptID) > 0 Then
        SetCat
    End If
    
LAM_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAM_ERR:
    EHandler Err.Number, Err.Description
    GoTo LAM_END
End Sub
Private Sub GetReportInfo()

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim crxReport           As CRAXDRT.Report
    Dim crxApplication      As CRAXDRT.Application
    Dim x                   As String
    Dim osp                 As Integer
    
    On Error GoTo GRI_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    ClearReportFields
    
    Me.txtRptName = Me.File1
    Me.txtRptFolder = Me.File1.Path
    Set rs = New ADODB.Recordset
    rsSQL = "select * from auto_report_names " & _
        "where arpt_folder='" & Me.txtRptFolder & _
        "' and arpt_filename='" & Me.txtRptName & "'"
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    
    If rs.EOF Then
        Me.lblNewOld.Caption = "New Entry"
        x = Me.txtRptFolder
        If Right$(x, 1) <> "\" Then x = x & "\"
        x = x & Me.txtRptName
        Set crxApplication = New CRAXDRT.Application
        Set crxReport = New CRAXDRT.Report
        Set crxReport = crxApplication.OpenReport(x, 1)
        Me.txtRptDesc = crxReport.ReportTitle
        Me.txtRptID = ""
        Me.txtSubCatID = ""
        Me.cmbArCat = ""
        Me.chkInactive = 0
    Else
        Me.lblNewOld.Caption = "Existing Entry"
        Me.txtRptDesc = rs![arpt_desc]
        Me.txtRptID = rs![arpt_id]
        Me.txtSubCatID = rs![arsubcat_id]
        If rs![arpt_inactive] Then
            Me.chkInactive = 1
        Else
            Me.chkInactive = 0
        End If
        SetCat
    End If

GRI_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set crxReport = Nothing
    Set crxApplication = Nothing
    Set rs = Nothing
    Exit Sub
GRI_ERR:
    EHandler Err.Number, Err.Description
    GoTo GRI_END
End Sub
Private Sub SaveReportItem()
    
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As Integer
    
    On Error GoTo SRI_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    rsSQL = "select * from auto_report_names where arpt_id="
    If NullToZero(Me.txtRptID) = 0 Then
        rsSQL = rsSQL & "-1"
    Else
        rsSQL = rsSQL & Me.txtRptID
    End If
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If NullToZero(Me.txtRptID) = 0 Then
            .AddNew
        End If
        ![arpt_desc] = Me.txtRptDesc
        ![arpt_folder] = Me.txtRptFolder
        ![arpt_filename] = Me.txtRptName
        ![arsubcat_id] = Me.txtSubCatID
        ![arpt_inactive] = Me.chkInactive
        .Update
        Me.txtRptID = ![arpt_id]
        Me.lblNewOld.Caption = "Existing Entry"
    End With
    
SRI_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SRI_ERR:
    EHandler Err.Number, Err.Description
    GoTo SRI_END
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
Private Sub Form_Resize()

    Dim i       As Integer
    Dim w       As Long
            
    On Error Resume Next
    
    If Me.Width < 10335 Then Me.Width = 10335
    If Me.Height < 6510 Then Me.Height = 6510
    
    With Me.framePBox(Me.framePBox.LBound)
        For i = Me.framePBox.LBound + 1 To Me.frameTabs.UBound
            Me.framePBox(i).Top = .Top
            Me.framePBox(i).Left = .Left
            Me.framePBox(i).Width = .Width
            Me.framePBox(i).Height = .Height
        Next i
    End With
    
    With Me.frameRunWhen(0)
        For i = Me.frameRunWhen.LBound + 1 To Me.frameRunWhen.UBound
            Me.frameRunWhen(0).Left = .Left
            Me.frameRunWhen(0).Top = .Top
            Me.frameRunWhen(0).Width = .Width
            Me.frameRunWhen(0).Height = .Height
        Next i
    End With
    With Me.tabStrip(0)
        .Width = Me.pboxEdit.Width
        .Height = Me.Height - (Me.pboxEdit.Height + 450)
        
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).Width = .ClientWidth
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).Height = .ClientHeight
        Next i

    End With
    
    With Me.tabStripJobs
        .Height = Me.pboxEdit.Height - 150
        .Left = 0
        .Width = Me.tabStrip(0).Width
        For i = Me.frameTJob.LBound To Me.frameTJob.UBound
            Me.frameTJob(i).Top = .ClientTop + .Top + Me.pboxEdit.Top
            Me.frameTJob(i).Width = .ClientWidth
            Me.frameTJob(i).Left = .ClientLeft
            Me.frameTJob(i).Height = .ClientHeight
        Next i
    End With
    
    With Me.txtDrive
        Me.Dir1.Height = Me.frameTabs(0).Height - (.Top + .Height + 150)
        Me.File1.Height = Me.frameTabs(0).Height - (Me.File1.Top + 150)
        Me.tvReports.Height = Me.frameTabs(0).Height - (Me.cmdTVRefresh(0).Top + Me.cmdTVRefresh(0).Height + 150)
        Me.lstJobs.Height = Me.tvReports.Height
        Me.lstJobs.Width = Me.frameTabs(0).Width - (Me.lstJobs.Left + 50)
        .Width = Me.frameTabs(0).Width - (.Left + 150)
    End With
    
    w = (Me.frameTabs(0).Width - 300) / 2
    Me.Dir1.Width = w
    Me.File1.Width = w
    Me.File1.Left = w + 150
    Me.lblDirPath.Left = w + 150
End Sub
Private Sub ShowFrameByKey(stripNum As Integer, selKey As String)
    Dim i       As Integer
    
    For i = Me.framePBox.LBound To Me.framePBox.UBound
        Me.framePBox(i).Visible = False
    Next i
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Visible = False
    Next i
    
    Select Case stripNum
        Case 0
            For i = Me.frameTabs.LBound To Me.frameTabs.UBound
                Me.frameTabs(i).Visible = False
            Next i
            Select Case selKey
                Case "TREEVIEW"
                    Me.frameTabs(1).Visible = True
                    Me.framePBox(0).Visible = True
                Case "FILEVIEW"
                    Me.frameTabs(0).Visible = True
                    Me.framePBox(0).Visible = True
                Case "JOBDEFS"
                    Me.frameTabs(2).Visible = True
                    Me.framePBox(1).Visible = True
            End Select
    End Select
End Sub
Private Sub optRunEvery_Click(Index As Integer)
    Dim i           As Long
    If Me.optRunEvery(0) Then i = 0
    If Me.optRunEvery(1) Then i = 1
    If Me.optRunEvery(2) Then i = 2
    ShowRunWhen i
End Sub
Private Sub optRunWhen_Click(Index As Integer)
    Me.cmbRunWhen.Enabled = False
    Me.cmbRunDay.Enabled = False
    Me.cmbRunOnDay.Enabled = False
    If Me.optRunWhen(0) Then
        Me.cmbRunOnDay.Enabled = True
    Else
        Me.cmbRunDay.Enabled = True
        Me.cmbRunWhen.Enabled = True
    End If
End Sub
Private Sub tabStrip_Click(Index As Integer)
    ShowFrameByKey Index, Me.tabStrip(Index).SelectedItem.Key
End Sub
Private Sub LoadRptTree()

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim f               As ADODB.Field
    Dim i               As Integer
    Dim osp             As Integer
    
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
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    rsSQL = "select  cat.arCat_id,cat.arcat_desc," & _
        "subcat.arsubcat_id,subcat.arsubcat_desc," & _
        "isnull(rpt.arpt_id,0) as arpt_id,rpt.arpt_desc " & _
        "from auto_report_category as cat inner join " & _
        "auto_report_subcategory as subcat on " & _
        "cat.arcat_id=subcat.arcat_id left join " & _
        "auto_report_names as rpt on " & _
        "subcat.arsubcat_id=rpt.arsubcat_id " & _
        "order by cat.arcat_desc,subcat.arsubcat_desc,arpt_desc"

    Me.tvReports.Nodes.Clear
    Set rs = New ADODB.Recordset
    Set tvRS = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LRT_END
        For Each f In .Fields
            tvRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        tvRS.Open
        Do Until .EOF
            tvRS.AddNew
            For Each f In .Fields
                tvRS.Fields(f.Name) = f.Value
            Next
            tvRS.Update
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
                sNode.Image = "report"
            Else
                sNode.Key = nNum & "-Z"
                sNode.Text = "{No items}"
            End If
            tvRS.MoveNext
        Loop
    End With
    
LRT_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRT_ERR:
    EHandler Err.Number, Err.Description
    GoTo LRT_END
End Sub
Private Sub tabStripJobs_Click()
    ShowJobTabFrame Me.tabStripJobs.SelectedItem.Key
End Sub
Private Sub ShowJobTabFrame(selKey As String)
    Dim i           As Integer
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Visible = False
    Next i
    Select Case selKey
        Case "PARS"
            Me.frameTJob(0).Visible = True
        Case "FORMULA"
            Me.frameTJob(1).Visible = True
        Case "SCHEDULE"
            Me.frameTJob(2).Visible = True
    End Select
End Sub
Private Sub tvJobs_Click()
    Dim x           As String
    Dim rNum        As Long
    
    ClearJobFields
    
    x = Me.tvJobs.SelectedItem.Key
    If Len(x) > 2 Then
        If Right$(x, 2) = "-2" Then
            rNum = CLng(Left$(x, Len(x) - 2))
            GetJobInfo rNum
        End If
    End If
End Sub
Private Sub tvReports_Click()
    Dim x           As String
    Dim rNum        As Long
    x = Me.tvReports.SelectedItem.Key
    Me.lstJobs.Clear
    Me.lblNewOld.Caption = ""
    If Len(x) > 2 Then
        If Right$(x, 2) = "-2" Then
            rNum = CLng(Left$(x, Len(x) - 2))
            GetReportByID rNum
        End If
    End If
End Sub
Private Sub LoadJobTree()

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim f               As ADODB.Field
    Dim i               As Integer
    Dim osp             As Integer
    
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
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    rsSQL = "select  arj.arjob_id,arj.arjob_desc,arj.arpt_id, " & _
        "arj.arjobcat_id , arjc.arjobcat_desc " & _
        "from auto_report_job_cat as arjc left join " & _
        "auto_report_jobs as arj on arj.arjobcat_id=arjc.arjobcat_id " & _
        "order by arjc.arjobcat_desc,arj.arjob_desc"

    Me.tvJobs.Nodes.Clear
    Set rs = New ADODB.Recordset
    Set jobRS = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LRT_END
        For Each f In .Fields
            jobRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        jobRS.Open
        Do Until .EOF
            jobRS.AddNew
            For Each f In .Fields
                jobRS.Fields(f.Name) = f.Value
            Next
            jobRS.Update
            .MoveNext
        Loop
    End With
    
    With Me.tvJobs
        jobRS.MoveFirst
        lnde = "shkjhixyzzy^&867"
        lsnde = lnde
        nNum = 0
        Set mNode = .Nodes.Add(, tvwChild)
        mNode.Text = "Job Definitions"
        mNode.Tag = "0"
        mNode.Image = "closed"
        rhIdx = mNode.Index
        Do Until jobRS.EOF
            nNum = nNum + 1
            If lnde <> jobRS![arjobcat_desc] Then
                lnde = jobRS![arjobcat_desc]
                Set mNode = .Nodes.Add(rhIdx, tvwChild)
                mNode.Text = lnde
                mNode.Tag = lnde
                mNode.Key = nNum & "-0"
                mNode.Image = "closed"
                qtIdx = mNode.Index
            End If
            Set sNode = .Nodes.Add(qtIdx, tvwChild)
            If NullToZero(jobRS![arjob_id]) <> 0 Then
                sNode.Key = jobRS![arjob_id] & "-2"
                sNode.Text = jobRS![arjob_desc]
                sNode.Image = "clock"
            Else
                sNode.Key = nNum & "-Z"
                sNode.Text = "{No items}"
            End If
            jobRS.MoveNext
        Loop
    End With
    
LRT_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRT_ERR:
    EHandler Err.Number, Err.Description
    GoTo LRT_END
End Sub
Private Sub GetReportByID(rNum As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim rID             As Long
    Dim osp             As Integer
    
    On Error GoTo GRB_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    ClearReportFields
    
    With tvRS
        .MoveFirst
        .Move rNum - 1
        rID = ![arpt_id]
    End With
    
    rsSQL = "select * from auto_report_names where arpt_id=" & rID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            Me.txtRptID = rNum
            Me.txtRptDesc = ![arpt_desc]
            Me.txtRptFolder = ![arpt_folder]
            Me.txtRptName = ![arpt_filename]
            Me.txtSubCatID = ![arsubcat_id]
            Me.chkInactive = ![arpt_inactive]
            SetCat
        End If
    End With
    
GRB_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
GRB_ERR:
    EHandler Err.Number, Err.Description
    GoTo GRB_END
End Sub
Private Sub tvReports_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "closed"
End Sub
Private Sub tvReports_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "open"
    Node.Sorted = False
End Sub
Private Sub tvJobs_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "closed"
End Sub
Private Sub tvJobs_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "open"
    Node.Sorted = False
End Sub
Public Sub ExpandAll(Index As Integer, onOrOff As Boolean)
    Dim i       As Long
    Select Case Index
        Case 0
            With Me.tvReports
                For i = 1 To .Nodes.Count
                    .Nodes(i).Expanded = onOrOff
                Next i
            End With
        Case 1
            With Me.tvJobs
                For i = 1 To .Nodes.Count
                    .Nodes(i).Expanded = onOrOff
                Next i
            End With
    End Select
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
Private Sub SetPrinter()

    On Error GoTo SP_END
    
    With Me.CommonDialog1
        .CancelError = True
        .DialogTitle = "Select Printer Destination"
        .FileName = NullToS(Me.txtJobDest)
        .ShowPrinter
        If Len(Printer.DeviceName) > 0 Then Me.txtJobDest = Printer.DeviceName
    End With
    
SP_END:
    Exit Sub
End Sub
Private Sub LoadReports()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As Integer
    Dim f           As ADODB.Field
    
    On Error GoTo LRPT_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    rsSQL = "select  arpt_id, arpt_desc " & _
        "from auto_report_names " & _
        "Order By arpt_desc"
    
    Set rs = New ADODB.Recordset
    Set rptRS = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbJobRpt.Clear
    With rs
        If Not .EOF Then
            For Each f In .Fields
                rptRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            rptRS.Open
            Do Until .EOF
                rptRS.AddNew
                For Each f In .Fields
                    rptRS.Fields(f.Name) = f.Value
                Next
                Me.cmbJobRpt.AddItem ![arpt_desc]
                rptRS.Update
                .MoveNext
            Loop
        End If
    End With
    If NullToZero(Me.txtJobRptID) > 0 Then
        SetRpt
    End If
    
LRPT_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LRPT_ERR:
    EHandler Err.Number, Err.Description
    GoTo LRPT_END
End Sub
Private Sub SetRpt()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With rptRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtJobRptID = ![arpt_id] Then
                b = True
                Me.cmbJobRpt = ![arpt_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbJobRpt = ""
End Sub
Private Sub SetCmbRpt()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With rptRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbJobRpt = ![arpt_desc] Then
                b = True
                Me.txtJobRptID = ![arpt_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub LoadJobCategories()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As Integer
    Dim f           As ADODB.Field
    
    On Error GoTo LJC_ERR
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    rsSQL = "select  arjobcat_id, arjobcat_desc " & _
        "from auto_report_job_cat " & _
        "Order By arjobcat_desc"
    
    Set rs = New ADODB.Recordset
    Set jcRS = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbJobCat.Clear
    With rs
        If Not .EOF Then
            For Each f In .Fields
                jcRS.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            jcRS.Open
            Do Until .EOF
                jcRS.AddNew
                For Each f In .Fields
                    jcRS.Fields(f.Name) = f.Value
                Next
                Me.cmbJobCat.AddItem ![arjobcat_desc]
                jcRS.Update
                .MoveNext
            Loop
        End If
    End With
    If NullToZero(Me.txtJobCatID) > 0 Then
        SetJobCat
    End If
    
LJC_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LJC_ERR:
    EHandler Err.Number, Err.Description
    GoTo LJC_END
End Sub
Private Sub SetJobCat()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With jcRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtJobCatID = ![arjobcat_id] Then
                b = True
                Me.cmbJobCat = ![arjobcat_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbJobCat = ""
End Sub
Private Sub SetCmbJobCat()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With jcRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbJobCat = ![arjobcat_desc] Then
                b = True
                Me.txtJobCatID = ![arjobcat_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub ClearJobFields()
    Me.txtJobCatID = ""
    Me.txtJobDesc = ""
    Me.txtJobDest = ""
    Me.txtJobID = ""
    Me.txtJobRptID = ""
    Me.chkJobDisabled = 0
    Me.cmbJobCat = ""
    Me.cmbJobRpt = ""
    Me.txtJobFormula = ""
    Me.cmbJobDestType.ListIndex = 0
    Me.cmbDatabase.ListIndex = 0
    Set crpParRS = Nothing
    Set Me.grdRptPars.DataSource = crpParRS
End Sub
Private Sub GetDSNsAndDrivers()
    Dim i As Integer
    Dim sDSNItem As String * 1024
    Dim sDRVItem As String * 1024
    Dim sDSN As String
    Dim sDRV As String
    Dim iDSNLen As Integer
    Dim iDRVLen As Integer
    Dim lHenv As Long         'handle to the environment

    On Error Resume Next
    Me.cmbDatabase.Clear
    Me.cmbDatabase.AddItem "(None)"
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
                Me.cmbDatabase.AddItem sDSN
            End If
        Loop
    End If
    Me.cmbDatabase.ListIndex = 0
End Sub
Private Sub GetCrystalReportProperties(rptID As Long)

    Dim rs                  As ADODB.Recordset
    Dim rsSQL               As String
    Dim rsOpen              As Boolean
    Dim pRS                 As ADODB.Recordset
    Dim pRSOpen             As Boolean
    Dim pRSSQL              As String
    
    Dim crxReport           As CRAXDRT.Report
    Dim crxTables           As CRAXDRT.DatabaseTables
    Dim crxTable            As CRAXDRT.DatabaseTable
    Dim CRXSections         As CRAXDRT.Sections
    Dim CRXSection          As CRAXDRT.Section
    Dim CRXSubreportObj     As CRAXDRT.SubreportObject
    Dim CRXSubreport        As CRAXDRT.Report
    Dim CRXReportObjects    As CRAXDRT.ReportObjects
    Dim ReportObject        As Object
    Dim CRXPFDs             As CRAXDRT.ParameterFieldDefinitions
    Dim CRXPFD              As CRAXDRT.ParameterFieldDefinition
    Dim crxApplication      As CRAXDRT.Application
   
    Dim i                   As Long
    Dim osp                 As Integer
    Dim fNam                As String
    Dim jKey                As Long
    Dim b                   As Boolean
    
    On Error GoTo GCRP_ERR
    osp = Screen.MousePointer
    rsOpen = False
    pRSOpen = False
    Screen.MousePointer = vbHourglass
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from auto_report_names where arpt_id=" & rptID
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    If rs.EOF Then
        MsgBox "Error locating report definition for id = " & rptID, vbInformation, App.Title
        GoTo GCRP_END
    End If
    
    fNam = rs![arpt_folder]
    If Right$(fNam, 1) <> "\" Then fNam = fNam & "\"
    fNam = fNam & rs![arpt_filename]
    
    Set crpParRS = New ADODB.Recordset
    With crpParRS
        .Fields.Append "ParameterFieldName", adVarChar, 255, adFldMayBeNull
        .Fields.Append "Value", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    Set jcrpParRS = New ADODB.Recordset
    With jcrpParRS
        .Fields.Append "ParameterFieldName", adVarChar, 255, adFldMayBeNull
        .Fields.Append "Value", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    
    Set crxApplication = New CRAXDRT.Application
    Set crxReport = New CRAXDRT.Report
    Set crxReport = crxApplication.OpenReport(fNam, 1)

    jKey = CLng(NullToZero(Me.txtJobID))
    If jKey > 0 Then
        Set pRS = New ADODB.Recordset
        pRSSQL = "select * from auto_report_job_pars where arjob_id=" & jKey
        pRS.Open pRSSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
        pRSOpen = True
        With pRS
            Do Until .EOF
                jcrpParRS.AddNew
                jcrpParRS![ParameterFieldName] = ![arjobp_par]
                jcrpParRS![Value] = ![arjobp_value]
                jcrpParRS.Update
                pRS.MoveNext
            Loop
            .Close
            pRSOpen = False
        End With
    End If
    
    With crxReport
        If jKey = 0 Then Me.txtJobFormula = crxReport.RecordSelectionFormula
        For i = 1 To .ParameterFields.Count
            crpParRS.AddNew
            crpParRS.Fields("ParameterFieldName") = .ParameterFields(i).ParameterFieldName
            crpParRS.Fields("Value") = .ParameterFields(i).Value
            If Len(.ParameterFields(i).Value) < 1 Then
                If .ParameterFields(i).IsDefaultValueSet Then crpParRS.Fields("Value") = .ParameterFields(i).GetNthDefaultValue(1)
            End If
            If jKey <> 0 Then
                jcrpParRS.MoveFirst
                b = False
                jcrpParRS.MoveFirst
                Do Until b Or jcrpParRS.EOF
                    If crpParRS.Fields("ParameterFieldName") = jcrpParRS![ParameterFieldName] Then
                        crpParRS![Value] = jcrpParRS![Value]
                        b = True
                    End If
                    jcrpParRS.MoveNext
                Loop
            End If
            crpParRS.Update
        Next i
        crpParRS.MoveFirst
    End With
    
    Set Me.grdRptPars.DataSource = crpParRS

GCRP_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    If pRSOpen Then
        pRSOpen = False
        pRS.Close
    End If
    Set rs = Nothing
    Set pRS = Nothing
    Set crxReport = Nothing
    Set crxApplication = Nothing
    Exit Sub
    
GCRP_ERR:
    EHandler Err.Number, Err.Description
    Resume Next
    GoTo GCRP_END
End Sub
Private Sub SaveJob()

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim jKey                As Long
    Dim osp                 As Integer
    
    On Error GoTo SJ_ERR
    osp = Screen.MousePointer
    rsOpen = False
    
    If NullToZero(Me.txtJobCatID) = 0 Then
        MsgBox "Job category not selected.", vbInformation, App.Title
        GoTo SJ_END
    End If
    If NullToZero(Me.txtJobRptID) = 0 Then
        MsgBox "Report not selected.", vbInformation, App.Title
        GoTo SJ_END
    End If
    If NullToS(Me.txtJobDesc) = "" Then
        MsgBox "Job description not entered.", vbInformation, App.Title
        GoTo SJ_END
    End If
    If NullToS(Me.txtJobDest) = "" Then
        MsgBox "Job destination not entered.", vbInformation, App.Title
        GoTo SJ_END
    End If
    If NullToS(Me.cmbDatabase) = "" Then
        MsgBox "Database not selected.", vbInformation, App.Title
        GoTo SJ_END
    End If
    If NullToS(Me.cmbJobDestType) = "" Then
        MsgBox "Destination type not selected.", vbInformation, App.Title
        GoTo SJ_END
    End If
      
    Screen.MousePointer = vbHourglass
    jKey = CLng(NullToZero(Me.txtJobID))
    rsSQL = "select * from auto_report_jobs where arjob_id="
    If jKey = 0 Then
        rsSQL = rsSQL & "-1"
    Else
        rsSQL = rsSQL & jKey
    End If
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If jKey = 0 Then .AddNew
        ![arjob_desc] = Me.txtJobDesc
        If Me.chkJobDisabled = 0 Then
            ![arjob_disabled] = 0
        Else
            ![arjob_disabled] = 1
        End If
        ![arpt_id] = Me.txtJobRptID
        ![arjob_desttype] = Me.cmbJobDestType.ListIndex
        ![arjob_destination] = Me.txtJobDest
        ![arjob_database] = Me.cmbDatabase
        ![arjobcat_id] = Me.txtJobCatID
        ![arjob_formula] = NullToS(Me.txtJobFormula)
        .Update
        jKey = ![arjob_id]
        Me.txtJobID = jKey
        .Close
        rsOpen = False
    End With
    
    rsSQL = "delete from auto_report_job_pars where arjob_id=" & jKey
    gADOConn.Execute rsSQL
    rsSQL = "select * from  auto_report_job_pars where arjob_id=-1"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With crpParRS
        .MoveFirst
        Do Until .EOF
            rs.AddNew
            rs![arjob_id] = jKey
            rs![arjobp_par] = crpParRS![ParameterFieldName]
            rs![arjobp_value] = crpParRS![Value]
            rs.Update
            .MoveNext
        Loop
    End With
    
SJ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
SJ_ERR:
    EHandler Err.Number, Err.Description
    GoTo SJ_END
End Sub
Private Sub GetJobInfo(jID As Long)

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim osp                 As Integer
    
    On Error GoTo GJI_ERR
    osp = Screen.MousePointer
    rsOpen = False
    
    ClearJobFields
    
    rsSQL = "select * from auto_report_jobs where arjob_id=" & jID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOConn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        If Not .EOF Then
            Me.txtJobDesc = ![arjob_desc]
            Me.chkJobDisabled = ![arjob_disabled]
            Me.txtJobRptID = ![arpt_id]
            Me.cmbJobDestType.ListIndex = ![arjob_desttype]
            Me.txtJobDest = ![arjob_destination]
            Me.cmbDatabase = ![arjob_database]
            Me.txtJobCatID = ![arjobcat_id]
            Me.txtJobID = ![arjob_id]
            Me.txtJobFormula = NullToS(![arjob_formula])
            GetCrystalReportProperties CLng(Me.txtJobRptID)
            SetJobCat
            SetRpt
        End If
    End With
    
GJI_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
GJI_ERR:
    EHandler Err.Number, Err.Description
    GoTo GJI_END
End Sub
Private Sub DayOpt_Click(Index As Integer)
    Dim i       As Integer
    Dim x       As String
    
    x = Space(7)
    x = CStr(Me.txtRunDays)
    If Len(x) < 7 Then
        x = x & Space(7 - Len(x))
    End If
    
    If Index = 7 Then
        If Me.DayOpt(Index) = 1 Then
            x = "YYYYYYY"
            SetDayOpt
            Me.DayOpt(Index) = 0
        End If
    Else
        i = Index + 1
        If Me.DayOpt(Index) = 1 Then
            Mid$(x, i, 1) = "Y"
        Else
            Mid$(x, i, 1) = "N"
        End If
    End If
    Me.txtRunDays = x
    Me.txtRunDays.Refresh
End Sub
Private Sub SetDayOpt()
    Dim i       As Long
    Dim j       As Long
    For i = 1 To 7
        j = i - 1
        If Mid$(Me.txtRunDays, i, 1) = "Y" Then
            Me.DayOpt(j) = 1
        Else
            Me.DayOpt(j).Value = 0
        End If
    Next i
End Sub
