VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAutoRpt 
   Caption         =   "Odyssey Job Scheduler"
   ClientHeight    =   8130
   ClientLeft      =   315
   ClientTop       =   1050
   ClientWidth     =   13020
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAutoRpt.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8130
   ScaleWidth      =   13020
   Begin VB.Frame frameTJob 
      Caption         =   "Job Definition"
      Height          =   4000
      Index           =   0
      Left            =   120
      TabIndex        =   50
      Top             =   3720
      Width           =   12500
      Begin VB.ComboBox cmbJobRpt 
         ForeColor       =   &H00400000&
         Height          =   315
         Left            =   5400
         TabIndex        =   57
         Top             =   720
         Width           =   3135
      End
      Begin VB.CommandButton cmdOutput 
         Caption         =   "Output Destinations"
         Height          =   435
         Left            =   2280
         TabIndex        =   154
         Top             =   2520
         Width           =   2055
      End
      Begin VB.TextBox txtAppID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   720
         TabIndex        =   144
         TabStop         =   0   'False
         Top             =   600
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtPaperSource 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   840
         TabIndex        =   143
         TabStop         =   0   'False
         Top             =   360
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtPaperSize 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   840
         TabIndex        =   142
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtPaperOrientation 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   600
         TabIndex        =   141
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRptName 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   720
         TabIndex        =   140
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRptFolder 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   720
         TabIndex        =   139
         TabStop         =   0   'False
         Top             =   360
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRptDesc 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   600
         TabIndex        =   138
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRptID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   480
         TabIndex        =   137
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbJobApp 
         ForeColor       =   &H00400000&
         Height          =   315
         ItemData        =   "frmAutoRpt.frx":0442
         Left            =   5400
         List            =   "frmAutoRpt.frx":0444
         TabIndex        =   128
         Top             =   720
         Width           =   3135
      End
      Begin VB.ComboBox cmbJobType 
         Height          =   315
         Left            =   2880
         TabIndex        =   126
         Top             =   360
         Width           =   2415
      End
      Begin VB.TextBox txtJobType 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   840
         TabIndex        =   125
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtJobTrigger 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   480
         TabIndex        =   123
         TabStop         =   0   'False
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdJobCopy 
         Caption         =   "Copy"
         Height          =   315
         Left            =   8640
         TabIndex        =   122
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txtSaveFolderDef 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   285
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   121
         Text            =   "savefolder"
         Top             =   1095
         Visible         =   0   'False
         Width           =   4455
      End
      Begin VB.TextBox txtDestSubject 
         Height          =   285
         Left            =   1320
         TabIndex        =   117
         Top             =   1440
         Width           =   7215
      End
      Begin VB.ComboBox cmbOutFormat 
         Height          =   315
         Left            =   1320
         TabIndex        =   115
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox txtJobPriority 
         Height          =   285
         Left            =   1320
         TabIndex        =   113
         Top             =   2520
         Width           =   855
      End
      Begin VB.ComboBox cmbDatabase 
         Height          =   315
         Left            =   1320
         TabIndex        =   64
         Top             =   1800
         Width           =   2655
      End
      Begin VB.CommandButton cmdJobAdd 
         Caption         =   "Add"
         Height          =   315
         Left            =   8640
         TabIndex        =   63
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtJobID 
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   62
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtJobDesc 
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
         TabIndex        =   61
         Top             =   720
         Width           =   3975
      End
      Begin VB.TextBox txtJobCatID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   480
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   1200
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbJobCat 
         Height          =   315
         Left            =   1320
         TabIndex        =   59
         Top             =   1080
         Width           =   2655
      End
      Begin VB.CheckBox chkJobDisabled 
         Alignment       =   1  'Right Justify
         Caption         =   "Disabled?"
         Height          =   255
         Left            =   7440
         TabIndex        =   58
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox txtJobRptID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   120
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   1200
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   315
         Index           =   0
         Left            =   8640
         TabIndex        =   55
         Top             =   960
         Width           =   1095
      End
      Begin VB.CommandButton cmdJobCat 
         Caption         =   "Refresh Job Categories"
         Height          =   375
         Left            =   7560
         TabIndex        =   54
         Top             =   2520
         Width           =   2175
      End
      Begin VB.CommandButton cmdRunJobNow 
         Caption         =   "Run Now"
         Height          =   315
         Left            =   8640
         TabIndex        =   53
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox txtJobPort 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   120
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtJobDriver 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   840
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblLabels 
         Caption         =   "Type"
         Height          =   255
         Index           =   7
         Left            =   2280
         TabIndex        =   127
         Top             =   390
         Width           =   495
      End
      Begin VB.Label lblFaxSubject 
         Caption         =   "Msg Subject"
         Height          =   255
         Left            =   120
         TabIndex        =   118
         Top             =   1455
         Width           =   1095
      End
      Begin VB.Label lblOutFormat 
         Caption         =   "File Format"
         Height          =   255
         Left            =   120
         TabIndex        =   116
         Top             =   2190
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Job Priority"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   114
         Top             =   2535
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Database"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   69
         Top             =   1830
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Job ID"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   68
         Top             =   375
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Description"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   67
         Top             =   735
         Width           =   975
      End
      Begin VB.Label lblLabels 
         Caption         =   "Job Category"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   66
         Top             =   1110
         Width           =   1095
      End
      Begin VB.Label lblRptApp 
         Caption         =   "Report"
         Height          =   255
         Left            =   5400
         TabIndex        =   65
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "9 Notes"
      Height          =   4000
      Index           =   9
      Left            =   120
      TabIndex        =   151
      Top             =   3720
      Width           =   12500
      Begin VB.TextBox txtNotes 
         Height          =   1935
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   153
         Top             =   240
         Width           =   7215
      End
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   9
         Left            =   7440
         TabIndex        =   152
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "app history"
      Height          =   4000
      Index           =   7
      Left            =   120
      TabIndex        =   129
      Top             =   3720
      Width           =   12500
      Begin VB.ListBox lstAppHist 
         Height          =   1620
         Left            =   120
         TabIndex        =   132
         Top             =   720
         Width           =   2415
      End
      Begin VB.TextBox txtAppHist 
         Height          =   2175
         Left            =   2640
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   133
         Text            =   "frmAutoRpt.frx":0446
         Top             =   240
         Width           =   6015
      End
      Begin VB.CommandButton cmdClearAppHist 
         Caption         =   "Clear"
         Height          =   375
         Left            =   120
         TabIndex        =   131
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefreshAppHist 
         Caption         =   "Refresh"
         Height          =   375
         Left            =   1560
         TabIndex        =   130
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "8 subrpt"
      Height          =   4000
      Index           =   8
      Left            =   120
      TabIndex        =   145
      Top             =   3720
      Width           =   12500
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   8
         Left            =   7440
         TabIndex        =   150
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton cmdCopyMain 
         Caption         =   "Copy main selection Formula"
         Height          =   375
         Left            =   4560
         TabIndex        =   149
         Top             =   120
         Width           =   2415
      End
      Begin VB.TextBox txtSubSel 
         ForeColor       =   &H00008000&
         Height          =   1455
         Index           =   0
         Left            =   3000
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   148
         Top             =   600
         Width           =   5295
      End
      Begin VB.ListBox lstSubReport 
         Height          =   1425
         Left            =   120
         TabIndex        =   146
         Top             =   600
         Width           =   2775
      End
      Begin VB.Label lblLabels 
         Caption         =   "Sub Report Name"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   147
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "schedule"
      ForeColor       =   &H80000011&
      Height          =   4000
      Index           =   4
      Left            =   120
      TabIndex        =   6
      Top             =   3720
      Width           =   12500
      Begin VB.Frame frameRunWhen 
         Caption         =   "month"
         Height          =   2295
         Index           =   1
         Left            =   2760
         TabIndex        =   8
         Top             =   240
         Width           =   6495
         Begin VB.CommandButton cmdJobSave 
            Caption         =   "Save"
            Height          =   375
            Index           =   4
            Left            =   5160
            TabIndex        =   81
            Top             =   240
            Width           =   855
         End
         Begin VB.ComboBox cmbRunOnDay 
            Height          =   315
            Left            =   1200
            TabIndex        =   26
            Text            =   "Combo1"
            Top             =   360
            Width           =   735
         End
         Begin VB.OptionButton optRunWhen 
            Caption         =   "The"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   25
            Top             =   720
            Width           =   735
         End
         Begin VB.OptionButton optRunWhen 
            Caption         =   "Day"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   24
            Top             =   360
            Width           =   735
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "All"
            Height          =   255
            Index           =   12
            Left            =   720
            TabIndex        =   23
            Top             =   1440
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Dec"
            Height          =   255
            Index           =   11
            Left            =   5040
            TabIndex        =   22
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Nov"
            Height          =   255
            Index           =   10
            Left            =   5040
            TabIndex        =   21
            Top             =   1320
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Oct"
            Height          =   255
            Index           =   9
            Left            =   5040
            TabIndex        =   20
            Top             =   1080
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Sep"
            Height          =   255
            Index           =   8
            Left            =   3960
            TabIndex        =   19
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Aug"
            Height          =   255
            Index           =   7
            Left            =   3960
            TabIndex        =   18
            Top             =   1320
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jul"
            Height          =   255
            Index           =   6
            Left            =   3960
            TabIndex        =   17
            Top             =   1080
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jun"
            Height          =   255
            Index           =   5
            Left            =   2880
            TabIndex        =   16
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "May"
            Height          =   255
            Index           =   4
            Left            =   2880
            TabIndex        =   15
            Top             =   1320
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Apr"
            Height          =   255
            Index           =   3
            Left            =   2880
            TabIndex        =   14
            Top             =   1080
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Mar"
            Height          =   255
            Index           =   2
            Left            =   1800
            TabIndex        =   13
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Feb"
            Height          =   255
            Index           =   1
            Left            =   1800
            TabIndex        =   12
            Top             =   1320
            Width           =   855
         End
         Begin VB.CheckBox chkRunMonth 
            Caption         =   "Jan"
            Height          =   255
            Index           =   0
            Left            =   1800
            TabIndex        =   11
            Top             =   1080
            Width           =   855
         End
         Begin VB.ComboBox cmbRunDay 
            Height          =   315
            Left            =   3000
            TabIndex        =   10
            Top             =   720
            Width           =   1695
         End
         Begin VB.ComboBox cmbRunWhen 
            Height          =   315
            Left            =   1200
            TabIndex        =   9
            Top             =   720
            Width           =   1695
         End
         Begin VB.Label lblRunWhen 
            Caption         =   "Of the month(s)"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   27
            Top             =   1080
            Width           =   1215
         End
      End
      Begin VB.TextBox txtQueueID 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   3000
         TabIndex        =   136
         TabStop         =   0   'False
         Top             =   2640
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cmbQueue 
         Height          =   315
         Left            =   120
         TabIndex        =   134
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtClock 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   101
         Text            =   "00:00:00"
         Top             =   2400
         Width           =   855
      End
      Begin VB.Frame frameRunWhen 
         Caption         =   "spec when"
         Height          =   2175
         Index           =   2
         Left            =   2760
         TabIndex        =   7
         Top             =   240
         Width           =   5895
         Begin VB.CommandButton cmdJobSave 
            Caption         =   "Save"
            Height          =   375
            Index           =   6
            Left            =   4440
            TabIndex        =   83
            Top             =   360
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpRunAtDate 
            Height          =   375
            Left            =   2160
            TabIndex        =   45
            Top             =   1080
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   661
            _Version        =   393216
            Format          =   80019456
            CurrentDate     =   37718
         End
         Begin VB.Label Label4 
            Caption         =   "Select a specific day to run this job"
            Height          =   375
            Index           =   5
            Left            =   240
            TabIndex        =   44
            Top             =   600
            Width           =   2895
         End
      End
      Begin VB.Frame frameRunWhen 
         Caption         =   "day"
         Height          =   2295
         Index           =   0
         Left            =   2640
         TabIndex        =   30
         Top             =   120
         Width           =   6495
         Begin VB.CommandButton cmdJobSave 
            Caption         =   "Save"
            Height          =   375
            Index           =   5
            Left            =   5400
            TabIndex        =   82
            Top             =   240
            Width           =   855
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Sun"
            Height          =   255
            Index           =   0
            Left            =   3000
            TabIndex        =   38
            Top             =   360
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Mon"
            Height          =   255
            Index           =   1
            Left            =   3000
            TabIndex        =   37
            Top             =   600
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Tue"
            Height          =   255
            Index           =   2
            Left            =   3000
            TabIndex        =   36
            Top             =   840
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Wed"
            Height          =   255
            Index           =   3
            Left            =   3000
            TabIndex        =   35
            Top             =   1080
            Width           =   735
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Thu"
            Height          =   255
            Index           =   4
            Left            =   3000
            TabIndex        =   34
            Top             =   1320
            Width           =   735
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Fri"
            Height          =   255
            Index           =   5
            Left            =   3000
            TabIndex        =   33
            Top             =   1560
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "Sat"
            Height          =   255
            Index           =   6
            Left            =   3000
            TabIndex        =   32
            Top             =   1800
            Width           =   615
         End
         Begin VB.CheckBox DayOpt 
            Caption         =   "All"
            Height          =   255
            Index           =   7
            Left            =   4320
            TabIndex        =   31
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label4 
            Caption         =   "Specific days of the week to run this job"
            Height          =   495
            Index           =   4
            Left            =   360
            TabIndex        =   43
            Top             =   360
            Width           =   2175
         End
      End
      Begin VB.Frame frameRunEvery 
         Caption         =   "Run Every"
         Height          =   1095
         Left            =   120
         TabIndex        =   46
         Top             =   120
         Width           =   2415
         Begin VB.OptionButton optRunEvery 
            Caption         =   "Day"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   49
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optRunEvery 
            Caption         =   "Month"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   48
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optRunEvery 
            Caption         =   "Specify when"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   47
            Top             =   600
            Width           =   1455
         End
      End
      Begin VB.TextBox txtRunMth 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   2400
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   360
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtRunDays 
         BackColor       =   &H0000FFFF&
         Height          =   285
         Left            =   2400
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   120
         Visible         =   0   'False
         Width           =   375
      End
      Begin MSComCtl2.DTPicker dtpNotBefore 
         Height          =   330
         Left            =   1200
         TabIndex        =   95
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   582
         _Version        =   393216
         Format          =   80019457
         CurrentDate     =   37718
      End
      Begin MSComCtl2.DTPicker dtpNotAfter 
         Height          =   330
         Left            =   1200
         TabIndex        =   96
         Top             =   1680
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   582
         _Version        =   393216
         Format          =   80019457
         CurrentDate     =   37718
      End
      Begin MSComCtl2.DTPicker dtpRunTime 
         Height          =   330
         Index           =   0
         Left            =   1200
         TabIndex        =   100
         Top             =   2040
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   582
         _Version        =   393216
         Format          =   80019458
         CurrentDate     =   37725
      End
      Begin VB.Label Label1 
         Caption         =   "Batch Queue"
         Height          =   255
         Index           =   26
         Left            =   120
         TabIndex        =   135
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Not After"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   99
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Not Before"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   98
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "After time"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   97
         Top             =   2040
         Width           =   855
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "job defs"
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12975
      Begin VB.TextBox txtDispJob 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   1815
         Left            =   7320
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   73
         Text            =   "frmAutoRpt.frx":044C
         Top             =   1200
         Width           =   5535
      End
      Begin VB.ListBox lstJobOrder 
         ForeColor       =   &H00800000&
         Height          =   840
         Left            =   8400
         TabIndex        =   70
         Top             =   240
         Width           =   4455
      End
      Begin VB.CommandButton cmdTVCollapse 
         Height          =   375
         Index           =   1
         Left            =   7800
         Picture         =   "frmAutoRpt.frx":0452
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Collapse all nodes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdTVExpand 
         Height          =   375
         Index           =   1
         Left            =   7320
         Picture         =   "frmAutoRpt.frx":0554
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Expand all nodes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdTVRefresh 
         Height          =   375
         Index           =   1
         Left            =   7320
         Picture         =   "frmAutoRpt.frx":0A86
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Refresh tree"
         Top             =   720
         Width           =   375
      End
      Begin MSComctlLib.TreeView tvJobs 
         Height          =   2775
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   4895
         _Version        =   393217
         Indentation     =   529
         LineStyle       =   1
         Style           =   7
         ImageList       =   "imlSmallIcons"
         Appearance      =   1
      End
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   3480
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10200
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":0BD0
            Key             =   "check"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":0F26
            Key             =   "clock2"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":11B8
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":12B2
            Key             =   "open"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":17F4
            Key             =   "document"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":1D36
            Key             =   "reportnote"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":2188
            Key             =   "clock"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":2322
            Key             =   "disabled"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":27B4
            Key             =   "inactive"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":2C06
            Key             =   "enabled"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAutoRpt.frx":3098
            Key             =   "report"
         EndProperty
      EndProperty
   End
   Begin VB.Frame frameTJob 
      Caption         =   "history"
      Height          =   4000
      Index           =   6
      Left            =   120
      TabIndex        =   76
      Top             =   3720
      Width           =   12500
      Begin VB.CommandButton cmdRefreshHist 
         Caption         =   "Refresh"
         Height          =   375
         Left            =   1680
         TabIndex        =   120
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdClearHist 
         Caption         =   "Clear History"
         Height          =   375
         Left            =   120
         TabIndex        =   119
         Top             =   240
         Width           =   1455
      End
      Begin MSDataGridLib.DataGrid grdRunHist 
         Height          =   3000
         Left            =   120
         TabIndex        =   77
         Top             =   720
         Width           =   12300
         _ExtentX        =   21696
         _ExtentY        =   5292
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
   Begin VB.Frame frameTJob 
      Caption         =   "pars"
      Height          =   4000
      Index           =   1
      Left            =   120
      TabIndex        =   41
      Top             =   3720
      Width           =   12500
      Begin VB.CommandButton cmdTestFunc 
         Caption         =   "Test In-built functions"
         Height          =   375
         Left            =   5760
         TabIndex        =   104
         Top             =   120
         Width           =   1935
      End
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   1
         Left            =   7920
         TabIndex        =   78
         Top             =   120
         Width           =   855
      End
      Begin MSDataGridLib.DataGrid grdRptPars 
         Height          =   3000
         Left            =   120
         TabIndex        =   42
         Top             =   600
         Width           =   12300
         _ExtentX        =   21696
         _ExtentY        =   5292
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
   Begin VB.Frame frameTJob 
      Caption         =   "formula"
      Height          =   4000
      Index           =   2
      Left            =   120
      TabIndex        =   39
      Top             =   3720
      Width           =   12500
      Begin VB.CommandButton cmdTestFormulaF 
         Caption         =   "Test in-built formula functions"
         Height          =   375
         Left            =   4680
         TabIndex        =   124
         Top             =   120
         Width           =   2535
      End
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   2
         Left            =   7440
         TabIndex        =   79
         Top             =   120
         Width           =   855
      End
      Begin VB.ListBox lstFormulaFields 
         Height          =   2985
         Left            =   240
         TabIndex        =   74
         Top             =   600
         Width           =   3500
      End
      Begin VB.TextBox txtJobFormula 
         ForeColor       =   &H00800000&
         Height          =   3000
         Left            =   4000
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   40
         Top             =   600
         Width           =   8000
      End
      Begin VB.Label Label1 
         Caption         =   "Formula Fields"
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   75
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.Frame frameTJob 
      Caption         =   "sort"
      Height          =   4000
      Index           =   3
      Left            =   120
      TabIndex        =   71
      Top             =   3720
      Width           =   12500
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   3
         Left            =   7920
         TabIndex        =   80
         Top             =   120
         Width           =   855
      End
      Begin MSDataGridLib.DataGrid grdSrtPars 
         Height          =   3000
         Left            =   120
         TabIndex        =   72
         Top             =   720
         Width           =   12300
         _ExtentX        =   21696
         _ExtentY        =   5292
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
   Begin VB.Frame frameTJob 
      Caption         =   "advanced"
      Height          =   4000
      Index           =   5
      Left            =   120
      TabIndex        =   84
      Top             =   3720
      Width           =   12500
      Begin VB.ComboBox cmbEmailType 
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   110
         Text            =   "Combo1"
         Top             =   2400
         Width           =   1575
      End
      Begin VB.ComboBox cmbEmailType 
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   109
         Text            =   "Combo1"
         Top             =   2040
         Width           =   1575
      End
      Begin VB.TextBox txtEmailTo 
         Height          =   285
         Index           =   1
         Left            =   3120
         TabIndex        =   107
         Top             =   2400
         Width           =   3855
      End
      Begin VB.TextBox txtEmailTo 
         Height          =   285
         Index           =   0
         Left            =   3120
         TabIndex        =   105
         Top             =   2040
         Width           =   3855
      End
      Begin VB.CommandButton cmdJobSave 
         Caption         =   "Save"
         Height          =   375
         Index           =   7
         Left            =   7560
         TabIndex        =   92
         Top             =   240
         Width           =   855
      End
      Begin VB.Frame frameReSubmit 
         Caption         =   "Re-submit timings"
         Height          =   1095
         Left            =   2040
         TabIndex        =   88
         Top             =   120
         Width           =   5295
         Begin VB.ListBox lstRunMin 
            Height          =   255
            Index           =   0
            Left            =   4320
            TabIndex        =   103
            Top             =   600
            Width           =   615
         End
         Begin VB.ListBox lstRunHr 
            Height          =   255
            Index           =   0
            Left            =   3720
            TabIndex        =   102
            Top             =   600
            Width           =   615
         End
         Begin MSComCtl2.DTPicker dtpRunTime 
            Height          =   330
            Index           =   1
            Left            =   2040
            TabIndex        =   93
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   582
            _Version        =   393216
            Format          =   80019458
            CurrentDate     =   37725
         End
         Begin MSComCtl2.DTPicker dtpRunTime 
            Height          =   330
            Index           =   2
            Left            =   2040
            TabIndex        =   94
            Top             =   600
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   582
            _Version        =   393216
            Format          =   80019458
            CurrentDate     =   37725
         End
         Begin VB.Label lblRST 
            Caption         =   "Timer Interval"
            Height          =   255
            Index           =   3
            Left            =   3720
            TabIndex        =   91
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label lblRST 
            Caption         =   "Don't start after"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   90
            Top             =   600
            Width           =   1575
         End
         Begin VB.Label lblRST 
            Caption         =   "Don't start before"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   89
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame frameJobType 
         Caption         =   "Job Type"
         Height          =   1095
         Left            =   120
         TabIndex        =   85
         Top             =   120
         Width           =   1815
         Begin VB.OptionButton optJobType 
            Caption         =   "Re-Submit"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   87
            Top             =   600
            Width           =   1215
         End
         Begin VB.OptionButton optJobType 
            Caption         =   "Standard"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   86
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   120
         X2              =   7320
         Y1              =   1440
         Y2              =   1440
      End
      Begin VB.Label Label5 
         Caption         =   "Send When"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   112
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label5 
         Caption         =   "When the job completes, you can send  two confirmation status messages:"
         Height          =   255
         Index           =   3
         Left            =   1560
         TabIndex        =   111
         Top             =   1680
         Width           =   5655
      End
      Begin VB.Label Label5 
         Caption         =   "Email addr (2)"
         Height          =   255
         Index           =   2
         Left            =   1800
         TabIndex        =   108
         Top             =   2400
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Email addr (1)"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   106
         Top             =   2040
         Width           =   1215
      End
   End
   Begin MSComctlLib.TabStrip tabStripJobs 
      Height          =   4815
      Left            =   0
      TabIndex        =   5
      Top             =   3240
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   8493
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Job Definition"
            Key             =   "JOBDEF"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Menu menMdel 
      Caption         =   "mdelPopUp"
      Visible         =   0   'False
      Begin VB.Menu mdelOpt 
         Caption         =   "mdelPopUp"
         Index           =   0
      End
   End
   Begin VB.Menu menFunct 
      Caption         =   "Functions"
      Visible         =   0   'False
      Begin VB.Menu menFunctRpt 
         Caption         =   "Report Parameter Functions"
         Begin VB.Menu menFunct1 
            Caption         =   "arg_date(getdate())"
         End
         Begin VB.Menu menFunct2 
            Caption         =   "arg_date(dateadd,getdate(),1)"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
         Begin VB.Menu menFunct20 
            Caption         =   "arg_date(dateadd,getdate(),d,1)"
         End
         Begin VB.Menu menFunct21 
            Caption         =   "arg_date(fdm,getdate(),0)"
         End
         Begin VB.Menu menFunct22 
            Caption         =   "arg_date(ldm,getdate(),0)"
         End
         Begin VB.Menu menFunct23 
            Caption         =   "arg_date(ytds,getdate(),-1,7)"
         End
         Begin VB.Menu menFunct24 
            Caption         =   "arg_date(ytde,getdate(),-1,7)"
         End
         Begin VB.Menu menFunct3 
            Caption         =   "arg_user()"
         End
      End
      Begin VB.Menu menFunctFile 
         Caption         =   "File name Functions"
         Begin VB.Menu menFunct4 
            Caption         =   "arg_file(folderPath,reportName,JobSeq(),suffix)"
         End
         Begin VB.Menu menFunct5 
            Caption         =   "arg_file(folderPath,reportName,JobID(),suffix)"
         End
         Begin VB.Menu menFunct6 
            Caption         =   "arg_file(folderPath,reportName,GETTIME(),suffix)"
         End
         Begin VB.Menu menFunct7 
            Caption         =   "arg_file(folderPath,reportName,YYYYMMDD(),suffix)"
         End
      End
   End
End
Attribute VB_Name = "frmAutoRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1582      2013-06-04  Add function to highlight notes tab whenever notes available.
' dc-mod #1629      2013-08-05  Increase the width of the report dropdown
' dc-mod APP-2433   2015-05-27  Job Scheduler - allow access for non ICT users for Temp Copy functions (gSecureCode)
' dc-mod APP-2971   2015-07-21  Enable Scroll bar in Job Scheduler for View access
' KT-mod APP-4309   2017-10-04  Widen Fields for Job Destination Enquiry and Job Scheduler to Disk

Option Explicit

Dim catRS           As ADODB.Recordset  'report categories
Dim tvRS            As ADODB.Recordset  'tree view recordset to match control
Dim jcRS            As ADODB.Recordset  'job categories
Dim jobRS           As ADODB.Recordset  'jobs recordset to match control
Dim jobTypeRS       As ADODB.Recordset  'job types
Dim appRS           As ADODB.Recordset  'applications
Dim rptRS           As ADODB.Recordset  'defined reports
Dim qRS             As ADODB.Recordset  'Batch queues
Dim rptAppRs        As ADODB.Recordset  'defined apps
Dim psRS            As ADODB.Recordset  'Paper sizes
Dim hstRS           As ADODB.Recordset  'Run history
Dim dlvRS           As ADODB.Recordset  'Delivery points
Dim crpParRS        As ADODB.Recordset  'Pars from report
Dim jcrpParRS       As ADODB.Recordset  'Defined pars from database
Dim sParRS          As ADODB.Recordset  'Sort pars from report
Dim jsParRS         As ADODB.Recordset  'Defined sort pars from db

Dim pMenVal         As String           'Value from pop-up menu

' APP-2433
Dim bJobScheduler   As Boolean
Dim bJobTempEdit    As Boolean
Dim prevTabIndex    As Integer
' END

Const c_frmMinWIdth     As Long = 13260 'Min form width
Const c_frmMinHeight    As Long = 8700  'and height
Const c_frmBFrameHeight As Long = 4000  'Height of bottom tab frame

Private Declare Function SQLDataSources Lib "ODBC32.DLL" (ByVal henv&, ByVal fDirection%, ByVal szDSN$, ByVal cbDSNMax%, pcbDSN%, ByVal szDescription$, ByVal cbDescriptionMax%, pcbDescription%) As Integer
Private Declare Function SQLAllocEnv% Lib "ODBC32.DLL" (env&)
Const SQL_SUCCESS As Long = 0
Const SQL_FETCH_NEXT As Long = 1


Private Sub chkRunMonth_Click(Index As Integer)
    Dim i       As Integer
    Dim v       As Integer
    Dim a       As Integer
    Dim tmpM    As String * 12
    Dim x       As String
    
    v = Me.chkRunMonth(Index)
    If Index = Me.chkRunMonth.UBound Then
        For i = Me.chkRunMonth.LBound To Me.chkRunMonth.UBound - 1
            Me.chkRunMonth(i) = v
        Next i
    Else
        a = v
        i = Me.chkRunMonth.LBound
        Do Until a <> v Or (i > Me.chkRunMonth.UBound - 2)
            If i <> Index Then a = Me.chkRunMonth(i)
            i = i + 1
        Loop
    End If
    tmpM = Space(12)
    x = ""
    For i = Me.chkRunMonth.LBound To Me.chkRunMonth.UBound - 1
        If Me.chkRunMonth(i) = 1 Then
            x = x & "Y"
        Else
            x = x & "N"
        End If
    Next i
    Me.txtRunMth = x
End Sub

Private Sub cmbJobApp_Click()
    SetCmbApp
End Sub
Private Sub cmbJobDestType_Click()
    EnableDestFields
End Sub
Private Sub EnableDestFields()
'    Dim i   As Integer
'
'    Me.lblOutFormat.Visible = False
'    Me.cmbOutFormat.Visible = False
'    Me.lblFaxSubject.enabled = False
'    Me.txtDestSubject.enabled = False
'
'    Select Case Me.cmbJobDestType.ListIndex
'        Case 0
'            Me.lblDestination.Caption = "Printer"
'            Me.txtJobDest(0).Visible = True
'        Case 1
'            Me.lblDestination.Caption = "Fax"
'            Me.txtJobDest(1).enabled = True
'            Me.txtJobDest(1).Visible = True
'            Me.lblFaxSubject.enabled = True
'            Me.txtDestSubject.enabled = True
'            Me.cmbOutFormat.Visible = True
'            Me.lblOutFormat.Visible = True
'        Case 2
'            Me.lblDestination.Caption = "E-Mail"
'            Me.txtJobDest(2).enabled = True
'            Me.txtJobDest(2).Visible = True
'            Me.lblFaxSubject.enabled = True
'            Me.txtDestSubject.enabled = True
'            Me.cmbOutFormat.Visible = True
'            Me.lblOutFormat.Visible = True
'        Case 3
'            Me.lblDestination.Caption = "File and path"
'            Me.txtJobDest(3).enabled = True
'            Me.txtJobDest(3).Visible = True
'            Me.cmbOutFormat.Visible = True
'            Me.lblOutFormat.Visible = True
'        Case 4
'            Me.lblDestination.Caption = "File and path"
'            Me.txtJobDest(3).enabled = True
'            Me.txtJobDest(3).Visible = True
'            Me.cmbOutFormat.Visible = True
'            Me.lblOutFormat.Visible = True
'            Me.lblFaxSubject.enabled = True
'            Me.txtDestSubject.enabled = True
'            LoadDeliveryPoints
'    End Select
    
End Sub
Private Sub cmbJobRpt_Click()
    SetCmbRpt
    GetCrystalReportProperties intNullToZero(Me.txtJobRptID)
    GetReportByID intNullToZero(Me.txtJobRptID)
End Sub
Private Sub cmbJobCat_Click()
    SetCmbJobCat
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
Private Sub cmbJobType_Click()
    SetCmbJobType
    If Me.cmbJobType.ListIndex = 0 Then
        Me.lblRptApp = "Report"
        SetJobFields True
    ElseIf Me.cmbJobType.ListIndex = 3 Then
        Me.lblRptApp = "SQL Query"
        SetJobFields True
    Else
        Me.lblRptApp = "Application"
        SetJobFields False
    End If
End Sub
Private Sub SetJobFields(rptMode As Boolean)
    Dim i As Integer
    Me.cmbJobRpt.Visible = rptMode
    Me.cmbJobApp.Visible = Not rptMode
    Me.cmbOutFormat.enabled = rptMode
    Me.cmbDatabase.enabled = rptMode
    Me.Label1(7).enabled = rptMode
    Me.lblOutFormat.enabled = rptMode
    Me.lblFaxSubject.enabled = rptMode
End Sub

Private Sub cmbQueue_Click()
    SetCmbBatchQueue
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
    
    On Error GoTo PH_ERR
    
    rsSQL = "usp_AR_PurgeHistoryByJOB"
    rTyp = "J"
    rKey = intNullToZero(Me.txtJobID)

    If rKey > 0 Then
        mResp = MsgBox("Clear history?", vbYesNo + vbQuestion + vbDefaultButton1, GetAppTitle)
        If mResp = vbYes Then
            Set cmd = SetSQLStoredProc(rsSQL, gJSDB, "@pKey", rKey)
            cmd.Execute i
            LoadRunHistory rTyp, rKey
        End If
    End If
    
PH_END:
    On Error Resume Next
    Set cmd = Nothing
    Exit Sub
PH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo PH_END
End Sub
Private Sub cmdCopyMain_Click()
    If Me.lstSubReport.ListIndex >= 0 Then
        Me.txtSubSel(Me.lstSubReport.ListIndex) = Me.txtJobFormula
    End If
End Sub
Private Sub cmdJobAdd_Click()
    ClearJobFields
End Sub
Private Sub cmdJobCat_Click()
    LoadJobCategories
End Sub
Private Sub cmdJobCopy_Click()

    Dim f       As frmCopyJob
    
    On Error GoTo CJ_ERR
    
    Set f = New frmCopyJob
    
    With f
        .txtOldJob = Me.txtJobID
        .txtOldDesc = Me.txtJobDesc
        .txtNewDesc = Me.txtJobDesc
        .Show vbModal, Me
    End With
    Unload frmCopyJob
    Set f = Nothing
            
    'Refresh TreeView List of Jobs
    Call LoadJobTree
        
CJ_END:
    On Error Resume Next
    Exit Sub
CJ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CJ_END
End Sub
Private Sub cmdJobSave_Click(Index As Integer)
    SaveJob
End Sub

Private Sub cmdOutput_Click()
    If Val(Me.txtJobID) <> 0 Then
        frmARDest.Tag = Me.txtJobID
        frmARDest.Show vbModal
    End If
End Sub

Private Sub cmdRefreshAppHist_Click()
    LoadAppHistory intNullToZero(Me.txtAppID)
End Sub
Private Sub cmdRefreshHist_Click()
    Dim osp         As VB6MousePointer

    osp = GetMousePointer
    SetMousePointer vb6Hourglass

    LoadRunHistory "J", intNullToZero(Me.txtJobID)
    
    SetMousePointer osp
    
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
    If appId > 0 Then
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
Private Sub cmdRunJobNow_Click()

    Dim jID     As Long
    Dim eTXT    As String
    Dim x       As String
    Dim mResp   As Integer
    Dim b       As Boolean
    Dim nRecs   As Long
    
    jID = intNullToZero(Me.txtJobID)
    
    ' APP-2433
    ' If jID < 1 And jID <> -999 Then GoTo RN_END
    If jID = 0 Then GoTo RN_END
    
    If bJobScheduler Then
        b = True
        mResp = vbYes
    Else
        x = "Select 'Yes' to send to output destinations, or " & vbCrLf & _
            "       'No' to view the report on your screen."
        mResp = MsgBox(x, vbQuestion + vbYesNoCancel + vbDefaultButton1, GetAppTitle)
        If mResp = vbCancel Then GoTo RN_END
        If mResp = vbYes Then
            b = False
        Else
            b = True
        End If
            
        mResp = MsgBox("Log run in job history?", vbYesNoCancel + vbDefaultButton1 + vbQuestion, GetAppTitle)
        If mResp = vbCancel Then GoTo RN_END
    End If
    ' END
    
    RunCrystalReport jID, 0, eTXT, mResp, nRecs, b
    If mResp = vbYes Then LoadRunHistory "J", jID
    
RN_END:
    Exit Sub
End Sub
Private Sub cmdTestFormulaF_Click()
    Dim inF             As String
    Dim outF            As String
    Dim x               As String
    Dim dtFormat        As Long
    Dim sts             As Long
    
    inF = Me.txtJobFormula
    If Me.txtJobType = 2 Then
        dtFormat = 1
    Else
        dtFormat = 0
    End If
    ParseArgumentFormula inF, outF, dtFormat, sts
    x = "Original formula:" & vbCrLf & inF & vbCrLf & vbCrLf & _
        "Compiled formula:" & vbCrLf & outF & vbCrLf & vbCrLf & _
        "Status: " & ARGStatMsg(sts)
    MsgBox x, vbInformation, GetAppTitle
End Sub
Private Sub cmdTestFunc_Click()
    TestParams
End Sub
Private Sub cmdTVCollapse_Click(Index As Integer)
    ExpandAll False
End Sub
Private Sub cmdTVExpand_Click(Index As Integer)
    ExpandAll True
End Sub
Private Sub cmdTVRefresh_Click(Index As Integer)
    LoadJobTree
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
    
    Me.width = c_frmMinWIdth
    Me.height = c_frmMinHeight
    Me.txtAppHist = ""
    
    With Me.tabStripJobs.tabs
        .clear
        .Add 1, "JOBDEF", "Job Definition"
        .Add 2, "PARS", "Parameters"
        .Add 3, "FORMULA", "Formula"
        .Add 4, "SORTING", "Sorting"
        .Add 5, "SCHEDULE", "Scheduling"
        .Add 6, "ADVANCED", "Advanced"
        .Add 7, "HISTORY", "History"
        .Add 8, "APPHIST", "App History"
        .Add 9, "SUBRPT", "Sub Reports"
        .Add 10, "NOTES", "Notes"
    End With
        
    Me.frameTabs.Caption = ""
    'Me.frameTabs.borderstyle = vb6BorderStyleNone

    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Caption = ""
        Me.frameTJob(i).BorderStyle = vb6BorderStyleNone
    Next i
    For i = Me.frameRunWhen.LBound To Me.frameRunWhen.UBound
        Me.frameRunWhen(i).Caption = ""
        Me.frameRunWhen(i).BorderStyle = vb6BorderStyleNone
    Next i
    
    LoadOutputFormats
    
    With Me.cmbOutFormat
        .clear
        For i = 0 To cri_numFmts - 1
            .AddItem cri_ofDesc(i)
        Next i
    End With
            
    For j = Me.lstRunHr.LBound To Me.lstRunHr.UBound
        With Me.lstRunHr(j)
            .clear
            If j = Me.lstRunHr.LBound Then
                k = 11
            Else
                k = 23
            End If
            For i = 0 To k
                .AddItem Format(i, "00")
            Next i
        End With
    Next j
    For j = Me.lstRunMin.LBound To Me.lstRunMin.UBound
        With Me.lstRunMin(j)
            .clear
            For i = 0 To 59
                .AddItem Format(i, "00")
            Next i
        End With
    Next j

    With Me.cmbRunDay
        .clear
        .AddItem "Sunday"
        .AddItem "Monday"
        .AddItem "Tuesday"
        .AddItem "Wednesday"
        .AddItem "Thursday"
        .AddItem "Friday"
        .AddItem "Saturday"
    End With
    With Me.cmbRunWhen
        .clear
        .AddItem "First"
        .AddItem "Second"
        .AddItem "Third"
        .AddItem "Fourth"
        .AddItem "Last"
    End With
    With Me.cmbRunOnDay
        .clear
        For i = 1 To 31
            .AddItem Format(i, "00")
        Next i
        .ListIndex = 0
    End With

    With Me.lstJobOrder
        .clear
        .AddItem "Job Category sequence"
        .AddItem "Report name sequence"
        .AddItem "Job name sequence"
        .AddItem "Job Number sequence"
        .ListIndex = 3  'Default to Job Number sequence
    End With
    
    For i = Me.cmbEmailType.LBound To Me.cmbEmailType.UBound
        With Me.cmbEmailType(i)
            .clear
            .AddItem "No message"
            .AddItem "On success"
            .AddItem "On failure"
            .AddItem "Both"
        End With
    Next i
           
    LoadJobCategories
    'LoadDeliveryPoints
    GetDSNsAndDrivers
    LoadReports
    LoadApps
    LoadJobTree
    LoadJobTypes
    LoadBatchQueues
    ShowFrameByKey "JOBDEFS"
    Me.optRunEvery(0) = True
    ShowRunWhen 0
    Me.optRunWhen(0) = True
    optRunWhen_Click CInt(0)
    ClearJobFields
    Me.txtDispJob.Visible = False
    
    ' dc-mod #1623
    SetDropDownWidth cmbJobApp
    SetDropDownWidth cmbJobRpt
    ' end
    
    ' APP-2433
    bJobScheduler = (gSecureCode <> "ISYS")
    prevTabIndex = 1
    SetJobSchedulerControl (0)
    ' END
    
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
    Me.cmbJobType.clear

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
                Me.cmbJobType.AddItem ![arjt_desc]
                jobTypeRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtJobType) > 0 Then
        SetJobType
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
Private Sub LoadBatchQueues()
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LBQ_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select * from auto_report_queues " & _
            "order by arq_desc"
    
    Set rs = New ADODB.Recordset
    Set qRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbQueue.clear
    With rs
        If Not .EOF Then
            For Each f In .fields
                qRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            qRS.Open
            Do Until .EOF
                qRS.AddNew
                For Each f In .fields
                    qRS.fields(f.Name) = f.Value
                Next
                Me.cmbQueue.AddItem ![arq_desc]
                qRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtQueueID) > 0 Then
        SetBatchQueue
    End If
   
LBQ_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LBQ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LBQ_END
End Sub
Private Sub Form_Resize()

    Dim i       As Integer
    Dim w       As Long

    On Error Resume Next

    If Me.width < c_frmMinWIdth Then Me.width = c_frmMinWIdth
    If Me.height < c_frmMinHeight Then Me.height = c_frmMinHeight

    With Me.tabStripJobs
        .height = c_frmBFrameHeight
        .Top = Me.height - (.height + 450)
        .Left = Me.ScaleLeft
        .width = Me.ScaleWidth
        For i = Me.frameTJob.LBound To Me.frameTJob.UBound
            Me.frameTJob(i).Top = .ClientTop
            Me.frameTJob(i).width = .ClientWidth
            Me.frameTJob(i).Left = .ClientLeft
            Me.frameTJob(i).height = .ClientHeight
        Next i
    End With

    With Me.frameRunWhen(0)
        For i = Me.frameRunWhen.LBound + 1 To Me.frameRunWhen.UBound
            Me.frameRunWhen(i).Left = .Left
            Me.frameRunWhen(i).Top = .Top
            Me.frameRunWhen(i).width = .width
            Me.frameRunWhen(i).height = .height
        Next i
    End With

    With Me.frameTJob(0)
        Me.txtJobFormula.width = .width - (Me.txtJobFormula.Left + 300)
        Me.txtJobFormula.height = .height - (Me.txtJobFormula.Top + 300)
        Me.lstFormulaFields.height = .height - (Me.lstFormulaFields.Top + 300)
    End With
    With Me.txtJobFormula
        For i = Me.txtSubSel.LBound To Me.txtSubSel.UBound
            Me.txtSubSel(i).width = .width - 450
            Me.txtSubSel(i).height = .height
        Next i
        Me.lstSubReport.height = .height
    End With
    With Me.grdRptPars
        .width = Me.frameTJob(0).width - (.Left + 150)
        .height = Me.frameTJob(0).height - (.Top + 300)
        If .Columns.count > 1 Then
            w = (.width - 600) / 3
            .Columns(0).width = w
            .Columns(1).width = w * 2
        End If
    End With

    With Me.grdSrtPars
        .width = Me.grdRptPars.width
        .Top = Me.grdRptPars.Top
        .height = Me.grdRptPars.height
        .Left = Me.grdRptPars.Left
        If .Columns.count > 1 Then
            w = (.width - 600) / 3
            .Columns(0).width = w * 2
            .Columns(1).width = w
        End If
    End With

    With Me.grdRunHist
        .width = Me.grdRptPars.width
        .Top = Me.cmdClearHist.height + Me.cmdClearHist.Top + 50
        .height = Me.frameTJob(6).height - (.Top + 150)
        .Left = Me.grdRptPars.Left
    End With

    With Me.frameTabs
        .width = Me.ScaleWidth
        w = Me.ScaleWidth / 9
        Me.tvJobs.width = w * 4
        Me.cmdTVExpand(1).Left = (w * 4) + 150
        Me.cmdTVRefresh(1).Left = Me.cmdTVExpand(1).Left
        Me.cmdTVCollapse(1).Left = Me.cmdTVExpand(1).Left + Me.cmdTVExpand(1).width + 50
        Me.lstJobOrder.Left = Me.cmdTVCollapse(1).Left + Me.cmdTVCollapse(1).width + 50
        .Top = Me.ScaleTop
        .height = Me.ScaleHeight - (Me.tabStripJobs.height + 150)
        Me.txtDispJob.Left = Me.cmdTVRefresh(1).Left
        Me.txtDispJob.width = (w * 5) - 300
        Me.txtDispJob.height = .height - (Me.lstJobOrder.Top + Me.lstJobOrder.height + 250)
        Me.tvJobs.height = .height - 300
    End With

End Sub
Private Sub ShowFrameByKey(selKey As String)
    
    Dim i       As Integer
    Dim s       As Integer
    Dim e       As Integer
       
    ClearJobFields
    
    s = Me.frameTJob.LBound
    

    If selKey = "EXTERNAL" Then
        For i = Me.frameTJob.LBound To Me.frameTJob.UBound
            Select Case i
                Case 1, 5, 6, 7, 9
                    Me.frameTJob(i).enabled = True
                    Me.frameTJob(i).Visible = True
                Case Else
                    Me.frameTJob(i).Visible = False
            End Select
        Next i
    Else
        For i = Me.frameTJob.LBound To Me.frameTJob.UBound
            If i < s Or i > e Then
                Me.frameTJob(i).Visible = False
            Else
                Me.frameTJob(i).enabled = True
                Me.frameTJob(i).Visible = True
            End If
        Next i
    End If
    
End Sub
Private Sub grdRptPars_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    With Me.grdRptPars
        If Button = vbRightButton Then
            If .col = 1 Then
                pMenVal = ""
                PopupMenu menFunct
                If Len(pMenVal) > 0 Then
                    .Text = pMenVal
                End If
            End If
        End If
    End With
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
Private Sub lstJobOrder_Click()
    LoadJobTree
End Sub
Private Sub lstSubReport_Click()
    Dim b       As Boolean
    Dim i       As Integer
    Dim j       As Integer
    On Error Resume Next
    i = Me.lstSubReport.ListIndex
    For j = 0 To Me.lstSubReport.ListCount
        If j = i Then
            Me.txtSubSel(j).Visible = True
        Else
            Me.txtSubSel(j).Visible = False
        End If
    Next j
End Sub

Private Sub menFunct1_Click()
    pMenVal = NullToS(Me.menFunct1.Caption)
End Sub
Private Sub menFunct2_Click()
    pMenVal = NullToS(Me.menFunct2.Caption)
End Sub
Private Sub menFunct20_Click()
    pMenVal = NullToS(Me.menFunct20.Caption)
End Sub
Private Sub menFunct21_Click()
    pMenVal = NullToS(Me.menFunct21.Caption)
End Sub
Private Sub menFunct22_Click()
    pMenVal = NullToS(Me.menFunct22.Caption)
End Sub
Private Sub menFunct23_Click()
    pMenVal = NullToS(Me.menFunct23.Caption)
End Sub
Private Sub menFunct24_Click()
    pMenVal = NullToS(Me.menFunct24.Caption)
End Sub
Private Sub menFunct3_Click()
    pMenVal = NullToS(Me.menFunct3.Caption)
End Sub
Private Sub menFunct4_Click()
    pMenVal = NullToS(Me.menFunct4.Caption)
End Sub
Private Sub menFunct5_Click()
    pMenVal = NullToS(Me.menFunct5.Caption)
End Sub
Private Sub menFunct6_Click()
    pMenVal = NullToS(Me.menFunct6.Caption)
End Sub
Private Sub menFunct7_Click()
    pMenVal = NullToS(Me.menFunct7.Caption)
End Sub
Private Sub optJobType_Click(Index As Integer)
    If Me.optJobType(0) Then
        EnableJobTypeFrame False
    Else
        EnableJobTypeFrame True
    End If
End Sub
Private Sub EnableJobTypeFrame(bVal As Boolean)
    Dim i   As Integer
    Me.frameReSubmit.enabled = bVal
    For i = Me.lstRunHr.LBound + 1 To Me.lstRunHr.UBound
'        Me.lstRunHr(i).Enabled = bVal
'        Me.lstRunMin(i).Enabled = bVal
'        Me.lstRunSec(i).Enabled = bVal
        Me.lblRST(i).enabled = bVal
    Next i
End Sub
Private Sub optRunEvery_Click(Index As Integer)
    Dim i           As Long
    If Me.optRunEvery(0) Then i = 0
    If Me.optRunEvery(1) Then i = 1
    If Me.optRunEvery(2) Then i = 2
    ShowRunWhen i
End Sub
Private Sub optRunWhen_Click(Index As Integer)
    Me.cmbRunWhen.enabled = False
    Me.cmbRunDay.enabled = False
    Me.cmbRunOnDay.enabled = False
    If Me.optRunWhen(0) Then
        Me.cmbRunOnDay.enabled = True
    Else
        Me.cmbRunDay.enabled = True
        Me.cmbRunWhen.enabled = True
    End If
End Sub
Private Sub tabStripJobs_Click()
    ' APP-2433
    'If bJobScheduler Then
    '    If bJobTempEdit Then
    '        If Me.tabStripJobs.SelectedItem.Index <> 1 And Me.tabStripJobs.SelectedItem.Index <> 2 And Me.tabStripJobs.SelectedItem.Index <> 3 Then
    '            Me.tabStripJobs.tabs(prevTabIndex).Selected = True
    '        End If
    '    Else
    '        If Me.tabStripJobs.SelectedItem.Index <> 1 Then
    '            Me.tabStripJobs.tabs(prevTabIndex).Selected = True
    '        End If
    '    End If
    'End If
    'prevTabIndex = Me.tabStripJobs.SelectedItem.Index
    ' END
    ShowJobTabFrame Me.tabStripJobs.SelectedItem.Key
End Sub
Private Sub ShowJobTabFrame(selKey As String)
    Dim i           As Integer
    Dim f           As Integer
    Dim t           As Integer
    
    For i = Me.frameTJob.LBound To Me.frameTJob.UBound
        Me.frameTJob(i).Visible = False
    Next i
    Select Case selKey
        Case "JOBDEF"
            Me.frameTJob(0).Visible = True
        Case "PARS"
            Me.frameTJob(1).Visible = True
        Case "FORMULA"
            Me.frameTJob(2).Visible = True
        Case "SORTING"
            Me.frameTJob(3).Visible = True
        Case "SCHEDULE"
            Me.frameTJob(4).Visible = True
        Case "ADVANCED"
            Me.frameTJob(5).Visible = True
        Case "HISTORY"
            Me.frameTJob(6).Visible = True
        Case "APPHIST"
            Me.frameTJob(7).Visible = True
        Case "SUBRPT"
            Me.frameTJob(8).Visible = True
        Case "NOTES"
            Me.frameTJob(9).Visible = True
    End Select
End Sub
Private Sub tvJobs_Click()
    Dim x           As String
    Dim rNum        As Long
    Dim osp             As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    ClearJobFields
    
    x = Me.tvJobs.SelectedItem.Key
    If Len(x) > 2 Then
        If Right$(x, 2) = "-2" Then
            rNum = CLng(Left$(x, Len(x) - 2))
            GetJobInfo rNum
            'Do not load the history yet as it takes a long time to load
            LoadRunHistory "XX", rNum
            Me.lstAppHist.clear
        End If
    End If
    
    SetMousePointer osp
End Sub
Private Sub LoadJobTree()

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
    ' APP-2433
    Dim qtIdx_c         As Integer
    ' END
    Dim mNode           As MSComctlLib.Node
    Dim sNode           As MSComctlLib.Node
    Dim lnde            As String
    Dim tnde            As String
    Dim lsnde           As String
    
    Dim lstOrder        As Integer
    
    On Error GoTo LRT_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    lstOrder = Me.lstJobOrder.ListIndex
    
    Select Case lstOrder
        Case 0
           rsSQL = "select * from vw_AR_JobsExplode_Hdr_List " & _
                "order by arjobcat_desc, arjob_desc"
        Case 1
            rsSQL = "select * from vw_AR_JobsExplode_Hdr_List " & _
                "order by arpt_desc, arjob_desc"
        Case 2
            rsSQL = "select * from vw_AR_JobsExplode_Hdr_List " & _
                "order by arjob_desc"
        Case 3
            rsSQL = "select * from vw_AR_JobsExplode_Hdr_List " & _
                "order by arjob_id"
    End Select
    
    Me.tvJobs.Nodes.clear
    Set rs = New ADODB.Recordset
    Set jobRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LRT_END
        For Each f In .fields
            jobRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        jobRS.Open
        Do Until .EOF
            b = False
            Select Case lstOrder
                Case 0
                    If Not vb6IsNull(![arjobcat_desc]) Then b = True
                Case 1
                    If Not vb6IsNull(![arpt_desc]) Then b = True
                Case 2
                    If Not vb6IsNull(![arjob_desc]) Then b = True
                Case 3
                    b = True
            End Select
            If b Then
                jobRS.AddNew
                For Each f In .fields
                    jobRS.fields(f.Name) = f.Value
                Next
                jobRS.Update
            End If
            .MoveNext
        Loop
    End With
    
    With Me.tvJobs
        jobRS.MoveFirst
        lnde = "shkjhixyzzy^&867"
        tnde = lnde
        lsnde = lnde
        nNum = 0
        Set mNode = .Nodes.Add(, tvwChild)
        Select Case lstOrder
            Case 0
                mNode.Text = "Jobs by Category"
            Case 1
                mNode.Text = "Jobs by Report"
            Case 2
                mNode.Text = "Job Order"
            Case 3
                mNode.Text = "Job ID Order"
        End Select
        mNode.Tag = "0"
        mNode.Image = "closed"
        rhIdx = mNode.Index
        ' APP-2433
        Set mNode = .Nodes.Add(rhIdx, tvwChild)
        mNode.Text = "(Temp)"
        mNode.Tag = lnde
        mNode.Key = nNum & "-00"
        mNode.Image = "closed"
        qtIdx_c = mNode.Index
        'END
        Do Until jobRS.EOF
            nNum = nNum + 1
            Select Case lstOrder
                Case 0
                    tnde = jobRS![arjobcat_desc]
                Case 1
                    tnde = jobRS![arpt_desc]
                Case 2
                    tnde = "Jobs"
                Case 3
                    tnde = "Job#"
            End Select
            If lnde <> tnde Then
                lnde = tnde
                Set mNode = .Nodes.Add(rhIdx, tvwChild)
                mNode.Text = lnde
                mNode.Tag = lnde
                mNode.Key = nNum & "-0"
                mNode.Image = "closed"
                qtIdx = mNode.Index
            End If
            ' APP-2433
            If intNullToZero(jobRS![arjob_id]) <> 0 Then
                If jobRS![arjob_id] > 0 Then
                    Set sNode = .Nodes.Add(qtIdx, tvwChild)
                    sNode.Key = jobRS![arjob_id] & "-2"
                    If lstOrder = 3 Then
                        sNode.Text = jobRS![arjob_id] & " - " & jobRS![arjob_desc]
                    Else
                        sNode.Text = jobRS![arjob_desc]
                    End If
                    If jobRS![arjob_disabled] = 0 Then
                        sNode.Image = "enabled"
                    Else
                        sNode.Image = "disabled"
                    End If
                Else
                    Set sNode = .Nodes.Add(qtIdx_c, tvwChild)
                    sNode.Key = jobRS![arjob_id] & "-2"
                    If lstOrder = 3 Then
                        sNode.Text = jobRS![arjob_id] & " - " & jobRS![arjob_desc]
                    Else
                        sNode.Text = jobRS![arjob_desc]
                    End If
                    If jobRS![arjob_disabled] = 0 Then
                        sNode.Image = "enabled"
                    Else
                        sNode.Image = "disabled"
                    End If
                End If
            Else
                Set sNode = .Nodes.Add(qtIdx, tvwChild)
                sNode.Key = nNum & "-Z"
                sNode.Text = "{No items}"
            End If
             ' END
            jobRS.MoveNext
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
Private Sub tvJobs_Collapse(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "closed"
End Sub
Private Sub tvJobs_Expand(ByVal Node As MSComctlLib.Node)
    If Node.Image <> "check" And Node.Image <> "report" Then Node.Image = "open"
    Node.Sorted = False
End Sub
Public Sub ExpandAll(onOrOff As Boolean)
    Dim i       As Long
    With Me.tvJobs
        For i = 1 To .Nodes.count
            .Nodes(i).Expanded = onOrOff
        Next i
    End With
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
    Me.cmbJobRpt.clear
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
                Me.cmbJobRpt.AddItem ![arpt_desc]
                rptRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtJobRptID) > 0 Then
        SetRpt
    End If
    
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
    Me.cmbJobApp.clear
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
                Me.cmbJobApp.AddItem ![ara_desc]
                rptAppRs.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtJobRptID) > 0 Then
        SetRpt
    End If
    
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
Private Sub SetApp()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With rptAppRs
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtJobRptID = ![ara_id] Then
                b = True
                Me.cmbJobApp = ![ara_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbJobApp = ""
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
Private Sub SetCmbApp()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With rptAppRs
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbJobApp = ![ara_desc] Then
                b = True
                Me.txtJobRptID = ![ara_id]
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
    Dim osp         As VB6MousePointer
    Dim f           As ADODB.Field
    
    On Error GoTo LJC_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    rsSQL = "select * " & _
        "from auto_report_job_cat " & _
        "Order By arjobcat_desc"
    
    Set rs = New ADODB.Recordset
    Set jcRS = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    Me.cmbJobCat.clear
    With rs
        If Not .EOF Then
            For Each f In .fields
                jcRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
            Next
            jcRS.Open
            Do Until .EOF
                jcRS.AddNew
                For Each f In .fields
                    jcRS.fields(f.Name) = f.Value
                Next
                Me.cmbJobCat.AddItem ![arjobcat_desc]
                jcRS.Update
                .MoveNext
            Loop
        End If
    End With
    If intNullToZero(Me.txtJobCatID) > 0 Then
        SetJobCat
    End If
    
LJC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LJC_ERR:
    Ehandler Err.Number, Err.Description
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
                Me.txtSaveFolderDef = NullToS(![arjobcat_def_save_folder])
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbJobCat = ""
End Sub
Private Sub SetBatchQueue()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With qRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtQueueID = ![arq_id] Then
                b = True
                Me.cmbQueue = ![arq_desc]
             Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbQueue = ""
End Sub
Private Sub SetCmbBatchQueue()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With qRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbQueue = ![arq_desc] Then
                b = True
                Me.txtQueueID = ![arq_id]
             Else
                .MoveNext
            End If
        Loop
    End With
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
                Me.txtSaveFolderDef = NullToS(![arjobcat_def_save_folder])
                Me.txtQueueID = intNullToZero(![arq_id])
                SetBatchQueue
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub SetJobType()
    Dim b       As Boolean
    On Error Resume Next
    b = False
    With jobTypeRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.txtJobType = ![arjt_id] Then
                b = True
                Me.cmbJobType = ![arjt_desc]
                Me.lblRptApp = ![arjt_desc]
            Else
                .MoveNext
            End If
        Loop
    End With
    If Not b Then Me.cmbJobType = ""
End Sub
Private Sub SetCmbJobType()
    Dim b       As Boolean
    On Error Resume Next
    b = False

    With jobTypeRS
        .MoveFirst
        Do Until .EOF Or b
            If Me.cmbJobType = ![arjt_desc] Then
                b = True
                Me.txtJobType = ![arjt_id]
            Else
                .MoveNext
            End If
        Loop
    End With
End Sub
Private Sub ClearJobFields()
    
    Dim i       As Integer
    
    On Error Resume Next
    
    Me.txtDispJob = ""
    Me.txtDispJob.Visible = False
    Me.txtJobCatID = ""
    Me.txtJobDesc = ""
    Me.txtJobID = ""
    Me.txtJobRptID = ""
    Me.txtJobType = 1
    Me.chkJobDisabled = 0
    Me.cmbJobCat = ""
    Me.txtSaveFolderDef = ""
    Me.cmbJobRpt = ""
    Me.txtJobFormula = ""
    Me.txtJobPriority = 127
    Me.cmbJobType.ListIndex = 0
    Me.txtDestSubject = ""
    Me.cmbOutFormat.ListIndex = cri_defFmtIdx
    EnableDestFields
    Me.cmbDatabase.ListIndex = 0
    For i = Me.lstRunHr.LBound To Me.lstRunHr.UBound
        Me.lstRunHr(i) = "00"
        Me.lstRunMin(i) = "00"
        Me.lstRunHr(i).ListIndex = 0
        Me.lstRunMin(i).ListIndex = 0
    Next i
    Me.dtpRunTime(0).Value = "00:00:00"
    Me.dtpRunTime(1).Value = "00:00:00"
    Me.dtpRunTime(2).Value = "23:59:59"
    Me.dtpNotAfter.Value = DateAdd("yyyy", 5, Date)
    Me.dtpNotBefore.Value = Date
    Me.optRunEvery(0) = True
    Me.cmbRunWhen.ListIndex = 0
    Me.cmbRunDay.ListIndex = 0
    Me.cmbRunOnDay.ListIndex = CInt(day(Date))
    Me.dtpRunAtDate.Value = Date
    Me.optRunWhen(0) = True
    Me.optJobType(0) = True
    Me.cmbEmailType(0).ListIndex = 2
    Me.cmbEmailType(1).ListIndex = 2
    Me.txtEmailTo(0) = ""
    Me.txtEmailTo(1) = ""
    Me.txtQueueID = 1
    SetCmbBatchQueue
    optJobType_Click CInt(0)
    Me.lstFormulaFields.clear
    For i = Me.chkRunMonth.LBound To Me.chkRunMonth.UBound
        Me.chkRunMonth(i) = 1
    Next i
    Set crpParRS = Nothing
    Set sParRS = Nothing
    Set Me.grdRptPars.DataSource = crpParRS
    Set Me.grdSrtPars.DataSource = sParRS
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
    Me.cmbDatabase.clear
    Me.cmbDatabase.AddItem "{default}"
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
    
    If Me.cmbDatabase.ListCount > 0 Then Me.cmbDatabase.ListIndex = 0
    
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
    Dim crxApplication      As CRAXDRT.application
   
    Dim i                   As Long
    Dim sIdx                As Integer
    Dim rIdx                As Integer
    Dim x                   As String
    
    Dim osp                 As VB6MousePointer
    Dim fNam                As String
    Dim jKey                As Long
    Dim w                   As Long
    Dim b                   As Boolean
    
    On Error GoTo GCRP_ERR
    osp = GetMousePointer
    
    rsOpen = False
    pRSOpen = False
    sIdx = Me.txtSubSel.UBound
    Do Until sIdx = 0
        Unload Me.txtSubSel(sIdx)
        sIdx = Me.txtSubSel.UBound
    Loop
    Me.txtSubSel(0) = ""
    SetMousePointer vb6Hourglass
    Me.lstSubReport.clear
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from auto_report_names where arpt_id=" & rptID
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    If rs.EOF Then
        MsgBox "Error locating report definition for id = " & rptID, vbInformation, GetAppTitle
        GoTo GCRP_END
    End If
    
    fNam = rs![arpt_folder]
    If Right$(fNam, 1) <> "\" Then fNam = fNam & "\"
    fNam = fNam & rs![arpt_filename]
    
    Set crpParRS = New ADODB.Recordset
    With crpParRS
        .fields.Append "ParameterFieldName", adVarChar, 255, adFldMayBeNull
        .fields.Append "Value", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    Set sParRS = New ADODB.Recordset
    With sParRS
        .fields.Append "Field", adVarChar, 255, adFldMayBeNull
        .fields.Append "SortDirection", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    Set jcrpParRS = New ADODB.Recordset
    With jcrpParRS
        .fields.Append "ParameterFieldName", adVarChar, 255, adFldMayBeNull
        .fields.Append "Value", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    Set jsParRS = New ADODB.Recordset
    With jsParRS
        .fields.Append "Field", adVarChar, 255, adFldMayBeNull
        .fields.Append "SortDirection", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    
    Set crxApplication = New CRAXDRT.application
    Set crxReport = New CRAXDRT.Report
    Set crxReport = crxApplication.OpenReport(fNam, 1)
    Set CRXSections = crxReport.Sections

    jKey = intNullToZero(Me.txtJobID)
    If jKey <> 0 Then
        Set pRS = New ADODB.Recordset
        pRSSQL = "select * from auto_report_job_pars where arjob_id=" & jKey
        pRS.Open pRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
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
            Set pRS = Nothing
        End With
        
        Set pRS = New ADODB.Recordset
        pRSSQL = "select * from auto_report_job_sort where arjob_id=" & jKey
        pRS.Open pRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        pRSOpen = True
        With pRS
            Do Until .EOF
                jsParRS.AddNew
                jsParRS![Field] = ![arjobs_field]
                jsParRS![SortDirection] = ![arjobs_sortdirection]
                jsParRS.Update
                pRS.MoveNext
            Loop
            .Close
            pRSOpen = False
            Set pRS = Nothing
        End With
    End If

    With crxReport
        Me.lstFormulaFields.clear
        For i = 1 To .FormulaFields.count
            Me.lstFormulaFields.AddItem .FormulaFields(i).Name
        Next i
        If jKey = 0 Then
            Me.txtJobFormula = .RecordSelectionFormula
            Me.txtPaperOrientation = .PaperOrientation
            Me.txtPaperSize = .PaperSize
            Me.txtPaperSource = .PaperSource
        End If
        For i = 1 To .ParameterFields.count
            crpParRS.AddNew
            crpParRS.fields("ParameterFieldName") = .ParameterFields(i).ParameterFieldName
            crpParRS.fields("Value") = .ParameterFields(i).Value
            If Len(.ParameterFields(i).Value) < 1 Then
                If .ParameterFields(i).IsDefaultValueSet Then crpParRS.fields("Value") = .ParameterFields(i).GetNthDefaultValue(1)
            End If
            If jKey <> 0 Then
                b = False
                If Not (jcrpParRS.EOF And jcrpParRS.BOF) Then jcrpParRS.MoveFirst
                Do Until b Or jcrpParRS.EOF
                    If crpParRS.fields("ParameterFieldName") = jcrpParRS![ParameterFieldName] Then
                        crpParRS![Value] = jcrpParRS![Value]
                        b = True
                    End If
                    jcrpParRS.MoveNext
                Loop
            End If
            crpParRS.Update
        Next i
        If Not (crpParRS.EOF And crpParRS.BOF) Then crpParRS.MoveFirst
    
        For i = 1 To .RecordSortFields.count
            sParRS.AddNew
            sParRS.fields("Field") = .RecordSortFields(i).Field.Name
            sParRS.fields("SortDirection") = .RecordSortFields(i).SortDirection
            If jKey <> 0 Then
                b = False
                If Not (jsParRS.EOF And jsParRS.BOF) Then jsParRS.MoveFirst
                Do Until b Or jsParRS.EOF
                    If sParRS.fields("Field") = jsParRS![Field] Then
                        sParRS![SortDirection] = jsParRS![SortDirection]
                        b = True
                    End If
                    jsParRS.MoveNext
                Loop
            End If
            sParRS.Update
        Next i
        If Not (sParRS.EOF And sParRS.BOF) Then sParRS.MoveFirst
        
    End With
    
    For sIdx = 1 To CRXSections.count
        Set CRXSection = CRXSections.item(sIdx)
        Set CRXReportObjects = CRXSection.ReportObjects
        For rIdx = 1 To CRXReportObjects.count
            If CRXReportObjects.item(rIdx).Kind = crSubreportObject Then
                Me.lstSubReport.AddItem CRXReportObjects.item(rIdx).SubreportName
                Set CRXSubreport = crxReport.OpenSubreport(CRXReportObjects.item(rIdx).SubreportName)
                If Me.lstSubReport.ListCount > 1 Then
                    load Me.txtSubSel(Me.lstSubReport.ListCount - 1)
                End If
                Me.txtSubSel(Me.lstSubReport.ListCount - 1) = NullToS(CRXSubreport.RecordSelectionFormula)
            End If
        Next rIdx
    Next sIdx
    
    If jKey > 0 Then
        Set pRS = New ADODB.Recordset
        pRSSQL = "select * from auto_report_job_subrpt where arjob_id=" & jKey
        pRS.Open pRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        pRSOpen = True
        With pRS
            Do Until .EOF
                i = 0
                b = False
                Do Until b Or i > Me.lstSubReport.ListCount - 1
                    If Me.lstSubReport.List(i) = .fields("arjob_sub_report").Value Then
                        x = NullToS(.fields("arjob_sel_formula").Value)
                        Me.txtSubSel(i) = x
                        b = True
                    End If
                    i = i + 1
                Loop
                .MoveNext
            Loop
        End With
    End If
    
    If Me.lstSubReport.ListCount > 0 Then
        Me.lstSubReport.ListIndex = 0
        lstSubReport_Click
    End If
    
    With Me.grdRptPars
        Set .DataSource = crpParRS
        If .Columns.count > 1 Then
            w = (.width - 600) / 3
            .Columns(0).width = w
            .Columns(1).width = w * 2
        End If
    End With
    With Me.grdSrtPars
        Set .DataSource = sParRS
        If .Columns.count > 1 Then
            w = (.width - 600) / 3
            .Columns(0).width = w * 2
            .Columns(1).width = w
        End If
    End With
    
GCRP_END:
    On Error Resume Next
    SetMousePointer osp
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
    Set CRXSubreport = Nothing
    Set crxApplication = Nothing
    Exit Sub
    
GCRP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GCRP_END
End Sub
Private Sub SaveJob()

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim jKey                As Long
    Dim i                   As Integer
    Dim b                   As Boolean
    Dim x                   As String
    Dim d                   As Date
    Dim osp                 As VB6MousePointer
    
    On Error GoTo SJ_ERR
    osp = GetMousePointer
    rsOpen = False
    
    If intNullToZero(Me.txtJobCatID) = 0 Then
        MsgBox "Job category not selected.", vbInformation, GetAppTitle
        GoTo SJ_END
    End If

    If intNullToZero(Me.txtJobRptID) = 0 Then
        MsgBox "Report/Application not selected.", vbInformation, GetAppTitle
        GoTo SJ_END
    End If
    
    If NullToS(Me.txtJobDesc) = "" Then
        MsgBox "Job description not entered.", vbInformation, GetAppTitle
        GoTo SJ_END
    End If
    If NullToS(Me.cmbJobType) = "" Then
        MsgBox "Job type not selected.", vbInformation, GetAppTitle
        GoTo SJ_END
    End If
    If NullToS(Me.cmbQueue) = "" Then
        MsgBox "Batch Queue not selected. (See under the Scheduling tab.)", vbInformation, GetAppTitle
        GoTo SJ_END
    End If

    If Me.cmbJobType.ListIndex = 0 Then
        b = False
        If NullToS(Me.cmbDatabase) = "" Then
            MsgBox "Database not selected.", vbInformation, GetAppTitle
            GoTo SJ_END
        End If
    End If
    If Format(Me.dtpRunTime(0).Value, "hh:mm:ss AM/PM") = "12:00:00 AM" Then
        MsgBox "Time cannot be midnight", vbInformation, GetAppTitle
        GoTo SJ_END
    End If
    SetMousePointer vb6Hourglass
    jKey = intNullToZero(Me.txtJobID)
    rsSQL = "select * from auto_report_jobs where arjob_id="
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
        ![arjob_desc] = Me.txtJobDesc
        If Me.chkJobDisabled = 0 Then
            ![arjob_disabled] = 0
        Else
            ![arjob_disabled] = 1
        End If
        ![arpt_id] = Me.txtJobRptID
        ![arjob_dest_subject] = NullToS(Me.txtDestSubject)
        ![arjob_dest_format] = Me.cmbOutFormat.ListIndex
        ![arjob_database] = Me.cmbDatabase
        ![arjobcat_id] = Me.txtJobCatID
        ![arjob_formula] = NullToS(Me.txtJobFormula)
        ![arjob_notBefore] = CDate(Me.dtpNotBefore.Value)
        ![arjob_notAfter] = CDate(Me.dtpNotAfter.Value)
        d = CDate( _
            Format(Me.dtpNotBefore, "Short Date") & " " & _
                    Me.dtpRunTime(0).Value)
        ![arjob_run_time] = d
        If Me.optJobType(0) Then
            ![arjob_run_type] = 0
        Else
            ![arjob_run_type] = 1
        End If
        d = CDate( _
            Format(Me.dtpNotBefore, "Short Date") & " " & _
                    Me.dtpRunTime(1).Value)
        ![arjob_run_notBeforeTime] = d
        d = CDate( _
            Format(Me.dtpNotBefore, "Short Date") & " " & _
                    Me.dtpRunTime(2).Value)
        ![arjob_run_notAfterTime] = d
        d = CDate( _
            Format(Me.dtpNotBefore, "Short Date") & " " & _
                    Me.dtpRunTime(2).Value)
        x = Format(Me.dtpNotBefore, "yyyy-mm-dd") & _
                " " & Format(Me.lstRunHr(0), "00") & _
                ":" & Format(Me.lstRunMin(0), "00") & _
                ":00"
        d = CDate(x)
        ![arjob_run_interval] = d

        If Me.optRunEvery(0) Then
            ![arjob_run_every] = 0
        Else
            If Me.optRunEvery(1) Then
                ![arjob_run_every] = 1
            Else
                ![arjob_run_every] = 2
            End If
        End If
        ![arjt_id] = Me.txtJobType
        ![arjob_run_at_date] = CDate(Me.dtpRunAtDate.Value)
        ![arjob_run_days] = Me.txtRunDays
        ![arjob_run_on_day] = Me.cmbRunOnDay
        ![arjob_run_on_type] = Me.cmbRunWhen.ListIndex
        ![arjob_run_on_daynum] = Me.cmbRunDay.ListIndex
        ![arjob_run_on_month] = Me.txtRunMth
        ![arjob_priority] = intNullToZero(Me.txtJobPriority)
        ![arjob_emailto_1] = NullToS(Me.txtEmailTo(0))
        ![arjob_emailto_2] = NullToS(Me.txtEmailTo(1))
        If Me.cmbEmailType(0).ListIndex > -1 Then
            ![arjob_emailtype_1] = Me.cmbEmailType(0).ListIndex
        Else
            ![arjob_emailtype_1] = 3
        End If
        If Me.cmbEmailType(1).ListIndex > -1 Then
            ![arjob_emailtype_2] = Me.cmbEmailType(1).ListIndex
        Else
            ![arjob_emailtype_2] = 3
        End If
        If Me.optRunWhen(0) Then
            ![arjob_run_when] = 0
        Else
            If Me.optRunWhen(1) Then
                ![arjob_run_when] = 1
            Else
                ![arjob_run_when] = 2
            End If
        End If
        
        If Me.cmbOutFormat.ListIndex < 0 Then
            ![arjob_dest_format] = cri_defFmtIdx
        Else
            ![arjob_dest_format] = Me.cmbOutFormat.ListIndex
        End If
        ![arq_id] = intNullToZero(Me.txtQueueID)
        ![arjob_notes] = NullToS(Me.txtNotes)
        
        ' dc-mod #1582
        Me.tabStripJobs.tabs(10).HighLighted = (Len(Me.txtNotes) > 0)
        ' end
        
        .Update
        jKey = ![arjob_id]
        Me.txtJobID = jKey
        .Close
        rsOpen = False
    End With
    
    If Me.cmbJobType.ListIndex = 0 Then
        rsSQL = "delete from auto_report_job_pars where arjob_id=" & jKey
        gJSDB.Execute rsSQL
        rsSQL = "select * from  auto_report_job_pars where arjob_id=-1"
        Set rs = New ADODB.Recordset
        rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
        rsOpen = True
        With crpParRS
            If Not (.BOF And .EOF) Then .MoveFirst
            Do Until .EOF
                rs.AddNew
                rs![arjob_id] = jKey
                rs![arjobp_par] = crpParRS![ParameterFieldName]
                rs![arjobp_value] = crpParRS![Value]
                rs.Update
                .MoveNext
            Loop
        End With
    End If

    rsSQL = "delete from auto_report_job_subrpt where arjob_id=" & jKey
    gJSDB.Execute rsSQL
    rsSQL = "select * from  auto_report_job_subrpt where arjob_id=-1"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    For i = 0 To Me.lstSubReport.ListCount - 1
        rs.AddNew
        rs![arjob_id] = jKey
        rs![arjob_sub_report] = Me.lstSubReport.List(i)
        rs![arjob_sel_formula] = NullToS(Me.txtSubSel(i))
        rs.Update
    Next i

SJ_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    MsgBox "Job has been Saved.", vbInformation, GetAppTitle
    Exit Sub
    
SJ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJ_END
End Sub
Private Sub GetJobInfo(jID As Long)

    Dim rs                  As ADODB.Recordset
    Dim rsOpen              As Boolean
    Dim rsSQL               As String
    
    Dim i                   As Integer
    Dim x                   As String
    Dim b                   As Boolean
    Dim rID                 As Long
    
    Dim dTxt                As String
    
    Dim osp                 As VB6MousePointer
    
    On Error GoTo GJI_ERR
    osp = GetMousePointer
    rsOpen = False
    dTxt = ""
    ClearJobFields
    
    rsSQL = "select * from vw_AR_JobsExplode_Hdr where arjob_id=" & jID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        If Not .EOF Then
            Me.txtJobDesc = ![arjob_desc]
            If ![arjob_disabled] Then
                Me.chkJobDisabled = 1
                dTxt = "*DISABLED*" & vbCrLf
            Else
                Me.chkJobDisabled = 0
            End If
            dTxt = dTxt & "ID: " & ![arjob_id]
            dTxt = dTxt & vbCrLf & "Job Name: " & ![arjob_desc]
            x = ![arpt_folder]
            If Right$(x, 1) <> "\" Then x = x & "\"
            x = x & ![arpt_filename]
            dTxt = dTxt & vbCrLf & "Report file path: " & x
            rID = ![arpt_id]
            Me.txtJobRptID = rID
            GetReportByID rID   'Load the report frame
            Me.txtDestSubject = NullToS(![arjob_dest_subject])
            Me.cmbDatabase = ![arjob_database]
            Me.txtJobCatID = ![arjobcat_id]
            Me.txtJobID = ![arjob_id]
            Me.txtQueueID = intNullToZero(![arq_id])
            SetBatchQueue
            Me.txtJobType = intNullToZero(![arjt_id])
            If Me.txtJobType = 0 Then Me.txtJobType = 1
            Me.txtJobFormula = NullToS(![arjob_formula])
            dTxt = dTxt & vbCrLf & "Report internal name: " & ![arpt_desc]
            dTxt = dTxt & vbCrLf & "Report ID:" & ![arpt_id]
            dTxt = dTxt & vbCrLf & "Report Category: " & ![arcat_desc]
            dTxt = dTxt & vbCrLf & "Report Sub-Category: " & ![arsubcat_desc]
            dTxt = dTxt & vbCrLf & "Database: " & NullToS(![arjob_database])
            dTxt = dTxt & vbCrLf & "Job Category: " & ![arjobcat_desc]
            dTxt = dTxt & vbCrLf & "Priority: " & intNullToZero(![arjob_priority])
            dTxt = dTxt & vbCrLf & "Batch Queue: " & ![QueueName]
            dTxt = dTxt & vbCrLf & "Scheduling: " & vbCrLf & ![RunWhen]
            Me.txtDispJob = dTxt
            Me.txtDispJob.Visible = True
            
            If Not vb6IsNull(![arjob_notBefore]) Then Me.dtpNotBefore.Value = ![arjob_notBefore]
            If Not vb6IsNull(![arjob_notAfter]) Then Me.dtpNotAfter.Value = ![arjob_notAfter]
            If Not vb6IsNull(![arjob_run_at_date]) Then Me.dtpRunAtDate.Value = ![arjob_run_at_date]
        
            If Not vb6IsNull(![arjob_run_time]) Then
                Me.dtpRunTime(0).Value = _
                    Format(![arjob_run_time], "hh:mm:ss")
            End If
            If Not vb6IsNull(![arjob_run_notBeforeTime]) Then
                Me.dtpRunTime(1).Value = _
                    Format(![arjob_run_notBeforeTime], "hh:mm:ss")
            End If
            If Not vb6IsNull(![arjob_run_notAfterTime]) Then
                Me.dtpRunTime(2).Value = _
                    Format(![arjob_run_notAfterTime], "hh:mm:ss")
            End If

            If Not vb6IsNull(![arjob_run_interval]) Then
'                Me.dtpRunTime(3).Value = _
'                    Format(![arjob_run_interval], "hh:mm:ss")
                i = DatePart("h", ![arjob_run_interval])
                Me.lstRunHr(0) = i
                Me.lstRunHr(0).ListIndex = i
                i = DatePart("m", ![arjob_run_interval])
                Me.lstRunMin(0) = i
                Me.lstRunMin(0).ListIndex = i
            End If
            If vb6IsNull(![arjob_run_type]) Then
                Me.optJobType(0) = True
            Else
                If ![arjob_run_type] Then
                    Me.optJobType(0) = True
                End If
            End If
            optJobType_Click CInt(0)
            Me.txtJobPriority = intNullToZero(![arjob_priority])
            i = shortNullToZero(![arjob_run_every])
            If i = 0 Then
                Me.optRunEvery(0) = True
            Else
                If i = 1 Then
                    Me.optRunEvery(1) = True
                Else
                    Me.optRunEvery(2) = True
                End If
            End If
            Me.txtRunDays = NullToS(![arjob_run_days])
            If vb6IsNull(![arjob_run_on_day]) Then
                Me.cmbRunOnDay.ListIndex = 0
            Else
                Me.cmbRunOnDay.ListIndex = ![arjob_run_on_day] - 1
            End If
            Me.cmbRunWhen.ListIndex = intNullToZero(![arjob_run_on_type])
            Me.cmbRunDay.ListIndex = intNullToZero(![arjob_run_on_daynum])
            Me.txtRunMth = NullToS(![arjob_run_on_month])
            i = shortNullToZero(![arjob_run_when])
            If i = 0 Then
                Me.optRunWhen(0) = True
                
            Else
                If i = 1 Then
                    Me.optRunWhen(1) = True
                Else
                    Me.optRunWhen(2) = True
                End If
            End If
            
            Me.txtEmailTo(0) = NullToS(![arjob_emailto_1])
            Me.txtEmailTo(1) = NullToS(![arjob_emailto_2])
            Me.cmbEmailType(0).ListIndex = intNullToZero(![arjob_emailtype_1])
            Me.cmbEmailType(1).ListIndex = intNullToZero(![arjob_emailtype_2])
            If vb6IsNull(![arjob_dest_format]) Then
                Me.cmbOutFormat.ListIndex = cri_defFmtIdx
            Else
                Me.cmbOutFormat.ListIndex = ![arjob_dest_format]
            End If
            SetMonthCheck Me.txtRunMth
            SetDayCheck Me.txtRunDays
            
            If ![arjt_id] = 1 Then
                GetCrystalReportProperties CLng(Me.txtJobRptID)
                SetJobFields True
                SetRpt
                Me.txtAppID = 0
                SetApp
            ElseIf ![arjt_id] = 4 Then
                SetJobFields True
                'cmbJobRpt.Visible = False
                SetRpt
                Me.txtAppID = 0
                SetApp
            Else
                SetJobFields False
                Me.txtAppID = ![arpt_id]
                SetApp
            End If
            SetJobCat
            ''SetDeliv
            SetJobType
            Me.txtNotes = ![arjob_notes]
            
            ' dc-mod #1582
            Me.tabStripJobs.tabs(10).HighLighted = (Len(Me.txtNotes) > 0)
            ' end
            
        End If
    End With
    
    ' APP-2433
    SetJobSchedulerControl (jID)
    ' END
    
GJI_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
GJI_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GJI_END
End Sub
Private Sub LoadRunHistory(histType As String, keyID As Long)
    Dim rsSQL               As String
    Dim i                   As Integer
    Dim osp                 As VB6MousePointer
    
    On Error GoTo LRH_ERR
    osp = GetMousePointer
    
    Set hstRS = New ADODB.Recordset
    If histType = "XX" Then 'This code will clear the datagrid control
        rsSQL = "select arjob_desc as Job, " & _
                "RptApp as ReportApp, " & _
                "arhst_run_date as RunDate, " & _
                "Run_status as RunStatus, " & _
                "RunTime, " & _
                "arhst_run_msg as Messages " & _
                "from vw_AR_ExplodeRunHist " & _
                "where arjob_id=-9999"
    ElseIf histType = "J" Then
        rsSQL = "select arjob_desc as Job, " & _
                "RptApp as ReportApp, " & _
                "arhst_run_date as RunDate, " & _
                "Run_status as RunStatus, " & _
                "RunTime, " & _
                "arhst_run_msg as Messages " & _
                "from vw_AR_ExplodeRunHist " & _
                "where arjob_id=" & keyID & _
                " order by arhst_run_date"
    Else
        rsSQL = "select arjob_desc as Job, " & _
                "RptApp as ReportApp, " & _
                "arhst_run_date as RunDate, " & _
                "Run_status as RunStatus, " & _
                "RunTime, " & _
                "arhst_run_msg as Messages " & _
                "from vw_AR_ExplodeRunHist " & _
                "where arpt_id=" & keyID & _
                " order by arhst_run_date"
    End If
    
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
Private Sub SetMonthCheck(strMthText As String)

    Dim i       As Integer
    Dim l       As Integer
    Dim x       As String
    Dim mTxt    As String
    
    mTxt = NullToS(strMthText)
    l = Len(mTxt)
    For i = Me.chkRunMonth.LBound To Me.chkRunMonth.UBound - 1
        Me.chkRunMonth(i) = 0
        If i < l Then
            x = ""
            x = mId$(mTxt, CLng(i + 1), 1)
            If x = "Y" Then Me.chkRunMonth(i) = 1
        End If
    Next i
End Sub
Private Sub SetDayCheck(strDayText As String)

    Dim i       As Integer
    Dim l       As Integer
    Dim x       As String
    Dim mTxt    As String
    
    mTxt = NullToS(strDayText)
    l = Len(mTxt)
    For i = Me.DayOpt.LBound To Me.DayOpt.UBound - 1
        Me.DayOpt(i) = 0
        If i < l Then
            x = ""
            x = mId$(mTxt, CLng(i + 1), 1)
            If x = "Y" Then Me.DayOpt(i) = 1
        End If
    Next i
End Sub
Private Sub DayOpt_Click(Index As Integer)
    
    Dim i       As Integer
    Dim v       As Integer
    Dim a       As Integer
    Dim tmpM    As String * 7
    Dim x       As String
    
    v = Me.DayOpt(Index)
    If Index = Me.DayOpt.UBound Then
        For i = Me.DayOpt.LBound To Me.DayOpt.UBound - 1
            Me.DayOpt(i) = v
        Next i
    Else
        a = v
        i = Me.DayOpt.LBound
        Do Until a <> v Or (i > Me.DayOpt.UBound - 2)
            If i <> Index Then a = Me.DayOpt(i)
            i = i + 1
        Loop
    End If
    tmpM = Space(7)
    x = ""
    For i = Me.DayOpt.LBound To Me.DayOpt.UBound - 1
        If Me.DayOpt(i) = 1 Then
            x = x & "Y"
        Else
            x = x & "N"
        End If
    Next i
    Me.txtRunDays = x
    
End Sub
Private Sub txtDestSubject_DblClick()
    If CalcLen(Me.txtJobDesc) > 0 Then Me.txtDestSubject = Me.txtJobDesc
End Sub
Private Sub txtJobDesc_DblClick()
    If Me.cmbJobType.ListIndex = 0 Then
        Me.txtJobDesc = Me.cmbJobRpt
    Else
        Me.txtJobDesc = Me.cmbJobApp
    End If
    If CalcLen(Me.txtDestSubject) < 1 Then Me.txtDestSubject = Me.txtJobDesc
End Sub
Private Sub txtJobFormula_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        Me.txtJobFormula.enabled = False
        pMenVal = ""
        txtJobFormula_MouseUp Button, Shift, x, Y
    End If
End Sub
Private Sub txtJobFormula_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim t       As String
    Dim l       As Long
    Dim s       As Long
    If Button = vbRightButton Then
        Me.txtJobFormula.enabled = True
        PopupMenu menFunct
        If Len(pMenVal) > 0 Then
            s = Me.txtJobFormula.SelStart
            l = Len(Me.txtJobFormula)
            t = ""
            If s > 0 Then t = Left$(Me.txtJobFormula, s)
            t = t & pMenVal
            If l > Me.txtJobFormula.SelStart Then
                t = t & Right$(Me.txtJobFormula, l - Me.txtJobFormula.SelStart)
            End If
            Me.txtJobFormula = t
        End If
    End If
End Sub
Private Sub txtJobPriority_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 8 And KeyAscii <> 13 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub
Private Sub TestParams()

    Dim tmpf        As frmARParamTest
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rStat       As Long
    
    rsOpen = False
    On Error GoTo TP_ERR
    
    With crpParRS
        If (.BOF And .EOF) Then GoTo TP_END
        .MoveFirst
        Set rs = New ADODB.Recordset
        rs.fields.Append "ParamName", adVarChar, 255, adFldMayBeNull
        rs.fields.Append "ParamValue", adVarChar, 255, adFldMayBeNull
        rs.fields.Append "ComputedValue", adVarChar, 255, adFldMayBeNull
        rs.fields.Append "DecodeStatus", adVarChar, 255, adFldMayBeNull
        rs.Open
        Do Until .EOF
            rs.AddNew
            rs![ParamName] = ![ParameterFieldName]
            rs![ParamValue] = ![Value]
            rs![ComputedValue] = DecodeArgumentFunction(rStat, NullToS(rs![ParamValue]), Now())
            rs![DecodeStatus] = ARGStatMsg(rStat)
            rs.Update
            .MoveNext
        Loop
        If Not (rs.EOF And rs.BOF) Then rs.MoveFirst
    End With
    
    Set tmpf = New frmARParamTest
    With tmpf
        Set .dcPars.Recordset = rs
        .grdPars.Refresh
        .Show vbModal, Me
    End With
    
TP_END:
    On Error Resume Next
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
TP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo TP_END
End Sub
Private Sub txtJobTrigger_Change()
    GetJobInfo CLng(Me.txtJobTrigger)
End Sub
'APP-2433
Private Sub SetJobSchedulerControl(jID As Long)
    
    If bJobScheduler = True Then
        ' default
         Dim i As Integer
        For i = Me.frameTJob.LBound + 1 To Me.frameTJob.UBound
            Me.frameTJob(i).enabled = False
        Next i
        For i = Me.cmdJobSave.LBound + 1 To Me.cmdJobSave.UBound
            Me.cmdJobSave(i).enabled = False
        Next i
        Me.cmdClearAppHist.enabled = False
        Me.cmdRefreshAppHist.enabled = False
        Me.cmdCopyMain.enabled = False
        Me.cmdClearHist.enabled = False
        Me.cmdRefreshHist.enabled = False
        Me.cmdTestFunc.enabled = False
        Me.cmdTestFormulaF.enabled = False
        Me.chkJobDisabled.enabled = False
        If jID = 0 Then
            ' not selected
            Me.cmdJobAdd.enabled = False
            Me.cmdJobCopy.enabled = False
            Me.cmdJobSave(0).enabled = False
            Me.cmdRunJobNow.enabled = False
            Me.cmdOutput.enabled = False
            Me.cmdJobCat.enabled = False
            bJobTempEdit = False
        ElseIf jID > 0 Then
            ' schedule job
            Me.cmdJobAdd.enabled = False
            Me.cmdJobCopy.enabled = True
            Me.cmdJobSave(0).enabled = False
            Me.cmdRunJobNow.enabled = True
            Me.cmdOutput.enabled = True
            Me.cmdJobCat.enabled = False
            bJobTempEdit = False
            ' APP-2971
            Me.frameTJob(1).enabled = True
            Me.frameTJob(2).enabled = True
            ' END
        Else
            ' temp job
            Me.frameTJob(1).enabled = True
            Me.frameTJob(2).enabled = True
            Me.cmdJobAdd.enabled = False
            Me.cmdJobCopy.enabled = True
            Me.cmdJobSave(0).enabled = True
            Me.cmdJobSave(1).enabled = True
            Me.cmdJobSave(2).enabled = True
            Me.cmdTestFunc.enabled = True
            Me.cmdTestFormulaF.enabled = True
            Me.cmdRunJobNow.enabled = True
            Me.cmdOutput.enabled = True
            Me.cmdJobCat.enabled = False
            bJobTempEdit = True
        End If
    End If

End Sub
'END
