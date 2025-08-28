VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARScheduler 
   Caption         =   "Auto Reports Scheduler"
   ClientHeight    =   4290
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   ScaleHeight     =   4290
   ScaleWidth      =   9495
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      Caption         =   "execute"
      Height          =   2655
      Index           =   1
      Left            =   0
      TabIndex        =   2
      Top             =   1440
      Width           =   8175
      Begin VB.CommandButton cmdRefresh 
         Height          =   375
         Index           =   1
         Left            =   7560
         Picture         =   "frmARScheduler.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   44
         ToolTipText     =   "Refresh"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdJobReleaseX 
         Caption         =   "Release Job"
         Height          =   375
         Left            =   5880
         TabIndex        =   42
         Top             =   240
         Width           =   1455
      End
      Begin MSDataGridLib.DataGrid grdExecuteQueue 
         Bindings        =   "frmARScheduler.frx":014A
         Height          =   1695
         Left            =   240
         TabIndex        =   41
         Top             =   720
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   2990
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BorderStyle     =   0
         ForeColor       =   4210688
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   0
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
      Begin MSAdodcLib.Adodc dcXQueue 
         Height          =   375
         Left            =   2040
         Top             =   240
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   16384
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "dcXQueue"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.CommandButton cmdJobHoldX 
         Caption         =   "Hold Job"
         Height          =   375
         Left            =   4320
         TabIndex        =   27
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblQueueName 
         Caption         =   "Execute Queue"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "input"
      Height          =   2655
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   1200
      Width           =   8175
      Begin VB.CommandButton cmdRefresh 
         Height          =   375
         Index           =   0
         Left            =   7440
         Picture         =   "frmARScheduler.frx":0161
         Style           =   1  'Graphical
         TabIndex        =   43
         ToolTipText     =   "Refresh"
         Top             =   240
         Width           =   375
      End
      Begin MSDataGridLib.DataGrid grdInputQueue 
         Bindings        =   "frmARScheduler.frx":02AB
         Height          =   1695
         Left            =   120
         TabIndex        =   40
         Top             =   720
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   2990
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BorderStyle     =   0
         ForeColor       =   4194304
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   0
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
      Begin VB.CommandButton cmdJobReleaseI 
         Caption         =   "Release Job"
         Height          =   375
         Left            =   5880
         TabIndex        =   29
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton cmdJobHoldI 
         Caption         =   "Hold Job"
         Height          =   375
         Left            =   4320
         TabIndex        =   28
         Top             =   240
         Width           =   1335
      End
      Begin MSAdodcLib.Adodc dcIQueue 
         Height          =   375
         Left            =   2040
         Top             =   240
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   4194304
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "dcIQueue"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Label lblQueueName 
         Caption         =   "Input Queue"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   30
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "history"
      Height          =   2775
      Index           =   3
      Left            =   1080
      TabIndex        =   45
      Top             =   840
      Width           =   9255
      Begin MSDataGridLib.DataGrid grdHist 
         Bindings        =   "frmARScheduler.frx":02C2
         Height          =   1575
         Left            =   120
         TabIndex        =   52
         Top             =   600
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   2778
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BorderStyle     =   0
         ForeColor       =   16512
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   0
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.CommandButton cmdRefresh 
         Height          =   375
         Index           =   2
         Left            =   3480
         Picture         =   "frmARScheduler.frx":02D7
         Style           =   1  'Graphical
         TabIndex        =   53
         ToolTipText     =   "Refresh"
         Top             =   360
         Width           =   375
      End
      Begin MSAdodcLib.Adodc dcHist 
         Height          =   330
         Left            =   6840
         Top             =   360
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   315
         Left            =   5160
         TabIndex        =   51
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58130433
         CurrentDate     =   37725
      End
      Begin VB.Frame frameViewOrder 
         Caption         =   "View Order"
         Height          =   615
         Left            =   120
         TabIndex        =   47
         Top             =   240
         Width           =   3255
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Report"
            Height          =   255
            Index           =   2
            Left            =   2040
            TabIndex        =   50
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Date"
            Height          =   255
            Index           =   1
            Left            =   1080
            TabIndex        =   49
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optHistOrder 
            Caption         =   "Job"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   48
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Label Label2 
         Caption         =   "Start Date"
         Height          =   255
         Left            =   4080
         TabIndex        =   46
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "Settings"
      Height          =   2295
      Index           =   2
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   8175
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   6960
         Locked          =   -1  'True
         TabIndex        =   38
         Top             =   1440
         Width           =   935
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   6960
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   1200
         Width           =   935
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   6960
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   960
         Width           =   935
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   6960
         Locked          =   -1  'True
         TabIndex        =   35
         Top             =   720
         Width           =   935
      End
      Begin VB.CommandButton cmdStopAllQueues 
         Caption         =   "Stop All Queues"
         Height          =   375
         Left            =   5880
         TabIndex        =   34
         Top             =   1800
         Width           =   1815
      End
      Begin VB.CommandButton cmdStartAllQueues 
         Caption         =   "Start All Queues"
         Height          =   375
         Left            =   3600
         TabIndex        =   33
         Top             =   1800
         Width           =   1815
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   1440
         Width           =   1095
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   1200
         Width           =   1095
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   21
         Top             =   1440
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   2
         Left            =   2880
         TabIndex        =   20
         Top             =   1200
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   19
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   0
         Left            =   2880
         TabIndex        =   18
         Top             =   720
         Width           =   615
      End
      Begin VB.CommandButton cmdCycSet 
         Caption         =   "Set cycle times as above"
         Height          =   375
         Left            =   480
         TabIndex        =   17
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   3
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   16
         Text            =   "txtRunStatus"
         Top             =   1440
         Width           =   2095
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   2
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   15
         Text            =   "txtRunStatus"
         Top             =   1200
         Width           =   2095
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   1
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   "txtRunStatus"
         Top             =   960
         Width           =   2095
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "txtRunStatus"
         Top             =   720
         Width           =   2095
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   3
         Left            =   1920
         TabIndex        =   12
         Top             =   1440
         Width           =   855
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   2
         Left            =   1920
         TabIndex        =   11
         Top             =   1200
         Width           =   855
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   1
         Left            =   1920
         TabIndex        =   10
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   0
         Left            =   1920
         TabIndex        =   9
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Usage"
         Height          =   255
         Index           =   6
         Left            =   7200
         TabIndex        =   39
         Top             =   480
         Width           =   615
      End
      Begin VB.Label lblQueueName 
         Caption         =   "Settings"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   32
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Ticks"
         Height          =   255
         Index           =   5
         Left            =   6000
         TabIndex        =   26
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Cycle Times"
         Height          =   255
         Index           =   4
         Left            =   1920
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Housekeeping"
         Height          =   255
         Index           =   3
         Left            =   480
         TabIndex        =   7
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Execute"
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   6
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Submitter"
         Height          =   255
         Index           =   1
         Left            =   480
         TabIndex        =   5
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Queue Displays"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1720
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   3
      Left            =   5280
      Top             =   120
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   2
      Left            =   4800
      Top             =   120
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   1
      Left            =   4320
      Top             =   120
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   0
      Left            =   3960
      Top             =   120
   End
End
Attribute VB_Name = "frmARScheduler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cMinSWidth                As Long = 9405
Const cMinSHeight               As Long = 4695


Private Sub cmdCycSet_Click()
    Dim i   As Integer
    On Error Resume Next
    For i = Me.txtCyc.LBound To Me.txtCyc.UBound
        Me.timerCycle(i).Interval = CLng(Me.txtCyc(i)) * 1000
        If Err <> 0 Then
            EHandler Err.Number, Err.Description
        End If
    Next i
    Me.cmdCycSet.Enabled = False
End Sub
Private Sub cmdJobHoldI_Click()
    SetJobStatus iqRS![jobSeq], iqRS![QStatus], 2
End Sub
Private Sub SetJobStatus(jbID As Long, oldStat As String, newStat As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As Integer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = Screen.MousePointer
    Screen.MousePointer = vbHourglass
    
    rsSQL = "select arsched_id,arsched_flag, " & _
        "dbo.fn_AR_DecodeSchedFlag(arsched_flag) as OldStat " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error location JobID=" & jbID, vbCritical, App.Title
            GoTo SJS_END
        End If
        If ![oldStat] <> oldStat Then
            MsgBox "Error changing status." & vbCrLf & vbCrLf & _
                "Status has altered since last screen refresh.", vbInformation, App.Title
            GoTo SJS_END
        End If
        ![arsched_flag] = newStat
        .Update
        UpdateInputQ
    End With
    
SJS_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    EHandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Private Sub cmdJobReleaseI_Click()
    SetJobStatus iqRS![jobSeq], iqRS![QStatus], 1
End Sub
Private Sub cmdRefresh_Click(Index As Integer)
    UpdateInputQ
    UpdateExecuteQ
    UpdateHistory
End Sub
Private Sub cmdStopStart_Click(Index As Integer)
    With Me.cmdStopStart(Index)
        If .Caption = "Stop" Then
            .Caption = "Start"
            Me.timerCycle(Index).Enabled = False
            Me.txtRunStatus(Index) = "Paused"
        Else
            .Caption = "Stop"
            exeInModule(Index) = 0
            exeTick(Index) = 0
            Me.txtCyc(Index) = Me.timerCycle(Index).Interval / 1000
            Me.txtRunTick(Index) = 0
            Me.timerCycle(Index).Enabled = True
            Me.txtRunStatus(Index) = "Running"
        End If
    End With
End Sub
Private Sub cmdStartAllQueues_Click()
    Dim Index       As Integer
    For Index = Me.cmdStopStart.LBound To Me.cmdStopStart.UBound
        If Me.cmdStopStart(Index).Caption = "Start" Then
            cmdStopStart_Click Index
        End If
    Next Index
End Sub
Private Sub cmdStopAllQueues_Click()
    Dim Index       As Integer
    For Index = Me.cmdStopStart.LBound To Me.cmdStopStart.UBound
        If Me.cmdStopStart(Index).Caption = "Stop" Then
            cmdStopStart_Click Index
        End If
    Next Index
End Sub
Private Sub dcHist_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    Me.dcHist.Caption = Me.dcHist.Recordset.AbsolutePosition & " of " & hCount
End Sub
Private Sub dcIQueue_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x   As String
    On Error Resume Next
    x = ""
    With Me.dcIQueue
        x = .Recordset.AbsolutePosition
        x = x & " of "
        x = x & iqCount
        .Caption = x
    End With
    With Me.dcIQueue.Recordset
        Me.cmdJobHoldI.Enabled = False
        Me.cmdJobReleaseI.Enabled = False
        If iqCount > 0 Then
            If .AbsolutePosition = adPosBOF _
                Or .AbsolutePosition = adPosEOF _
                Or .AbsolutePosition = adPosUnknown Then
            Else
                'Enable buttons
                If .Fields("QStatus") = "Pending" Then
                    Me.cmdJobHoldI.Enabled = True
                Else
                    If .Fields("QStatus") = "Held" Then
                        Me.cmdJobReleaseI.Enabled = True
                    End If
                End If
                
            End If
        End If
    End With
End Sub
Private Sub dcxQueue_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim x   As String
    On Error Resume Next
    x = ""
    With Me.dcXQueue
        x = .Recordset.AbsolutePosition
        x = x & " of "
        x = x & xqCount
        .Caption = x
    End With
    With Me.dcXQueue.Recordset
        Me.cmdJobHoldX.Enabled = False
        Me.cmdJobReleaseX.Enabled = False
        If xqCount > 0 Then
            If .AbsolutePosition = adPosBOF _
                Or .AbsolutePosition = adPosEOF _
                Or .AbsolutePosition = adPosUnknown Then
            Else
                'Enable buttons
                If .Fields("QStatus") = "Pending" Then
                    Me.cmdJobHoldX.Enabled = True
                Else
                    If .Fields("QStatus") = "Held" Then
                        Me.cmdJobReleaseX.Enabled = True
                    End If
                End If
                
            End If
        End If
    End With
End Sub

Private Sub Form_Load()
    Dim i           As Integer
    
    xqCount = 0
    iqCount = 0
    Me.Height = cMinSHeight
    Me.Width = cMinSWidth
    Me.timerCycle(0).Interval = gCycleSec_INTERACTIVE
    Me.timerCycle(1).Interval = gCycleSec_SUBMIT
    Me.timerCycle(2).Interval = gCycleSec_EXECUTE
    Me.timerCycle(3).Interval = gCycleSec_CLEANUP
    Me.dtpStartDate.Value = Date
    Me.optHistOrder(0) = True
    
    For i = 0 To maxQ - 1
        Me.timerCycle(i).Enabled = False
        Me.cmdStopStart(i).Caption = "Start"
        Me.txtRunStatus(i) = "Paused"
        Me.txtCyc(i) = Me.timerCycle(i).Interval / 1000
        exeNext(i) = Now
        exeTick(i) = 0
        exeInModule(i) = 0
    Next i
    
    With Me.TabStrip1.Tabs
        .Clear
        .Add 1, "INPUT", "Input Queue"
        .Add 2, "EXECUTE", "Execute Queue"
        .Add 3, "SETTINGS", "Settings"
        .Add 4, "HISTORY", "History"
    End With
    
    UpdateInputQ
    UpdateExecuteQ
    UpdateHistory
    SetTab1Frame "INPUT"
    
End Sub
Private Sub Form_Resize()
    Dim i       As Integer
    
    If Me.Height < cMinSHeight Then Me.Height = cMinSHeight
    If Me.Width < cMinSWidth Then Me.Width = cMinSWidth
    
    With Me.TabStrip1
        .Top = 0
        .Left = 0
        .Width = Me.Width - 150
        .Height = Me.Height - 450
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).Top = .ClientTop
            Me.frameTabs(i).Height = .ClientHeight
            Me.frameTabs(i).Width = .ClientWidth
            Me.frameTabs(i).BorderStyle = 0
            Me.frameTabs(i).Caption = ""
        Next i
    End With
    With Me.grdExecuteQueue
        .Width = Me.frameTabs(0).Width - (.Left + 50)
        .Top = Me.lblQueueName(0).Top + Me.lblQueueName(0).Height + 50
        .Height = Me.frameTabs(0).Height - (.Top + 300)
        Me.grdInputQueue.Width = .Width
        Me.grdInputQueue.Height = .Height
        Me.grdInputQueue.Top = .Top
        Me.grdInputQueue.Left = .Left
        Me.grdHist.Left = Me.frameViewOrder.Left
        Me.grdHist.Width = Me.frameTabs(0).Width - (Me.grdHist.Left + 50)
        Me.grdHist.Top = Me.frameViewOrder.Top + Me.frameViewOrder.Height + 50
        Me.grdHist.Height = Me.frameTabs(0).Height - (Me.grdHist.Top + 50)
    End With
    SetInputQWidths
    SetExecuteQWidths
End Sub
Private Sub optHistOrder_Click(Index As Integer)
    UpdateHistory
End Sub
Private Sub TabStrip1_Click()
    Dim i   As Integer
    Dim j   As Integer
    SetTab1Frame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub SetTab1Frame(tKey As String)
    Dim i       As Integer
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    Select Case tKey
        Case "INPUT"
            Me.frameTabs(0).Visible = True
        Case "EXECUTE"
            Me.frameTabs(1).Visible = True
        Case "SETTINGS"
            Me.frameTabs(2).Visible = True
        Case "HISTORY"
            Me.frameTabs(3).Visible = True
    End Select
End Sub
Private Sub timerCycle_Timer(Index As Integer)
    Select Case Index
        Case 0
            Update_Screens Index
        Case 1
            Submit_Jobs Index
        Case 2
            Schedule_Job Index
        Case 3
            Cleanup_Queues Index
    End Select
End Sub
Private Sub Update_Screens(Index As Integer)

    On Error GoTo TR_ERR
    
    TimerPassStart Index
    If Now() < exeNext(Index) Then GoTo TR_END
    
    UpdateInputQ
    UpdateExecuteQ
    UpdateHistory
    TimerPassEnd Index
    
TR_END:
    Exit Sub
TR_ERR:
    EHandler Err.Number, Err.Description
    GoTo TR_END
End Sub
Private Sub Cleanup_Queues(Index As Integer)
    On Error GoTo TR_ERR
    TimerPassStart Index
    If Now() < exeNext(Index) Then GoTo TR_END
    CleanupJobQueues
    TimerPassEnd Index
TR_END:
    On Error Resume Next
    Exit Sub
TR_ERR:
    EHandler Err.Number, Err.Description
    GoTo TR_END
End Sub
Private Sub TimerPassEnd(Index As Integer)
    
    TimerPassEndOff Index
    
    Me.txtRunStatus(Index) = "Iterations=" & _
        exeInModule(Index)
    Me.txtRunStatus(Index).Refresh
    Me.txtRunTick(Index) = exeTick(Index)
    Me.txtRunTick(Index).Refresh
    UpdateUsage
    
End Sub
Private Sub UpdateUsage()
    
    Dim i       As Integer
    Dim t       As Double
    Dim w       As Double
    Dim d       As Double
    
    t = 0#
    w = 0#
    For i = 0 To maxQ - 1
        t = t + CDbl(exeTick(i))
        w = w + CDbl(exeTick(i) * exeCycle(i))
    Next i
    For i = 0 To maxQ - 1
        If w <> 0# Then
            d = CDbl(exeTick(i) * exeCycle(i)) / w
        Else
            d = 0#
        End If
        Me.txtUsePct(i) = Format(d, "0.00%")
    Next i
End Sub



Private Sub UpdateInputQ()

    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As Integer
    
    On Error GoTo UIQ_ERR
    
    rsOpen = False
    osp = Screen.MousePointer
    rsSQL = "usp_AR_ListQueuedJobs"
    iqCount = 0
    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Set iqRS = Nothing
    Set iqRS = New ADODB.Recordset
    Me.dcIQueue.Caption = ""
'    Set Me.dcIQueue.Recordset = New ADODB.Recordset
    
    With iqRS
        .Fields.Append "JobSeq", adInteger, 4, adFldMayBeNull
        .Fields.Append "QStatus", adVarChar, 20, adFldMayBeNull
        .Fields.Append "Priority", adInteger, 4, adFldMayBeNull
        .Fields.Append "JobName", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Submitted", adDate, 8, adFldMayBeNull
        .Fields.Append "MsgText", adVarChar, 255, adFldMayBeNull
        .Open
    End With
  
    Screen.MousePointer = vbHourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gADOconn)
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        If .EOF Then
            iqRS.AddNew
            iqRS.Fields("JobSeq") = 0
            iqRS.Fields("JobName") = "{Empty queue}"
            iqRS.Update
            iqCount = 0
        Else
            Do Until .EOF
                iqRS.AddNew
                iqRS.Fields("JobSeq") = ![arsched_id]
                iqRS.Fields("QStatus") = ![QStatus]
                iqRS.Fields("JobName") = ![arjob_desc]
                iqRS.Fields("Submitted") = ![arsched_submitted]
                iqRS.Fields("Priority") = 0
                l = DateDiff("s", iqRS.Fields("Submitted"), Now())
                x = ""
                If ![arsched_flag] = 1 Then
                    x = x & " Waiting="
                Else
                    x = x & " Held For="
                End If
                x = x & SecsToHMSstring(l)
                iqRS![MsgText] = x
                
                iqRS.Update
                iqCount = iqCount + 1
                .MoveNext
            Loop
        End If
    End With
    
    With iqRS
        If Not (.BOF And .EOF) Then .MoveFirst
    End With
    Set Me.dcIQueue.Recordset = iqRS
    Me.dcIQueue.Recordset.MoveFirst
    Me.grdInputQueue.Refresh
    SetInputQWidths
    
UIQ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
UIQ_ERR:
    EHandler Err.Number, Err.Description
    GoTo UIQ_END
End Sub
Private Sub UpdateExecuteQ()

    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As Integer
    
    On Error GoTo UXQ_ERR
    
    rsOpen = False
    osp = Screen.MousePointer
    rsSQL = "usp_AR_ListExecuteQueue"
    
    Me.cmdJobReleaseI.Enabled = False
    Me.cmdJobHoldX.Enabled = False
    Me.cmdJobHoldI.Enabled = False
    
    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Me.dcXQueue.Caption = ""
    Set xqRS = Nothing
    Set xqRS = New ADODB.Recordset
'    Set Me.dcXQueue.Recordset = Nothing
    
    With xqRS
        .Fields.Append "JobSeq", adInteger, 4, adFldMayBeNull
        .Fields.Append "QStatus", adVarChar, 20, adFldMayBeNull
        .Fields.Append "Priority", adInteger, 4, adFldMayBeNull
        .Fields.Append "JobName", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Submitted", adDate, 8, adFldMayBeNull
        .Fields.Append "Started", adDate, 8, adFldMayBeNull
        .Fields.Append "MsgText", adVarChar, 255, adFldMayBeNull
        .Open
    End With
    
    Screen.MousePointer = vbHourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gADOconn)
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        If .EOF Then
            xqRS.AddNew
            xqRS.Fields("JobSeq") = 0
            xqRS.Fields("JobName") = "{Empty queue}"
            xqRS.Update
        Else
            Do Until .EOF
                x = _
                    "JobSeq=" & ![arsched_id] & " " & ![QStatus] & _
                    " JobName=" & Trim$(![arjob_desc]) & _
                    " Submitted=" & Format(![arsched_submitted], "ddMMMyy hh:mm:ss")
                xqRS.AddNew
                xqRS.Fields("JobSeq") = ![arsched_id]
                xqRS.Fields("QStatus") = ![QStatus]
                xqRS.Fields("JobName") = ![arjob_desc]
                xqRS.Fields("Submitted") = ![arsched_submitted]
                xqRS.Fields("Started") = ![arsched_started]
                xqRS.Fields("Priority") = 0
                x = ""
                If ![arsched_flag] = 3 Then
                    x = x & " Started=" & Format(![arsched_started], "ddMMMyy hh:mm:ss")
                    l = DateDiff("s", ![arsched_started], Now())
                    x = x & " Elapsed=" & SecsToHMSstring(l)
                Else
                    l = DateDiff("s", ![arsched_submitted], Now())
                    x = x & " Delay=" & SecsToHMSstring(l)
                End If
                xqRS![MsgText] = x
                xqRS.Update
                .MoveNext
            Loop
        End If
    End With
    
    With xqRS
        If Not (.BOF And .EOF) Then .MoveFirst
    End With
    Set Me.dcXQueue.Recordset = xqRS
    Me.dcXQueue.Recordset.MoveFirst
    Me.grdExecuteQueue.Refresh
    SetExecuteQWidths
    
UXQ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
UXQ_ERR:
    EHandler Err.Number, Err.Description
    GoTo UXQ_END
End Sub
Private Sub UpdateHistory()

    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim rsOpen          As Boolean
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As Integer
    
    On Error GoTo UH_ERR
    rsOpen = False
    hCount = 0
    osp = Screen.MousePointer
    rsSQL = "select arhst_run_date as RunTime, " & _
            "RunStatus, " & _
            "arjob_id as JobID, " & _
            "arhst_run_msg as Narrative, " & _
            "RunTime as Elapsed, " & _
            "arjob_desc as JobName, " & _
            "arpt_desc as ReportName " & _
            "from vw_AR_ViewRunHistory where arhst_run_date >=convert(datetime,'" & _
            Format(Me.dtpStartDate, "yyyy-mm-dd 00:00:00") & "',102) "
    If Me.optHistOrder(0) Then rsSQL = rsSQL & "order by arjob_desc, arhst_run_date"
    If Me.optHistOrder(1) Then rsSQL = rsSQL & "order by arhst_run_date"
    If Me.optHistOrder(2) Then rsSQL = rsSQL & "order by arpt_desc, arhst_run_date"
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenStatic, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            .MoveLast
            hCount = .RecordCount
            .MoveFirst
        End If
    End With
    On Error Resume Next
    Set Me.dcHist.Recordset = rs
    Me.dcHist.Caption = Me.dcHist.Recordset.AbsolutePosition & " of " & hCount
    Me.grdHist.Refresh
    SetHistQWidths
    
UH_END:
    On Error Resume Next
    Screen.MousePointer = osp
    Exit Sub
UH_ERR:
    EHandler Err.Number, Err.Description
    GoTo UH_END
End Sub
Private Sub txtCyc_Change(Index As Integer)
    Me.cmdCycSet.Enabled = True
End Sub
Private Sub txtCyc_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii <> 8 And KeyAscii <> 13 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            KeyAscii = 0
        End If
    End If
End Sub
Private Sub SetInputQWidths()

    Dim i           As Integer
    Dim w           As Long
    Dim r           As Integer
    Dim c           As Integer
    Dim idx         As Integer
    
    With Me.grdInputQueue
        If .Columns.Count = 6 Then
            .Columns(0).Width = 740
            .Columns(1).Width = 850
            .Columns(2).Width = 750
            .Columns(3).Width = 2950
            .Columns(4).Width = 1950
            w = 0
            For i = 0 To 4
                w = w + .Columns(i).Width
            Next i
            w = .Width - (w + 450)
            If w < 300 Then w = 900
            .Columns(5).Width = w
            c = .Columns.Count
            r = iqCount
        End If
    End With
End Sub
Private Sub SetExecuteQWidths()
    Dim i           As Integer
    Dim w           As Long
    With Me.grdExecuteQueue
        If .Columns.Count = 7 Then
            .Columns(0).Width = 700
            .Columns(1).Width = 700
            .Columns(2).Width = 600
            .Columns(3).Width = 2950
            .Columns(4).Width = 1950
            .Columns(5).Width = 1950
            w = 0
            For i = 0 To 5
                w = w + .Columns(i).Width
            Next i
            w = .Width - (w + 450)
            If w < 300 Then w = 900
            .Columns(6).Width = w
        End If
    End With
End Sub
Private Sub SetHistQWidths()
    Dim i           As Integer
    Dim w           As Long
    With Me.grdHist
        If .Columns.Count = 7 Then
            .Columns(0).Width = 1950
            .Columns(1).Width = 1200
            .Columns(2).Width = 800
            .Columns(3).Width = 2000
            .Columns(4).Width = 1200
            .Columns(5).Width = 1200
            .Columns(6).Width = 1200
        End If
    End With
End Sub

