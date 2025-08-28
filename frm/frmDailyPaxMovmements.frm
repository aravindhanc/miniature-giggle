VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmDailyPaxMovements 
   Caption         =   "Daily VIP Roster"
   ClientHeight    =   6345
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8940
   Icon            =   "frmDailyPaxMovmements.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   8940
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtOfficeID 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   7320
      TabIndex        =   60
      Text            =   "0"
      Top             =   4080
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Frame frameTabs 
      Caption         =   "4"
      Height          =   1455
      Index           =   4
      Left            =   240
      TabIndex        =   39
      Top             =   2520
      Width           =   6255
      Begin VB.TextBox txtCoffeeTime 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   47
         ToolTipText     =   "Enter time as HHMM - no colon"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtNumCoffee 
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   41
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txtCoffeeName 
         Height          =   285
         Index           =   0
         Left            =   2160
         TabIndex        =   40
         Top             =   960
         Width           =   3855
      End
      Begin VB.Label Label2 
         Caption         =   "Time"
         Height          =   255
         Index           =   4
         Left            =   1320
         TabIndex        =   46
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Number of"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   45
         Top             =   360
         Width           =   855
      End
      Begin MSForms.SpinButton SpinCoffee 
         Height          =   315
         Left            =   2160
         TabIndex        =   44
         Top             =   360
         Width           =   615
         Size            =   "1085;556"
         Max             =   10
         Position        =   10
      End
      Begin VB.Label Label2 
         Caption         =   "Name"
         Height          =   255
         Index           =   2
         Left            =   2160
         TabIndex        =   43
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lblCoffeeNum 
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   42
         Top             =   960
         Width           =   375
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "3"
      Height          =   1215
      Index           =   3
      Left            =   720
      TabIndex        =   32
      Top             =   2520
      Width           =   5895
      Begin VB.TextBox txtChefName 
         Height          =   285
         Index           =   0
         Left            =   1920
         TabIndex        =   36
         Top             =   720
         Width           =   3855
      End
      Begin VB.TextBox txtNumChefs 
         Height          =   285
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblChefNum 
         Height          =   255
         Index           =   0
         Left            =   1440
         TabIndex        =   38
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label2 
         Caption         =   "Name of Chef"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   37
         Top             =   720
         Width           =   1095
      End
      Begin MSForms.SpinButton SpinChefs 
         Height          =   315
         Left            =   2880
         TabIndex        =   35
         Top             =   360
         Width           =   615
         Size            =   "1085;556"
         Max             =   10
         Position        =   10
      End
      Begin VB.Label Label2 
         Caption         =   "Number of Chefs"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   33
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "7"
      Height          =   1815
      Index           =   7
      Left            =   2520
      TabIndex        =   55
      Top             =   2160
      Width           =   5895
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   5
         Left            =   120
         TabIndex        =   56
         ToolTipText     =   "Right-click to insert Guide names"
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "8"
      Height          =   1815
      Index           =   8
      Left            =   840
      TabIndex        =   57
      Top             =   2520
      Width           =   5895
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   6
         Left            =   120
         TabIndex        =   58
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "6"
      Height          =   1815
      Index           =   6
      Left            =   1200
      TabIndex        =   53
      Top             =   2280
      Width           =   5895
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   4
         Left            =   120
         TabIndex        =   54
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "0"
      Height          =   1815
      Index           =   0
      Left            =   600
      TabIndex        =   23
      Top             =   2400
      Width           =   5535
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "1"
      Height          =   1815
      Index           =   1
      Left            =   360
      TabIndex        =   25
      Top             =   2280
      Width           =   5895
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   1
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "2"
      Height          =   1815
      Index           =   2
      Left            =   120
      TabIndex        =   30
      Top             =   2400
      Width           =   5895
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   2
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.Frame frameTabs 
      Caption         =   "5"
      Height          =   1815
      Index           =   5
      Left            =   120
      TabIndex        =   48
      Top             =   2400
      Width           =   6375
      Begin MSDataGridLib.DataGrid grdDat 
         Height          =   1455
         Index           =   3
         Left            =   120
         TabIndex        =   49
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   2566
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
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
   End
   Begin VB.PictureBox pBoxT 
      Align           =   1  'Align Top
      Height          =   2295
      Left            =   0
      ScaleHeight     =   2235
      ScaleWidth      =   8880
      TabIndex        =   6
      Top             =   0
      Width           =   8940
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   61
         Top             =   960
         Width           =   2415
      End
      Begin VB.CommandButton cmdLoad 
         Caption         =   "Load Reservations"
         Height          =   375
         Left            =   6960
         TabIndex        =   29
         Top             =   360
         Width           =   1695
      End
      Begin VB.ComboBox cmbSupplier 
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   2520
         TabIndex        =   15
         Top             =   960
         Width           =   4095
      End
      Begin VB.ComboBox cmbCity 
         Height          =   315
         Index           =   0
         Left            =   2520
         TabIndex        =   13
         Top             =   360
         Width           =   2415
      End
      Begin VB.ComboBox cmbDept 
         Height          =   315
         Left            =   120
         TabIndex        =   12
         Top             =   360
         Width           =   2415
      End
      Begin VB.TextBox txtODBCTimeout 
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   "30"
         Top             =   1800
         Width           =   615
      End
      Begin VB.TextBox txtOFName 
         Height          =   315
         Left            =   1800
         TabIndex        =   10
         ToolTipText     =   "Double-click to create new file name"
         Top             =   1440
         Width           =   6855
      End
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "..."
         Height          =   315
         Left            =   8280
         TabIndex        =   9
         ToolTipText     =   "Browse"
         Top             =   1800
         Width           =   375
      End
      Begin VB.CommandButton cmdCreateWB 
         Caption         =   "Create Workbook"
         Height          =   375
         Left            =   6960
         TabIndex        =   8
         Top             =   720
         Width           =   1695
      End
      Begin VB.CheckBox chkDelFirst 
         Alignment       =   1  'Right Justify
         Caption         =   "Delete file if it already exists?"
         Height          =   255
         Left            =   3360
         TabIndex        =   7
         Top             =   1800
         Width           =   2415
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   8400
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSComCtl2.DTPicker dtpXFRDate 
         Height          =   315
         Left            =   4920
         TabIndex        =   14
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   65470467
         CurrentDate     =   38099
      End
      Begin ComctlLib.ProgressBar ProgressBar1 
         Height          =   255
         Left            =   6960
         TabIndex        =   50
         Top             =   1080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   450
         _Version        =   327682
         Appearance      =   1
      End
      Begin VB.Label Label1 
         Caption         =   "Supplier"
         Height          =   255
         Index           =   3
         Left            =   2520
         TabIndex        =   62
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Supplier City"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   22
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Transfer Date"
         Height          =   255
         Index           =   1
         Left            =   4920
         TabIndex        =   21
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Operating City"
         Height          =   255
         Index           =   2
         Left            =   2520
         TabIndex        =   20
         Top             =   120
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Department"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   19
         Top             =   120
         Width           =   1335
      End
      Begin MSForms.SpinButton spinODBC 
         Height          =   315
         Left            =   2520
         TabIndex        =   18
         Top             =   1800
         Width           =   615
         Size            =   "1085;556"
         Min             =   10
         Max             =   900
         Position        =   10
         SmallChange     =   10
      End
      Begin VB.Label Label1 
         Caption         =   "Query Timeout (sec)"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   17
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Save Workbook as"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   16
         Top             =   1440
         Width           =   1695
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   2520
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   1508
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pboxB 
      Align           =   2  'Align Bottom
      Height          =   1815
      Left            =   0
      ScaleHeight     =   1755
      ScaleWidth      =   8880
      TabIndex        =   0
      Top             =   4530
      Width           =   8940
      Begin VB.ListBox lstGuides 
         BackColor       =   &H0000FFFF&
         ForeColor       =   &H00000000&
         Height          =   450
         Index           =   4
         Left            =   3600
         TabIndex        =   59
         Top             =   120
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.ListBox lstGuides 
         ForeColor       =   &H00000000&
         Height          =   1425
         Index           =   3
         Left            =   6600
         TabIndex        =   51
         Top             =   240
         Width           =   2175
      End
      Begin VB.ListBox lstGuides 
         ForeColor       =   &H00404080&
         Height          =   1425
         Index           =   2
         Left            =   4440
         TabIndex        =   27
         Top             =   240
         Width           =   2175
      End
      Begin VB.ListBox lstGuides 
         ForeColor       =   &H00008000&
         Height          =   1425
         Index           =   1
         Left            =   2280
         TabIndex        =   4
         Top             =   240
         Width           =   2175
      End
      Begin VB.ListBox lstGuides 
         ForeColor       =   &H00800000&
         Height          =   1425
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Meeting Places"
         Height          =   255
         Index           =   10
         Left            =   6600
         TabIndex        =   52
         Top             =   0
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Vehicles"
         Height          =   255
         Index           =   9
         Left            =   4440
         TabIndex        =   28
         Top             =   0
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Guides"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   3
         Top             =   0
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Drivers"
         Height          =   255
         Index           =   7
         Left            =   2280
         TabIndex        =   2
         Top             =   0
         Width           =   1815
      End
   End
   Begin VB.Menu popUpMenu2 
      Caption         =   "DriversAndGuides"
      Visible         =   0   'False
      Begin VB.Menu menDandG 
         Caption         =   "Drivers and Guides"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmDailyPaxMovements"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Base 0

Dim rs                      As ADODB.Recordset
Dim rs3                     As ADODB.Recordset
Dim rsAYQBBQ                As New ADODB.Recordset
Dim rsTGuides               As New ADODB.Recordset
Dim rsTours                 As New ADODB.Recordset
Dim rsSunset                As New ADODB.Recordset
Dim rsPickups               As New ADODB.Recordset
Dim rsBkng                  As New ADODB.Recordset
Dim rsCharters              As New ADODB.Recordset
Dim WithEvents rsTransfers  As ADODB.Recordset
Attribute rsTransfers.VB_VarHelpID = -1

Dim countryID               As Integer
Dim starTalkCount           As Long

Dim hotel()                 As String
Dim tour()                  As String
Dim tourPax()               As Long
Dim numHotels               As Long
Dim numTours                As Long

Dim fraIdx                  As Integer
Dim entIdx                  As Integer

Const missingHotelText      As String = "?No Hotel Name?"
'================================================================

Private Sub cmbCity_Click(Index As Integer)
    If Index = 1 Then LoadSupplierCombo
End Sub
Private Sub LoadOfficeInfo()
    LoadDeptCombo
    LoadReferenceTables
    SetCountryID
    LoadCityCombo
End Sub
Private Sub cmbSupplier_Click()
    CreateDefFileName
End Sub
Private Sub cmdCreateWB_Click()
    Dim x As String
    If CalcLen(Me.txtOFName) < 1 Then
        MsgBox "Workbook filename has not been entered.", vbCritical, GetAppTitle
    Else
        CreateWB
    End If
End Sub
Private Sub cmdLoad_Click()

    Dim lStat       As Boolean
    
    With Me.ProgressBar1
        .Max = 8
        .Min = 0
        .Value = 0
        .Visible = True
    End With
    
    Me.cmdCreateWB.enabled = False
    If VerifySelections() Then
        Me.ProgressBar1.Value = 1
        lStat = LoadBookings
        If lStat Then
            Me.ProgressBar1.Value = 2
            lStat = LoadTransferRS
        End If
        If Not lStat Then
            MsgBox "No records found.", vbInformation, GetAppTitle
        Else
            CreateSunsetRS
            Me.ProgressBar1.Value = 3
            lStat = LoadAssignmentRS
            If lStat Then
                Me.ProgressBar1.Value = 4
                lStat = LoadAYQBBQRS
            End If
            If lStat Then
                Me.ProgressBar1.Value = 5
                lStat = LoadPickupRS
            End If
            If lStat Then
                Me.ProgressBar1.Value = 6
                lStat = GetStarTalkNumbers
            End If
            If lStat Then
                Me.ProgressBar1.Value = 7
                lStat = LoadCharters
            End If
            If lStat Then
                Me.ProgressBar1.Value = 8
                DisplaySelections
                Me.cmdCreateWB.enabled = True
            End If
        End If
    End If
    
    Me.ProgressBar1.Visible = False
    
End Sub
Private Sub dtpXFRDate_Click()
    CreateDefFileName
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    On Error Resume Next
    If Me.width < 9045 Then Me.width = 9045
    If Me.height < 5535 Then Me.height = 5535
    With Me.TabStrip1
        .Top = Me.pBoxT.height + Me.pBoxT.Top + 50
        .width = Me.width - 150
        .height = Me.height - (Me.pboxB.height + Me.pBoxT.height + 500)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).Top = .ClientTop
            Me.grdDat(i).Top = 50
            Me.grdDat(i).Left = 0
            Me.grdDat(i).width = .ClientWidth - 50
            Me.grdDat(i).height = .ClientHeight - 100
        Next i
    End With
    
    For i = Me.grdDat.LBound To Me.grdDat.UBound
        SetGrdDatColWidths i
    Next i
    
End Sub
Private Sub grdDat_MouseDown(Index As Integer, Button As Integer, _
                Shift As Integer, x As Single, y As Single)
    If Index = 5 And Button = 2 Then
        PopupMenu popUpMenu2
    End If
End Sub
Private Sub lstGuides_Click(Index As Integer)
    UpdateDriverGuide Index
End Sub
Private Sub menDandG_Click(Index As Integer)
    Dim i As Integer
    On Error Resume Next
    If Index > 0 Then
        Select Case fraIdx
            Case 3
                Me.txtChefName(entIdx) = Me.menDandG(Index).Caption
            Case 4
                Me.txtCoffeeName(entIdx) = Me.menDandG(Index).Caption
            Case 7
                i = Me.grdDat(5).col
                If i > 0 And i < rsTGuides.Fields.count Then
                    grdDat(5).Text = Me.menDandG(Index).Caption
                End If
        End Select
    End If
End Sub
Private Sub SpinChefs_Change()
    Me.txtNumChefs = Me.SpinChefs.Value
    ShowChefControls
End Sub
Private Sub spinODBC_Change()
    Me.txtODBCTimeout = Me.spinODBC.Value
    gDB.CommandTimeout = CLng(Me.txtODBCTimeout)
End Sub
Private Sub SpinCoffee_Change()
    Me.txtNumCoffee = Me.SpinCoffee.Value
    ShowCoffeeControls
End Sub
Private Sub ShowChefControls()
    
    Dim i       As Integer
    Dim j       As Integer
    Dim c       As Integer
    Dim m       As Integer
    
    On Error Resume Next
    
    c = Me.txtChefName.count
    m = CInt(Me.txtNumChefs)
    Do Until c = 1 Or c <= m
        i = Me.txtChefName.UBound
        Unload Me.txtChefName(i)
        Unload Me.lblChefNum(i)
        c = Me.txtChefName.count
    Loop
    If m = 0 Then
        Me.txtChefName(0).enabled = False
        Me.txtChefName(0).Text = ""
    Else
        If m = 1 Then
            Me.txtChefName(0).enabled = True
        Else
            For j = c + 1 To m
                i = j - 1
                Load Me.txtChefName(i)
                Me.txtChefName(i).width = Me.txtChefName(0).width
                Me.txtChefName(i).height = Me.txtChefName(0).height
                Me.txtChefName(i).Left = Me.txtChefName(0).Left
                Me.txtChefName(i).Top = Me.txtChefName(0).Top + (Me.txtChefName(0).height + 50) * i
                Me.txtChefName(i).Visible = True
                Me.txtChefName(i).enabled = True
                Me.txtChefName(i).Text = ""
                
                Load Me.lblChefNum(i)
                Me.lblChefNum(i).width = Me.lblChefNum(0).width
                Me.lblChefNum(i).height = Me.lblChefNum(0).height
                Me.lblChefNum(i).Left = Me.lblChefNum(0).Left
                Me.lblChefNum(i).Top = Me.lblChefNum(0).Top + (Me.lblChefNum(0).height + 50) * i
                Me.lblChefNum(i).Visible = True
                Me.lblChefNum(i).Caption = j
                
            Next j
        End If
    End If
End Sub
Private Sub ShowCoffeeControls()
    
    Dim i       As Integer
    Dim j       As Integer
    Dim c       As Integer
    Dim m       As Integer
    
    On Error Resume Next
    
    c = Me.txtCoffeeName.count
    m = CInt(Me.txtNumCoffee)
    Do Until c = 1 Or c <= m
        i = Me.txtCoffeeName.UBound
        Unload Me.txtCoffeeName(i)
        Unload Me.lblCoffeeNum(i)
        Unload Me.txtCoffeeTime(i)
        c = Me.txtCoffeeName.count
    Loop
    If m = 0 Then
        Me.txtCoffeeName(0).enabled = False
        Me.txtCoffeeName(0).Text = ""
        Me.txtCoffeeTime(0).enabled = False
        Me.txtCoffeeTime(0).Text = ""
    Else
        If m = 1 Then
            Me.txtCoffeeName(0).enabled = True
            Me.txtCoffeeTime(0).enabled = True
        Else
            For j = c + 1 To m
                i = j - 1
                Load Me.txtCoffeeName(i)
                Me.txtCoffeeName(i).width = Me.txtCoffeeName(0).width
                Me.txtCoffeeName(i).height = Me.txtCoffeeName(0).height
                Me.txtCoffeeName(i).Left = Me.txtCoffeeName(0).Left
                Me.txtCoffeeName(i).Top = Me.txtCoffeeName(0).Top + (Me.txtCoffeeName(0).height + 50) * i
                Me.txtCoffeeName(i).Visible = True
                Me.txtCoffeeName(i).enabled = True
                Me.txtCoffeeName(i).Text = ""
                
                Load Me.txtCoffeeTime(i)
                Me.txtCoffeeTime(i).width = Me.txtCoffeeTime(0).width
                Me.txtCoffeeTime(i).height = Me.txtCoffeeTime(0).height
                Me.txtCoffeeTime(i).Left = Me.txtCoffeeTime(0).Left
                Me.txtCoffeeTime(i).Top = Me.txtCoffeeTime(0).Top + (Me.txtCoffeeTime(0).height + 50) * i
                Me.txtCoffeeTime(i).Visible = True
                Me.txtCoffeeTime(i).enabled = True
                Me.txtCoffeeTime(i).Text = ""
                
                Load Me.lblCoffeeNum(i)
                Me.lblCoffeeNum(i).width = Me.lblCoffeeNum(0).width
                Me.lblCoffeeNum(i).height = Me.lblCoffeeNum(0).height
                Me.lblCoffeeNum(i).Left = Me.lblCoffeeNum(0).Left
                Me.lblCoffeeNum(i).Top = Me.lblCoffeeNum(0).Top + (Me.lblCoffeeNum(0).height + 50) * i
                Me.lblCoffeeNum(i).Visible = True
                Me.lblCoffeeNum(i).Caption = j
                
            Next j
        End If
    End If
End Sub
Private Sub cmdBrowse_Click()
    On Error GoTo CB_END
    With Me.CommonDialog1
        .DialogTitle = "Workbook Location"
        .DefaultExt = ".XLS"
        .Filter = CreateFilterString( _
            "Excel Files", "*.XLS", _
            "All Files", "*.*")
        .Filename = Me.txtOFName
        .CancelError = True
        .ShowOpen
        Me.txtOFName = .Filename
    End With
CB_END:
    Exit Sub
End Sub
Private Sub Form_Load()
    
    Dim i As Integer

    Me.txtOfficeID = gTempLong
    
    Set rsTransfers = New ADODB.Recordset
    Me.dtpXFRDate.Value = Date
    Me.txtODBCTimeout = 90
    Me.spinODBC.Value = 90
    Me.chkDelFirst = 0
    Me.cmdCreateWB.enabled = False
    Me.txtNumChefs = 1
    Me.SpinChefs.Value = 1
    Me.lblChefNum(0).Caption = "1"
    Me.txtNumCoffee = 1
    Me.SpinCoffee.Value = 1
    Me.lblCoffeeNum(0).Caption = "1"
    Me.ProgressBar1.Visible = False
    
    With Me.TabStrip1
        .tabs.clear
        .tabs.Add 1, "TOURS", "Tours"
        .tabs.Add 2, "XFR", "Transfers"
        .tabs.Add 3, "AYQBBQ", "AYQ BBQ"
        .tabs.Add 4, "CHEFS", "BBQ Chefs"
        .tabs.Add 5, "COFFEE", "Coffee"
        .tabs.Add 6, "SUNS", "Champagne Sunset"
        .tabs.Add 7, "PICKUPS", "Other Pickups"
        .tabs.Add 8, "TGUIDES", "Transfer Guides"
        .tabs.Add 9, "BKNG", "Bookings"
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Caption = ""
            Me.frameTabs(i).BorderStyle = 0
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).Top = .ClientTop
        Next i
        .tabs(1).Selected = True
    End With
    SetVisFrame "TOURS"
    
    Me.txtOFName = ""
    LoadOfficeInfo
    LoadSupplierCombo

End Sub
Private Sub LoadDeptCombo()
    Dim txtSQL          As String
    Dim i               As Long

    i = Me.txtOfficeID
    txtSQL = "select department_id,rtrim(ltrim(department)) as department_name " & _
        "from department " & _
        "where office_id=" & i & _
        " order by department"
    Me.cmbDept.clear
    Call LoadBox(cmbDept, txtSQL, -1)
End Sub
Private Sub LoadCityCombo()
    Dim txtSQL          As String
    Dim i               As Long
    txtSQL = "select city_id,rtrim(ltrim(city_name)) as city_name " & _
        "from city " & _
        "where country_id=" & countryID & _
        " order by city_name"
    Me.cmbCity(0).clear
    Me.cmbCity(1).clear
    Call LoadBox(cmbCity(0), txtSQL, -1)
    Call LoadBox(cmbCity(1), txtSQL, -1)
End Sub
Private Sub LoadSupplierCombo()
    Dim txtSQL          As String
    Dim i               As Long
    i = -1
    If Me.cmbCity(1).ListIndex > -1 Then
        i = Me.cmbCity(1).ItemData(Me.cmbCity(1).ListIndex)
    End If
    txtSQL = "select supplier_id,rtrim(ltrim(name)) as supplier_name " & _
        "from supplier " & _
        "where city_id=" & i & _
        " order by name"
    Me.cmbSupplier.clear
    Call LoadBox(cmbSupplier, txtSQL, -1)
End Sub
Private Sub LoadReferenceTables()

    Dim txtSQL          As String
    Dim oID             As Long
    Dim i               As Integer
    Dim j               As Integer
    Dim k               As Integer
    
    On Error GoTo LRT_ERR
    
    For i = Me.lstGuides.LBound To Me.lstGuides.UBound
        Me.lstGuides(i).clear
    Next i
    j = Me.menDandG.count
    Do Until j < 2
        Unload Me.menDandG(j - 1)
        j = Me.menDandG.count
    Loop
       
    oID = Me.txtOfficeID

    txtSQL = "select dg_id,dg_name as dgname " & _
        "from vw_DriversGuides " & _
        "where office_id=" & oID & _
        " and dg_type in (0,2)" & _
        " order by dg_type,dg_name"
    Call LoadBox(lstGuides(0), txtSQL, -1)

    'For j = 0 To lstGuides(0).ListCount - 1
    '    Load Me.menGuides(j + 1)
    '    Me.menGuides(j + 1).Caption = lstGuides(0).List(j)
    'Next j
    
    txtSQL = "select dg_id,dg_name as dgname " & _
        "from vw_DriversGuides " & _
        "where office_id=" & oID & _
        " and dg_type in (0,1)" & _
        " order by dg_type,dg_name"
    Call LoadBox(lstGuides(1), txtSQL, -1)

    txtSQL = "select min(dg_id) as dgid, dg_name from vw_driversguides " & _
        "Where office_id = " & oID & " group by dg_name order by dg_name"
    Call LoadBox(lstGuides(4), txtSQL, -1)
    For k = 0 To Me.lstGuides(4).ListCount - 1
        Load Me.menDandG(k + 1)
        Me.menDandG(k + 1).Caption = Me.lstGuides(4).List(k)
    Next k
    
    txtSQL = "select vehicle_id,vehicle_desc " & _
        "from vehicles " & _
        "where office_id=" & oID & _
        " order by vehicle_desc"
    Call LoadBox(lstGuides(2), txtSQL, -1)
    
    txtSQL = "select meet_id,meet_place " & _
        "from meeting_places " & _
        "where office_id=" & oID & _
        " order by meet_place"
    Call LoadBox(lstGuides(3), txtSQL, -1)
    
LRT_END:
    Exit Sub
LRT_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LRT_END
End Sub
Private Sub SetCountryID()
    Dim txtSQL          As String
    countryID = -1
    If Me.txtOfficeID > 0 Then
        txtSQL = "select country_id from office " & _
            "where office_id=" & Me.txtOfficeID
        If ioATTEMPT(0, ioQUERY, txtSQL, adOpenForwardOnly, adLockReadOnly) >= 0 Then
            countryID = RECSET(0)("country_id")
        End If
    End If
End Sub
Private Sub CreateWB()

    Dim xlApp               As excel.application
    Dim xlAppSet            As Boolean
    Dim wbOpen              As Boolean
    Dim lStat               As Boolean
    
    Dim i                   As Long
    Dim j                   As Long
    Dim k                   As Long
    Dim mResp               As VBA.VbMsgBoxResult
    Dim x                   As String
    Dim lastX               As String
    Dim lastT               As String
    Dim t                   As String
    Dim amDone              As Boolean
    Dim pmDone              As Boolean
    
    Dim nRecs               As Long
    Dim tIdx                As Long
    Dim hIdx                As Long
    
    Dim rw                  As Long
    Dim cl                  As Long
    Dim ss1                 As String
    Dim ss2                 As String
    
    Dim tr()                As Long
    Dim hr()                As Long
    Dim er()                As Long
    
    Dim smp                 As VB6MousePointer

    On Error GoTo CWB_ERR
    
    xlAppSet = False
    wbOpen = False
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
        
    If Len(Dir(Me.txtOFName)) > 0 Then
        If Me.chkDelFirst = 1 Then
            mResp = vbOK
        Else
            mResp = MsgBox(Me.txtOFName & " already exists." & _
                vbCrLf & vbCrLf & "Delete?", _
                vbOKCancel + vbDefaultButton2 + vbQuestion, GetAppTitle)
        End If
        If mResp = vbOK Then
            Kill Me.txtOFName
        Else
            GoTo CWB_END
        End If
    End If
    
    nRecs = 0
    
    Set xlApp = New excel.application
    xlAppSet = True
    xlApp.Visible = False
    xlApp.Workbooks.Add
    wbOpen = True
    
    rw = 1
    With xlApp
        .Cells(rw, 1).Value = "Time"
        .Cells(rw, 2).Value = "Tour"
        .Cells(rw, 3).Value = "Res#"
        For i = 1 To numHotels
            .Cells(rw, i + 3).Value = hotel(i)
        Next i
        cl = numHotels + 3
        .Cells(rw, cl + 1).Value = "Total"
        .Columns("D:" & ColNumToCol(cl + 1)).Select
        .Selection.HorizontalAlignment = xlRight
        .Cells(rw, cl + 2).Value = "Meet Time"
        .Cells(rw, cl + 3).Value = "Meet Place"
        .Cells(rw, cl + 4).Value = "Guide"
        .Cells(rw, cl + 5).Value = "Driver"
        .Cells(rw, cl + 6).Value = "Vehicle"
        amDone = False
        pmDone = False
        If Not (rsTours.BOF And rsTours.EOF) Then rsTours.MoveFirst
        Do Until rsTours.EOF
            If rsTours("ma") = 0 Then
                If Not amDone Then
                    rw = rw + 2
                    .Cells(rw, 1).Value = "AM Tours"
                    .Range("A" & rw).Select
                    .Selection.Font.Bold = True
                    .Selection.Font.Size = 10
                    .Selection.Font.Italic = True
                    amDone = True
                End If
            Else
                If Not pmDone Then
                    rw = rw + 2
                    .Cells(rw, 1) = "PM Tours"
                    .Range("A" & rw).Select
                    .Selection.Font.Bold = True
                    .Selection.Font.Size = 10
                    .Selection.Font.Italic = True
                    pmDone = True
                End If
            End If
            rw = rw + 1
            cl = 0
            k = numHotels + 7
            For i = 0 To rsTours.Fields.count - 1
                Select Case i
                    Case 0
                        cl = cl + 1
                    Case 1
                        cl = cl + 1
                        .Cells(rw, cl).Value = rsTours.Fields(i).Value
                    Case 2
                        cl = cl + 2 'Jump 1 column - no res#
                        .Cells(rw, cl).Value = rsTours.Fields(i).Value
                    Case 3 To k
                        cl = cl + 1
                        .Cells(rw, cl).Value = rsTours.Fields(i).Value
                End Select
            Next i
            rsTours.MoveNext
        Loop

    End With
    
    rw = rw + 2
    With xlApp
        .Cells(rw, 1).Value = "Charters"
        .Range("A" & rw).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        If rsCharters.EOF And rsCharters.BOF Then
            rw = rw + 1
            .Cells(rw, 1).Value = "None today"
        Else
            rsCharters.MoveFirst
            Do Until rsCharters.EOF
                rw = rw + 1
                .Cells(rw, 2).Value = rsCharters.Fields(0).Value
                .Cells(rw, 3).Value = rsCharters.Fields(1).Value
                .Cells(rw, 4).Value = rsCharters.Fields(2).Value
                rsCharters.MoveNext
            Loop
        End If
    End With
    
    rw = rw + 2
    With xlApp
        .Cells(rw, 1).Value = "Pickups"
        .Range("A" & rw).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        If rsPickups.EOF And rsPickups.BOF Then
            rw = rw + 1
            .Cells(rw, 1).Value = "None today"
        Else
            rsPickups.MoveFirst
            lastX = "lkjlkj908jlkjd"
            Do Until rsPickups.EOF
                x = Trim$(rsPickups("Location"))
                If lastX <> x Then
                    rw = rw + 1
                    .Cells(rw, 1).Value = x
                    .Cells(rw, 1).Select
                    .Selection.Font.Bold = True
                    lastX = x
                End If
                rw = rw + 1
                .Cells(rw, 2).Value = rsPickups("Tour")
                .Cells(rw, numHotels + 4).Value = rsPickups("NumPax")
                .Cells(rw, numHotels + 5).Value = rsPickups("MeetTime")
                .Cells(rw, numHotels + 6).Value = rsPickups("MeetPlace")
                .Cells(rw, numHotels + 7).Value = rsPickups("Guide")
                .Cells(rw, numHotels + 8).Value = rsPickups("Driver")
                .Cells(rw, numHotels + 9).Value = rsPickups("Vehicle")
                rsPickups.MoveNext
            Loop
        End If
    End With
    
    rw = rw + 2
    ReDim tr(0)
    ReDim hr(0)
    ReDim er(0)
    rsTransfers.MoveFirst
    
    With xlApp
        .Cells(rw, 1).Value = "Transfers"
        .Range("A" & rw).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        lastX = ";k;l0990890lkjjle"
        lastT = lastX
        rw = rw + 1
        rsTransfers.MoveFirst
        rsTGuides.MoveFirst
        x = rsTransfers("Service")
        Do Until rsTransfers.EOF
            t = rsTransfers("Tour")
            If x <> lastX Then
                rw = rw + 1
                .Cells(rw, 1).Value = x
                .Range("A" & rw).Select
                .Selection.Font.Bold = True
                lastT = "alkj099893jn,n,n!!"
                ReDim Preserve hr(UBound(hr) + 1)
                ReDim Preserve er(UBound(er) + 1)
                hr(UBound(hr)) = rw + 1
            End If
            lastX = x
            If lastT <> t Then
                rw = rw + 1
                .Cells(rw, 1).Value = CStr(rsTransfers("Time"))
                .Cells(rw, 2).Value = t
                ReDim Preserve tr(UBound(tr) + 1)
                tr(UBound(tr)) = rw
            End If
            lastT = t
            For i = 4 To numHotels + 9
                .Cells(rw, i) = rsTransfers.Fields(i - 1)
            Next i
            rsTransfers.MoveNext
            If Not rsTransfers.EOF Then x = rsTransfers("Service")
            If rsTransfers.EOF Or x <> lastX Then
                er(UBound(er)) = rw
                For hIdx = 1 To numHotels
                    .Cells(rw + 1, hIdx + 3) = NullToS(rsTGuides.Fields(hIdx).Value)
                Next hIdx
                For hIdx = 1 To numHotels + 1
                    ss1 = ""
                    For i = hr(UBound(hr)) To rw
                        BuildSumString ss1, i, hIdx + 3
                    Next i
                    .Cells(rw + 2, 3).Value = "Total"
                    .Cells(rw + 2, hIdx + 3).Formula = "=SUM(" & ss1 & ")"
                Next hIdx
                .Rows(rw + 2 & ":" & rw + 2).Select
                .Selection.Font.Bold = True
                rw = rw + 2
                If Not rsTGuides.EOF Then rsTGuides.MoveNext
            End If
        Loop
    End With
    
'Extra headings to be filled in by users

    rw = rw + 2
    With xlApp
    
        rw = rw + 2
        .Cells(rw, 1).Value = "AYQ BBQ"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        If rsAYQBBQ.RecordCount > 0 Then
            rsAYQBBQ.MoveFirst
            Do Until rsAYQBBQ.EOF
                rw = rw + 1
                .Cells(rw, 2).Value = Trim$(rsAYQBBQ("Tour"))
                .Cells(rw, numHotels + 4).Value = rsAYQBBQ("NumPax")
                .Cells(rw, numHotels + 7) = rsAYQBBQ("Guide")
                .Cells(rw, numHotels + 8) = rsAYQBBQ("Driver")
                .Cells(rw, numHotels + 9) = rsAYQBBQ("Vehicle")
                rsAYQBBQ.MoveNext
            Loop
        End If
        rw = rw + 2
        .Cells(rw, 1).Value = "BBQ Chef(s)"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        For i = 1 To CLng(Me.txtNumChefs)
            If CalcLen(Me.txtChefName(i - 1)) > 0 Then
                rw = rw + 1
                .Cells(rw, numHotels + 7).Value = Me.txtChefName(i - 1)
            End If
        Next i
        
        rw = rw + 2
        .Cells(rw, 1).Value = "Startalk"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        rw = rw + 1
        .Cells(rw, 2).Value = "Total Pax"
        .Cells(rw, numHotels + 4).Value = CStr(starTalkCount)
        
        rw = rw + 2
        .Cells(rw, 1).Value = "Coffee"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        For i = 1 To CLng(Me.txtNumCoffee)
            If CalcLen(Me.txtCoffeeName(i - 1)) > 0 Then
                rw = rw + 1
                .Cells(rw, 1).Value = CStr(FmtCoffeeTime(Me.txtCoffeeTime(i - 1)))
                .Cells(rw, numHotels + 7).Value = Me.txtCoffeeName(i - 1)
            End If
        Next i
        
        rw = rw + 2
        .Cells(rw, 1).Value = "Champagne Sunset"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        rsSunset.MoveFirst
        Do Until rsSunset.EOF
            rw = rw + 1
            .Cells(rw, 1).Value = CStr(rsSunset("Time"))
            .Cells(rw, numHotels + 7).Value = NullToS(rsSunset("Guide"))
            .Cells(rw, numHotels + 8).Value = NullToS(rsSunset("Driver"))
            rsSunset.MoveNext
        Loop
        
        rw = rw + 2
        .Cells(rw, 1).Value = "APT Short Breaks"
        .Cells(rw, 1).Select
        .Selection.Font.Bold = True
        .Selection.Font.Size = 12
        .Selection.Font.Italic = True
        rw = rw + 1
        .Cells(rw, 1).Value = "12:00"
        
    End With

'===============================================================
'Page formatting

    'Top line - Column Heading line
    xlApp.Rows("1:1").Select
    With xlApp.Selection
        .Font.Bold = True
        .Font.Size = 7
        .RowHeight = 45
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlTop
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .ShrinkToFit = True
        .MergeCells = False
    End With

    xlApp.Columns(ColNumToCol(numHotels + 7)).ColumnWidth = 17
    xlApp.Columns(ColNumToCol(numHotels + 8)).ColumnWidth = 17
    xlApp.Columns(ColNumToCol(numHotels + 9)).ColumnWidth = 12
    
    ss1 = ColNumToCol(1) & ":" & ColNumToCol(3)
    DrawXLBorders xlApp, "C", ss1, xlThin

    ss1 = ColNumToCol(3) & ":" & ColNumToCol(numHotels + 3)
    DrawXLBorders xlApp, "C", ss1, xlThin
    For i = numHotels + 4 To numHotels + 9
        ss1 = ColNumToCol(i) & ":" & ColNumToCol(i)
        DrawXLBorders xlApp, "C", ss1, xlThin
    Next i
    
    DrawXLBorders xlApp, "R", "1", xlMedium

    For i = 1 To UBound(hr)
        ss1 = hr(i) - 1 & ":" & er(i) + 1
        DrawXLBorders xlApp, "R", ss1, xlThin
    Next i
    
    xlApp.Columns("D:" & ColNumToCol(numHotels + 4)).Select
    With xlApp.Selection
        .HorizontalAlignment = xlRight
        .Orientation = 0
        .AddIndent = False
        .MergeCells = False
    End With
    
    For i = 1 To UBound(hr)
        xlApp.Rows(er(i) + 1).Select
        xlApp.Selection.HorizontalAlignment = xlLeft
    Next i
        
    With xlApp.ActiveSheet.PageSetup
        .PrintTitleRows = "$1:$1"
        .PrintTitleColumns = ""
        .PrintArea = ""
        .LeftHeader = "&""Arial,Bold Italic""&12Daily Passenger Movements"
        .CenterHeader = ""
        .RightHeader = "&""Arial,Bold""&10" & Format(Me.dtpXFRDate.Value, "dddd dd mmm yyyy")
        .LeftFooter = "&""Arial""&7Printed: &D &T"
        .CenterFooter = "&""Arial""&7" & "File: " & Me.txtOFName
        .RightFooter = "&""Arial""&7Page &P of &N"
        .LeftMargin = xlApp.application.InchesToPoints(0.354330708661417)
        .RightMargin = xlApp.application.InchesToPoints(0.354330708661417)
        .TopMargin = xlApp.application.InchesToPoints(0.590551181102362)
        .BottomMargin = xlApp.application.InchesToPoints(0.590551181102362)
        .HeaderMargin = xlApp.application.InchesToPoints(0.31496062992126)
        .FooterMargin = xlApp.application.InchesToPoints(0.31496062992126)
        .PrintHeadings = False
        .PrintGridlines = False
        .PrintComments = xlPrintNoComments
        '.PrintQuality = 600
        .CenterHorizontally = False
        .CenterVertically = False
        .Orientation = xlLandscape
        .Draft = False
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .BlackAndWhite = False
        .Zoom = 100
    End With
    
    SetMousePointer smp
    
    On Error Resume Next
    
    rsTransfers.MoveFirst
    rsTours.MoveFirst
    rsCharters.MoveFirst
    rsAYQBBQ.MoveFirst
    rsSunset.MoveFirst
    rsPickups.MoveFirst
    rsTGuides.MoveFirst
    
    MsgBox "Workbook created successfully.", vbInformation, GetAppTitle
    
CWB_END:
    On Error Resume Next
    SetMousePointer smp
    If wbOpen Then
        wbOpen = False
        With xlApp
            .ActiveWorkbook.SaveAs Filename:=Me.txtOFName _
            , FileFormat:=xlNormal, Password:="", WriteResPassword:="", _
            ReadOnlyRecommended:=False, CreateBackup:=False
            .Quit
        End With
    End If
    If xlAppSet Then
        xlAppSet = False
        Set xlApp = Nothing
    End If
    
    Exit Sub
CWB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CWB_END
    
End Sub
Private Function GetTransferDesc() As String
    Dim x As String
    If CalcLen(rs("pickup_info")) > 0 Then
        x = "Pickup: " & Trim$(NullToS(rs("pickup_info")))
    Else
        If CalcLen(rs("dropoff_info")) > 0 Then
            x = "Dropoff: " & Trim$(NullToS(rs("dropoff_info")))
        Else
            x = "Transfer - Undefined location"
        End If
    End If
    GetTransferDesc = x
End Function
Private Sub BuildTourPaxArray()
    
    Dim htIdx           As Long
    Dim tIdx            As Long
    On Error Resume Next
    ReDim tour(0)
    With rs
        .MoveFirst
        Do Until .EOF
            tIdx = MatchTour(UnpackTourCode(rs("pckg_desc")))
            .MoveNext
        Loop
    End With
    ReDim tourPax(0, 0)
    ReDim tourPax(UBound(tour), UBound(hotel))
    For htIdx = 1 To UBound(hotel)
        For tIdx = 1 To UBound(tour)
            tourPax(tIdx, htIdx) = 0
        Next tIdx
    Next htIdx
    
    With rs
        .MoveFirst
        Do Until .EOF
            htIdx = MatchHotel(rs("comments3"))
            tIdx = MatchTour(UnpackTourCode(rs("pckg_desc")))
            tourPax(tIdx, htIdx) = tourPax(tIdx, htIdx) + rs("numPax")
            .MoveNext
        Loop
    End With
        
End Sub
Private Sub BuildHotelArray()
    
    Dim htIdx           As Long
    On Error Resume Next
    ReDim hotel(0)
    With rs
        .MoveFirst
        Do Until .EOF
            htIdx = MatchHotel(rs("comments3"))
            .MoveNext
        Loop
    End With
End Sub
Private Function MatchTour(tTxt As String) As Long
    
    Dim i       As Long
    Dim e       As Long
    Dim tIdx    As Long
    
    e = UBound(tour)
    tIdx = -1
    i = 1
    Do Until i > e Or tIdx > -1
        If tTxt = tour(i) Then
            tIdx = i
        Else
            i = i + 1
        End If
    Loop
    If tIdx < 0 Then
        ReDim Preserve tour(UBound(tour) + 1)
        tIdx = UBound(tour)
        tour(tIdx) = tTxt
    End If
    MatchTour = tIdx
    
End Function
Private Function UnpackTourCode(tTxt As String) As String
    Dim i   As Long
    Dim x   As String
    
    x = Trim$(tTxt)
    i = InStr(x, " -") - 1
    If i > 0 Then x = Left$(x, i)
    If Left$(x, 2) = "VJ" Then x = "VJ"
    UnpackTourCode = x
End Function
Private Function MatchHotel(htTxt As String) As Long
    
    Dim i           As Long
    Dim e           As Long
    Dim htIdx       As Long
    Dim Tmp         As String
    Dim x           As String
    
    e = UBound(hotel)
    htIdx = -1
    i = 1
    Tmp = Trim$(htTxt)
    If Len(Tmp) < 1 Then Tmp = missingHotelText
    x = UCase$(Tmp)
    Do Until i > e Or htIdx > -1
        If x = UCase$(hotel(i)) Then
            htIdx = i
        Else
            i = i + 1
        End If
    Loop
    If htIdx < 0 Then
        ReDim Preserve hotel(UBound(hotel) + 1)
        htIdx = UBound(hotel)
        hotel(htIdx) = Tmp
    End If
    MatchHotel = htIdx
    
End Function
Private Function LoadAssignmentRS() As Boolean

    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    Set rs3 = New ADODB.Recordset
    LoadAssignmentRS = False
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers6", gDB, _
        "@input_date", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"), _
        "@cityID", Me.cmbCity(0).ItemData(Me.cmbCity(0).ListIndex))
    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rs3 = cmd.Execute
    
    LoadAssignmentRS = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END

End Function
Private Function GetStarTalkNumbers() As Boolean

    Dim txtSQL              As String
    Dim b                   As Boolean
    
    b = True
    On Error GoTo GST_ERR
    
    txtSQL = "select count(*) as NumPax " & _
            "from fit_trip_detail_supplier as f " & _
            "where f.pool_code='STARTALK' " & _
            "and dbo.udf_DateOnly(f.detail_date)='" & _
            Format(Me.dtpXFRDate, "dd mmm yyyy") & "'"
    starTalkCount = 0
    If ioATTEMPT(0, ioQUERY, txtSQL, adOpenForwardOnly, adLockReadOnly) >= 0 Then
        starTalkCount = RECSET(0)("NumPax")
    End If
GST_END:
    GetStarTalkNumbers = b
    Exit Function
GST_ERR:
    Ehandler Err.Number, Err.Description
    b = False
    GoTo GST_END
End Function
Private Function LoadAYQBBQRS() As Boolean

    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    Dim rst         As ADODB.Recordset
    Dim f           As ADODB.Field
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    Set rsAYQBBQ = New ADODB.Recordset
    Set rst = New ADODB.Recordset
    LoadAYQBBQRS = False
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers5", gDB, _
        "@supplierID", Me.cmbSupplier.ItemData(Me.cmbSupplier.ListIndex), _
        "@travelDate", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"))
    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rst = cmd.Execute
    With rst
        For Each f In .Fields
            rsAYQBBQ.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        rsAYQBBQ.Open
        Do Until .EOF
            rsAYQBBQ.AddNew
            For Each f In .Fields
                rsAYQBBQ.Fields(f.Name) = f.Value
            Next
            rsAYQBBQ.Update
            .MoveNext
        Loop
        If rsAYQBBQ.RecordCount > 0 Then rsAYQBBQ.MoveFirst
        rst.Close
        Set rst = Nothing
    End With
    
    Set Me.grdDat(2).DataSource = rsAYQBBQ
    SetGrdDatColWidths 2
    SetVisFrame "SUNS"
    LoadAYQBBQRS = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Set rst = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END
End Function
Private Function LoadPickupRS() As Boolean

    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    Dim rst         As ADODB.Recordset
    Dim f           As ADODB.Field
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    Set rsPickups = New ADODB.Recordset
    Set rst = New ADODB.Recordset
    LoadPickupRS = False
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers3", gDB, _
        "@travelDate", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"), _
        "@supplierID", Me.cmbSupplier.ItemData(Me.cmbSupplier.ListIndex), _
        "@officeID", Me.txtOfficeID, _
        "@cityID", Me.cmbCity(0).ItemData(Me.cmbCity(0).ListIndex))

    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rst = cmd.Execute
    With rst
        For Each f In .Fields
            rsPickups.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        rsPickups.Open
        If Not .EOF Then
            Do Until .EOF
                rsPickups.AddNew
                For Each f In .Fields
                    rsPickups.Fields(f.Name) = f.Value
                Next
                rsPickups.Update
                .MoveNext
            Loop
            rsPickups.MoveFirst
        End If
        rst.Close
        Set rst = Nothing
    End With
    
    Set Me.grdDat(4).DataSource = rsPickups
    SetGrdDatColWidths 4
    SetVisFrame "PICKUPS"
    LoadPickupRS = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Set rst = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END
End Function
Private Function LoadTransferRS() As Boolean
    
    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    Dim lastTr      As String
    Dim lastTm      As String
    Dim lastTd      As String
    Dim t           As String
    Dim x           As String
    Dim pax         As Long
    Dim i           As Long
    Dim hIdx        As Long
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    LoadTransferRS = False
    Set rs = New ADODB.Recordset
    Set rsTransfers = New ADODB.Recordset
    Set rsTGuides = New ADODB.Recordset
    
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers2", gDB, _
            "@input_cutoff", 1, _
            "@input_office", Me.txtOfficeID, _
            "@input_dept", Me.cmbDept.ItemData(Me.cmbDept.ListIndex), _
            "@input_city", Me.cmbCity(0).ItemData(Me.cmbCity(0).ListIndex), _
            "@input_supplier", Me.cmbSupplier.ItemData(Me.cmbSupplier.ListIndex), _
            "@input_date", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"))
    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rs = cmd.Execute
    
    BuildHotelArray
    BuildTourPaxArray
    
    numHotels = UBound(hotel)
    numTours = UBound(tour)
    If numHotels = 0 Or numTours = 0 Then GoTo LTG_END
    
    With rsTGuides
        .Fields.Append "Service", adVarChar, 255, adFldMayBeNull
        For i = 1 To numHotels
            .Fields.Append FixHeadText(hotel(i)), adVarChar, 80, adFldMayBeNull
        Next i
        .Open
    End With
    
    With rsTransfers
        .Fields.Append "Time", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Tour", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Service", adVarChar, 50, adFldMayBeNull
        For i = 1 To numHotels
            .Fields.Append FixHeadText(hotel(i)), adInteger, 4, adFldMayBeNull
        Next i
        .Fields.Append "Total", adInteger, 4, adFldMayBeNull
        .Fields.Append "MeetTime", adVarChar, 50, adFldMayBeNull
        .Fields.Append "MeetPlace", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Guide", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Driver", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Vehicle", adVarChar, 50, adFldMayBeNull
        .Fields.Append "driver_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "guide_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "vehicle_id", adInteger, 4, adFldMayBeNull
        .Open
        rs.MoveFirst
        lastTm = NullToS(rs("air_time"))
        lastTr = UnpackTourCode(rs("pckg_desc"))
        lastTd = GetTransferDesc
        pax = 0
        SetNewrsTransferRec numHotels, lastTm, lastTr, lastTd
        Do Until rs.EOF
            t = UnpackTourCode(rs("pckg_desc"))
            If NullToS(rs("air_time")) <> lastTm _
                Or t <> lastTr _
                Or lastTd <> GetTransferDesc Then
                .Fields("Total").Value = pax
                .Update
                pax = 0
                lastTm = NullToS(rs("air_time"))
                lastTr = t
                lastTd = GetTransferDesc
                SetNewrsTransferRec numHotels, lastTm, lastTr, lastTd
            End If
            hIdx = MatchHotel(rs("comments3"))
            .Fields(hIdx + 2).Value = .Fields(hIdx + 2).Value + rs("numPax")
            pax = pax + rs("numPax")
            rs.MoveNext
        Loop
        .Fields("Total") = pax
        .Update
        .MoveFirst
    End With
    With rs
        .MoveFirst
        lastTd = "ask-090jjlkjlkjd9i"
        Do Until .EOF
            x = GetTransferDesc
            If lastTd <> x Then
                rsTGuides.AddNew
                rsTGuides("Service") = x
                For i = 1 To numHotels
                    rsTGuides.Fields(i).Value = ""
                Next i
                rsTGuides.Update
            End If
            lastTd = x
            .MoveNext
        Loop
        .MoveFirst
        If rsTGuides.RecordCount > 0 Then rsTGuides.MoveFirst
    End With
    
    Set Me.grdDat(1).DataSource = rsTransfers
    Set Me.grdDat(5).DataSource = rsTGuides
    SetGrdDatColWidths 1
    SetGrdDatColWidths 5
    SetVisFrame "XFR"
    LoadTransferRS = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END
End Function
Private Function LoadCharters() As Boolean

    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    Dim rst         As ADODB.Recordset
    Dim f           As ADODB.Field
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    Set rsCharters = New ADODB.Recordset
    Set rst = New ADODB.Recordset
    LoadCharters = False
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers_vipchtr", gDB, _
        "@input_date", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"))
    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rst = cmd.Execute
    With rst
        For Each f In .Fields
            rsCharters.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        rsCharters.Open
        If Not .EOF Then
            Do Until .EOF
                rsCharters.AddNew
                For Each f In .Fields
                    rsCharters.Fields(f.Name) = f.Value
                Next
                rsCharters.Update
                .MoveNext
            Loop
            rsCharters.MoveFirst
        End If
        rst.Close
        Set rst = Nothing
    End With
    
    LoadCharters = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Set rst = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END
End Function
Private Function LoadBookings() As Boolean

    Dim cmd         As ADODB.Command
    Dim smp         As VB6MousePointer
    Dim rst         As ADODB.Recordset
    Dim f           As ADODB.Field
    
    On Error GoTo LTG_ERR
    
    smp = GetMousePointer
    Set rsBkng = New ADODB.Recordset
    Set rst = New ADODB.Recordset
    LoadBookings = False
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc("usp_process_transfers2Pax", gDB, _
            "@input_cutoff", 1, _
            "@input_office", Me.txtOfficeID, _
            "@input_dept", Me.cmbDept.ItemData(Me.cmbDept.ListIndex), _
            "@input_city", Me.cmbCity(0).ItemData(Me.cmbCity(0).ListIndex), _
            "@input_supplier", Me.cmbSupplier.ItemData(Me.cmbSupplier.ListIndex), _
            "@input_date", Format(Me.dtpXFRDate.Value, "dd mmm yyyy"))
    cmd.CommandTimeout = Me.txtODBCTimeout
    Set rst = cmd.Execute
    With rst
        For Each f In .Fields
            rsBkng.Fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        rsBkng.Open
        Do Until .EOF
            rsBkng.AddNew
            For Each f In .Fields
                rsBkng.Fields(f.Name) = f.Value
            Next
            rsBkng.Update
            .MoveNext
        Loop
        If rsBkng.RecordCount > 0 Then rsBkng.MoveFirst
        rst.Close
        Set rst = Nothing
    End With
    
    Set Me.grdDat(6).DataSource = rsBkng
    SetGrdDatColWidths 6
    SetVisFrame "BKNG"
    LoadBookings = True
    
LTG_END:
    SetMousePointer smp
    Set cmd = Nothing
    Set rst = Nothing
    Exit Function
LTG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LTG_END
End Function
Private Sub CreateSunsetRS()

    Set rsSunset = New ADODB.Recordset
    With rsSunset
        .Fields.Append "Time", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Guide", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Driver", adVarChar, 50, adFldMayBeNull
        .Fields.Append "guide_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "driver_id", adInteger, 4, adFldMayBeNull
        .Open
        .AddNew
        .Fields("Time").Value = "16:00"
        .Update
        .AddNew
        .Fields("Time").Value = "16:30"
        .Update
        .AddNew
        .Fields("Time").Value = "16:30"
        .Update
        .MoveFirst
    End With
    Set Me.grdDat(3).DataSource = rsSunset
    SetGrdDatColWidths 3
    
End Sub
Private Sub DisplaySelections()
    
    Dim i           As Long
    Dim hIdx        As Long
    Dim tHot        As Long
    Dim pax         As Long
    Dim lastTm      As Long
    Dim lastTr      As String
    
    On Error GoTo DS_ERR
    
    Set rsTours = Nothing
    Set rsTours = New ADODB.Recordset
    tHot = UBound(hotel)
    
    With rsTours
        .Fields.Append "Time", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Tour", adVarChar, 50, adFldMayBeNull
        For i = 1 To tHot
            .Fields.Append FixHeadText(hotel(i)), adInteger, 4, adFldMayBeNull
        Next i
        .Fields.Append "Total", adInteger, 4, adFldMayBeNull
        .Fields.Append "MeetTime", adVarChar, 50, adFldMayBeNull
        .Fields.Append "MeetPlace", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Guide", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Driver", adVarChar, 50, adFldMayBeNull
        .Fields.Append "Vehicle", adVarChar, 50, adFldMayBeNull
        .Fields.Append "driver_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "guide_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "vehicle_id", adInteger, 4, adFldMayBeNull
        .Fields.Append "ma", adInteger, 4, adFldMayBeNull
        .Open
        If Not (rs3.EOF And rs3.BOF) Then
            rs3.MoveFirst
            lastTm = rs3("ma")
            lastTr = rs3("tour")
            SetNewrsToursRec tHot, lastTm, lastTr
            pax = 0
            Do Until rs3.EOF
                If rs3("ma") <> lastTm Or rs3("tour") <> lastTr Then
                    .Fields("Total").Value = pax
                    rsTours.Update
                    lastTm = rs3("ma")
                    lastTr = rs3("tour")
                    pax = 0
                    SetNewrsToursRec tHot, lastTm, lastTr
                End If
                hIdx = MatchHotel(rs3("hotel"))
                .Fields(hIdx + 1).Value = intNullToZero(.Fields(hIdx + 1).Value) + rs3("NumPax")
                pax = pax + rs3("NumPax")
                rs3.MoveNext
            Loop
            .Fields("Total") = pax
            rsTours.Update
            rsTours.MoveFirst
        End If
    End With
    Set Me.grdDat(0).DataSource = rsTours
    SetVisFrame "TOURS"
    SetGrdDatColWidths 0

DS_END:
    Exit Sub
DS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo DS_END
End Sub
Private Sub SetNewrsToursRec(tHot As Long, txtTm As Long, txtTr As String)
    Dim i           As Long
    Dim l           As Long
    Dim x1          As Long
    Dim x2          As Long
    
    x1 = tHot + 3
    x2 = x1 + 4
    With rsTours
        l = .Fields.count - 1
        .AddNew
        For i = 0 To l
            Select Case i
                Case l
                    .Fields(i).Value = txtTm
                Case 1
                    .Fields(i).Value = txtTr
                Case x1 To x2
                    .Fields(i).Value = ""
                Case Else
                    .Fields(i).Value = 0
            End Select
        Next i
    End With
End Sub
Private Sub SetNewrsTransferRec(tHot As Long, txtTm As String, txtTr As String, txtTd As String)
    Dim i           As Long
    Dim x1          As Long
    Dim x2          As Long
    
    x1 = tHot + 4
    x2 = x1 + 4
    With rsTransfers
        .AddNew
        For i = 0 To .Fields.count - 1
            Select Case i
                Case 0
                    .Fields(i).Value = Format(txtTm, "hh:mm")
                Case 1
                    .Fields(i).Value = txtTr
                Case 2
                    .Fields(i).Value = txtTd
                Case x1 To x2
                    .Fields(i).Value = ""
                Case Else
                    .Fields(i).Value = 0
            End Select
        Next i
    End With
End Sub
Private Sub SetGrdDatColWidths(Index As Integer)
    Dim i       As Integer
    Dim j       As Integer
    Select Case Index
        Case 0
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 9 Then
                    .Columns(0).width = 750
                    .Columns(1).width = 850
                    .Columns(i).width = 0
                    .Columns(i - 1).width = 0
                    .Columns(i - 2).width = 0
                    .Columns(i - 6).width = 900
                    .Columns(i - 7).width = 850
                    .Columns(i - 8).width = 600
                End If
            End With
        Case 1
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 9 Then
                    .Columns(0).width = 750
                    .Columns(1).width = 850
                    .Columns(2).width = 1250
                    .Columns(i).width = 0
                    .Columns(i - 1).width = 0
                    .Columns(i - 2).width = 0
                    .Columns(i - 6).width = 900
                    .Columns(i - 7).width = 850
                    .Columns(i - 8).width = 600
                End If
            End With
        Case 2
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 2 Then
                    .Columns(0).width = 1250
                    .Columns(1).width = 850
                    .Columns(i).width = 0
                    .Columns(i - 1).width = 0
                    .Columns(i - 2).width = 0
                End If
            End With
        Case 3
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 2 Then
                    .Columns(0).width = 900
                    .Columns(1).width = 1350
                    .Columns(2).width = 1350
                    .Columns(i).width = 0
                    .Columns(i - 1).width = 0
                End If
            End With
        Case 4
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 7 Then
                    .Columns(0).width = 1350
                    .Columns(1).width = 900
                    .Columns(2).width = 1500
                    .Columns(3).width = 850
                    .Columns(4).width = 850
                    .Columns(5).width = 1350
                    .Columns(6).width = 1350
                    .Columns(7).width = 1350
                    .Columns(8).width = 1350
                End If
            End With
        Case 5
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 2 Then
                    .Columns(0).width = 3250
                    For j = 1 To i
                        .Columns(j).width = 1250
                    Next j
                End If
            End With
        Case 6
            With Me.grdDat(Index)
                i = .Columns.count - 1
                If i > 6 Then
                    .Columns(0).width = 850
                    .Columns(1).width = 1050
                    .Columns(1).NumberFormat = "Short Date"
                    .Columns(2).width = 2300
                    .Columns(3).width = 2300
                    .Columns(4).width = 1500
                    .Columns(5).width = 1750
                    .Columns(6).width = 650
                    .Columns(7).width = 1750
                End If
            End With
    End Select
End Sub
Private Function FixHeadText(inTxt As String) As String
    Dim i   As Long
    Dim x   As String
    Dim t   As String
    x = ""
    If Len(inTxt) < 1 Then
        x = missingHotelText
    Else
        For i = 1 To Len(inTxt)
            t = mId$(inTxt, i, 1)
            If UCase$(t) < "A" Or UCase$(t) > "Z" Then
            Else
                x = x & t
            End If
        Next i
    End If
    FixHeadText = x
End Function
Private Sub UpdateDriverGuide(Index As Integer)

    Dim i       As Integer
    Dim fIdx    As Integer
    
    On Error Resume Next
    i = Me.lstGuides(Index).ListIndex
    
    Select Case fraIdx
        Case 0
            If rsTours.state = adStateOpen Then
                Select Case Index
                    Case 0
                        rsTours("guide_id") = Me.lstGuides(Index).ItemData(i)
                        rsTours("Guide") = Me.lstGuides(Index)
                        rsTours.Update
                    Case 1
                        rsTours("driver_id") = Me.lstGuides(Index).ItemData(i)
                        rsTours("Driver") = Me.lstGuides(Index)
                        rsTours.Update
                    Case 2
                        rsTours("vehicle_id") = Me.lstGuides(Index).ItemData(i)
                        rsTours("Vehicle") = Me.lstGuides(Index)
                        rsTours.Update
                    Case 3
                        rsTours("MeetPlace") = Me.lstGuides(Index)
                        rsTours.Update
                End Select
            End If
        Case 1
            If rsTransfers.state = adStateOpen Then
                Select Case Index
                    Case 0
                        rsTransfers("guide_id") = Me.lstGuides(Index).ItemData(i)
                        rsTransfers("Guide") = Me.lstGuides(Index)
                        rsTransfers.Update
                    Case 1
                        rsTransfers("driver_id") = Me.lstGuides(Index).ItemData(i)
                        rsTransfers("Driver") = Me.lstGuides(Index)
                        rsTransfers.Update
                    Case 2
                        rsTransfers("vehicle_id") = Me.lstGuides(Index).ItemData(i)
                        rsTransfers("Vehicle") = Me.lstGuides(Index)
                        rsTransfers.Update
                    Case 3
                        rsTransfers("MeetPlace") = Me.lstGuides(Index)
                        rsTransfers.Update
                End Select
            End If
        Case 2
            If rsAYQBBQ.state = adStateOpen Then
                Select Case Index
                    Case 0
                        rsAYQBBQ("guide_id") = Me.lstGuides(Index).ItemData(i)
                        rsAYQBBQ("Guide") = Me.lstGuides(Index)
                        rsAYQBBQ.Update
                    Case 1
                        rsAYQBBQ("driver_id") = Me.lstGuides(Index).ItemData(i)
                        rsAYQBBQ("Driver") = Me.lstGuides(Index)
                        rsAYQBBQ.Update
                    Case 2
                        rsAYQBBQ("vehicle_id") = Me.lstGuides(Index).ItemData(i)
                        rsAYQBBQ("Vehicle") = Me.lstGuides(Index)
                        rsAYQBBQ.Update
                End Select
            End If
        Case 3
        Case 4
        Case 5
            If rsSunset.state = adStateOpen Then
                Select Case Index
                    Case 0
                        rsSunset("guide_id") = Me.lstGuides(Index).ItemData(i)
                        rsSunset("Guide") = Me.lstGuides(Index)
                        rsSunset.Update
                    Case 1
                        rsSunset("driver_id") = Me.lstGuides(Index).ItemData(i)
                        rsSunset("Driver") = Me.lstGuides(Index)
                        rsSunset.Update
                End Select
            End If
        Case 6
            If rsPickups.state = adStateOpen Then
                Select Case Index
                    Case 0
                        rsPickups("Guide") = Me.lstGuides(Index)
                        rsPickups.Update
                    Case 1
                        rsPickups("Driver") = Me.lstGuides(Index)
                        rsPickups.Update
                    Case 2
                        rsPickups("Vehicle") = Me.lstGuides(Index)
                        rsPickups.Update
                    Case 3
                        rsPickups("MeetPlace") = Me.lstGuides(Index)
                        rsPickups.Update
                End Select
            End If
            
    End Select
End Sub
Private Function StringTimeSecs(strTime As String) As Long
    Dim i       As Long
    Dim k       As Long
    i = 0
    On Error Resume Next
    If Len(strTime) = 8 Then
        k = CLng(Left$(strTime, 2))
        i = i + k * 3600
        k = CLng(mId$(strTime, 4, 2))
        i = i + k * 60
        k = CLng(Right$(strTime, 2))
        i = i + k
    End If
    StringTimeSecs = i
End Function
Private Sub TabStrip1_Click()
    SetVisFrame Me.TabStrip1.SelectedItem.Key
End Sub
Private Sub SetVisFrame(selK As String)
    Dim x   As String
    Dim i   As Integer
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    For i = 0 To Me.lstGuides.count - 1
        Me.lstGuides(i).enabled = False
    Next i
    
    Select Case selK
        Case "TOURS"
            fraIdx = 0
            For i = 0 To Me.lstGuides.count - 1
                Me.lstGuides(i).enabled = True
            Next i
        Case "XFR"
            fraIdx = 1
            For i = 0 To Me.lstGuides.count - 1
                Me.lstGuides(i).enabled = True
            Next i
        Case "AYQBBQ"
            fraIdx = 2
            Me.lstGuides(0).enabled = True
            Me.lstGuides(1).enabled = True
            Me.lstGuides(2).enabled = True
        Case "CHEFS"
            fraIdx = 3
            Me.lstGuides(0).enabled = True
            Me.lstGuides(1).enabled = True
        Case "COFFEE"
            fraIdx = 4
            Me.lstGuides(0).enabled = True
            Me.lstGuides(1).enabled = True
        Case "SUNS"
            fraIdx = 5
            Me.lstGuides(0).enabled = True
            Me.lstGuides(1).enabled = True
        Case "PICKUPS"
            fraIdx = 6
            For i = 0 To Me.lstGuides.count - 1
                Me.lstGuides(i).enabled = True
            Next i
        Case "TGUIDES"
            fraIdx = 7
            Me.lstGuides(0).enabled = True
        Case "BKNG"
            fraIdx = 8
    End Select
    
    Me.frameTabs(fraIdx).Visible = True
    
End Sub
Private Function VerifySelections() As Boolean

    Dim b           As Boolean
    Dim errTxt      As String
    
    b = True

    If Me.cmbDept.ListIndex < 0 Then
        errTxt = "Department has not been selected."
        GoTo VS_ERR
    End If
    If Me.cmbCity(0).ListIndex < 0 Or Me.cmbCity(1).ListIndex < 0 Then
        errTxt = "City has not been selected."
        GoTo VS_ERR
    End If
    If Me.cmbSupplier.ListIndex < 0 Then
        errTxt = "Supplier has not been selected."
        GoTo VS_ERR
    End If
    
VS_END:
    VerifySelections = b
    Exit Function
VS_ERR:
    b = False
    MsgBox errTxt, vbInformation, GetAppTitle
    GoTo VS_END
End Function
Private Sub txtChefName_MouseDown(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        entIdx = Index
        Me.txtChefName(Index).enabled = False
        txtChefName_MouseUp Index, Button, Shift, x, y
    End If
End Sub
Private Sub txtChefName_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        entIdx = Index
        Me.txtChefName(Index).enabled = True
        PopupMenu popUpMenu2
    End If
End Sub
Private Sub txtCoffeeName_MouseDown(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        entIdx = Index
        Me.txtCoffeeName(Index).enabled = False
        txtCoffeeName_MouseUp Index, Button, Shift, x, y
    End If
End Sub
Private Sub txtCoffeeName_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        entIdx = Index
        Me.txtCoffeeName(Index).enabled = True
        PopupMenu popUpMenu2
    End If
End Sub
Private Sub txtCoffeeTime_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If Not cv.VerifyIntChar(KeyAscii) Then
            KeyAscii = 0
        End If
    End If
End Sub
Private Function FmtCoffeeTime(cTm As String) As String
    If Len(cTm) = 4 Then
        FmtCoffeeTime = Left$(cTm, 2) & ":" & Right$(cTm, 2)
    Else
        FmtCoffeeTime = cTm
    End If
End Function
Private Sub txtOFName_DblClick()
    CreateDefFileName
End Sub
Private Sub CreateDefFileName()

    Dim x   As String
    Dim f   As fNameObj
    
    f = SetFNameObj(Me.txtOFName)
    
    If Me.txtOfficeID > 0 And Me.cmbSupplier.ListIndex > -1 Then
        x = Format(Me.dtpXFRDate, "yyyy_mm_dd") & _
            "_" & Format(Me.txtOfficeID, "000") & _
            "_" & Format(Me.cmbSupplier.ItemData(Me.cmbSupplier.ListIndex), "00000") & _
            "_paxXFR.XLS"
        If CalcLen(f.DirPath) > 0 Then
            x = f.DirPath & "\" & x
        Else
            x = "\\ylradc2\common$\operations\OdysseyReports\" & x
        End If
        Me.txtOFName = x
    End If
End Sub
