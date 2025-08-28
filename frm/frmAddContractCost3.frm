VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmAddContractCost3 
   Caption         =   "Contract Costs"
   ClientHeight    =   8220
   ClientLeft      =   60
   ClientTop       =   570
   ClientWidth     =   11490
   ClipControls    =   0   'False
   Icon            =   "frmAddContractCost3.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8220
   ScaleWidth      =   11490
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame Frame4 
      Caption         =   "PST"
      Height          =   570
      Left            =   6225
      TabIndex        =   120
      Top             =   3390
      Width           =   1410
      Begin VB.CheckBox chkPSTincl 
         Alignment       =   1  'Right Justify
         Caption         =   "incl:"
         Height          =   285
         Left            =   675
         TabIndex        =   122
         Tag             =   "F"
         Top             =   210
         Width           =   600
      End
      Begin VB.TextBox txtPST 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   90
         TabIndex        =   121
         Text            =   "0.0"
         Top             =   210
         Width           =   525
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "GST"
      Height          =   570
      Left            =   4695
      TabIndex        =   117
      Top             =   3390
      Width           =   1410
      Begin VB.TextBox txtGST 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   90
         TabIndex        =   119
         Text            =   "10.0"
         Top             =   210
         Width           =   525
      End
      Begin VB.CheckBox chkGSTincl 
         Alignment       =   1  'Right Justify
         Caption         =   "incl:"
         Height          =   285
         Left            =   675
         TabIndex        =   118
         Tag             =   "F"
         Top             =   210
         Value           =   1  'Checked
         Width           =   600
      End
   End
   Begin VB.ComboBox cmbEstimates 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":000C
      Left            =   7740
      List            =   "frmAddContractCost3.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   115
      Top             =   6030
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.CheckBox chkCostAdd 
      Alignment       =   1  'Right Justify
      Caption         =   "Add new Meal / Pass config:"
      Height          =   435
      Left            =   6060
      TabIndex        =   114
      Tag             =   "F"
      Top             =   5070
      Width           =   1455
   End
   Begin VB.TextBox txtCostEst 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   9300
      TabIndex        =   111
      Text            =   "5.0"
      Top             =   5130
      Width           =   525
   End
   Begin VB.TextBox txtPriceEst 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   6960
      TabIndex        =   110
      Text            =   "5.0"
      Top             =   5670
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.CheckBox chkPriceEst 
      Alignment       =   1  'Right Justify
      Caption         =   "Prices:"
      Height          =   285
      Left            =   6060
      TabIndex        =   109
      Tag             =   "F"
      Top             =   5670
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox chkCostEst 
      Alignment       =   1  'Right Justify
      Caption         =   "Create 12 month Cost estimates:"
      Height          =   465
      Left            =   7680
      TabIndex        =   108
      Tag             =   "F"
      Top             =   5070
      Width           =   1515
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   7
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   82
      Text            =   "0.00"
      Top             =   2925
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   7
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   83
      Text            =   "0.00"
      Top             =   2925
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   6
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   81
      Text            =   "0.00"
      Top             =   2610
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   6
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   80
      Text            =   "0.00"
      Top             =   2610
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.ComboBox cmbSupplier 
      Enabled         =   0   'False
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":0010
      Left            =   135
      List            =   "frmAddContractCost3.frx":0012
      TabIndex        =   104
      Tag             =   "1"
      Top             =   1110
      Width           =   2085
   End
   Begin VB.CheckBox chkShareQuad 
      Alignment       =   1  'Right Justify
      Caption         =   "Quad share allowed"
      Height          =   465
      Left            =   3765
      TabIndex        =   103
      Tag             =   "F"
      Top             =   4080
      Width           =   1140
   End
   Begin VB.CheckBox chkShareTwin 
      Alignment       =   1  'Right Justify
      Caption         =   "Twin Share allowed"
      Height          =   375
      Left            =   2385
      TabIndex        =   102
      Tag             =   "F"
      Top             =   4125
      Width           =   1140
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   315
      Index           =   2
      Left            =   10305
      Style           =   1  'Graphical
      TabIndex        =   101
      Top             =   2070
      Width           =   1095
   End
   Begin VB.ComboBox cmbCostAction 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":0014
      Left            =   3420
      List            =   "frmAddContractCost3.frx":0021
      TabIndex        =   99
      Tag             =   "1"
      Top             =   4665
      Width           =   6600
   End
   Begin VB.ComboBox cmbContractType 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":00BB
      Left            =   135
      List            =   "frmAddContractCost3.frx":00BD
      Style           =   2  'Dropdown List
      TabIndex        =   97
      Tag             =   "1"
      Top             =   420
      Width           =   2085
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   2700
      TabIndex        =   41
      Tag             =   "S"
      Top             =   720
      Width           =   195
   End
   Begin VB.ComboBox cmbCostBase 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":00BF
      Left            =   3285
      List            =   "frmAddContractCost3.frx":00C9
      TabIndex        =   94
      Text            =   "Actual"
      Top             =   3600
      Width           =   1275
   End
   Begin VB.TextBox txtContractId2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      Enabled         =   0   'False
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10260
      TabIndex        =   92
      Text            =   "156"
      Top             =   3120
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.ComboBox cmbCostBasis 
      Height          =   315
      Index           =   5
      ItemData        =   "frmAddContractCost3.frx":00E0
      Left            =   5550
      List            =   "frmAddContractCost3.frx":00ED
      TabIndex        =   90
      Top             =   720
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   5
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   78
      Text            =   "0.00"
      Top             =   2295
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   5
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   79
      Text            =   "0.00"
      Top             =   2295
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   2
      Left            =   2700
      TabIndex        =   47
      Tag             =   "S"
      Top             =   1440
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   3
      Left            =   2700
      TabIndex        =   50
      Tag             =   "S"
      Top             =   1800
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   4
      Left            =   2700
      TabIndex        =   53
      Tag             =   "S"
      Top             =   2160
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   5
      Left            =   2700
      TabIndex        =   56
      Tag             =   "S"
      Top             =   2520
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   1
      Left            =   2700
      TabIndex        =   44
      Tag             =   "S"
      Top             =   1080
      Width           =   195
   End
   Begin VB.ComboBox cmbRateType 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":011A
      Left            =   8685
      List            =   "frmAddContractCost3.frx":0124
      TabIndex        =   88
      Top             =   3585
      Width           =   1320
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Cost Report"
      Height          =   315
      Index           =   4
      Left            =   10305
      Style           =   1  'Graphical
      TabIndex        =   87
      Top             =   2475
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Clear Costs"
      Height          =   315
      Index           =   1
      Left            =   10305
      Style           =   1  'Graphical
      TabIndex        =   86
      Top             =   1710
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Create Costs"
      Height          =   315
      Index           =   0
      Left            =   10305
      Style           =   1  'Graphical
      TabIndex        =   85
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   4
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   77
      Text            =   "0.00"
      Top             =   1980
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   4
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   76
      Text            =   "0.00"
      Top             =   1980
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   3
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   75
      Text            =   "0.00"
      Top             =   1665
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   3
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   74
      Text            =   "0.00"
      Top             =   1665
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   2
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   73
      Text            =   "0.00"
      Top             =   1350
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   2
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   72
      Text            =   "0.00"
      Top             =   1350
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   1
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   71
      Text            =   "0.00"
      Top             =   1035
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   1
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   70
      Text            =   "0.00"
      Top             =   1035
      Width           =   765
   End
   Begin VB.TextBox txtChild 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   0
      Left            =   9225
      MaxLength       =   20
      TabIndex        =   67
      Text            =   "0.00"
      Top             =   720
      Width           =   780
   End
   Begin VB.TextBox txtAdult 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "Null"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3081
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   0
      Left            =   8430
      MaxLength       =   20
      TabIndex        =   66
      Text            =   "0.00"
      Top             =   720
      Width           =   765
   End
   Begin VB.ListBox lstBoardType 
      Height          =   3435
      Left            =   135
      Style           =   1  'Checkbox
      TabIndex        =   39
      Top             =   2910
      Width           =   2085
   End
   Begin VB.ComboBox cmbConfig 
      Height          =   315
      ItemData        =   "frmAddContractCost3.frx":013F
      Left            =   135
      List            =   "frmAddContractCost3.frx":0141
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   2475
      Width           =   2085
   End
   Begin VB.ComboBox cmbRoom 
      Height          =   315
      Left            =   135
      Style           =   2  'Dropdown List
      TabIndex        =   35
      Tag             =   "1"
      Top             =   1770
      Width           =   2085
   End
   Begin VB.Frame fraWknd 
      Caption         =   "&Weekend Day(s):"
      Height          =   615
      Left            =   6150
      TabIndex        =   8
      Top             =   -30
      Visible         =   0   'False
      Width           =   5175
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Tag             =   "S"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   4440
         TabIndex        =   15
         Tag             =   "J"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   3840
         TabIndex        =   14
         Tag             =   "F"
         Top             =   240
         Width           =   495
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   3120
         TabIndex        =   13
         Tag             =   "Q"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   12
         Tag             =   "W"
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   11
         Tag             =   "T"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   10
         Tag             =   "M"
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Allotment Code"
      Height          =   1455
      Left            =   2400
      TabIndex        =   16
      Top             =   5085
      Width           =   3495
      Begin VB.OptionButton optAllot 
         Caption         =   "Freesale"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   17
         Top             =   280
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optAllot 
         Caption         =   "On Request"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   18
         Top             =   560
         Width           =   1215
      End
      Begin VB.OptionButton optAllot 
         Caption         =   "Allot. Code"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   19
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   5
         Left            =   240
         MaxLength       =   20
         TabIndex        =   20
         Text            =   "FREESALE"
         Top             =   1080
         Width           =   3105
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   1095
      Index           =   6
      Left            =   6345
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   33
      Top             =   6930
      Width           =   3720
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   1080
      Index           =   7
      Left            =   2385
      MaxLength       =   135
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   31
      Top             =   6930
      Width           =   3510
   End
   Begin VB.Frame fraSell 
      Caption         =   "Sell &Day(s):"
      Height          =   615
      Left            =   5070
      TabIndex        =   0
      Top             =   3960
      Width           =   4950
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Tag             =   "S"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   750
         TabIndex        =   2
         Tag             =   "M"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   1470
         TabIndex        =   3
         Tag             =   "T"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   2205
         TabIndex        =   4
         Tag             =   "W"
         Top             =   240
         Value           =   1  'Checked
         Width           =   735
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   2985
         TabIndex        =   5
         Tag             =   "Q"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   3660
         TabIndex        =   6
         Tag             =   "F"
         Top             =   240
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   4215
         TabIndex        =   7
         Tag             =   "J"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
   End
   Begin VB.CheckBox chkVouch 
      Caption         =   "Print &Voucher"
      Height          =   255
      Left            =   8790
      TabIndex        =   32
      Top             =   6645
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   0
      Left            =   3000
      TabIndex        =   42
      Top             =   720
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   97124353
      CurrentDate     =   38078
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   1
      Left            =   3000
      TabIndex        =   45
      Top             =   1080
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   2
      Left            =   3000
      TabIndex        =   48
      Top             =   1440
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   3
      Left            =   3000
      TabIndex        =   51
      Top             =   1800
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   4
      Left            =   3000
      TabIndex        =   54
      Top             =   2160
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   5
      Left            =   3000
      TabIndex        =   57
      Top             =   2520
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   1
      Left            =   4275
      TabIndex        =   46
      Top             =   1080
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   2
      Left            =   4275
      TabIndex        =   49
      Top             =   1440
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   3
      Left            =   4275
      TabIndex        =   52
      Top             =   1800
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   4
      Left            =   4275
      TabIndex        =   55
      Top             =   2160
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   5
      Left            =   4275
      TabIndex        =   58
      Top             =   2520
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   97124353
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   0
      Left            =   4275
      TabIndex        =   43
      Top             =   720
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   97124353
      CurrentDate     =   38442
   End
   Begin VB.Frame Frame2 
      Caption         =   "Free Code"
      Height          =   1455
      Left            =   120
      TabIndex        =   21
      Top             =   6555
      Visible         =   0   'False
      Width           =   2115
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   2
         Left            =   1560
         TabIndex        =   29
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   1140
         TabIndex        =   28
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   27
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.OptionButton optFree 
         Caption         =   "None"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   22
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   4
         Left            =   1140
         TabIndex        =   25
         Text            =   "0"
         Top             =   600
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   3
         Left            =   1560
         TabIndex        =   24
         Text            =   "0"
         Top             =   600
         Width           =   345
      End
      Begin VB.OptionButton optFree 
         Caption         =   "Free Days/Stay Duration"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   23
         Top             =   600
         Width           =   2295
      End
      Begin VB.OptionButton optFree 
         Caption         =   "Free/Pax/Max"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   26
         Top             =   960
         Width           =   1815
      End
   End
   Begin VB.Label lbl 
      Caption         =   "Voucher Comments:"
      Height          =   255
      Index           =   2
      Left            =   6345
      TabIndex        =   34
      Top             =   6645
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Cost/Price Estimates:"
      Height          =   255
      Index           =   12
      Left            =   7800
      TabIndex        =   116
      Top             =   5730
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.Label lblEstCost 
      Caption         =   "%."
      Height          =   255
      Index           =   0
      Left            =   7560
      TabIndex        =   113
      Top             =   5730
      Visible         =   0   'False
      Width           =   180
   End
   Begin VB.Label lblEstCost 
      Caption         =   "%."
      Height          =   255
      Index           =   12
      Left            =   9900
      TabIndex        =   112
      Top             =   5190
      Width           =   240
   End
   Begin VB.Label lblCost 
      Caption         =   "Extra Person:"
      Height          =   255
      Index           =   7
      Left            =   7020
      TabIndex        =   107
      Top             =   2985
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Label lblCost 
      Caption         =   "Extra Person:"
      Height          =   255
      Index           =   6
      Left            =   7020
      TabIndex        =   106
      Top             =   2670
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Label lbl 
      Caption         =   "Supplier:"
      Height          =   255
      Index           =   14
      Left            =   195
      TabIndex        =   105
      Top             =   810
      Width           =   1560
   End
   Begin VB.Label lbl 
      Caption         =   "Existing Cost Action:"
      Height          =   390
      Index           =   10
      Left            =   2385
      TabIndex        =   100
      Top             =   4620
      Width           =   1170
   End
   Begin VB.Label lbl 
      Caption         =   "Contract Type:"
      Height          =   255
      Index           =   9
      Left            =   195
      TabIndex        =   98
      Top             =   120
      Width           =   1560
   End
   Begin VB.Label lbl 
      Caption         =   "Use season:"
      Height          =   255
      Index           =   8
      Left            =   5550
      TabIndex        =   96
      Top             =   480
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Label lbl 
      Caption         =   "Cost Type:"
      Height          =   285
      Index           =   7
      Left            =   2385
      TabIndex        =   95
      Top             =   3630
      Width           =   870
   End
   Begin VB.Label lbl 
      Caption         =   "Contract No:"
      Height          =   255
      Index           =   6
      Left            =   10320
      TabIndex        =   93
      Top             =   2820
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lblCost 
      Caption         =   "Extra Person:"
      Height          =   255
      Index           =   5
      Left            =   7035
      TabIndex        =   91
      Top             =   2355
      Visible         =   0   'False
      Width           =   1365
   End
   Begin VB.Label lbl 
      Caption         =   "Rate Type:"
      Height          =   195
      Index           =   16
      Left            =   7740
      TabIndex        =   89
      Top             =   3630
      Width           =   870
   End
   Begin VB.Label lbl 
      Caption         =   "Basis: Per Person"
      Height          =   255
      Index           =   13
      Left            =   6915
      TabIndex        =   84
      Top             =   480
      Width           =   1290
   End
   Begin VB.Label lblColTitle 
      Caption         =   "Child:"
      Height          =   255
      Index           =   1
      Left            =   9300
      TabIndex        =   69
      Top             =   480
      Width           =   435
   End
   Begin VB.Label lblColTitle 
      Caption         =   "Adult:"
      Height          =   255
      Index           =   0
      Left            =   8400
      TabIndex        =   68
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lblCost 
      Caption         =   "Dinner:"
      Height          =   255
      Index           =   3
      Left            =   7035
      TabIndex        =   65
      Top             =   1725
      Width           =   1395
   End
   Begin VB.Label lblCost 
      Caption         =   "Extra Person:"
      Height          =   255
      Index           =   4
      Left            =   7035
      TabIndex        =   64
      Top             =   2040
      Width           =   1365
   End
   Begin VB.Label lblCost 
      Caption         =   "Breakfast:"
      Height          =   255
      Index           =   2
      Left            =   7035
      TabIndex        =   63
      Top             =   1410
      Width           =   1365
   End
   Begin VB.Label lblCost 
      Caption         =   "Room Only Single:"
      Height          =   255
      Index           =   1
      Left            =   7035
      TabIndex        =   62
      Top             =   1095
      Width           =   1395
   End
   Begin VB.Label lblCost 
      Caption         =   "Room Only Twin:"
      Height          =   255
      Index           =   0
      Left            =   7035
      TabIndex        =   61
      Top             =   780
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "To:"
      Height          =   255
      Index           =   5
      Left            =   4335
      TabIndex        =   60
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "From:"
      Height          =   255
      Index           =   4
      Left            =   3060
      TabIndex        =   59
      Top             =   480
      Width           =   735
   End
   Begin MSForms.TabStrip tabSeason 
      Height          =   2835
      Left            =   2400
      TabIndex        =   40
      Top             =   120
      Width           =   255
      ListIndex       =   0
      Size            =   "450;5001"
      Items           =   "Tab1;Tab2;"
      TipStrings      =   ";;"
      Names           =   "Tab1;Tab2;"
      NewVersion      =   -1  'True
      TabsAllocated   =   2
      Tags            =   ";;"
      TabData         =   2
      Accelerator     =   ";;"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      TabState        =   "3;3"
   End
   Begin VB.Label lbl 
      Caption         =   "Meal/Passenger Config:"
      Height          =   255
      Index           =   3
      Left            =   195
      TabIndex        =   38
      Top             =   2190
      Width           =   2055
   End
   Begin VB.Label lbl 
      Caption         =   "Room Type:"
      Height          =   255
      Index           =   0
      Left            =   195
      TabIndex        =   36
      Top             =   1470
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Invoice Comments:"
      Height          =   255
      Index           =   1
      Left            =   2385
      TabIndex        =   30
      Top             =   6645
      Width           =   1815
   End
End
Attribute VB_Name = "frmAddContractCost3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Base 0

Dim Loading As Integer
Dim Nseason As Integer
Dim pardtDateData() As Date
Dim pariCheckData() As Integer
Dim parcuCostData() As Currency
Dim pdtDate As Date
Dim pdtDateStart2 As Date
Dim pdtDateStart As Date
Dim pdtDateEnd As Date
Dim pdtDateEnd2 As Date

Dim piCostRec As Integer
Dim piCostType As Integer
Dim piDateRec As Integer
Dim piRateType As Integer
Dim piRoomType As Integer
Dim piSeasonMax As Integer
Dim piSeasonMax2 As Integer
Dim piShareQuad As Integer
Dim piShareTwin As Integer
Dim piTabNew As Integer
Dim piTabOld As Integer
Dim piVoucherPrint As Integer
Dim psDaysOfWeek As String
Dim psProgControl As String
Dim psRefId As String
Dim psSQL As String
Dim rsObject As ADODB.Recordset

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
' KT 17/10/17 APP-5442 - Contracts upload cost has a default date that is only to 2020. Need it changed to 2050.

Private Function CheckPstApplicable()
    Dim blnEnable As Boolean
    Dim txtSQL As String
    
    blnEnable = False
    'Check this is a hotel
    If cmbContractType.ListCount > 0 And cmbContractType.ListIndex >= 0 Then
        If cmbContractType.ItemData(cmbContractType.ListIndex) = 1 Then
            'Check that the suppliers country is 46 (Canada)
            If cmbSupplier.ListCount > 0 And cmbSupplier.ListIndex >= 0 Then
                If IsNumeric(cmbSupplier.ItemData(cmbSupplier.ListIndex)) Then
                    txtSQL = "SELECT country_id FROM supplier WHERE supplier_id = " & CInt(cmbSupplier.ItemData(cmbSupplier.ListIndex))
                    Call ATTEMPT(0, QUERY, txtSQL, True)
                    If Not RECSET(0).EOF Then
                        If RECSET(0)("country_id") = 46 Then blnEnable = True
                    End If
                    RECSET(0).Close
                End If
            End If
        End If
    End If
    
    txtPST.enabled = blnEnable
    'Zero PST if not required.
    If Not blnEnable Then txtPST.Text = 0
    chkPSTincl.enabled = blnEnable
    Frame4.enabled = blnEnable
End Function

Private Sub btnsel_Click(Index As Integer)
Dim i As Integer

    Call tabSeason_Change

    Select Case Index
       
        Case 0:         'Create Costs
            psRefId = RefID()
            psDaysOfWeek = FnDays(Me.chkselldate(0).Value, Me.chkselldate(1).Value, Me.chkselldate(2).Value, Me.chkselldate(3).Value, Me.chkselldate(4).Value, Me.chkselldate(5).Value, Me.chkselldate(6).Value)
            
            If FnValidateData() = "Pass" Then
                ' Validation check passes records for uploading
                        
                If Me.cmbCostBase.Text = "Actual" Then
                    piCostType = 1
                ElseIf Me.cmbCostBase.Text = "Estimated" Then
                    piCostType = 0
                End If
                
                If Me.chkVouch.Value = vbChecked Then
                    piVoucherPrint = 1
                Else
                    piVoucherPrint = 0
                End If
                
                If Me.chkShareTwin.Value = vbChecked Then
                    piShareTwin = 1
                Else
                    piShareTwin = 0
                End If
                
                If Me.chkShareQuad.Value = vbChecked Then
                    piShareQuad = 1
                Else
                    piShareQuad = 0
                End If
                                
                On Error GoTo UploadErr

                pdtDateStart = DateSerial(2049, 12, 31)
                pdtDateEnd = DateSerial(2001, 1, 1)
        
                ' Determine earlist and ending dates
                    For i = 0 To UBound(pardtDateData(), 1)
                        If pardtDateData(i, 1) <> vbEmpty Then
                            If pardtDateData(i, 1) < pdtDateStart Then
                                pdtDateStart = pardtDateData(i, 1)
                            End If
                        End If
                        If pardtDateData(i, 2) <> vbEmpty Then
                            If pardtDateData(i, 2) > pdtDateEnd Then
                                pdtDateEnd = pardtDateData(i, 2)
                            End If
                        End If
                    Next
                    
                    pdtDateStart2 = pdtDateStart
                    pdtDateEnd2 = pdtDateEnd
                    
                    If Me.chkCostEst.Value = vbChecked And Trim(Me.txtCostEst.Text) <> "" Then
                        pdtDateEnd2 = pdtDateEnd + 367
                    End If
                        
                        
                    For i = 0 To lstBoardType.ListCount - 1
                        If lstBoardType.Selected(i) = True Then
                            piSeasonMax = 0
                            Call LoadBatchData(Me, 0, 0, 1, lstBoardType.ItemData(i), 1, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 6, 8, 1, lstBoardType.ItemData(i), 2, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 12, 16, 1, lstBoardType.ItemData(i), 3, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 18, 24, 1, lstBoardType.ItemData(i), 4, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 24, 32, 1, lstBoardType.ItemData(i), 5, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 30, 40, 1, lstBoardType.ItemData(i), 6, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 36, 48, 1, lstBoardType.ItemData(i), 7, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 42, 56, 1, lstBoardType.ItemData(i), 8, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 48, 64, 1, lstBoardType.ItemData(i), 9, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 54, 72, 1, lstBoardType.ItemData(i), 10, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 60, 80, 1, lstBoardType.ItemData(i), 11, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 66, 88, 1, lstBoardType.ItemData(i), 12, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 72, 96, 1, lstBoardType.ItemData(i), 13, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 78, 104, 1, lstBoardType.ItemData(i), 14, "Dates", pdtDateStart2, pdtDateEnd2)
                            Call LoadBatchData(Me, 84, 112, 1, lstBoardType.ItemData(i), 15, "Dates", pdtDateStart2, pdtDateEnd2)
                        End If
                    Next
                
                psProgControl = "Fail"

                If Me.chkCostEst.Value = vbChecked And Trim(Me.txtCostEst.Text) <> "" Then
                
                    psSQL = "SELECT * FROM contract_detail WHERE contract_id = " & Me.Tag
                    psSQL = psSQL & " AND room_type_id = " & Me.cmbRoom.ItemData(Me.cmbRoom.ListIndex)
                    psSQL = psSQL & " AND start_date > '" & Format(pdtDateEnd, gDateFmt) & "'"
                    psSQL = psSQL & " AND actual_flag = 1"
                    psSQL = psSQL & " AND code1 IN(-1"
                        For i = 0 To lstBoardType.ListCount - 1
                            If lstBoardType.Selected(i) = True Then
                                psSQL = psSQL & "," & lstBoardType.ItemData(i)
                            End If
                        Next
                    psSQL = psSQL & ")"
                    i = ATTEMPT(0, QUERY, psSQL, False)
                        If i = 0 Then
                            'Build prices for 12 months on
                            pdtDateStart = DateSerial(2049, 12, 31)
                            pdtDateEnd = DateSerial(2001, 1, 1)
                    
                                For i = 0 To lstBoardType.ListCount - 1
                                    If lstBoardType.Selected(i) = True Then
                                        piSeasonMax2 = 1
                                        
                                        Call LoadBatchData(Me, 0, 0, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                        Call LoadBatchData(Me, 6, 8, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                        Call LoadBatchData(Me, 12, 16, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                        Call LoadBatchData(Me, 18, 24, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                        Call LoadBatchData(Me, 24, 32, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                        Call LoadBatchData(Me, 30, 40, 1, lstBoardType.ItemData(i), piSeasonMax + piSeasonMax2, "Next12Months", pdtDateStart2, pdtDateEnd2)
                                    End If
                                Next
                        Else
                            MsgBox "Procedure halted - Actual Costs exist. Estimated costs cannot be inserted"
                        End If
                Else
                    psProgControl = "Pass"
                End If
    
    
                If Me.chkPriceEst.Value = vbChecked And Trim(Me.txtPriceEst.Text) <> "" Then
                
                End If
                
                Select Case cmbCostAction.List(cmbCostAction.ListIndex)
                    Case "1. Adding new season to existing contract"
                        psSQL = "usp_tour_costs_dates '" & psRefId & "', 'MODIFY_SEASON"
                    Case "2. New Contract or Stop procedure if current costs exist"
                        psSQL = "usp_tour_costs_dates '" & psRefId & "', 'CHECK_DATES"
                    Case "3. Delete existing costs for all future seasons"
                        psSQL = "usp_tour_costs_dates '" & psRefId & "', 'DELETE_FUTURE"
                    Case "4. Delete all existing costs for all seasons"
                        psSQL = "usp_tour_costs_dates '" & psRefId & "', 'DELETE_ALL_SEASONS"
                End Select
                                
                If Me.chkCostAdd.Value = vbChecked Then
                    psSQL = psSQL & "_ADD_COST'"
                Else
                    psSQL = psSQL & "'"
                End If
                                                                
                i = ATTEMPT(0, TRANSACTION, psSQL, False)
                psSQL = "Fail"
                
                If cmbCostAction.List(cmbCostAction.ListIndex) = _
                    "2. New Contract or Stop procedure if current costs exist" Then
                    psSQL = "SELECT * FROM contract_costandprice_import WHERE RefId = '" & psRefId & "' AND Date_Validate = 'Fail'"
                    i = ATTEMPT(0, QUERY, psSQL, False)
                        If i > 0 Then
                            MsgBox "Procedure halted - Costs already exist"
                        Else
                            psSQL = "Pass"
                        End If
                Else
                    psSQL = "Pass"
                End If
                                
                If psSQL = "Pass" Then
                                
                    psSQL = "exec usp_tour_costs_upload '" & psRefId & "'"
                    
    
                    i = ATTEMPT(0, TRANSACTION, psSQL, False)
                        If i <= 0 Then
                            psSQL = "Pass"
'                            MsgBox "Cost update completed"
                        ElseIf i = 2 Then
                            psSQL = "Fail"
                            MsgBox "Cost update failed"
                        End If
                End If
                                
                ' Synchronise costs and price season dates
                If psSQL = "Pass" Then
                    psSQL = "exec usp_contract_dates_match '" & psRefId & "', '" & Val(Me.Tag) & "', 'COST_UPLOAD'"
                    i = ATTEMPT(0, TRANSACTION, psSQL, False)
                        If i <= 0 Then
                            MsgBox "Cost update completed"
                        ElseIf i = 2 Then
                            MsgBox "Cost update failed"
                        End If
                End If
                
                gCHANGE = True
            End If
        
        Case 1:         'Clear Costs
            Call ClearCostData
            piTabOld = 99
            piTabNew = 0
            Call tabSeason_Change
        
        Case 2:         'Close
            Unload Me
    
    End Select
    
    Exit Sub

UploadErr:
        
    Call MsgBox("The specified costs cannot be uploaded." & vbCrLf & Err.Number & " : " & Err.Description, vbOKOnly, "Notice")
    Screen.MousePointer = vbDefault
    Exit Sub
    
End Sub

Private Sub chkCon_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
End Sub

Private Sub chkcostdate_Click(Index As Integer)

    With Me
        If .chkcostdate(Index).Value = 1 Then
            .dtSeasonFrom.item(Index).enabled = True
            .dtSeasonTo.item(Index).enabled = True
        Else
            .dtSeasonFrom.item(Index).enabled = False
            .dtSeasonTo.item(Index).enabled = False
        End If
    End With
    
End Sub


Private Sub chkselldate_Click(Index As Integer)

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
End Sub

Private Sub chkVouch_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
End Sub

Private Sub chkWkend_Click(Index As Integer)

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    
End Sub


Private Sub dtItem_Change(Index As Integer)

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub


Private Sub cmbConfig_Click()

    Dim i As Integer
    
    Select Case Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex)
        Case 1, 10
            psSQL = "SELECT DISTINCT dbo.lookup.id, dbo.lookup.description FROM dbo.lookup INNER JOIN " & _
                  "dbo.contract_costandprice_config ON dbo.lookup.id = dbo.contract_costandprice_config.code1 " & _
                  "WHERE (dbo.lookup.type = 'BOARD ARRANGEMENT') " & _
                  "AND (dbo.contract_costandprice_config.costconfig_ref = '" & Trim(cmbConfig.List(cmbConfig.ListIndex)) & "') " & _
                  "AND (dbo.contract_costandprice_config.supplier_code = '" & Trim(cmbContractType.ItemData(cmbContractType.ListIndex)) & "') " & _
                  "ORDER BY dbo.lookup.description"
    
        Case 12
            psSQL = "SELECT DISTINCT dbo.lookup.id, dbo.lookup.description FROM dbo.lookup INNER JOIN " & _
                  "dbo.contract_costandprice_config ON dbo.lookup.id = dbo.contract_costandprice_config.code1 " & _
                  "WHERE (dbo.lookup.type = 'MEAL ARRANGEMENT') " & _
                  "AND (dbo.contract_costandprice_config.costconfig_ref = '" & Trim(cmbConfig.List(cmbConfig.ListIndex)) & "') " & _
                  "AND (dbo.contract_costandprice_config.supplier_code = '" & Trim(cmbContractType.ItemData(cmbContractType.ListIndex)) & "') " & _
                  "ORDER BY dbo.lookup.description"
    End Select
    
    
    Call LoadBox(lstBoardType, psSQL, -1)
    
        For i = 0 To lstBoardType.ListCount - 1
            lstBoardType.Selected(i) = True
        Next i
        
'    If Loading = False Then
        Call FnDisplayObjects(Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex), cmbContractType.Text, "")
        Call FnDisplayObjects(Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex), cmbConfig.Text, "")
'    End If

End Sub


Private Sub cmbContractType_Click()

    If Loading Then Exit Sub

    Select Case Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex)
        Case 1
            psSQL = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 ORDER BY description"
        Case 10
            psSQL = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 ORDER BY description"
        Case 12
            psSQL = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0 ORDER BY description"
    End Select
    
    Call LoadBox(cmbRoom, psSQL, 0)
    psSQL = "SELECT Max(costconfig_id) as id, costconfig_ref FROM contract_costandprice_config WHERE supplier_code = " & Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex) & " AND costconfig_type = 'Cost' GROUP BY costconfig_ref ORDER BY costconfig_ref"
    Call LoadBox(cmbConfig, psSQL, 0)
    
    Call ClearCostData
    piTabOld = 99
    piTabNew = 0
    Call tabSeason_Change
    Call FnDisplayObjects(Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex), cmbContractType.Text, "CLEAR")
    Call CheckPstApplicable

End Sub



Private Sub cmbEstimates_Click()

    If Loading Then Exit Sub

    Select Case Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex)
        Case 1
            psSQL = "SELECT id, description FROM VW_LKlookup WHERE type = 'HOTEL CATEGORY' AND id > 0 ORDER BY description"
        Case 10
            psSQL = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 ORDER BY description"
    End Select
    
    Call LoadBox(cmbRoom, psSQL, 0)
    psSQL = "SELECT Max(costconfig_id) as id, costconfig_ref FROM contract_costandprice_config WHERE supplier_code = " & Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex) & " GROUP BY costconfig_ref ORDER BY costconfig_ref"
    Call LoadBox(cmbConfig, psSQL, 0)
    
End Sub

Private Sub cmbSupplier_Click()
    Call CheckPstApplicable
End Sub

Private Sub cmbSupplier_GotFocus()

    cmbSupplier.width = 6000

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbSupplier.ListIndex >= 0 Then Exit Sub
        
        If Len(Trim(cmbSupplier.Text)) <= 0 Then Exit Sub
            If vb6IsNumeric(Trim(cmbSupplier.Text)) Then
                psSQL = "select supplier_id, '(' + cast(supplier_id as nvarchar) + ') ' + name from supplier WHERE supplier_id = " & FixQuote(Trim(cmbSupplier.Text)) & " order by name"
            Else
                psSQL = "select supplier_id, '(' + cast(supplier_id as nvarchar) + ') ' + name from supplier WHERE name like '" & FixQuote(Trim(cmbSupplier.Text)) & "%' order by name"
            End If

        Call LoadBox(cmbSupplier, psSQL, 0)
        Call CheckPstApplicable
    End If

End Sub


Private Sub cmbSupplier_LostFocus()
    
    If Loading Then Exit Sub
        With cmbSupplier
            .width = 2085
            .SelLength = 0
        End With
    
    If cmbSupplier.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbSupplier.Text)) <= 0 Then Exit Sub
    psSQL = "select supplier_id, name from supplier WHERE name like '" & FixQuote(Trim(cmbSupplier.Text)) & "%' order by name"
    Call LoadBox(cmbSupplier, psSQL, 0)

    Call CheckPstApplicable

End Sub




Private Sub Form_Activate()

Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim x As Integer


ReDim pariCheckData(98, 1)  '35
    ' 1 - Checkbox Enabled/Disabled
ReDim parcuCostData(126, 2)
    ' 1 - Cost - Person 1
    ' 2 - Cost - Person 2
ReDim pardtDateData(98, 2)  '35
    ' 1 - Date From
    ' 2 - DateTo

piTabOld = 99

'Me.height = 8175
    
    If Loading Then
        With Me
            Call ClearCostData
                ' Ensure all costs are set to zero
                With .tabSeason
                    .Left = 2400
                    .Top = 120
                    .width = 7785
                    .height = 3195
                    .clear
                    With .tabs
                        .Add "Seas1", "Season 1"
                        .Add "Seas2", "Season 2"
                        .Add "Seas3", "Season 3"
                        .Add "Seas4", "Season 4"
                        .Add "Seas5", "Season 5"
                        .Add "Seas6", "Season 6"
                        .Add "Seas7", "Season 7"
                        .Add "Seas8", "Season 8"
                        .Add "Seas9", "Season 9"
                        .Add "Seas10", "Season 10"
                        .Add "Seas11", "Season 11"
                        .Add "Seas12", "Season 12"
                        .Add "Seas13", "Season 13"
                        .Add "Seas14", "Season 14"
                        .Add "Seas15", "Season 15"
                    End With
                End With
        End With
        
        Nseason = 0

        
' Load Contract types
        psSQL = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
        Call LoadBox(cmbContractType, psSQL, 0)

' Load Ratet types
        Me.cmbRateType.ListIndex = 1

' Load Hotel Room Type types

        psSQL = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 ORDER BY description"
        Call LoadBox(cmbRoom, psSQL, 0)
    
' Load Hotel Room Type types
        psSQL = "SELECT DISTINCT dbo.contract_detail.supplier_id, dbo.supplier.name " & _
                "FROM dbo.supplier " & _
                "INNER JOIN dbo.contract_detail ON dbo.supplier.supplier_id = dbo.contract_detail.supplier_id " & _
                "WHERE (dbo.contract_detail.contract_id = " & Me.Tag & ")"
        Call LoadBox(cmbSupplier, psSQL, 0)
        
        If cmbSupplier.ListCount > 0 Then
            cmbSupplier.enabled = False
        Else
            cmbSupplier.enabled = True
        End If
                
        Call ChooseItem(cmbContractType, Val(cmbContractType.Tag))
            ' Contract Type
        Call ChooseItem(cmbCostAction, Val(cmbCostAction.Tag))
            ' Cost Action
        Call ChooseItem(cmbRoom, Val(cmbRoom.Tag))
            ' Room Type
'        Call DisplayCosts
            ' Show Cost data from array
                    
' Load configurations
        psSQL = "SELECT Max(costconfig_id) as id, costconfig_ref FROM contract_costandprice_config WHERE supplier_code = " & Me.cmbContractType.ItemData(Me.cmbContractType.ListIndex) & " AND costconfig_type = 'Cost' GROUP BY costconfig_ref ORDER BY costconfig_ref"
        Call LoadBox(cmbConfig, psSQL, 0)
        
        Call cmbConfig_Click
                    
        Me.dtSeasonFrom(0).SetFocus
            ' Set cursor to first position
            
        Call CheckPstApplicable
        
        Loading = False

    End If
    
    Loading = False
    
End Sub



Private Sub Form_Load()

Dim i As Integer

    Loading = True
    piCostRec = 7
    piDateRec = 5
'    Call PositionForm(Me, Screen.ActiveForm, 200, 500)
    Call optFree_Click(0)

    Call InitForm(Me)
    
End Sub



Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub optAllot_Click(Index As Integer)
    
    If Loading Then Exit Sub
    
    Select Case Index:
    Case 0:
        txtItem(5).Text = "FREESALE"
        txtItem(5).enabled = False
    Case 1:
        txtItem(5).Text = "ONREQUEST"
        txtItem(5).enabled = False
    Case 2:
        txtItem(5).Text = ""
        txtItem(5).enabled = True
    End Select
    btnSel(0).enabled = True
    
End Sub

Private Sub optFree_Click(Index As Integer)

Dim i As Integer

    Select Case Index
    Case 0:
        For i = 0 To 4
            txtItem(i).enabled = False
        Next i
        
    Case 1:
        For i = 3 To 4
            txtItem(i).enabled = True
        Next i
        
        For i = 0 To 2
            txtItem(i).enabled = False
        Next i
        
    Case 2:
        For i = 3 To 4
            txtItem(i).enabled = False
        Next i
        
        For i = 0 To 2
            txtItem(i).enabled = True
        Next i
    End Select
    
    If Loading Then Exit Sub
    btnSel(0).enabled = True
    
End Sub


Private Sub tabSeason_Change()

    piTabNew = Me.tabSeason.SelectedItem.Index
    
' Move data from form into array
    Select Case piTabOld
        Case 0
            Call LoadCostDataArray(Me, 0, 0)
                ' First cost tab
        Case 1
            Call LoadCostDataArray(Me, 6, 8)
                ' Second cost tab
        Case 2
            Call LoadCostDataArray(Me, 12, 16)
                ' Third cost tab
        Case 3
            Call LoadCostDataArray(Me, 18, 24)
                ' Fourth cost tab
        Case 4
            Call LoadCostDataArray(Me, 24, 32)
                ' Fifth cost tab
        Case 5
            Call LoadCostDataArray(Me, 30, 40)
                ' Sixth cost tab
        Case 6
            Call LoadCostDataArray(Me, 36, 48)
                ' Seventh cost tab
        Case 7
            Call LoadCostDataArray(Me, 42, 56)
                ' Eighth cost tab
        Case 8
            Call LoadCostDataArray(Me, 48, 64)
                ' Ninth cost tab
        Case 9
            Call LoadCostDataArray(Me, 54, 72)
                ' Tenth cost tab
        Case 10
            Call LoadCostDataArray(Me, 60, 80)
                ' Eleventh cost tab
        Case 11
            Call LoadCostDataArray(Me, 66, 88)
                ' Twelfth cost tab
        Case 12
            Call LoadCostDataArray(Me, 72, 96)
                ' Thirteenth cost tab
        Case 13
            Call LoadCostDataArray(Me, 78, 104)
                ' Fourteenth cost tab
        Case 14
            Call LoadCostDataArray(Me, 84, 112)
                ' Fifteenth cost tab
                                                   
    
    End Select

' Move data from array into form
    Select Case piTabNew
        Case 0
            Call LoadFormDataArray(Me, 0, 0)
                ' First cost tab
        Case 1
            Call LoadFormDataArray(Me, 6, 8)
                ' Second cost tab
        Case 2
            Call LoadFormDataArray(Me, 12, 16)
                ' Third cost tab
        Case 3
            Call LoadFormDataArray(Me, 18, 24)
                ' Fourth cost tab
        Case 4
            Call LoadFormDataArray(Me, 24, 32)
                ' Fifth cost tab
        Case 5
            Call LoadFormDataArray(Me, 30, 40)
                ' Sixth cost tab
        Case 6
            Call LoadFormDataArray(Me, 36, 48)
                ' Seventh cost tab
        Case 7
            Call LoadFormDataArray(Me, 42, 56)
                ' Eighth cost tab
        Case 8
            Call LoadFormDataArray(Me, 48, 64)
                ' Ninth cost tab
        Case 9
            Call LoadFormDataArray(Me, 54, 72)
                ' Tenth cost tab
        Case 10
            Call LoadFormDataArray(Me, 60, 80)
                ' Eleventh cost tab
        Case 11
            Call LoadFormDataArray(Me, 66, 88)
                ' Twelfth cost tab
        Case 12
            Call LoadFormDataArray(Me, 72, 96)
                ' Thirteenth cost tab
        Case 13
            Call LoadFormDataArray(Me, 78, 104)
                ' Fourteenth cost tab
        Case 14
            Call LoadFormDataArray(Me, 84, 112)
                ' Fifteenth cost tab
    End Select
    
    piTabOld = piTabNew
    
End Sub


Private Sub txtAdult_GotFocus(Index As Integer)

    Call txtGotFocus(Me.txtAdult(Index))

End Sub


Private Sub txtAdult_LostFocus(Index As Integer)
    
    Call txtLostFocus(Me.txtAdult(Index))

End Sub


Private Sub txtChild_GotFocus(Index As Integer)

    Call txtGotFocus(Me.txtChild(Index))

End Sub


Private Sub txtChild_LostFocus(Index As Integer)

    Call txtLostFocus(Me.txtChild(Index))

End Sub


Private Sub txtItem_LostFocus(Index As Integer)

    Call txtLostFocus(Me.txtItem(Index))
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    Call txtLostFocus(Me.txtItem(Index))
    'select text on focus
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 5 Then
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
    
End Sub


Private Sub LoadFormDataArray(pvObj, pvArrayPosDate, pvArrayPosCost)
' This routine moves data from the array into the form
' The tab number determines which position in the array the data is written into

Dim i As Integer

    With pvObj
        
        ' Dates
        For i = 0 To piDateRec
            If pardtDateData(i + pvArrayPosDate, 1) <> vbEmpty Then
                pvObj.dtSeasonFrom(i).Value = _
                    pardtDateData(i + pvArrayPosDate, 1)
            End If
            If pardtDateData(i + pvArrayPosDate, 2) <> vbEmpty Then
                pvObj.dtSeasonTo(i).Value = _
                    pardtDateData(i + pvArrayPosDate, 2)
            End If

            ' Dates activated
            pvObj.chkcostdate(i).Value = _
                Int(pariCheckData(i + pvArrayPosDate, 1))

            If pvObj.chkcostdate(i).Value = vbUnchecked Then
                pvObj.dtSeasonFrom(i).enabled = False
                pvObj.dtSeasonTo(i).enabled = False
            ElseIf pvObj.chkcostdate(i).Value = vbChecked Then
                pvObj.dtSeasonFrom(i).enabled = True
                pvObj.dtSeasonTo(i).enabled = True
            End If
        Next
    
        ' Costs
        For i = 0 To piCostRec
            pvObj.txtAdult(i).Text = ""
            pvObj.txtAdult(i).Text = _
                parcuCostData(i + pvArrayPosCost, 1)
            Call txtLostFocus(pvObj.txtAdult(i))
            pvObj.txtChild(i).Text = ""
            pvObj.txtChild(i).Text = _
                parcuCostData(i + pvArrayPosCost, 2)
            Call txtLostFocus(pvObj.txtChild(i))
        Next
    End With
    
End Sub


Private Sub LoadCostDataArray(pvObj, pvArrayPosDate, pvArrayPosCost)
' This routine moves data from the form into the form
' The tab number determines which position in the array the data is written from

Dim i As Integer
    
    With pvObj
        For i = 0 To piDateRec
            pardtDateData(i + pvArrayPosDate, 1) = _
                pvObj.dtSeasonFrom(i).Value
            pardtDateData(i + pvArrayPosDate, 2) = _
                pvObj.dtSeasonTo(i).Value
            pariCheckData(i + pvArrayPosDate, 1) = _
                pvObj.chkcostdate(i).Value
        Next
        
        For i = 0 To piCostRec
            If IsNumeric(pvObj.txtAdult(i).Text) = False Then
                pvObj.txtAdult(i).Text = 0
            End If
            
            If IsNumeric(pvObj.txtChild(i).Text) = False Then
                pvObj.txtChild(i).Text = 0
            End If
            
            parcuCostData(i + pvArrayPosCost, 1) = _
                pvObj.txtAdult(i).Text
            parcuCostData(i + pvArrayPosCost, 2) = _
                pvObj.txtChild(i).Text
        Next
    End With
    
End Sub

Private Function RefID()

    Dim psVarA As String
    psVarA = Format(Now, "hhmmss")
    
    Randomize
    psVarA = psVarA & "_" & Format(9999 * Rnd, "0000")
    
    RefID = psVarA

End Function


Private Sub LoadBatchData(pvObj As Object, pvStartDate As Integer, pvStartCost As Integer, pvRoomType As Integer, pvCode1 As Integer, pvSeasonCount, psAction, pvDateMin, pvDateMax)

    Dim i As Integer
    
    psSQL = ""
    psSQL = "INSERT INTO contract_costandprice_import (refId, contract_id, supplier_id, room_type_id, rate_type, code1, config_type, min_config, max_config, actual_flag, share_twin, share_quad, GST_pct, PST_pct, " & _
            "free_code, pool_code, comments, comments2, voucher, days_of_week, season_count, min_date, max_date, start_date1, end_date1, start_date2, end_date2, start_date3, end_date3, start_date4, end_date4, start_date5, end_date5, start_date6, end_date6, costandprice1_twin, costandprice2_twin, costandprice1_single, costandprice2_single, costandprice1_extra, costandprice2_extra, costandprice1_meal1, costandprice2_meal1,costandprice1_meal2, costandprice2_meal2, costandprice1_meal3, costandprice2_meal3, costandprice1_meal4, costandprice2_meal4, costandprice1_meal5, costandprice2_meal5) "
    
    ' start_date1, end_date1, start_date2, end_date2, start_date3, end_date3, start_date4, end_date4, start_date5, end_date5, start_date6, end_date6, costandprice1_twin, costandprice1_single, costandprice1_extra, costandprice1_meal1, costandprice1_meal2, costandprice2_twin, costandprice2_single, costandprice2_extra, costandprice2_meal1, costandprice2_meal2)
    
        If psAction = "Dates" Then
            psSQL = psSQL & "VALUES (" & _
                 "'" & psRefId & "', '" & pvObj.Tag & "', '" & pvObj.cmbSupplier.ItemData(pvObj.cmbSupplier.ListIndex) & "', '" & pvObj.cmbRoom.ItemData(pvObj.cmbRoom.ListIndex) & "', '" & pvObj.cmbRateType.ItemData(pvObj.cmbRateType.ListIndex) & "', '" & pvCode1 & "', '" & pvObj.cmbConfig.List(pvObj.cmbConfig.ListIndex) & "', '1', '99', '" & piCostType & "', '" & piShareTwin & "', '" & piShareQuad & "', '" & pvObj.txtGST.Text & "', '" & pvObj.txtPST.Text & "', '', '" & Me.txtItem(5).Text & "', '" & Me.txtItem(7).Text & "', '" & Me.txtItem(6).Text & "', '" & piVoucherPrint & "', '" & psDaysOfWeek & "', '" & pvSeasonCount & "', '" & Format(pdtDateStart2, gDateFmt) & "', '" & Format(pdtDateEnd2, gDateFmt) & "', "
        ElseIf psAction = "Next12Months" Then
            psSQL = psSQL & "VALUES (" & _
                 "'" & psRefId & "', '" & pvObj.Tag & "', '" & pvObj.cmbSupplier.ItemData(pvObj.cmbSupplier.ListIndex) & "', '" & pvObj.cmbRoom.ItemData(pvObj.cmbRoom.ListIndex) & "', '" & pvObj.cmbRateType.ItemData(pvObj.cmbRateType.ListIndex) & "', '" & pvCode1 & "', '" & pvObj.cmbConfig.List(pvObj.cmbConfig.ListIndex) & "', '1', '99', '0', '" & piShareTwin & "', '" & piShareQuad & "', '" & pvObj.txtGST.Text & "', '" & pvObj.txtPST.Text & "', '', '" & Me.txtItem(5).Text & "', '" & Me.txtItem(7).Text & "', '" & Me.txtItem(6).Text & "', '" & piVoucherPrint & "', '" & psDaysOfWeek & "', '" & pvSeasonCount & "', '" & Format(pdtDateStart2, gDateFmt) & "', '" & Format(pdtDateEnd2, gDateFmt) & "', "
        End If

' Sample of entire SQL statement
' refId, contract_id, config_type, min_config, max_config, actual_flag, GST_pct, free_code, pool_code,
'        Format(RECSET(0).Fields(i).Value, gDateFmt)
        
' start_date1, end_date1, start_date2, end_date2, start_date3, end_date3, start_date4, end_date4, start_date5, end_date5, start_date6, end_date6,
        For i = 0 To piDateRec
            If pariCheckData(i + pvStartDate, 1) = 1 And Trim(pardtDateData(i + pvStartDate, 1)) <> "" And Trim(pardtDateData(i + pvStartDate, 2)) <> "" Then
                
                If psAction = "Dates" Then
                    piSeasonMax = piSeasonMax + 1
                    
                    psSQL = psSQL & _
                        "'" & Format(pardtDateData(i + pvStartDate, 1), gDateFmt) & "', "
                    psSQL = psSQL & _
                        "'" & Format(pardtDateData(i + pvStartDate, 2), gDateFmt) & "', "
                ElseIf psAction = "Next12Months" Then
                    piSeasonMax2 = piSeasonMax2 + 1
                    
                    pdtDate = DateSerial(Year(pardtDateData(i + pvStartDate, 1)) + 1, Month(pardtDateData(i + pvStartDate, 1)), day(pardtDateData(i + pvStartDate, 1)))
                    psSQL = psSQL & _
                        "'" & Format(pdtDate, gDateFmt) & "', "
                    pdtDate = DateSerial(Year(pardtDateData(i + pvStartDate, 2)) + 1, Month(pardtDateData(i + pvStartDate, 2)), day(pardtDateData(i + pvStartDate, 2)))
                    psSQL = psSQL & _
                        "'" & Format(pdtDate, gDateFmt) & "', "
                End If
                                                    
            Else
                psSQL = psSQL & "NULL, NULL, "
            End If
        Next
                
' costandprice1_twin, costandprice2_twin, costandprice1_single, costandprice2_single, costandprice1_extra, costandprice2_extra, costandprice1_meal1, costandprice2_meal1,costandprice1_meal2, costandprice2_meal2, costandprice1_meal3, costandprice2_meal3) "
        
        
        For i = 0 To piCostRec
            
            If "X" & Trim(parcuCostData(i + pvStartCost, 1)) & "X" = "XX" Then
                parcuCostData(i + pvStartCost, 1) = 0
            End If
            
            If "X" & Trim(parcuCostData(i + pvStartCost, 2)) & "X" = "XX" Then
                parcuCostData(i + pvStartCost, 2) = 0
            End If
            
            If psAction = "Dates" Then
                If i > 2 Then
                    'meal config, pst doesn't apply
                    psSQL = psSQL & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 1)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, 0, True) & ", " & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 2)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, 0, True) & ""
                Else
                    psSQL = psSQL & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 1)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, Val(txtPST.Text), chkPSTincl.Value = vbChecked) & ", " & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 2)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, Val(txtPST.Text), chkPSTincl.Value = vbChecked) & ""
                End If
            ElseIf psAction = "Next12Months" Then
                If i > 2 Then
                    'meal config, pst doesn't apply
                    psSQL = psSQL & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 1)) * (1 + (Me.txtCostEst.Text / 100)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, 0, True) & ", " & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 2)) * (1 + (Me.txtCostEst.Text / 100)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, 0, True) & ""
                Else
                    psSQL = psSQL & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 1)) * (1 + (Me.txtCostEst.Text / 100)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, Val(txtPST.Text), chkPSTincl.Value = vbChecked) & ", " & _
                        "" & 0 + CalculateTax(Val(parcuCostData(i + pvStartCost, 2)) * (1 + (Me.txtCostEst.Text / 100)), Val(txtGST.Text), chkGSTincl.Value = vbChecked, Val(txtPST.Text), chkPSTincl.Value = vbChecked) & ""
                End If
            End If
            
            If i < piCostRec Then
                psSQL = psSQL & ", "
            End If
        Next

    psSQL = psSQL & ")"

    i = ATTEMPT(0, TRANSACTION, psSQL, False)

End Sub

Private Function CalculateTax(dblCost As Double, dblGST As Double, blnGSTinc As Boolean, dblPST As Double, blnPSTinc As Boolean) As Double
    'this function returns the cost inclusive of all taxes (gst and pst)
    CalculateTax = dblCost
    
    If Not (blnGSTinc And blnPSTinc) Then
        'if it doesn't already include all taxes
        'calculate net cost so that we don't calculate tax on tax
        If blnGSTinc Then
            CalculateTax = CalculateTax / (1 + (dblGST / 100))
        ElseIf blnPSTinc Then
            CalculateTax = CalculateTax / (1 + (dblPST / 100))
        End If
        
        'now calculate cost including taxes
        CalculateTax = CalculateTax * (1 + (dblGST / 100) + (dblPST / 100))
    End If
        
    'round final figure to 2 decimal places
    CalculateTax = Round(CalculateTax, 2)
End Function


Private Function txtLostFocus(gvObj As Object)

    gvObj.Text = Format(gvObj.Text, "0.00;-0.00")

End Function

Private Function txtGotFocus(gvObj As Object)

    gvObj.SelStart = 0
    gvObj.SelLength = Len(gvObj)

End Function




Private Sub ClearCostData()
'  This module resets all cost and date data
        
    Dim i As Integer
    Dim j As Integer
    
        ' Set first item
        If Month(Date) < 4 Then
            i = Year(Date)
        Else
            i = Year(Date) + 1
        End If
    
        ' Dates
        For j = 0 To UBound(pardtDateData, 1) - 1
            pardtDateData(j, 1) = DateSerial(i, 4, 1)
            pardtDateData(j, 2) = DateSerial(2050, 3, 31) ' APP-5442
            pariCheckData(j, 1) = vbUnchecked
        Next
        
        pariCheckData(0, 1) = vbChecked
        
        ' Costs
        For i = 0 To UBound(parcuCostData, 1) - 1
            For j = 0 To UBound(parcuCostData, 2) - 1
                parcuCostData(i, j) = 0
            Next
        Next

End Sub


Private Function FnDays(gvDaySun As Integer, gvDayMon As Integer, gvDayTue As Integer, gvDayWed As Integer, gvDayThu As Integer, gvDayFri As Integer, gvDaySat As Integer)
' This function builds a string of the days of the week

    Dim fsVarTempA As String
    
    fsVarTempA = ""
    
        If gvDaySun = 1 Then
            fsVarTempA = fsVarTempA & "S"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDayMon = 1 Then
            fsVarTempA = fsVarTempA & "M"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDayTue = 1 Then
            fsVarTempA = fsVarTempA & "T"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDayWed = 1 Then
            fsVarTempA = fsVarTempA & "W"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDayThu = 1 Then
            fsVarTempA = fsVarTempA & "Q"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDayFri = 1 Then
            fsVarTempA = fsVarTempA & "F"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If

        If gvDaySat = 1 Then
            fsVarTempA = fsVarTempA & "J"
        Else
            fsVarTempA = fsVarTempA & "-"
        End If
    
    FnDays = fsVarTempA

End Function


Private Function FnValidateData()
' This function validates data on the form
' The value passed back in the function determines where the upload will proceed.
' and includes the error message

    Dim i As Integer
    Dim j As Integer
    Dim msValidateTest As String
    msValidateTest = "Pass"
    
        For i = 0 To UBound(pardtDateData, 1) - 1
            For j = 0 To UBound(pardtDateData, 1) - 1
                If pariCheckData(i, 1) > 0 And pariCheckData(j, 1) > 0 And i <> j Then
                    If pardtDateData(i, 1) >= pardtDateData(j, 1) And pardtDateData(i, 1) <= pardtDateData(j, 2) Then
                        msValidateTest = "Season dates overlap"
                    ElseIf pardtDateData(i, 2) >= pardtDateData(j, 1) And pardtDateData(i, 1) <= pardtDateData(j, 2) Then
                        msValidateTest = "Season dates overlap"
                    End If
                End If
                
                If pariCheckData(i, 1) > 0 And pardtDateData(i, 2) < pardtDateData(i, 1) Then
                    msValidateTest = "End of Season earlier than start of season"
                End If
            Next
        Next

        If Trim(cmbSupplier.Text) = "" Then
            msValidateTest = "Supplier not selected"
        End If

    If msValidateTest <> "Pass" Then
        MsgBox "Procedure terminated - " & msValidateTest
    End If

    FnValidateData = msValidateTest

End Function


Private Function FnDisplayObjects(giRef, gsRef, psAction)
' This function controls the display of configurable objects
' on the form
    Dim f As Object
    
    Dim pvVarA As String
    Dim i As Integer

    Set rsObject = New ADODB.Recordset
    
    If rsObject.state = adStateOpen Then rsObject.Close
        
    psSQL = "SELECT * FROM object_control WHERE supplier_code = " & giRef & " AND form = '" & Me.Name & "' AND ref = '" & gsRef & "'"
        
    rsObject.Open psSQL, gDB, adOpenDynamic, adLockBatchOptimistic, adCmdText
    
        If psAction = "CLEAR" Then
            For i = 0 To lblColTitle.count - 1
                Me.lblColTitle(i).Visible = False
            Next
            For i = 0 To lblCost.count - 1
                Me.lblCost(i).Visible = False
                Me.txtAdult(i).Visible = False
                Me.txtChild(i).Visible = False
            Next
        End If
        
        With rsObject
            If .RecordCount > 0 Then
                .MoveFirst
                    ' Hide all existing objects
                    For i = 0 To lblColTitle.count - 1
                        Me.lblColTitle(i).Visible = False
                    Next
                    
                    For i = 0 To lblCost.count - 1
                        Me.lblCost(i).Visible = False
                        Me.txtAdult(i).Visible = False
                        Me.txtChild(i).Visible = False
                    Next
    
                Do Until .EOF
                    If Trim(rsObject("object_index").Value) <> "" Then
                        ' Array Controls
                        Me.Controls(Trim(rsObject("object").Value))(Trim(rsObject("object_index").Value)).Visible = True
                        
                        If Trim(rsObject("object_value").Value) <> "" Then
                            Me.Controls(Trim(rsObject("object").Value))(Trim(rsObject("object_index").Value)).Caption = _
                                Trim(rsObject("object_value").Value)
                        End If
                    Else
                        ' Non-array controls
                        Me.Controls(Trim(rsObject("object").Value)).Visible = True
                        
                        If Left(UCase(Trim(rsObject("object").Value)), 3) = "CMB" Then
                            For i = 0 To Me.Controls(Trim(rsObject("object").Value)).ListCount - 1
                                If UCase(Me.Controls(Trim(rsObject("object").Value)).List(i)) = _
                                    UCase(Trim(rsObject("object_value").Value)) Then
                                    
                                    Me.Controls(Trim(rsObject("object").Value)).ListIndex = i
                                End If
                            Next
                        ElseIf Left(UCase(Trim(rsObject("object").Value)), 3) = "TXT" Then
                            Me.Controls(Trim(rsObject("object").Value)).Text = _
                                Trim(rsObject("object_value").Value)
                        
                        ElseIf Left(UCase(Trim(rsObject("object").Value)), 3) = "CHK" Then
                            If Trim(rsObject("object_value").Value) = "1" Then
                                Me.Controls(Trim(rsObject("object").Value)).Value = vbChecked
                            Else
                                Me.Controls(Trim(rsObject("object").Value)).Value = vbUnchecked
                            End If
                                                                                                                                                             
                        ElseIf Trim(rsObject("object_value").Value) <> "" Then
                            Me.Controls(Trim(rsObject("object").Value)).Caption = _
                                Trim(rsObject("object_value").Value)
                        End If
                    End If
                    .MoveNext
                Loop
            
            End If
        End With
        
    rsObject.Close
    Set rsObject = Nothing

End Function

Private Function vb6IsNumeric(anyThing As Variant) As Boolean
    vb6IsNumeric = False
    On Error Resume Next
    If IsNumeric(anyThing) Then vb6IsNumeric = True
End Function
