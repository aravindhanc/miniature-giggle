VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddPromotion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Promotion / Special Fare"
   ClientHeight    =   8025
   ClientLeft      =   930
   ClientTop       =   1080
   ClientWidth     =   10890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   10890
   Begin VB.Frame fraMain 
      Caption         =   "Promotion Details "
      Height          =   3195
      Index           =   6
      Left            =   360
      TabIndex        =   14
      Top             =   3960
      Width           =   10185
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   20
         Left            =   7800
         MaxLength       =   8
         TabIndex        =   60
         Text            =   "0"
         Top             =   2280
         Width           =   1335
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   19
         Left            =   7800
         MaxLength       =   8
         TabIndex        =   57
         Text            =   "0"
         Top             =   1920
         Width           =   1335
      End
      Begin VB.CheckBox chkFinalDue 
         Caption         =   "Final Due Date :"
         Height          =   195
         Left            =   810
         TabIndex        =   61
         Top             =   2730
         Width           =   1575
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   11
         Left            =   4200
         MaxLength       =   8
         TabIndex        =   59
         Top             =   2280
         Width           =   1335
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   17
         Left            =   8010
         TabIndex        =   44
         Top             =   810
         Width           =   1095
      End
      Begin VB.TextBox txt 
         Enabled         =   0   'False
         Height          =   285
         Index           =   16
         Left            =   4185
         MaxLength       =   5
         TabIndex        =   56
         Text            =   "0"
         Top             =   1965
         Width           =   735
      End
      Begin VB.CheckBox chkComm 
         Caption         =   "Use package/contract commission?"
         Height          =   195
         Left            =   825
         TabIndex        =   52
         Top             =   2010
         Value           =   1  'Checked
         Width           =   3015
      End
      Begin VB.ComboBox cmbRType 
         Height          =   315
         Left            =   2025
         Style           =   2  'Dropdown List
         TabIndex        =   42
         Top             =   810
         Width           =   3015
      End
      Begin VB.CheckBox chkNett 
         Caption         =   "Display as Nett?"
         Height          =   195
         Left            =   825
         TabIndex        =   50
         Top             =   1770
         Width           =   2415
      End
      Begin VB.ComboBox cmbAction 
         Height          =   315
         Left            =   1425
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   450
         Width           =   3615
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   8
         Left            =   7650
         MaxLength       =   10
         TabIndex        =   40
         Top             =   450
         Width           =   1455
      End
      Begin VB.TextBox txt 
         Enabled         =   0   'False
         Height          =   285
         Index           =   9
         Left            =   8490
         TabIndex        =   55
         Top             =   1485
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CheckBox chkDep 
         Caption         =   "Require Deposit?"
         Enabled         =   0   'False
         Height          =   195
         Left            =   825
         TabIndex        =   48
         Top             =   1530
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CheckBox chkCombine 
         Caption         =   "Can be combined with Past Passenger Discounts?"
         Height          =   195
         Left            =   825
         TabIndex        =   46
         Top             =   1290
         Value           =   1  'Checked
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTDueDate 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   3
         EndProperty
         Height          =   375
         Left            =   2400
         TabIndex        =   62
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   64094211
         CurrentDate     =   2958465
      End
      Begin MSComCtl2.DTPicker dtExpiryDate 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   3
         EndProperty
         Height          =   375
         Left            =   7800
         TabIndex        =   63
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   64094211
         CurrentDate     =   2958465
      End
      Begin VB.Label lbl 
         Caption         =   "TravelCash Expiry Date :"
         Height          =   255
         Index           =   20
         Left            =   5880
         TabIndex        =   144
         Top             =   2760
         Width           =   1815
      End
      Begin VB.Label lbl 
         Caption         =   "TravelCash Redeemed :"
         Height          =   255
         Index           =   19
         Left            =   5880
         TabIndex        =   143
         Top             =   2295
         Width           =   1815
      End
      Begin VB.Label lbl 
         Caption         =   "TravelCash Earned :"
         Height          =   255
         Index           =   18
         Left            =   6120
         TabIndex        =   142
         Top             =   1935
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "Deposit Amount Per Person (selling currency) :"
         Height          =   255
         Index           =   15
         Left            =   840
         TabIndex        =   141
         Top             =   2295
         Width           =   3495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "eg. 0,  0.10, 0.50, 1.0, 100.00"
         Height          =   255
         Index           =   37
         Left            =   6930
         TabIndex        =   47
         Top             =   1140
         Width           =   2175
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Round Amt:"
         Height          =   255
         Index           =   36
         Left            =   6930
         TabIndex        =   45
         Top             =   840
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Rate Per Person :"
         Height          =   255
         Index           =   35
         Left            =   6210
         TabIndex        =   43
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "%"
         Height          =   255
         Index           =   34
         Left            =   5025
         TabIndex        =   41
         Top             =   2010
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "No. of Passengers:"
         Height          =   255
         Index           =   28
         Left            =   6930
         TabIndex        =   32
         Top             =   1500
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Rounding Rule:"
         Height          =   255
         Index           =   8
         Left            =   585
         TabIndex        =   25
         Top             =   870
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Action:"
         Height          =   255
         Index           =   7
         Left            =   585
         TabIndex        =   24
         Top             =   510
         Width           =   735
      End
   End
   Begin VB.TextBox txtPromo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   140
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame fmeURL 
      Caption         =   "Display on these Trade sites :"
      Height          =   1095
      Left            =   8040
      TabIndex        =   137
      Top             =   2400
      Width           =   2775
      Begin VB.ListBox lstURL 
         Height          =   735
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   138
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   10
      Left            =   2640
      MaxLength       =   100
      TabIndex        =   3
      Top             =   2160
      Width           =   5415
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Market Details"
      Height          =   3195
      Index           =   2
      Left            =   360
      TabIndex        =   16
      Top             =   3960
      Width           =   10185
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   73
         Top             =   405
         Width           =   9945
         Begin VB.ComboBox cmbCurrency 
            Height          =   315
            Left            =   2115
            TabIndex        =   117
            Text            =   "Combo1"
            Top             =   900
            Width           =   3360
         End
         Begin VB.ListBox lstCurrency 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   76
            Top             =   15
            Width           =   9885
         End
         Begin VB.Label lbl 
            Caption         =   "Sale Currency:"
            Height          =   360
            Index           =   12
            Left            =   2115
            TabIndex        =   118
            Top             =   585
            Width           =   3375
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   72
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCompany 
            Columns         =   2
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   107
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   75
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstDepartment 
            Columns         =   2
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   116
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   74
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstOffice 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   115
            Top             =   15
            Width           =   9885
         End
      End
      Begin MSComctlLib.TabStrip tabMarket 
         Height          =   3150
         Left            =   0
         TabIndex        =   71
         Top             =   0
         Width           =   10140
         _ExtentX        =   17886
         _ExtentY        =   5556
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Company"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Currency"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Office"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Department"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Contract/Supplier"
      Height          =   3195
      Index           =   5
      Left            =   360
      TabIndex        =   34
      Top             =   3960
      Width           =   10185
      Begin VB.Frame fraContract 
         Caption         =   "Contract"
         Height          =   1635
         Left            =   0
         TabIndex        =   126
         Top             =   0
         Width           =   10185
         Begin VB.TextBox txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   12
            Left            =   1665
            TabIndex        =   131
            Top             =   285
            Width           =   495
         End
         Begin VB.TextBox txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   13
            Left            =   2175
            TabIndex        =   130
            Top             =   285
            Width           =   4935
         End
         Begin VB.CommandButton cmdConType 
            Caption         =   "..."
            Height          =   255
            Left            =   7215
            TabIndex        =   129
            Top             =   285
            Width           =   375
         End
         Begin VB.ComboBox cmbContType 
            Height          =   315
            Left            =   1665
            Style           =   2  'Dropdown List
            TabIndex        =   128
            Top             =   645
            Width           =   4335
         End
         Begin VB.ComboBox cmbMiscType 
            Height          =   315
            Left            =   1665
            Style           =   2  'Dropdown List
            TabIndex        =   127
            Top             =   1005
            Width           =   4335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract ID/Name:"
            Height          =   255
            Index           =   16
            Left            =   135
            TabIndex        =   134
            Top             =   285
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract Type:"
            Height          =   255
            Index           =   32
            Left            =   375
            TabIndex        =   133
            Top             =   645
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Misc Type:"
            Height          =   255
            Index           =   3
            Left            =   615
            TabIndex        =   132
            Top             =   1005
            Width           =   975
         End
      End
      Begin VB.Frame fraSupplier 
         Caption         =   "Supplier"
         Height          =   1515
         Left            =   0
         TabIndex        =   121
         Top             =   1680
         Width           =   10185
         Begin VB.CommandButton cmdSup 
            Caption         =   "..."
            Height          =   255
            Index           =   1
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   123
            Top             =   450
            Width           =   375
         End
         Begin VB.TextBox txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   15
            Left            =   1680
            TabIndex        =   122
            Top             =   450
            Width           =   5415
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Supplier:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   31
            Left            =   720
            TabIndex        =   125
            Top             =   450
            Width           =   855
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Note : Select an office name which is setup as a supplier (eg. APT Hampton)"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   33
            Left            =   960
            TabIndex        =   124
            Top             =   810
            Width           =   5415
         End
      End
   End
   Begin VB.Frame fraMain 
      Caption         =   "Comments and Promotion Sub Package"
      Height          =   3195
      Index           =   8
      Left            =   360
      TabIndex        =   26
      Top             =   3960
      Width           =   10185
      Begin VB.TextBox txt 
         Height          =   780
         Index           =   7
         Left            =   1800
         MaxLength       =   250
         TabIndex        =   28
         Top             =   1432
         Width           =   7965
      End
      Begin VB.TextBox txt 
         Height          =   780
         Index           =   18
         Left            =   1800
         MaxLength       =   254
         TabIndex        =   29
         Top             =   2265
         Width           =   7965
      End
      Begin VB.ComboBox cmbSubPckgPromo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1800
         TabIndex        =   35
         Text            =   "cmbSubPckgPromo"
         Top             =   240
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txt 
         Height          =   780
         Index           =   6
         Left            =   1800
         MaxLength       =   250
         TabIndex        =   27
         Top             =   600
         Width           =   7965
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Voucher Description:"
         Height          =   375
         Index           =   11
         Left            =   120
         TabIndex        =   31
         Top             =   1425
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Invoice Description :"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   30
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Internal Res. Description:"
         Height          =   555
         Index           =   39
         Left            =   120
         TabIndex        =   68
         Top             =   2265
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Package ID:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   33
         Top             =   270
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.Frame fraMain 
      Caption         =   "Allotment Details"
      Height          =   3195
      Index           =   7
      Left            =   360
      TabIndex        =   15
      Top             =   3960
      Width           =   10185
      Begin VB.OptionButton optInv 
         Caption         =   "Allotment"
         Height          =   375
         Index           =   2
         Left            =   5040
         TabIndex        =   19
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optInv 
         Caption         =   "On Request"
         Height          =   375
         Index           =   1
         Left            =   3360
         TabIndex        =   18
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optInv 
         Caption         =   "Freesale"
         Height          =   375
         Index           =   0
         Left            =   1800
         TabIndex        =   17
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   4
         Left            =   4440
         TabIndex        =   38
         Top             =   1800
         Width           =   735
      End
      Begin VB.CommandButton cmdAllot 
         Caption         =   "Go To Inventory"
         Height          =   285
         Left            =   5040
         TabIndex        =   36
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   3
         Left            =   1920
         TabIndex        =   22
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   2
         Left            =   1920
         MaxLength       =   20
         TabIndex        =   20
         Top             =   960
         Width           =   3015
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "No. of days(+/-) offset to Pre-Cursor Tour Departure Date:"
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   1800
         Width           =   4215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Maximum Allotment:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   23
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Allotment ID:"
         Height          =   255
         Index           =   22
         Left            =   600
         TabIndex        =   21
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Date Ranges"
      Height          =   3195
      Index           =   1
      Left            =   360
      TabIndex        =   11
      Top             =   3960
      Width           =   10185
      Begin MSFlexGridLib.MSFlexGrid grdDates 
         Height          =   2685
         Left            =   60
         TabIndex        =   69
         Top             =   465
         Width           =   10080
         _ExtentX        =   17780
         _ExtentY        =   4736
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedRows       =   2
         FocusRect       =   0
         SelectionMode   =   1
      End
      Begin VB.CommandButton cmdDates 
         Caption         =   "Modify"
         Height          =   315
         Index           =   2
         Left            =   9225
         TabIndex        =   120
         Top             =   60
         Width           =   885
      End
      Begin VB.CommandButton cmdDates 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8130
         TabIndex        =   119
         Top             =   60
         Width           =   885
      End
      Begin VB.CommandButton cmdDates 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7050
         TabIndex        =   70
         Top             =   60
         Width           =   885
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Package Details"
      Height          =   3195
      Index           =   4
      Left            =   360
      TabIndex        =   12
      Top             =   3960
      Width           =   10185
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   6
         Left            =   90
         TabIndex        =   92
         Top             =   405
         Width           =   9945
         Begin VB.TextBox txt 
            Height          =   315
            Index           =   14
            Left            =   4470
            TabIndex        =   110
            Top             =   765
            Width           =   615
         End
         Begin VB.ComboBox cmbTourLen 
            Height          =   315
            Left            =   1590
            Style           =   2  'Dropdown List
            TabIndex        =   94
            Top             =   765
            Width           =   2775
         End
         Begin VB.TextBox txt 
            Height          =   315
            Index           =   5
            Left            =   5190
            TabIndex        =   93
            Top             =   765
            Width           =   615
         End
         Begin VB.Label lbl 
            Caption         =   "Min:"
            Height          =   225
            Index           =   6
            Left            =   4470
            TabIndex        =   111
            Top             =   480
            Width           =   435
         End
         Begin VB.Label lbl 
            Caption         =   "Max:"
            Height          =   225
            Index           =   9
            Left            =   5190
            TabIndex        =   109
            Top             =   480
            Width           =   435
         End
         Begin VB.Label lbl 
            Caption         =   "Tour Length:"
            Height          =   225
            Index           =   4
            Left            =   1590
            TabIndex        =   108
            Top             =   480
            Width           =   1035
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   5
         Left            =   90
         TabIndex        =   100
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstTourClass 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   101
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   98
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstPackageType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   103
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   99
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstTourMarket 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   102
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   97
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstBrand 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   104
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   95
         Top             =   420
         Width           =   9945
         Begin VB.CommandButton cmdPackage 
            Caption         =   "Add"
            Height          =   315
            Index           =   0
            Left            =   7920
            TabIndex        =   113
            Top             =   0
            Width           =   885
         End
         Begin VB.CommandButton cmdPackage 
            Caption         =   "Delete"
            Height          =   315
            Index           =   1
            Left            =   9045
            TabIndex        =   112
            Top             =   0
            Width           =   885
         End
         Begin VB.ComboBox cmbPackage 
            Height          =   315
            Left            =   30
            TabIndex        =   96
            Text            =   "cmbPackage"
            Top             =   0
            Width           =   7710
         End
         Begin MSFlexGridLib.MSFlexGrid grdPackage 
            Height          =   2220
            Left            =   0
            TabIndex        =   114
            Top             =   375
            Width           =   9900
            _ExtentX        =   17463
            _ExtentY        =   3916
            _Version        =   393216
            Cols            =   3
            SelectionMode   =   1
         End
      End
      Begin MSComctlLib.TabStrip tabPackage 
         Height          =   3150
         Left            =   0
         TabIndex        =   91
         Top             =   0
         Width           =   10140
         _ExtentX        =   17886
         _ExtentY        =   5556
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   6
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Package"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Brand"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Tour Market"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Package Type"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Tour Class"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Tour Length"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Customer Details"
      Height          =   3195
      Index           =   3
      Left            =   360
      TabIndex        =   13
      Top             =   3960
      Width           =   10185
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   6
         Left            =   90
         TabIndex        =   84
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgentSubType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   89
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   5
         Left            =   90
         TabIndex        =   83
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgentType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   88
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   82
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgencyChain 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   87
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   85
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCustomerMarket 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   90
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   81
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCustomerType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   86
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   79
         Top             =   405
         Width           =   9945
         Begin VB.CommandButton cmdCustomer 
            Caption         =   "Delete"
            Height          =   315
            Index           =   1
            Left            =   9045
            TabIndex        =   106
            Top             =   15
            Width           =   885
         End
         Begin VB.CommandButton cmdCustomer 
            Caption         =   "Add"
            Height          =   315
            Index           =   0
            Left            =   7920
            TabIndex        =   80
            Top             =   15
            Width           =   885
         End
         Begin MSFlexGridLib.MSFlexGrid grdCustomer 
            Height          =   2220
            Left            =   0
            TabIndex        =   105
            Top             =   390
            Width           =   9900
            _ExtentX        =   17463
            _ExtentY        =   3916
            _Version        =   393216
            Cols            =   3
            SelectionMode   =   1
         End
      End
      Begin MSComctlLib.TabStrip tabCustomer 
         Height          =   3150
         Left            =   0
         TabIndex        =   77
         Top             =   0
         Width           =   10140
         _ExtentX        =   17886
         _ExtentY        =   5556
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   6
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customer"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customer Type"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Customer Market"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Agency Chain"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Agent Type"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Agent Sub-Type"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Customer Market:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   78
         Top             =   2100
         Width           =   1335
      End
   End
   Begin VB.Frame fraSaleType 
      Caption         =   "Applicable for the following sites :"
      Height          =   615
      Left            =   2520
      TabIndex        =   49
      Top             =   2880
      Width           =   5415
      Begin VB.CheckBox ChkSale 
         Caption         =   "Internal Sale"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   54
         Top             =   240
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Travel Trade"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   53
         Top             =   240
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Consumer Web"
         Height          =   255
         Index           =   2
         Left            =   3720
         TabIndex        =   51
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame fraPromoStatus 
      Caption         =   "Promotion Status"
      Height          =   615
      Left            =   240
      TabIndex        =   58
      Top             =   2880
      Width           =   2175
      Begin VB.OptionButton optPromoStatus 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   65
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optPromoStatus 
         Caption         =   "Open"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   64
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   0
      ScaleHeight     =   390
      ScaleWidth      =   10890
      TabIndex        =   8
      Top             =   7635
      Width           =   10890
      Begin VB.CommandButton cmdMain 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   3
         Left            =   9585
         TabIndex        =   10
         Top             =   0
         Width           =   975
      End
      Begin VB.CommandButton cmdMain 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   8175
         TabIndex        =   9
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.TextBox txt 
      Height          =   645
      Index           =   1
      Left            =   2640
      MaxLength       =   100
      TabIndex        =   2
      Top             =   1200
      Width           =   8175
   End
   Begin VB.ComboBox cmbPromo 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   3255
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   0
      Top             =   480
      Width           =   3615
   End
   Begin MSComctlLib.TabStrip tabMain 
      Height          =   3630
      Left            =   240
      TabIndex        =   7
      Top             =   3600
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   6403
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   8
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Date Ranges"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Contract/Supplier"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Promotion"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Allotment"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Comments"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lblPromo 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion# :"
      Height          =   255
      Left            =   1320
      TabIndex        =   139
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Document Hyperlink"
      Height          =   255
      Index           =   14
      Left            =   2640
      TabIndex        =   136
      Top             =   1920
      Width           =   5415
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion Document Name:"
      Height          =   255
      Index           =   13
      Left            =   120
      TabIndex        =   135
      Top             =   2160
      Width           =   2295
   End
   Begin VB.Label lblCreation 
      Height          =   255
      Left            =   2640
      TabIndex        =   67
      Top             =   2520
      Width           =   5415
   End
   Begin VB.Label lbl 
      Caption         =   "Creation Details :"
      Height          =   255
      Index           =   38
      Left            =   1080
      TabIndex        =   66
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   10860
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   10860
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Description : (internal use only)"
      Height          =   495
      Index           =   2
      Left            =   1080
      TabIndex        =   6
      Top             =   1230
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion Type :"
      Height          =   255
      Index           =   1
      Left            =   1080
      TabIndex        =   5
      Top             =   900
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion/Special Fare Code :"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   510
      Width           =   2175
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Visible         =   0   'False
      Begin VB.Menu edtmnu 
         Caption         =   "Dates"
         Index           =   0
         Begin VB.Menu datmnu 
            Caption         =   "&Delete"
            Index           =   0
         End
         Begin VB.Menu datmnu 
            Caption         =   "&Modify"
            Index           =   1
         End
      End
      Begin VB.Menu edtmnu 
         Caption         =   "Customer"
         Index           =   1
         Begin VB.Menu cusmnu 
            Caption         =   "&Delete"
            Index           =   0
         End
      End
      Begin VB.Menu edtmnu 
         Caption         =   "Package"
         Index           =   2
         Begin VB.Menu pkgmnu 
            Caption         =   "&Delete"
            Index           =   0
         End
      End
   End
End
Attribute VB_Name = "frmAddPromotion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean

Private Type Promotion
    Company As String
    Currency As String
    Customer As String
    CustomerType As String
    AgencyChain As String
    AgentType As String
    AgentSubType As String
    CustomerMarket As String
    brand As String
    PackageType As String
    tourMarket As String
    tourClass As String
    SaleCode As String
    Description As String
    contractType As Integer
    miscType As Integer
    NumberPax As Integer
    Deposit As Integer
    Combine As Integer
    commission As Integer
    CommissionRate As Double
    TourLengthType As String
    TourLengthMin As Integer
    TourLengthMax As Integer
    PromoAction As Integer
    PromoRate As Double
    PromoType As Integer
    DisplayComment As String
    VoucherComment As String
    MaxAllotment As Integer
    package As String
    Allotment As String
    contract As Integer
    Supplier As Integer
    SubPackage As Integer
    offset As Integer
    Nett As Integer
    RoundingRule As Integer
    RoundingAmount As Double
    InternalSale As Integer
    TravelTrade As Integer
    ConsumerWeb As Integer
    FinalDueDate As Date
    InternalComment As String
    CreatorId As String
    CreationDate As String
    office As String
    department As String
    document_hyperlink As String
    document_name As String
    url_id As String
    depositAmount As Currency
    TravelCashEarned As Currency
    TravelCashRedeemed As Currency
    ExpiryDate As String
End Type
Dim promo As Promotion

Private Sub cmdCustomer_Click(Index As Integer)
Dim i As Integer, j As Integer
Dim blnSkip As Boolean

    Select Case Index
    Case 0:
        gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            For i = Min(frmFindRefSel.grdRef.row, frmFindRefSel.grdRef.rowsel) To Max(frmFindRefSel.grdRef.row, frmFindRefSel.grdRef.rowsel)
                blnSkip = False
                For j = 2 To grdCustomer.Rows - 1
                    If grdCustomer.TextMatrix(j, 1) = frmFindRefSel.grdRef.RowData(i) Then
                        Call MsgBox("Customer '" & frmFindRefSel.grdRef.TextMatrix(i, 1) & "' is already selected in the list.", vbInformation, GetAppTitle)
                        blnSkip = True
                    End If
                Next j
                If Not blnSkip Then
                    grdCustomer.AddItem ("" & vbTab & frmFindRefSel.grdRef.RowData(i) & vbTab & frmFindRefSel.grdRef.TextMatrix(i, 1) & vbTab & "")
                End If
            Next i
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
    Case 1:
        'pgh - Remove in reverse so we don't muck up the row numbers
        For i = Max(grdCustomer.row, grdCustomer.rowsel) To Min(grdCustomer.row, grdCustomer.rowsel) Step -1
            grdCustomer.row = i
            If grdCustomer.row > grdCustomer.FixedRows Then
                grdCustomer.RemoveItem (grdCustomer.row)
            End If
        Next i
    End Select
End Sub

Private Sub chkComm_Click()
    If chkComm.Value = 1 Then
        txt(16).Text = "0"
        txt(16).enabled = False
    Else
        txt(16).enabled = True
    End If
End Sub

Private Sub chkFinalDue_Click()
    If chkFinalDue.Value = vbChecked Then
        DTDueDate.enabled = True
    Else
        DTDueDate.enabled = False
    End If
End Sub

Private Sub cmbContType_Click()
    If fraMain(4).Tag = "1" Then
        If cmbContType.ItemData(cmbContType.ListIndex) <> 5 Then
            If cmbMiscType.ListCount >= 1 Then cmbMiscType.ListIndex = 0
            cmbMiscType.enabled = False
        Else
            cmbMiscType.enabled = True
        End If
    End If
End Sub

Private Sub cmbPackage_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If KeyAscii = 13 Then
        If cmbPackage.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
        Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
    End If

End Sub

Private Sub cmbPackage_LostFocus()
Dim txtSQL$

    If cmbPackage.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbPackage.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT package_id, '(' + convert(varchar(6), package_id) + ') ' + pckg_description FROM dbo.package_header (nolock) WHERE pckg_description LIKE '" & Trim$(FixQuote(cmbPackage.Text)) & "%' AND status1 <> 'C' AND pckg_type <> 1 ORDER BY pckg_description"
    Call LoadBox_wText(cmbPackage, txtSQL$, 1, vALL)
End Sub

Private Sub cmbPromo_Click()
    'Special Fare
    If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
        chkNett.Visible = True
        chkCombine.Visible = False
        '***********************
        'pgh - Change this to disallow the tab
        lbl(4).Visible = False
        lbl(6).Visible = False
        lbl(9).Visible = False
        cmbTourLen.Visible = False
        txt(14).Visible = False
        txt(5).Visible = False
        '***********************
        'Promotion Action and Rate
        lbl(7).Visible = False
        cmbAction.Visible = False
        lbl(35).Visible = False
        txt(8).Visible = False
        lbl(15).Visible = False
        txt(11).Visible = False
        'Supplier
        fraSupplier.Visible = False
        'Currency
        cmbCurrency.Visible = True
        lbl(12).Visible = True
        lstCurrency.Visible = False
        'Disable Sale Source Options
        ChkSale(0).enabled = False
        ChkSale(1).enabled = False
        ChkSale(2).enabled = False
        ChkSale(0).Value = vbUnchecked
        ChkSale(1).Value = vbUnchecked
        ChkSale(2).Value = vbUnchecked
        'flemnu(1).enabled = False
        lstURL.Visible = False
    Else
        'General/Passenger Promotions
        chkNett.Visible = False
        chkCombine.Visible = True
        '***********************
        'pgh - Change this to disallow the tab
        'lbl(15).Visible = True
        cmbTourLen.Visible = True
        txt(14).Visible = True
        txt(5).Visible = True
        '***********************
        'Promotion Action and Rate
        lbl(7).Visible = True
        cmbAction.Visible = True
        lbl(35).Visible = True
        txt(8).Visible = True
        lbl(15).Visible = True
        txt(11).Visible = True
        'Supplier
        fraSupplier.Visible = True
        'Currency
        cmbCurrency.Visible = False
        lbl(12).Visible = False
        lstCurrency.Visible = True
        'flemnu(1).enabled = True
        'Enable Sale Source Options
        ChkSale(0).enabled = True
        ChkSale(1).enabled = True
        ChkSale(2).enabled = True
        lstURL.Visible = True
    End If
    
End Sub

Private Sub cmdAllot_Click()
Dim rcds&

    LoadVBForm frmInv
    frmInv.Tag = "YYY"
    If optInv(2).Value = True And Len(txt(2).Text) Then
        frmInv.txt.Tag = txt(2).Text
    End If
    frmInv.Show vbModal
End Sub

Private Sub cmdConType_Click()

    LoadVBForm frmAddLay2
    gCHANGEITEM = False
    Call ChooseItem(frmAddLay2.cmbType, cmbContType.ItemData(cmbContType.ListIndex))
    frmAddLay2.Show vbModal
    If gCHANGEITEM Then
        txt(12).Text = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
        txt(13).Text = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
    End If
    Unload frmAddLay2
    Set frmAddLay2 = Nothing
    
End Sub

Private Sub cmdDates_Click(Index As Integer)
Dim i As Integer
Dim blnDuplicate As Boolean

    Select Case Index
    Case 0:     'Add
        LoadVBForm frmAddPromoDates
        gCHANGE = False
        blnDuplicate = True
        Do While blnDuplicate
            frmAddPromoDates.Show vbModal
            blnDuplicate = False
            If gCHANGE Then
                For i = grdDates.FixedRows + 1 To grdDates.Rows - 1
                    If grdDates.TextMatrix(i, 1) = frmAddPromoDates.DTPick(0).Value And grdDates.TextMatrix(i, 2) = frmAddPromoDates.DTPick(1).Value And grdDates.TextMatrix(i, 3) = frmAddPromoDates.DTPick(2).Value And grdDates.TextMatrix(i, 4) = frmAddPromoDates.DTPick(3).Value Then
                        Call MsgBox("Date Range is already selected in the list.", vbInformation, GetAppTitle)
                        blnDuplicate = True
                        gCHANGE = False
                    End If
                Next i
            End If
        Loop
        If gCHANGE Then
            grdDates.AddItem ("" & vbTab & frmAddPromoDates.DTPick(0).Value & vbTab & frmAddPromoDates.DTPick(1).Value & vbTab & frmAddPromoDates.DTPick(2).Value & vbTab & frmAddPromoDates.DTPick(3).Value & vbTab & "")
        End If
        Unload frmAddPromoDates
        Set frmAddPromoDates = Nothing
        
    Case 1:     'Remove
        If grdDates.row > grdDates.FixedRows Then
            grdDates.RemoveItem (grdDates.row)
        End If
    Case 2:     'Modify
        If grdDates.row > grdDates.FixedRows Then
            LoadVBForm frmAddPromoDates
            frmAddPromoDates.DTPick(0).Value = grdDates.TextMatrix(grdDates.row, 1)
            frmAddPromoDates.DTPick(1).Value = grdDates.TextMatrix(grdDates.row, 2)
            frmAddPromoDates.DTPick(2).Value = grdDates.TextMatrix(grdDates.row, 3)
            frmAddPromoDates.DTPick(3).Value = grdDates.TextMatrix(grdDates.row, 4)
            frmAddPromoDates.Caption = "Modify Promotion Date Ranges"
            gCHANGE = False
            blnDuplicate = True
            Do While blnDuplicate
                frmAddPromoDates.Show vbModal
                blnDuplicate = False
                If gCHANGE Then
                    For i = grdDates.FixedRows + 1 To grdDates.Rows - 1
                        If grdDates.TextMatrix(i, 1) = frmAddPromoDates.DTPick(0).Value And grdDates.TextMatrix(i, 2) = frmAddPromoDates.DTPick(1).Value And grdDates.TextMatrix(i, 3) = frmAddPromoDates.DTPick(2).Value And grdDates.TextMatrix(i, 4) = frmAddPromoDates.DTPick(3).Value And i <> grdDates.row Then
                            Call MsgBox("Date Range is already selected in the list.", vbInformation, GetAppTitle)
                            blnDuplicate = True
                            gCHANGE = False
                        End If
                    Next i
                End If
            Loop
            If gCHANGE Then
                grdDates.TextMatrix(grdDates.row, 1) = frmAddPromoDates.DTPick(0).Value
                grdDates.TextMatrix(grdDates.row, 2) = frmAddPromoDates.DTPick(1).Value
                grdDates.TextMatrix(grdDates.row, 3) = frmAddPromoDates.DTPick(2).Value
                grdDates.TextMatrix(grdDates.row, 4) = frmAddPromoDates.DTPick(3).Value
            End If
            Unload frmAddPromoDates
            Set frmAddPromoDates = Nothing
        End If
    End Select
End Sub

Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub cmdPackage_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        If cmbPackage.ItemData(cmbPackage.ListIndex) > 0 Then
            For i = 2 To grdPackage.Rows - 1
                If grdPackage.TextMatrix(i, 1) = cmbPackage.ItemData(cmbPackage.ListIndex) Then
                    Call MsgBox("Package is already selected in the list.", vbInformation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            grdPackage.AddItem ("" & vbTab & cmbPackage.ItemData(cmbPackage.ListIndex) & vbTab & Trim(Right(cmbPackage.List(cmbPackage.ListIndex), Len(cmbPackage.List(cmbPackage.ListIndex)) - InStr(cmbPackage.List(cmbPackage.ListIndex), ")"))) & vbTab & "")
        End If
    Case 1:     'Remove
        'pgh - Remove in reverse so we don't muck up the row numbers
        For i = Max(grdPackage.row, grdPackage.rowsel) To Min(grdPackage.row, grdPackage.rowsel) Step -1
            grdPackage.row = i
            If grdPackage.row > grdPackage.FixedRows Then
                grdPackage.RemoveItem (grdPackage.row)
            End If
        Next i
    End Select
End Sub

Private Sub cmdSup_Click(Index As Integer)
    LoadVBForm frmFindRefSel
    frmFindRefSel.optRef(0).enabled = False
    frmFindRefSel.optRef(1).Value = True
    gCHANGEITEM = False
    frmFindRefSel.Show vbModal
    If gCHANGE Then
        txt(15).Text = frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.row * frmFindRefSel.grdRef.Cols + 1)
        txt(15).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        Unload frmFindRefSel
        Set frmFindRefSel = Nothing
    Else
        txt(15).Text = ""
        txt(15).Tag = 0
    End If
End Sub

Private Function GetListItems(lstValues As ListBox) As String
    '*********************************************************
    'Author:    Paul Heasley 17.08.2006
    'Purpose:   Converts the selected values ItemData property
    '           in a ListBox into a comma delimited string.
    '           Assumes that the first value(0) in the ListBox
    '           is an 'ALL' value
    'Inputs:    lstValues: The ListBox control
    'Returns:   Comma delimited string of ListBox values.
    '*********************************************************
    Dim strReturn As String
    Dim i As Integer

    strReturn = ""
    If lstValues.ListCount > 0 Then
        If lstValues.Selected(0) Then
            strReturn = "0"
        Else
            For i = 1 To lstValues.ListCount - 1
                If lstValues.Selected(i) Then
                    strReturn = strReturn & lstValues.ItemData(i) & ","
                End If
            Next i
            If Len(strReturn) > 0 Then
                strReturn = Left(strReturn, Len(strReturn) - 1)
            Else
                strReturn = "0"
            End If
        End If
    End If
    
    GetListItems = strReturn
End Function

Private Function GetListItems_wDash(lstValues As ListBox) As String
    '*********************************************************
    'Author:    Paul Heasley 17.08.2006
    'Purpose:   Converts the selected values Text property
    '           in a ListBox into a comma delimited string.
    '           Assumes that the Text is in the format
    '           "Value - Description" and that the first
    '           value(0) in the ListBox is an 'ALL' value
    'Inputs:    lstValues: The ListBox control
    'Returns:   Comma delimited string of ListBox values.
    '*********************************************************
    Dim strReturn As String
    Dim i As Integer

    strReturn = ""
    If lstValues.Selected(0) Then
        strReturn = "All"
    Else
        For i = 1 To lstValues.ListCount - 1
            If lstValues.Selected(i) Then
                strReturn = strReturn & Trim$(Split(lstValues.List(i), "-")(0)) & ","
            End If
        Next i
        If Len(strReturn) > 0 Then
            strReturn = Left(strReturn, Len(strReturn) - 1)
        End If
    End If
    
    GetListItems_wDash = strReturn
End Function

Private Sub cusmnu_Click(Index As Integer)
    cmdCustomer_Click (Index + 1)
End Sub

Private Sub datmnu_Click(Index As Integer)
    Call cmdDates_Click(Index + 1)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim rcds&
Dim iInternalSale As Integer, iTravelTrade As Integer, iConsumerWeb As Integer
Dim i As Integer, j As Integer, chkSelected As Boolean, iPromoStatus As Integer
Dim result As VbMsgBoxResult
Dim save_code As String
Dim save_description As String
Dim intPromoId As Integer
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult


    Select Case Index:
    Case 0: 'Save
        
        '***********************************************
        'Perform Validation of required fields.
        '***********************************************
        
        'Must have a sale_code for passenger and general promotions
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If Len(txt(0).Text) < 1 Then
                Call MsgBox("You must enter a Promotion Code.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If Len(txt(1).Text) < 1 Then
            Call MsgBox("You must enter a Promotion Description.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        'If not a Special Fare
        If cmbPromo.ItemData(cmbPromo.ListIndex) <> 3 Then
            chkSelected = False
            For i = 0 To 2
                If ChkSale(i).Value = 1 Then
                    chkSelected = True
                    Exit For
                End If
            Next i
            If chkSelected = False Then
                Call MsgBox("Please select a site(s) for which the promotion is applicable.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            'Trade Web site selection validation
            If ChkSale(1).Value = 0 And lstURL.selCount > 0 Then
                Call MsgBox("Trade Web Site selection is invalid as Travel Trade is not selected.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("Ensure Special Fare Box is ticked on Customer", vbOKOnly, "Notice")
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) <> 3 Then
            'Check Tour length
            If cmbTourLen.ListIndex >= 0 Then
                promo.TourLengthType = Trim$(Split(cmbTourLen.Text, "-")(0))
                If Len(txt(14).Text) < 1 Then
                    Call MsgBox("Please enter a valid number of days for the minimum Tour Length", vbOKOnly, GetAppTitle)
                    fraMain(1).ZOrder 0
                    txt(14).SetFocus
                    Exit Sub
                End If
                If Len(txt(5).Text) < 1 Then
                    Call MsgBox("Please enter a valid number of days for the maximum Tour Length", vbOKOnly, GetAppTitle)
                    fraMain(1).ZOrder 0
                    txt(15).SetFocus
                    Exit Sub
                End If
            End If
            
            'Check Promotion Action
            If cmbAction.ListIndex < 0 And Len(txt(7).Text) < 1 And Not gMODIFY2 Then
                MsgBox "Please select a Promotion Action.", vbOKOnly, GetAppTitle
                cmbAction.SetFocus
                Exit Sub
            ElseIf cmbAction.ListIndex >= 0 Then
                promo.PromoAction = cmbAction.ItemData(cmbAction.ListIndex)
                If Len(txt(8).Text) < 1 Then
                    Call MsgBox("Please enter a Promotion Rate.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        
        If grdDates.Rows <= grdDates.FixedRows + 1 Then
            Call MsgBox("Please select booking and departure dates.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        '***********************************************
        'Process each tab. Test the frame's Tag property
        'to see if the tab has been accessed or not.
        '***********************************************
        
        If fraMain(2).Tag = "1" Then  'Market
            promo.Company = GetListItems(lstCompany)
            If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
                promo.Currency = Trim(Split(cmbCurrency.Text, "-")(0))
            Else
                promo.Currency = GetListItems_wDash(lstCurrency)
            End If
            promo.office = GetListItems(lstOffice)
            promo.department = GetListItems(lstDepartment)
        End If
                
        If fraMain(3).Tag = "1" Then   'Customer
            promo.Customer = ""
            For i = 2 To grdCustomer.Rows - 1
                promo.Customer = promo.Customer & grdCustomer.TextMatrix(i, 1) & ","
            Next i
            If Len(promo.Customer) = 0 Then promo.Customer = "0,"
            promo.Customer = Left(promo.Customer, Len(promo.Customer) - 1)
            If promo.Customer <> "0" Then   'Remove filtering if specific customer selected.
                promo.CustomerType = "0"
                promo.AgencyChain = "0"
                promo.AgentType = "0"
                promo.AgentSubType = "0"
                promo.CustomerMarket = "0"
            Else
                promo.CustomerType = GetListItems(lstCustomerType)
                promo.AgencyChain = GetListItems(lstAgencyChain)
                promo.AgentType = GetListItems(lstAgentType)
                promo.AgentSubType = GetListItems(lstAgentSubType)
                promo.CustomerMarket = GetListItems(lstCustomerMarket)
            End If
        End If
        
        If fraMain(4).Tag = "1" Then   'Package
            promo.package = ""
            For i = 2 To grdPackage.Rows - 1
                promo.package = promo.package & grdPackage.TextMatrix(i, 1) & ","
            Next i
            If Len(promo.package) = 0 Then promo.package = "0,"
            promo.package = Left(promo.package, Len(promo.package) - 1)
            If promo.package <> "0" Then
                promo.brand = "0"
                promo.PackageType = "0"
                promo.tourMarket = "0"
                promo.tourClass = "0"
                promo.TourLengthType = ""
                promo.TourLengthMin = 0
                promo.TourLengthMax = 0
            Else
                promo.brand = GetListItems(lstBrand)
                promo.PackageType = GetListItems(lstPackageType)
                promo.tourMarket = GetListItems(lstTourMarket)
                promo.tourClass = GetListItems(lstTourClass)
                promo.TourLengthMin = Val(txt(14).Text)
                promo.TourLengthMax = Val(txt(5).Text)
            End If
        End If
        
        If fraMain(5).Tag = "1" Then   'Contract
            promo.contract = Val(txt(12).Text)
            If cmbContType.ListIndex >= 0 Then
                promo.contractType = cmbContType.ItemData(cmbContType.ListIndex)
            Else
                promo.contractType = 0
            End If
            If promo.contractType = 5 And cmbMiscType.ListIndex >= 0 Then   'Misc Contract Type
                promo.miscType = cmbMiscType.ItemData(cmbMiscType.ListIndex)
            Else
                promo.miscType = 0
            End If
            promo.Supplier = Val(txt(15).Tag)
        End If
        
        If IsNumeric(Trim$(txt(16).Text)) = False Or Val(Trim$(txt(16).Text)) < 0 Or Val(Trim$(txt(16).Text)) > 99 Then
            MsgBox "Invalid commission rate", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If fraMain(6).Tag = "1" Then   'Promotions
            promo.PromoRate = txt(8).Text
            promo.NumberPax = txt(9).Text
            promo.Combine = chkCombine.Value
            promo.CommissionRate = txt(16).Text
            promo.commission = chkComm.Value
            promo.Deposit = chkDep.Value
            promo.depositAmount = Val(txt(11).Text)
            promo.Nett = chkNett.Value
            promo.RoundingRule = cmbRType.ItemData(cmbRType.ListIndex)
            promo.RoundingAmount = Val(txt(17).Text)
            promo.TravelCashEarned = Val(txt(19).Text)
            promo.TravelCashRedeemed = Val(txt(20).Text)
            promo.ExpiryDate = dtExpiryDate.Value
        End If
        
        If fraMain(7).Tag = "1" Then   'Allotment
            promo.Allotment = txt(2).Text
            promo.MaxAllotment = txt(3).Text
            promo.offset = txt(4).Text
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If Val(promo.Supplier) <= 0 Then
                Call MsgBox("You must select a Supplier.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Else
            '??
            promo.Supplier = 0
        End If

        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If optInv(2).Value = True And Trim$(promo.Allotment) = "" Then
                Call MsgBox("Inventory Code must be entered.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If

        If fraMain(8).Tag = "1" Then   'Comments
            If cmbSubPckgPromo.ListIndex >= 0 Then
                promo.SubPackage = cmbSubPckgPromo.ItemData(cmbSubPckgPromo.ListIndex)
            Else
                promo.SubPackage = 0
            End If
            promo.DisplayComment = txt(6).Text
            promo.VoucherComment = txt(7).Text
            promo.InternalComment = txt(18).Text
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If Trim$(promo.DisplayComment) = "" Then
                Call MsgBox("Invoice Description Must Be Entered.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If optPromoStatus(0).Value = True Then
            iPromoStatus = 1    'Open
        Else
            iPromoStatus = 0    'Closed
        End If

        iInternalSale = CInt(ChkSale(0).Value)
        iTravelTrade = CInt(ChkSale(1).Value)
        iConsumerWeb = CInt(ChkSale(2).Value)
        
        If lstURL.selCount <= 0 Then
            promo.url_id = ""
        Else
            promo.url_id = GetListItems(lstURL)
        End If
        'Final Due Date only applicable for General Promotion Types
        If cmbPromo.ItemData(cmbPromo.ListIndex) <> 2 And chkFinalDue.Value = vbChecked Then
            Call MsgBox("Final Due Date is only applicable for General Promotion Types.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If chkFinalDue.Value = vbUnchecked Then
            DTDueDate.Value = "31 Dec 9999"
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 And Len(txt(10).Text) > 0 Then
            Call MsgBox("A Promotion Document is only applicable for Passenger/General Promotions.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            promo.document_hyperlink = gMRKTDIR
            promo.document_name = txt(10).Text
        Else
            promo.document_hyperlink = ""
            promo.document_name = ""
        End If
        
        If promo.TravelCashEarned <> 0 And promo.TravelCashRedeemed <> 0 Then
            Call MsgBox("Only one of TravelCash Earned or Redeemed can be entered.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If gMODIFY2 = False And cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            txtSQL$ = "SELECT * FROM dbo.promotion WHERE sale_code = '" & FixQuote(Trim$(txt(0).Text)) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If MsgBox("Promotion Code already exists. Do you wish to continue and save?", vbYesNo, "Save Promotion") = vbNo Then
                    Exit Sub
                End If
            End If
        End If
        
        gDB.BeginTrans
        If gMODIFY2 Then    'Confirm update
            If MsgBox("This will overwrite [" & Trim$(txt(1).Text) & "]! Proceed?", vbYesNo, "Update Promotion") = vbYes Then
                txtSQL$ = "DELETE FROM dbo.promotion WHERE promotion_number = " & Val(frmAddPromotion.Tag)
                Call ATTEMPT(0, TRANSACTION, txtSQL$, True)
'                If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
'                    gDB.RollbackTrans
'                    MsgBox "There was an error removing old promotion information!", vbCritical, GetAppTitle
'                    Exit Sub
'                End If
                txtSQL$ = "DELETE FROM dbo.promotion_dates WHERE promotion_number = " & Val(frmAddPromotion.Tag)
                Call ATTEMPT(0, TRANSACTION, txtSQL$, True)
'                If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
'                    gDB.RollbackTrans
'                    MsgBox "There was an error removing old promotion dates!", vbCritical, GetAppTitle
'                    Exit Sub
'                End If
            Else
                gDB.RollbackTrans
                Exit Sub
            End If
            intPromoId = Val(frmAddPromotion.Tag)
        Else    'Get new promotion number
            txtSQL$ = "SELECT max(promotion_number) + 1 as promotion_number FROM dbo.promotion"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                intPromoId = RECSET(0)("promotion_number")
            Else
                gDB.RollbackTrans
                Call MsgBox("Unable to save promotion - Could not retrieve new promotion number.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            promo.CreatorId = gUSRID
            promo.CreationDate = Now()
        End If
        
        'Build SQL Statement
        txtSQL$ = "INSERT INTO dbo.promotion(promotion_number, sale_code, description, company_code, market_code, pckg_type, contract_type, misc_type, deposit, deposit_amount, curr, combine, comm_flag, comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, promo_type, "
        txtSQL$ = txtSQL$ & "customer_id, no_pax, customer_type, agency_chain_code, agency_code, agency_subcode, brand_id, tour_market_id, tour_classification, display_comment, voucher_comments, max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, supplier_id, offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, promotion_status, creator_id, creation_date, final_due_date, internal_comment, office, department, document_hyperlink, document_name, url_id, TravelCashEarned, TravelCashRedeemed, ExpiryDate)"
        txtSQL$ = txtSQL$ & " VALUES ("
        txtSQL$ = txtSQL$ & intPromoId & ", "     'promotion number
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim$(txt(0).Text)) & "', " 'sale_code
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim$(txt(1).Text)) & "', " ' description
        txtSQL$ = txtSQL$ & promo.Company & ", " 'company_code
        txtSQL$ = txtSQL$ & "'" & promo.CustomerMarket & "', " 'market_code
        txtSQL$ = txtSQL$ & "'" & promo.PackageType & "', " 'pckg_type
        txtSQL$ = txtSQL$ & promo.contractType & ", " 'contract_type
        txtSQL$ = txtSQL$ & promo.miscType & ", " 'miscellaneous_type
        txtSQL$ = txtSQL$ & promo.Deposit & ", " ' deposit
        txtSQL$ = txtSQL$ & "Round('" & promo.depositAmount & "', 2), " ' deposit amount
        txtSQL$ = txtSQL$ & "'" & promo.Currency & "', "  ' curr
        txtSQL$ = txtSQL$ & promo.Combine & ", " ' combine
        txtSQL$ = txtSQL$ & promo.commission & ", " ' Use package/contract commission rate
        txtSQL$ = txtSQL$ & promo.CommissionRate & ", " ' Commission Rate
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthType & "', "  ' tour_length_type
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthMin & "', "  ' tour_length_type
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthMax & "', "   ' tour_length_type
        txtSQL$ = txtSQL$ & promo.PromoAction & ", " 'promo_action
        txtSQL$ = txtSQL$ & "Round('" & promo.PromoRate & "', 2), " 'promo_rate
        If cmbPromo.ListIndex >= 0 Then
            txtSQL$ = txtSQL$ & cmbPromo.ItemData(cmbPromo.ListIndex) & ", " 'promo_type
        Else
            txtSQL$ = txtSQL$ & "0, " 'promo_type
        End If
        txtSQL$ = txtSQL$ & "'" & promo.Customer & "', " ' customer_id
        txtSQL$ = txtSQL$ & promo.NumberPax & ", " ' no_pax
        txtSQL$ = txtSQL$ & "'" & promo.CustomerType & "', " ' customer_type
        txtSQL$ = txtSQL$ & "'" & promo.AgencyChain & "', "  ' agency_chain_code
        txtSQL$ = txtSQL$ & "'" & promo.AgentType & "', " ' agency_code
        txtSQL$ = txtSQL$ & "'" & promo.AgentSubType & "' , " ' agency_subcode
        txtSQL$ = txtSQL$ & "'" & promo.brand & "', " ' brand_id
        txtSQL$ = txtSQL$ & "'" & promo.tourMarket & "', " ' tour_market_id
        txtSQL$ = txtSQL$ & "'" & promo.tourClass & "', " ' tour_classification
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.DisplayComment)) & "', " ' display_comment
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.VoucherComment)) & "', " ' voucher_comments
        txtSQL$ = txtSQL$ & promo.MaxAllotment & ", " ' max_fld
        txtSQL$ = txtSQL$ & "'" & promo.package & "', " ' package_id
        txtSQL$ = txtSQL$ & promo.SubPackage & ", " ' sub_package_id
        txtSQL$ = txtSQL$ & "'" & promo.Allotment & "', " ' allotment_id
        txtSQL$ = txtSQL$ & promo.contract & ", " ' contract_id
        txtSQL$ = txtSQL$ & promo.Supplier & ", " ' supplier_id
        txtSQL$ = txtSQL$ & promo.offset & ", " 'offset
        txtSQL$ = txtSQL$ & promo.Nett & ", " 'Nett
        txtSQL$ = txtSQL$ & promo.RoundingRule & ", " 'Round Rule
        txtSQL$ = txtSQL$ & promo.RoundingAmount & ", " 'Round Amount
        txtSQL$ = txtSQL$ & iInternalSale & ", " 'Internal sale
        txtSQL$ = txtSQL$ & iTravelTrade & ", " 'Travel Trade
        txtSQL$ = txtSQL$ & iConsumerWeb & ", " 'consumer web
        txtSQL$ = txtSQL$ & iPromoStatus & ", " 'promotion status
        txtSQL$ = txtSQL$ & "'" & FixQuote(promo.CreatorId) & "', " 'creator_id
        txtSQL$ = txtSQL$ & "'" & promo.CreationDate & "', " 'creation_date
        txtSQL$ = txtSQL$ & "'" & Format(DTDueDate.Value, gDateFmt) & "', "  'final due date
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.InternalComment)) & "', "   'internal res comment
        txtSQL$ = txtSQL$ & "'" & promo.office & "', " 'office
        txtSQL$ = txtSQL$ & "'" & promo.department & "', " 'department
        txtSQL$ = txtSQL$ & "'" & promo.document_hyperlink & "', " 'document hyperlink
        txtSQL$ = txtSQL$ & "'" & promo.document_name & "', "  'document name
        txtSQL$ = txtSQL$ & "'" & promo.url_id & "', " 'url_id
        txtSQL$ = txtSQL$ & promo.TravelCashEarned & ", " 'travelcashearned
        txtSQL$ = txtSQL$ & promo.TravelCashRedeemed & ", " 'travelcashredeemed
        txtSQL$ = txtSQL$ & "'" & Format(promo.ExpiryDate, gDateFmt) & "')" 'url_id
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
            gDB.RollbackTrans
            MsgBox "There was an error saving your data!", vbCritical, GetAppTitle
            Exit Sub
        End If
        
        'pgh mod907 31.07.2006 - Allow for multiple departure dates or booking dates.
        For i = grdDates.FixedRows + 1 To grdDates.Rows - 1
            txtSQL$ = "INSERT INTO dbo.promotion_dates (promotion_number, create_start_date, create_end_date, dep_start_date, dep_end_date)" & _
                " VALUES (" & intPromoId & ", " & _
                "'" & Format(grdDates.TextMatrix(i, 1), gDateFmt) & "', " & _
                "'" & Format(grdDates.TextMatrix(i, 2), gDateFmt) & "', " & _
                "'" & Format(grdDates.TextMatrix(i, 3), gDateFmt) & "', " & _
                "'" & Format(grdDates.TextMatrix(i, 4), gDateFmt) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
                gDB.RollbackTrans
                MsgBox "There was an error saving the promotion dates!", vbCritical, GetAppTitle
                Exit Sub
            Exit Sub
        End If
        Next i
        gDB.CommitTrans
        If gMODIFY2 Then
            MsgBox "Your data has been successfully updated", vbOKOnly, GetAppTitle
        Else
            MsgBox "Your data has been successfully saved", vbOKOnly, GetAppTitle
        End If
        gCHANGE = True
        frmAddPromotion.Tag = intPromoId
        Me.Hide
        
    Case 1: 'Save As
        If Not gMODIFY2 Then
            Call MsgBox("Please use SAVE option.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        save_code = ""
        save_description = ""
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
            With cib
                .BoxCaption = "Save As"
                .BoxPromptText = "Please enter the Promotion Description for this Special Fare."
                .BoxDataType = ibxText
                .InputBoxValue "", save_description, m
            End With
        Else
            With cib
                .BoxCaption = "Save As"
                .BoxPromptText = "Please enter the Promotion Code for this Promotion."
                .BoxDataType = ibxText
                .InputBoxValue "", save_code, m
            End With
        End If
        
        If m = vbCancel Then Exit Sub
        If Len(save_code) > 0 Or Len(save_description) > 0 Then
                
            If Len(save_code) = 0 Then
                save_code = Trim(txt(0).Text)
            End If
            If Len(save_description) = 0 Then
                save_description = Trim(txt(1).Text)
            End If
            
            'Check for duplicates
            txtSQL$ = "SELECT * FROM dbo.promotion WHERE promo_type < 3 AND sale_code = '" & FixQuote(Trim$(save_code)) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If MsgBox("Promotion Code already exists. Do you wish to continue and save?", vbYesNo, "Save Promotion") = vbNo Then
                    Exit Sub
                End If
            End If
            
            gMODIFY2 = False
            'Retrieve next available promotion number
            txtSQL$ = "SELECT max(IsNull(promotion.promotion_number, promotion_dates.promotion_number)) + 1 AS prom_num FROM dbo.promotion FULL OUTER JOIN dbo.promotion_dates ON promotion.promotion_number = promotion_dates.promotion_number"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                intPromoId = RECSET(0)("prom_num")
            Else
                Call MsgBox("Unable to save promotion.", vbOKOnly + vbCritical, GetAppTitle)
                Exit Sub
            End If
            
            gDB.BeginTrans
            txtSQL$ = "INSERT INTO dbo.promotion (promotion_number, sale_code, description, company_code, market_code, pckg_type, contract_type, misc_type, deposit, curr, combine, comm_flag, comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, promo_type, customer_id, no_pax, customer_type, agency_chain_code, agency_code, agency_subcode, brand_id, tour_market_id, tour_classification, display_comment, voucher_comments, max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, supplier_id, offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, promotion_status, creator_id, creation_date, final_due_date, internal_comment, office, department, document_hyperlink, document_name, url_id, deposit_amount, travelcashearned, travelcashredeemed, expirydate)" & _
                " SELECT " & intPromoId & ", '" & FixQuote(Trim(save_code)) & "', '" & FixQuote(Trim(save_description)) & "', company_code, market_code, pckg_type, contract_type, misc_type, deposit, curr, combine, comm_flag, comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, promo_type, customer_id, no_pax, customer_type, agency_chain_code, agency_code, agency_subcode, brand_id, tour_market_id, tour_classification, display_comment, voucher_comments, max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, supplier_id, offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, promotion_status, '" & FixQuote(gUSRID) & "', getdate(), final_due_date, internal_comment, office, department, document_hyperlink, document_name, url_id, deposit_amount, travelcashearned, travelcashredeemed, expirydate FROM dbo.promotion WHERE promotion_number = " & Val(frmAddPromotion.Tag) & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
                gDB.RollbackTrans
                MsgBox "There was an error saving the promotion information!", vbCritical, GetAppTitle
                Exit Sub
            End If
            txtSQL$ = "INSERT INTO dbo.promotion_dates SELECT " & intPromoId & ", create_start_date, create_end_date, dep_start_date, dep_end_date" & _
                " FROM dbo.promotion_dates WHERE promotion_number = " & Val(frmAddPromotion.Tag)
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) <= 0 Then
                gDB.RollbackTrans
                MsgBox "There was an error saving the promotion dates!", vbCritical, GetAppTitle
                Exit Sub
            End If
            
            gDB.CommitTrans
            MsgBox "Your data has been successfully saved", vbOKOnly, GetAppTitle
            gCHANGE = True
            Me.Hide
        End If
        
    Case 3: 'Cancel
        Unload Me
                
    End Select


End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer

    'pgh - For some reason when you add a customer using frmFindRefSel
    'it calls this method again, so use 'loading' to stop unwanted behaviour
    If Loading Then
       If gMODIFY2 Then
           If Val(frmAddPromotion.Tag) > 0 Then
               txtSQL$ = "SELECT * FROM dbo.promotion (nolock) WHERE promotion_number = " & Val(frmAddPromotion.Tag)
               If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                   promo.SaleCode = RECSET(0)("sale_code")
                   promo.Description = RECSET(0)("description")
                   promo.Company = RECSET(0)("company_code")
                   promo.CustomerMarket = RECSET(0)("market_code")
                   promo.Customer = RECSET(0)("customer_id")
                   promo.PackageType = RECSET(0)("pckg_type")
                   promo.contractType = RECSET(0)("contract_type")
                   promo.miscType = RECSET(0)("misc_type")
                   promo.NumberPax = RECSET(0)("no_pax")
                   promo.Deposit = RECSET(0)("deposit")
                   promo.depositAmount = RECSET(0)("deposit_amount")
                   promo.Currency = RECSET(0)("curr")
                   promo.Combine = RECSET(0)("combine")
                   promo.commission = RECSET(0)("comm_flag")
                   If promo.commission = 1 Then
                       txt(16).enabled = False
                   Else
                       txt(16).enabled = True
                   End If
                   promo.CommissionRate = RECSET(0)("comm_rate")
                   promo.TourLengthType = RECSET(0)("tour_length_type")
                   promo.TourLengthMin = RECSET(0)("min_days")
                   promo.TourLengthMax = RECSET(0)("max_days")
                   promo.PromoAction = RECSET(0)("promo_action")
                   'If promo.PromoAction = 3 Then
                       promo.PromoRate = Round(RECSET(0)("promo_rate"), 2)
                   'Else
                   '    promo.PromoRate = RECSET(0)("promo_rate")
                   'End If
                   promo.PromoType = RECSET(0)("promo_type")
                   promo.CustomerType = RECSET(0)("customer_type")
                   promo.AgencyChain = RECSET(0)("agency_chain_code")
                   promo.AgentType = RECSET(0)("agency_code")
                   promo.AgentSubType = RECSET(0)("agency_subcode")
                   promo.brand = RECSET(0)("brand_id")
                   promo.tourMarket = RECSET(0)("tour_market_id")
                   promo.tourClass = RECSET(0)("tour_classification")
                   promo.DisplayComment = RECSET(0)("display_comment")
                   promo.VoucherComment = RECSET(0)("voucher_comments")
                   promo.MaxAllotment = RECSET(0)("max_fld")
                   promo.package = RECSET(0)("package_id")
                   promo.Allotment = RECSET(0)("allotment_id")
                   If Trim$(RECSET(0)("allotment_id")) = "FREESALE" Then
                       optInv(0).Value = True
                       txt(2).enabled = False
                   ElseIf Trim$(RECSET(0)("allotment_id")) = "ONREQUEST" Then
                       optInv(1).Value = True
                       txt(2).enabled = False
                   Else
                       optInv(2).Value = True
                       txt(2).enabled = True
                   End If
                   promo.contract = RECSET(0)("contract_id")
                   promo.Supplier = RECSET(0)("supplier_id")
                   promo.SubPackage = RECSET(0)("sub_package_id_promo")
                   promo.offset = RECSET(0)("offset")
                   promo.Nett = RECSET(0)("nett")
                   promo.RoundingRule = RECSET(0)("rounding_rule")
                   promo.RoundingAmount = RECSET(0)("rounding_amount")
                   promo.FinalDueDate = RECSET(0)("final_due_date")
                   promo.InternalComment = RECSET(0)("internal_comment")
                   promo.CreatorId = RECSET(0)("creator_id")
                   promo.CreationDate = RECSET(0)("creation_date")
                   promo.office = RECSET(0)("office")
                   promo.department = RECSET(0)("department")
                   promo.document_hyperlink = RECSET(0)("document_hyperlink")
                   promo.document_name = RECSET(0)("document_name")
                   promo.url_id = RECSET(0)("url_id")
                   
                   'Set the form values for the promotion requiring modifications.
                   Call ChooseItem(cmbPromo, RECSET(0)("promo_type"))
                   
                   Call SelectListItems(lstURL, promo.url_id)
                   
                   lbl(14).Caption = RECSET(0)("document_hyperlink")
                   txt(1).Text = RECSET(0)("description")
                   lbl(14).Caption = RECSET(0)("document_hyperlink")
                   txt(10).Text = RECSET(0)("document_name")
                   ChkSale(0).Value = RECSET(0)("internal_sale")
                   ChkSale(1).Value = RECSET(0)("travel_trade")
                   ChkSale(2).Value = RECSET(0)("consumer_web")
                   If RECSET(0)("promotion_status") = 1 Then
                       optPromoStatus(0).Value = True
                       optPromoStatus(1).Value = False
                   Else
                       optPromoStatus(0).Value = False
                       optPromoStatus(1).Value = True
                   End If
                   lblCreation.Caption = UCase(Trim(RECSET(0)("creator_id"))) & " - " & Format(RECSET(0)("creation_date"), "dd mmm yyyy hh:mm:ss")
                   DTDueDate.Value = Format(promo.FinalDueDate, "dd mmm yyyy")
                   If Format(promo.FinalDueDate, "dd mmm yyyy") = "31 Dec 9999" Then
                       chkFinalDue.Value = vbUnchecked
                       DTDueDate.enabled = False
                   Else
                       chkFinalDue.Value = vbChecked
                       DTDueDate.enabled = True
                   End If
                   promo.TravelCashEarned = RECSET(0)("TravelCashEarned")
                   promo.TravelCashRedeemed = RECSET(0)("TravelCashRedeemed")
                   promo.ExpiryDate = RECSET(0)("expirydate")
                   txt(19).Text = RECSET(0)("TravelCashEarned")
                   txt(20).Text = RECSET(0)("TravelCashRedeemed")
                   dtExpiryDate.Value = Format(RECSET(0)("expirydate"), gDateFmt)
                   
               End If
    
               txtSQL$ = "SELECT promotion_number, create_start_date, create_end_date, dep_start_date, dep_end_date FROM dbo.promotion_dates WHERE promotion_number = " & Val(frmAddPromotion.Tag)
               If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'pgh mod907 - Add date ranges
                   Do Until RECSET(0).EOF
                       grdDates.AddItem ("" & vbTab & RECSET(0)("create_start_date") & vbTab & RECSET(0)("create_end_date") & vbTab & RECSET(0)("dep_start_date") & vbTab & RECSET(0)("dep_end_date") & vbTab & "")
                       RECSET(0).MoveNext
                   Loop
               End If
           End If
       ElseIf Loading = True Then
           promo.Company = 0
           promo.CustomerMarket = 0
           promo.Customer = 0
           promo.PackageType = 0
           promo.contractType = 0
           promo.miscType = 0
           promo.NumberPax = 0
           promo.Deposit = 0
           promo.depositAmount = 0
           promo.Currency = "All"
           promo.Combine = 0
           promo.commission = 0
           promo.CommissionRate = 0
           promo.TourLengthType = ""
           promo.TourLengthMin = 0
           promo.TourLengthMax = 0
           promo.PromoAction = 0
           promo.PromoRate = 0
           promo.CustomerType = 0
           promo.AgencyChain = 0
           promo.AgentType = 0
           promo.AgentSubType = 0
           promo.brand = 0
           promo.tourMarket = 0
           promo.tourClass = 0
           promo.DisplayComment = ""
           promo.VoucherComment = ""
           promo.MaxAllotment = 0
           promo.package = 0
           promo.Allotment = "FREESALE"
           optInv(0).Value = True
           txt(2).Text = "FREESALE"
           txt(2).enabled = False
           promo.contract = 0
           promo.Supplier = 0
           promo.SubPackage = 0
           promo.offset = 0
           promo.Nett = 0
           promo.RoundingRule = 0
           promo.RoundingAmount = 0
           promo.FinalDueDate = Date
           promo.InternalComment = ""
           promo.office = 0
           promo.department = 0
           promo.document_hyperlink = ""
           promo.document_name = ""
           promo.url_id = ""
           promo.TravelCashEarned = 0
           promo.TravelCashRedeemed = 0
           promo.ExpiryDate = Date
       End If
       Loading = False
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    Loading = True
    fraMain(1).ZOrder 0
    fraMarket(1).ZOrder 0
    fraCustomer(1).ZOrder 0
    fraPackage(1).ZOrder 0
    cmbPromo.clear
    txtSQL$ = "SELECT id, description from " & _
        "dbo.lookup where type = 'PROMOTION TYPE' AND id > 0 " & _
        "order by description"
    Call LoadBox(cmbPromo, txtSQL$, 0)
    
    txtSQL$ = "SELECT id, description from dbo.lookup (nolock) where type = 'URL' AND id > 0 order by id"
    Call LoadBox_wText(lstURL, txtSQL$, 0, vALL)
    
    optPromoStatus(0).Value = True
    optPromoStatus(1).Value = False
    chkFinalDue.Value = vbUnchecked
    DTDueDate.enabled = False
    cmbCurrency.Visible = False
    lbl(12).Visible = False
    'Flag the first tabs as last active tabs
    tabMain.tabs(1).Key = "L"
    tabCustomer.tabs(1).Key = "L"

    grdDates.Cols = 5
    grdDates.Rows = 3
    grdDates.ColWidth(0) = 0
    grdDates.ColWidth(1) = 1800
    grdDates.ColWidth(2) = 1800
    grdDates.ColWidth(3) = 1800
    grdDates.ColWidth(4) = 1800
    grdDates.RowHeight(2) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdDates, "Booking Dates" & vbTab & "Booking Dates" & vbTab & "Departure Dates" & vbTab & "Departure Dates")
    grdDates.MergeCells = flexMergeRestrictRows
    grdDates.MergeRow(0) = True
    grdDates.row = 1
    grdDates.col = grdDates.FixedCols
    grdDates.ColSel = grdDates.Cols - 1
    grdDates.clip = "From" & vbTab & "To" & vbTab & "From" & vbTab & "To"
    grdDates.row = grdDates.Rows - 1  'Remove inital highlighting
    
    grdCustomer.Cols = 3
    grdCustomer.Rows = 2
    grdCustomer.ColWidth(0) = 0
    grdCustomer.ColWidth(1) = 1000
    grdCustomer.ColWidth(2) = 7500
    grdCustomer.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
    
    grdPackage.Cols = 3
    grdPackage.Rows = 2
    grdPackage.ColWidth(0) = 0
    grdPackage.ColWidth(1) = 1000
    grdPackage.ColWidth(2) = 7500
    grdPackage.RowHeight(1) = 0    'Always need one non fixed row in grid
    Call CLEARGrid(grdPackage, "ID" & vbTab & "Package Name")

    lbl(14).Caption = gMRKTDIR

End Sub

Private Sub grdCustomer_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdCustomer.row > grdCustomer.FixedRows Then
            PopupMenu edtmnu(1)
        End If
    End If
End Sub

Private Sub grdDates_DblClick()
    Call cmdDates_Click(2)
End Sub

Private Sub grdDates_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
Dim i As Integer, j As Integer
Dim intCurrentRow As Integer
Dim BackColour, ForeColour
    
    If Button = vbRightButton Then
        If grdDates.row > grdDates.FixedRows Then
            PopupMenu edtmnu(0)
        End If
    Else
        'pgh - We need to manually highlight the rows because we used the
        'grdDates.MergeRow() function so the row will no longer highlight normally.
        intCurrentRow = grdDates.row
        For i = grdDates.FixedRows To grdDates.Rows - 1
            grdDates.row = i
            If i = intCurrentRow Then
                BackColour = vbHighlight
                ForeColour = vbHighlightText
            Else
                BackColour = grdDates.BackColor
                ForeColour = grdDates.ForeColor
            End If
            For j = grdDates.FixedCols To grdDates.Cols - 1
                grdDates.col = j
                grdDates.CellBackColor = BackColour
                grdDates.CellForeColor = ForeColour
            Next j
        Next i
        grdDates.row = intCurrentRow
    End If
End Sub

Private Sub grdPackage_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdPackage.row > grdPackage.FixedRows Then
            PopupMenu edtmnu(2)
        End If
    End If
End Sub

Private Sub lstAgencyChain_Click()
    Call ToggleSelectAll(lstAgencyChain)
End Sub

Private Sub lstAgentSubType_Click()
    Call ToggleSelectAll(lstAgentSubType)
End Sub

Private Sub lstAgentType_Click()
    Call ToggleSelectAll(lstAgentType)
End Sub

Private Sub lstBrand_Click()
    Call ToggleSelectAll(lstBrand)
End Sub
Private Sub lstURL_Click()
    Call ToggleSelectAll(lstURL)
End Sub
Private Sub lstCompany_Click()
    Call ToggleSelectAll(lstCompany)
End Sub

Private Sub lstCurrency_Click()
    Call ToggleSelectAll(lstCurrency)
End Sub

Private Sub lstCustomerMarket_Click()
    Call ToggleSelectAll(lstCustomerMarket)
End Sub

Private Sub lstCustomerType_Click()
    Call ToggleSelectAll(lstCustomerType)
End Sub

Private Sub ToggleSelectAll(lstValues As ListBox)
Dim i As Integer
    
    If Not Loading Then
        'Select / Deselect all options
        Loading = True
        If lstValues.ListIndex = 0 Then
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = lstValues.Selected(0)
            Next i
            lstValues.ListIndex = 0
        Else
            lstValues.Selected(0) = False
        End If
        Loading = False
    End If
    lstValues.Refresh
    Call CheckDependencies(lstValues)
End Sub

Private Function BuildDependencyQuery(lstParent As ListBox, strFieldName As String) As String
Dim strValues As String

    BuildDependencyQuery = ""
    strValues = GetListItems(lstParent)
    If Len(strValues) = 0 Then
        BuildDependencyQuery = " AND " & strFieldName & " IN ('')"
    ElseIf strValues <> "0" Then
        BuildDependencyQuery = " AND " & strFieldName & " IN (" & strValues & ")"
    End If
End Function

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox

    If Not Loading Then
        Select Case lstParent.Name
        Case "lstCustomerType":
            Set lstDependant = lstCustomerMarket
            txtSQL$ = "SELECT DISTINCT market_code, CustomerMarket FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND market_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                " ORDER BY CustomerMarket"
                
        Case "lstCustomerMarket":
            Set lstDependant = lstAgencyChain
            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                " ORDER BY RetailChain"
        
        Case "lstAgencyChain":
            Set lstDependant = lstAgentType
            txtSQL$ = "SELECT DISTINCT agency_code, AgencyType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
                " ORDER BY AgencyType"
        
        Case "lstAgentType":
            Set lstDependant = lstAgentSubType
            txtSQL$ = "SELECT DISTINCT agency_subtype_code, AgencySubType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_subtype_code <> 0" & _
                BuildDependencyQuery(lstCustomerType, "customer_code") & _
                BuildDependencyQuery(lstCustomerMarket, "market_code") & _
                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
                BuildDependencyQuery(lstAgentType, "agency_code") & _
                " ORDER BY AgencySubType"
            
        Case "lstBrand":
            Set lstDependant = lstTourMarket
            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                " ORDER BY TourMarket"
        
        Case "lstTourMarket":
            Set lstDependant = lstPackageType
            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                " ORDER BY PackageType"
        
        Case "lstPackageType":
            Set lstDependant = lstTourClass
            txtSQL$ = "SELECT DISTINCT tour_classification_id, TourClass FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_classification_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                BuildDependencyQuery(lstPackageType, "pckg_type") & _
                " ORDER BY TourClass"
        
        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"
                
        End Select
        
        If Not lstDependant Is Nothing Then
            Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
            lstDependant.Selected(0) = True
            lstDependant.Refresh
            Call CheckDependencies(lstDependant)
        End If
    End If
End Sub

Private Sub lstDepartment_Click()
    Call ToggleSelectAll(lstDepartment)
End Sub

Private Sub lstOffice_Click()
    Dim txtSQL$
    Dim strOffice As String
    
    Call ToggleSelectAll(lstOffice)
'    If Not loading Then
'        strOffice = GetListItems(lstOffice)
'        If Len(strOffice) > 0 Then
'            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM department LEFT JOIN office ON department.office_id = office.office_id "
'            If strOffice <> "0" Then
'                txtSQL$ = txtSQL$ & "WHERE department.office_id IN (" & strOffice & ") "
'            End If
'            txtSQL$ = txtSQL$ & "ORDER BY office_name, department"
'            Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
'            Call SelectListItems(lstDepartment, promo.department)
'        Else
'            lstDepartment.clear
'        End If
'    End If
End Sub

Private Sub lstPackageType_Click()
    Call ToggleSelectAll(lstPackageType)
End Sub

Private Sub lstTourClass_Click()
    Call ToggleSelectAll(lstTourClass)
End Sub

Private Sub lstTourMarket_Click()
    Call ToggleSelectAll(lstTourMarket)
End Sub

Private Sub optInv_Click(Index As Integer)
    If Index = 0 Then
        txt(2).Text = "FREESALE"
        txt(2).enabled = False
    ElseIf Index = 1 Then
        txt(2).Text = "ONREQUEST"
        txt(2).enabled = False
    Else
        txt(2).Text = ""
        txt(2).enabled = True
    End If
End Sub

Private Sub pkgmnu_Click(Index As Integer)
    Call cmdPackage_Click(Index + 1)
End Sub

Private Sub tabCustomer_Click()
    Dim i As Integer
    
    If tabCustomer.SelectedItem.Index > 1 And grdCustomer.Rows > grdCustomer.FixedRows + 1 Then
        Call MsgBox("Customer filtering is not applicable when a specific customer has been selected.", vbOKOnly, GetAppTitle)
        'pgh - Set selected tab to last active tab
        For i = 1 To tabCustomer.tabs.count
            If tabCustomer.tabs(i).Key = "L" Then
                tabCustomer.SelectedItem = tabCustomer.tabs(i)
                Exit For
            End If
        Next
    Else
        'pgh - Flag this customer as the last active tab.
        For i = 1 To tabCustomer.tabs.count
            tabCustomer.tabs(i).Key = ""
        Next
        tabCustomer.SelectedItem.Key = "L"
        fraCustomer(tabCustomer.SelectedItem.Index).ZOrder 0
    End If
End Sub

Private Sub SelectListItems(lstValues As ListBox, strItems As String)
    '*********************************************************
    'Author:    Paul Heasley 17.08.2006
    'Purpose:   Selects all items in a ListBox control whose
    '           ItemData property matches a value in the comma
    '           delimited string parameter.
    'Inputs:    lstValues: The ListBox control
    'Returns:   Comma delimited string of items to be selected.
    '*********************************************************
    Dim i As Integer, j As Integer
    Dim aryItems() As String
    
    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        If strItems = "0" Then
            lstValues.Selected(0) = True
        Else
            Loading = True
            lstValues.Selected(0) = False
            aryItems = Split(strItems, ",")
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = False
                For j = 0 To UBound(aryItems)
                    If lstValues.ItemData(i) = aryItems(j) Then
                        lstValues.Selected(i) = True
                        Exit For
                    End If
                Next j
            Next i
            Loading = False
        End If
    End If
    Call CheckDependencies(lstValues)
End Sub

Private Sub SelectListItems_wDash(lstValues As ListBox, strItems As String)
    '*********************************************************
    'Author:    Paul Heasley 17.08.2006
    'Purpose:   Selects items in a ListBox control which match
    '           a value the comma delimited string parameter.
    '           Assumes ListBox items are in the format
    '           "Value - Description".
    'Inputs:    lstValues: The ListBox control
    'Returns:   Comma delimited string of items to be selected.
    '*********************************************************
    Dim i As Integer, j As Integer
    Dim aryItems() As String
    
    If strItems = "All" Then
        lstValues.Selected(0) = True
    Else
        aryItems = Split(strItems, ",")
        For i = 1 To lstValues.ListCount - 1
            lstValues.Selected(i) = False
            For j = 0 To UBound(aryItems)
                If Trim$(Split(lstValues.List(i), "-")(0)) = aryItems(j) Then
                    lstValues.Selected(i) = True
                    Exit For
                End If
            Next j
        Next i
    End If
End Sub

Private Sub tabMain_Click()
Dim txtSQL$
Dim i As Integer
Dim aryCustomer() As String
Dim aryPackage() As String
Dim strCurrency As String

    If fraMain(tabMain.SelectedItem.Index).Tag <> "1" Then  'pgh Frame not loaded yet
        Select Case tabMain.SelectedItem.Index:
        Case 1: 'Date Range
            'should be loaded already
            
        Case 2: 'Market
            'Load Market Frame
            txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code FROM dbo.curr (nolock) WHERE base_currency = '" & gCurr & "' AND currency_type = 2 ORDER BY currency_code"
            Call LoadBox_wText(lstCurrency, txtSQL, 0, vALL)
            Call SelectListItems_wDash(lstCurrency, promo.Currency)
            'cmbCurrency is used for Special Fares.
            Call LoadBox_wText(cmbCurrency, txtSQL$, 0, "All")
            Call ChooseText_wDash(cmbCurrency, Left(promo.Currency, InStr(promo.Currency & ",", ",") - 1))

            txtSQL$ = "SELECT company_code, company_name FROM dbo.company (nolock) ORDER BY company_code"
            Call LoadBox_wText(lstCompany, txtSQL$, 0, vALL)
            Call SelectListItems(lstCompany, promo.Company)
            
            txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) ORDER BY office_name"
            Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
            Call SelectListItems(lstOffice, promo.office)
            
            'KC D45, 12 Aug 2008
            'Ensure correct department is selected.
            
            txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id IN (" & GetListItems(lstOffice) & ") ORDER BY department"
            Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
            Call SelectListItems(lstDepartment, promo.department)
                   
        Case 3: 'Customer
            'Load Customer Frame
            txtSQL$ = "SELECT DISTINCT customer_code, CustomerType FROM dbo.vw_CustomerGroupings (nolock) WHERE usr_uid = '" & secLogonUsrUID & "' AND customer_code <> 0 ORDER BY CustomerType"
            Call LoadBox_wText(lstCustomerType, txtSQL$, 0, vALL)
            Call SelectListItems(lstCustomerType, promo.CustomerType)
            Call SelectListItems(lstCustomerMarket, promo.CustomerMarket)
            Call SelectListItems(lstAgencyChain, promo.AgencyChain)
            Call SelectListItems(lstAgentType, promo.AgentType)
            Call SelectListItems(lstAgentSubType, promo.AgentSubType)
            
'            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT SUB TYPE' order by description"
'            Call LoadBox_wText(lstAgentSubType, txtSQL$, 0, vALL)
'            Call SelectListItems(lstAgentSubType, promo.AgentSubType)
'
'            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT TYPE' order by description"
'            Call LoadBox_wText(lstAgentType, txtSQL$, 0, vALL)
'            Call SelectListItems(lstAgentType, promo.AgentType)
'
'            txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENCY CHAIN' order by description"
'            Call LoadBox_wText(lstAgencyChain, txtSQL$, 0, vALL)
'            Call SelectListItems(lstAgencyChain, promo.AgencyChain)
'
'            txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER' order by description"
'            Call LoadBox_wText(lstCustomerType, txtSQL$, 0, vALL)
'            Call SelectListItems(lstCustomerType, promo.CustomerType)
'
'            txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'CUSTOMER MARKET' ORDER BY id"
'            Call LoadBox_wText(lstCustomerMarket, txtSQL$, 0, vALL)
'            Call SelectListItems(lstCustomerMarket, promo.CustomerMarket)
            
            If gMODIFY2 Then
                'Load Customer Frame
                If InStr(promo.Customer, ",") > 0 Then
                    aryCustomer = Split(promo.Customer, ",")
                Else
                    ReDim aryCustomer(0)
                    aryCustomer(0) = promo.Customer
                End If
                For i = LBound(aryCustomer) To UBound(aryCustomer)
                    If Val(aryCustomer(i)) > 0 Then
                        grdCustomer.AddItem ("" & vbTab & Val(aryCustomer(i)) & vbTab & "" & vbTab & "")
                        txtSQL$ = "SELECT name FROM dbo.customer (nolock) where customer_id = " & Val(aryCustomer(i))
                        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                            grdCustomer.TextMatrix(grdCustomer.Rows - 1, 2) = RECSET(1)("name")
                        End If
                    End If
                Next i
            End If
        
        Case 4:  'Package
            'Load package frame
            cmbPackage.clear
            cmbPackage.AddItem vALL, 0
            cmbPackage.ItemData(0) = 0
            cmbPackage.ListIndex = 0
            
            txtSQL$ = "SELECT DISTINCT brand_id, Brand FROM dbo.vw_ProductGroupings (nolock) WHERE usr_uid = '" & secLogonUsrUID & "' AND brand_id <> 0 ORDER BY Brand"
            Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)
            Call SelectListItems(lstBrand, promo.brand)
            'pgh - All Listboxes dependant on the brand are loaded automatically using CheckDependencies()
            Call SelectListItems(lstTourMarket, promo.tourMarket)
            Call SelectListItems(lstPackageType, promo.PackageType)
            Call SelectListItems(lstTourClass, promo.tourClass)
    
            cmbTourLen.clear
            Call cmbTourLen.AddItem("TD - Tour Days", 0)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 1
            Call cmbTourLen.AddItem("DP - Days Prior To Departure", 1)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 2
            Call cmbTourLen.AddItem("CD - Coach Days", 2)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 3
        
            If gMODIFY2 Then
                If InStr(promo.package, ",") > 0 Then
                    aryPackage = Split(promo.package, ",")
                Else
                    ReDim aryPackage(0)
                    aryPackage(0) = promo.package
                End If
                For i = LBound(aryPackage) To UBound(aryPackage)
                    If Val(aryPackage(i)) > 0 Then
                        grdPackage.AddItem ("" & vbTab & Val(aryPackage(i)) & vbTab & "" & vbTab & "")
                        txtSQL$ = "SELECT pckg_description FROM dbo.package_header (nolock) WHERE package_id = " & Val(aryPackage(i))
                        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                            grdPackage.TextMatrix(grdPackage.Rows - 1, 2) = RECSET(1)("pckg_description")
                        End If
                    End If
                Next i
                'Call ChooseItem(cmbPackage, A.package_id)
                If Len(promo.TourLengthType) > 0 Then
                    Call ChooseText_wDash(cmbTourLen, promo.TourLengthType)
                    txt(14).Text = promo.TourLengthMin
                    txt(5).Text = promo.TourLengthMax
                End If
            End If
                           
        Case 5:  'Contract
            'Load contract frame
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id NOT IN (0, 3, 6, 9, 11) AND type = 'CONTRACT TYPE' ORDER BY description"
            Call LoadBox_wText(cmbContType, txtSQL$, 0, vALL)
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 AND type = 'MISC CATEGORY' ORDER BY description"
            Call LoadBox_wText(cmbMiscType, txtSQL$, 0, vALL)
            txt(12).Text = 0    'contract_id
            
            If gMODIFY2 Then
                'Load Contracts Frame
                txt(12).Text = promo.contract
                txtSQL$ = "SELECT description FROM dbo.contract (nolock) WHERE contract_id = " & promo.contract
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    txt(13).Text = RECSET(1)("description")
                End If
                Call ChooseItem(cmbContType, promo.contractType)
                Call ChooseItem(cmbMiscType, promo.miscType)
                'Load Supplier
                txt(15).Tag = promo.Supplier
                txtSQL$ = "SELECT name FROM dbo.supplier (nolock) WHERE supplier_id = " & promo.Supplier
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    txt(15).Text = RECSET(1)("name")
                End If
            
            End If
            
        Case 6: 'Promotion
            'Load Promotion Frame
            'Load Promotion Action
            cmbAction.clear
            Call cmbAction.AddItem("$ - Dollar Amount", 0)
            cmbAction.ItemData(cmbAction.NewIndex) = 1
            Call cmbAction.AddItem("$ - Dollar Adjustment", 1)
            cmbAction.ItemData(cmbAction.NewIndex) = 2
            Call cmbAction.AddItem("% - Percent", 2)
            cmbAction.ItemData(cmbAction.NewIndex) = 3
            'Call cmbAction.AddItem("Avg - Average", 3)
            'cmbAction.ItemData(cmbAction.NewIndex) = 4
            'Call cmbAction.AddItem("Voucher", 3)
            'cmbAction.ItemData(cmbAction.NewIndex) = 4
            
            'txtSQL$ = "SELECT package_id, pckg_description FROM package_header WHERE pckg_type = 1 ORDER BY pckg_description"
            'Call LoadBox_wText(cmbSubPckgPromo, txtSQL$, 0, "")
            
            cmbRType.clear
            Call cmbRType.AddItem("None", 0)
            cmbRType.ItemData(cmbRType.NewIndex) = 0
            Call cmbRType.AddItem("Round Up", 1)
            cmbRType.ItemData(cmbRType.NewIndex) = 1
            Call cmbRType.AddItem("Round Down", 2)
            cmbRType.ItemData(cmbRType.NewIndex) = 2
            Call cmbRType.AddItem("Nearest", 3)
            cmbRType.ItemData(cmbRType.NewIndex) = 3
            Call cmbRType.AddItem("Remove Cents", 4)
            cmbRType.ItemData(cmbRType.NewIndex) = 4
            cmbRType.ListIndex = 0
            
            txt(17).Text = "0.00"

            txt(8).Text = 0     'promo_rate
            txt(9).Text = 0     'no_pax
            
            chkFinalDue.Value = vbUnchecked
            DTDueDate.enabled = False
            
            If gMODIFY2 Then
                Select Case Int(promo.PromoAction):
                    Case 1:
                        Call ChooseText(cmbAction, "$ - Dollar Amount")
                    Case 2:
                        Call ChooseText(cmbAction, "$ - Dollar Adjustment")
                    Case 3:
                        Call ChooseText(cmbAction, "% - Percent")
                End Select
                'If Int(promo.PromoAction) = 3 Then
                    txt(8).Text = Round(promo.PromoRate, 2)
                'Else
                '    txt(8).Text = promo.PromoRate
                'End If
                chkDep.Value = promo.Deposit
                txt(11).Text = promo.depositAmount
                chkCombine.Value = promo.Combine
                chkComm.Value = promo.commission
                txt(16).Text = promo.CommissionRate
                chkNett = promo.Nett
                txt(9).Text = promo.NumberPax
                cmbRType.ListIndex = promo.RoundingRule
                txt(17).Text = Format(promo.RoundingAmount, "##0.00")
                DTDueDate.Value = promo.FinalDueDate
                If Format(promo.FinalDueDate, "dd mmm yyyy") = "31 Dec 9999" Then
                    chkFinalDue.Value = vbUnchecked
                    DTDueDate.enabled = False
                Else
                    chkFinalDue.Value = vbChecked
                    DTDueDate.enabled = True
                End If
            End If
            
        Case 7: 'Allotment
            If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
                Call MsgBox("Allotment Section is not applicable to Special Fare promotions.", vbOKOnly, GetAppTitle)
                'pgh - Set selected tab to last active tab
                For i = 1 To tabMain.tabs.count
                    If tabMain.tabs(i).Key = "L" Then
                        tabMain.SelectedItem = tabMain.tabs(i)
                        Exit For
                    End If
                Next
                Exit Sub
            End If
        
            txt(3).Text = 0     'max_fld
            txt(4).Text = 0     'offset
            
            If gMODIFY2 Then
                'Load allotment frame
                txt(2).Text = promo.Allotment
                txt(3).Text = promo.MaxAllotment
                txt(4).Text = promo.offset
            End If
             
        Case 8: 'Comments
            If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
                Call MsgBox("Comments Section is not applicable to Special Fare promotions.", vbOKOnly, GetAppTitle)
                'pgh - Set selected tab to last active tab
                For i = 1 To tabMain.tabs.count
                    If tabMain.tabs(i).Key = "L" Then
                        tabMain.SelectedItem = tabMain.tabs(i)
                        Exit For
                    End If
                Next
                Exit Sub
            End If
            
            'Load Comments Frame
            'txtSQL$ = "SELECT package_id, pckg_description FROM package_header WHERE pckg_type = 1 ORDER BY pckg_description"
            'Call LoadBox_wText(cmbSubPckgPromo, txtSQL$, 0, "")
        
            If gMODIFY2 Then
                'Load comments frane
                'Call ChooseItem(cmbSubPckgPromo, RECSET(0)("sub_package_id_promo"))
                txt(6).Text = promo.DisplayComment
                txt(7).Text = promo.VoucherComment
                txt(18).Text = promo.InternalComment
            End If
            
        End Select
        fraMain(tabMain.SelectedItem.Index).Tag = "1"
    End If
    'pgh - Flag this customer as the last active tab.
    For i = 1 To tabMain.tabs.count
        tabMain.tabs(i).Key = ""
    Next
    tabMain.SelectedItem.Key = "L"
    fraMain(tabMain.SelectedItem.Index).ZOrder 0
    
End Sub

Private Sub tabMarket_Click()
     fraMarket(tabMarket.SelectedItem.Index).ZOrder 0
End Sub

Private Sub tabPackage_Click()
Dim i As Integer
    
    If tabPackage.SelectedItem.Index > 1 And grdPackage.Rows > grdPackage.FixedRows + 1 Then
        Call MsgBox("Package filtering is not applicable when a specific package has been selected.", vbOKOnly, GetAppTitle)
        'Set selected tab to last active tab
        For i = 1 To tabPackage.tabs.count
            If tabPackage.tabs(i).Key = "L" Then
                tabPackage.SelectedItem = tabPackage.tabs(i)
                Exit For
            End If
        Next
    Else
        'Flag this package as the last active tab.
        For i = 1 To tabPackage.tabs.count
            tabPackage.tabs(i).Key = ""
        Next
        tabPackage.SelectedItem.Key = "L"
        fraPackage(tabPackage.SelectedItem.Index).ZOrder 0
    End If
    
End Sub

Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 2
            KeyAscii = cv.UCaseAscii(KeyAscii)
        Case 8, 11, 17, 19, 20
            KeyAscii = cv.DecimalChar(KeyAscii)
        Case 3, 4, 5, 9, 14
            KeyAscii = cv.IntChar(KeyAscii)
    End Select
End Sub
