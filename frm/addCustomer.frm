VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAddCustomer 
   Caption         =   "Customer"
   ClientHeight    =   7185
   ClientLeft      =   165
   ClientTop       =   975
   ClientWidth     =   11715
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7185
   ScaleWidth      =   11715
   Begin VB.CheckBox chkExcludeFromCRM 
      Caption         =   "Exclude From CRM"
      Height          =   255
      Left            =   7440
      TabIndex        =   114
      Top             =   480
      Width           =   1935
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   25
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   3
      Top             =   480
      Width           =   4905
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   0
      Top             =   120
      Width           =   4905
   End
   Begin VB.CheckBox chkFare 
      Caption         =   "Special Fares"
      Height          =   255
      Left            =   10080
      TabIndex        =   2
      Top             =   120
      Width           =   1455
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   7440
      MaxLength       =   20
      TabIndex        =   1
      Top             =   120
      Width           =   2505
   End
   Begin VB.Frame fme 
      Caption         =   "Customer Information Details"
      Height          =   6090
      Index           =   0
      Left            =   120
      TabIndex        =   36
      Top             =   960
      Width           =   11505
      Begin VB.ComboBox cmbSubType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1320
         Width           =   4020
      End
      Begin VB.ComboBox cmbType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   4020
      End
      Begin VB.ComboBox cmbComm 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7080
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   600
         Width           =   4140
      End
      Begin VB.ComboBox cmbAgencyChain 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   600
         Width           =   4020
      End
      Begin VB.ListBox lstAreas 
         Height          =   1635
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   29
         Top             =   4320
         Width           =   4935
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Set Password and Brands"
         Height          =   495
         Index           =   5
         Left            =   5280
         TabIndex        =   30
         Top             =   5520
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.ComboBox cmbCustomerMarket 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7080
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   240
         Width           =   4140
      End
      Begin VB.ComboBox cmbCurrency 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7080
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   960
         Width           =   4140
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   9960
         TabIndex        =   31
         Top             =   4200
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   3
         Left            =   9960
         TabIndex        =   32
         Top             =   4920
         Width           =   1215
      End
      Begin VB.ComboBox cmbAgnt 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   960
         Width           =   4020
      End
      Begin VB.ComboBox cmbStat 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7080
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1320
         Width           =   4140
      End
      Begin VB.Frame fme 
         Caption         =   "Brands"
         Height          =   1095
         Index           =   11
         Left            =   5280
         TabIndex        =   58
         Top             =   4200
         Visible         =   0   'False
         Width           =   2295
         Begin VB.ListBox lstBrand 
            Height          =   735
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   225
            Width           =   2055
         End
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   255
            Left            =   120
            TabIndex        =   34
            Tag             =   "U"
            Top             =   1800
            Width           =   2055
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   9
         Left            =   360
         TabIndex        =   92
         Top             =   2160
         Width           =   9015
         Begin VB.CheckBox chkHideComm 
            Caption         =   "Hide Commission on Web Booking Screen"
            Height          =   255
            Left            =   4920
            TabIndex        =   98
            Top             =   270
            Width           =   3495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   19
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   95
            Text            =   "Invalid"
            Top             =   1320
            Visible         =   0   'False
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   24
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   93
            Top             =   240
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   18
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   94
            Top             =   600
            Width           =   2415
         End
         Begin VB.CheckBox Chk 
            Caption         =   "Check1"
            Height          =   255
            Index           =   0
            Left            =   5880
            TabIndex        =   97
            Top             =   1320
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.Label lblWebLogin 
            Caption         =   "Database Login Exists"
            ForeColor       =   &H000000C0&
            Height          =   255
            Left            =   1920
            TabIndex        =   106
            Top             =   960
            Visible         =   0   'False
            Width           =   4815
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Web Pr&ofile"
            Height          =   255
            Left            =   720
            TabIndex        =   101
            Top             =   1350
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Web Login"
            Height          =   255
            Index           =   37
            Left            =   600
            TabIndex        =   100
            Top             =   270
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Web Broadcast"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   17
            Left            =   4560
            TabIndex        =   99
            Top             =   1320
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Web Password"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   11
            Left            =   120
            TabIndex        =   96
            Top             =   630
            Width           =   1695
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   8
         Left            =   360
         TabIndex        =   89
         Top             =   2160
         Width           =   9015
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   1155
            Index           =   20
            Left            =   1320
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   90
            Top             =   240
            Width           =   6555
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Co&mments:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   16
            Left            =   240
            TabIndex        =   91
            Top             =   540
            Width           =   975
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   3
         Left            =   360
         TabIndex        =   45
         Top             =   2160
         Width           =   9015
         Begin VB.CommandButton btnThird 
            Caption         =   "..."
            Height          =   255
            Left            =   6000
            TabIndex        =   27
            Tag             =   "0"
            Top             =   720
            Width           =   495
         End
         Begin VB.ComboBox cmbThird 
            Height          =   315
            Left            =   1680
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Tag             =   "third_party_id"
            Top             =   720
            Width           =   4215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Bill To Customer:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   21
            Left            =   120
            TabIndex        =   46
            Top             =   720
            Width           =   1455
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   6
         Left            =   360
         TabIndex        =   63
         Top             =   2160
         Width           =   9015
         Begin VB.OptionButton optPay 
            Caption         =   "EFT"
            Height          =   255
            Index           =   1
            Left            =   3240
            TabIndex        =   65
            Top             =   150
            Width           =   855
         End
         Begin VB.OptionButton optPay 
            Caption         =   "Cheque"
            Height          =   255
            Index           =   0
            Left            =   1920
            TabIndex        =   64
            Top             =   150
            Width           =   1095
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   21
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   66
            Top             =   480
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   22
            Left            =   1800
            MaxLength       =   9
            TabIndex        =   67
            Top             =   840
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   23
            Left            =   1800
            MaxLength       =   32
            TabIndex        =   68
            Top             =   1200
            Width           =   4065
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Bank BSB"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   39
            Left            =   360
            TabIndex        =   71
            Top             =   480
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Bank Account No"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   38
            Left            =   120
            TabIndex        =   70
            Top             =   855
            Width           =   1575
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Bank Account Title"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   35
            Left            =   120
            TabIndex        =   69
            Top             =   1200
            Width           =   1575
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   7
         Left            =   360
         TabIndex        =   107
         Top             =   2160
         Width           =   9015
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   28
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   110
            Top             =   1080
            Width           =   5160
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   27
            Left            =   2385
            MaxLength       =   20
            TabIndex        =   109
            Top             =   720
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   26
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   108
            Top             =   360
            Width           =   2505
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&E-Mail Address:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   42
            Left            =   840
            TabIndex        =   113
            Top             =   1095
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Fax :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   41
            Left            =   600
            TabIndex        =   112
            Top             =   735
            Width           =   1575
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&Phone :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   36
            Left            =   840
            TabIndex        =   111
            Top             =   375
            Width           =   1335
         End
      End
      Begin MSComctlLib.TabStrip TabStrip 
         Height          =   2175
         Left            =   120
         TabIndex        =   28
         Top             =   1800
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   3836
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   10
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Location Address"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Postal Address"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Bill To Address"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Contact Details"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Gen. Details"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Payment Method"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Accounts Contact"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Comments"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Web Details"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab10 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Partner Program"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   4
         Left            =   360
         TabIndex        =   72
         Top             =   2160
         Width           =   9015
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   12
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   73
            Top             =   360
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   13
            Left            =   5040
            MaxLength       =   20
            TabIndex        =   74
            Top             =   360
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   14
            Left            =   2385
            MaxLength       =   20
            TabIndex        =   75
            Top             =   720
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   15
            Left            =   5040
            MaxLength       =   20
            TabIndex        =   76
            Top             =   720
            Width           =   2505
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   16
            Left            =   2400
            MaxLength       =   50
            TabIndex        =   77
            Top             =   1080
            Width           =   5160
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&Phone 1st/2nd:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   8
            Left            =   840
            TabIndex        =   80
            Top             =   375
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "FA&X/Home Phone:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   9
            Left            =   600
            TabIndex        =   79
            Top             =   735
            Width           =   1575
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&E-Mail Address:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   10
            Left            =   840
            TabIndex        =   78
            Top             =   1095
            Width           =   1335
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   5
         Left            =   360
         TabIndex        =   81
         Top             =   2160
         Width           =   9015
         Begin VB.CheckBox Chk 
            Height          =   255
            Index           =   1
            Left            =   6585
            TabIndex        =   83
            Top             =   240
            Width           =   255
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   17
            Left            =   2160
            MaxLength       =   20
            TabIndex        =   82
            Top             =   240
            Width           =   2385
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "GST/VAT Applicable"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   23
            Left            =   4680
            TabIndex        =   85
            Top             =   270
            Width           =   1695
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "ABN/VAT Number"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   18
            Left            =   360
            TabIndex        =   84
            Top             =   270
            Width           =   1455
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   10
         Left            =   360
         TabIndex        =   103
         Top             =   2160
         Width           =   9015
         Begin VB.ComboBox cmbClass 
            Height          =   315
            Left            =   2145
            Style           =   2  'Dropdown List
            TabIndex        =   104
            Tag             =   "third_party_id"
            Top             =   720
            Width           =   4215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "APT Partner Class: "
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   34
            Left            =   585
            TabIndex        =   105
            Top             =   750
            Width           =   1455
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   2
         Left            =   360
         TabIndex        =   50
         Top             =   2160
         Width           =   9015
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   7
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   19
            Top             =   150
            Width           =   6585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   8
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   20
            Top             =   440
            Width           =   6585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   10
            Left            =   2160
            MaxLength       =   30
            TabIndex        =   22
            Top             =   1015
            Width           =   3585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   11
            Left            =   7080
            MaxLength       =   10
            TabIndex        =   23
            Top             =   1015
            Width           =   1665
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   9
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   21
            Top             =   720
            Width           =   6585
         End
         Begin VB.ComboBox cmbPostState 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   6360
            TabIndex        =   25
            Top             =   1320
            Width           =   2460
         End
         Begin VB.ComboBox cmbPostCountry 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2160
            TabIndex        =   24
            Top             =   1320
            Width           =   2580
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Postal Address Line &1:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   30
            Left            =   240
            TabIndex        =   57
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Postal Address Line &2:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   29
            Left            =   240
            TabIndex        =   56
            Top             =   495
            Width           =   1815
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&City:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   25
            Left            =   1680
            TabIndex        =   55
            Top             =   1050
            Width           =   375
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&State:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   24
            Left            =   5760
            TabIndex        =   54
            Top             =   1350
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Postal Address Line &3:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   22
            Left            =   240
            TabIndex        =   53
            Top             =   765
            Width           =   1815
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&ZIP/Postcode:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   20
            Left            =   5760
            TabIndex        =   52
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&Country:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   19
            Left            =   1320
            TabIndex        =   51
            Top             =   1335
            Width           =   735
         End
      End
      Begin VB.Frame fme 
         Height          =   1680
         Index           =   1
         Left            =   360
         TabIndex        =   40
         Top             =   2160
         Width           =   9015
         Begin VB.ComboBox cmbLocCountry 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2160
            TabIndex        =   17
            Top             =   1320
            Width           =   2580
         End
         Begin VB.ComboBox cmbLocState 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   6360
            TabIndex        =   18
            Top             =   1320
            Width           =   2460
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   4
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   14
            Top             =   720
            Width           =   6585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   6
            Left            =   7080
            MaxLength       =   10
            TabIndex        =   16
            Top             =   1015
            Width           =   1665
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   5
            Left            =   2160
            MaxLength       =   30
            TabIndex        =   15
            Top             =   1015
            Width           =   3585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   3
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   13
            Top             =   440
            Width           =   6585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   2
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   12
            Top             =   150
            Width           =   6585
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&Country:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   28
            Left            =   1320
            TabIndex        =   49
            Top             =   1335
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&ZIP/Postcode:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   27
            Left            =   5760
            TabIndex        =   48
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Location Address Line &3:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   26
            Left            =   240
            TabIndex        =   47
            Top             =   765
            Width           =   1815
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&State:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   6
            Left            =   5760
            TabIndex        =   44
            Top             =   1350
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "&City:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   5
            Left            =   1680
            TabIndex        =   43
            Top             =   1050
            Width           =   375
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Location Address Line &2:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   4
            Left            =   240
            TabIndex        =   42
            Top             =   495
            Width           =   1815
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackStyle       =   0  'Transparent
            Caption         =   "Location Address Line &1:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   41
            Top             =   240
            Width           =   1935
         End
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "&A&gent Sub-Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   88
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "Customer &Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   86
         Top             =   270
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "Default Currency:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   32
         Left            =   5640
         TabIndex        =   62
         Top             =   990
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Co&mmission Type:"
         ForeColor       =   &H80000008&
         Height          =   195
         Index           =   7
         Left            =   5640
         TabIndex        =   61
         Top             =   660
         Width           =   1275
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "Sales Rep Areas:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   33
         Left            =   600
         TabIndex        =   60
         Top             =   4080
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Market:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   31
         Left            =   5640
         TabIndex        =   59
         Top             =   270
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "Agent Stat&us:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   5880
         TabIndex        =   39
         Top             =   1365
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "A&gent Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   360
         TabIndex        =   38
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackStyle       =   0  'Transparent
         Caption         =   "&Agency Chain:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   37
         Top             =   660
         Width           =   1215
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Agency Mgr:"
      Height          =   255
      Index           =   40
      Left            =   120
      TabIndex        =   102
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackStyle       =   0  'Transparent
      Caption         =   "&IATA Number:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   6240
      TabIndex        =   87
      Top             =   135
      Width           =   1095
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   11520
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   35
      Top             =   120
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As ..."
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
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu ldrmnu 
         Caption         =   "&Modify Sales Rep Areas"
         Index           =   0
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Customer Extranet"
         Index           =   1
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "Customer Extranet by &Tour Details"
         Index           =   2
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "Create Database Login"
         Enabled         =   0   'False
         Index           =   3
         Visible         =   0   'False
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "Reset Customer Password"
         Enabled         =   0   'False
         Index           =   4
         Visible         =   0   'False
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "Remove Database Login"
         Enabled         =   0   'False
         Index           =   5
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmAddCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1649 2013-08-28 Customer File email validation
' APP-4061 KT 11/07/16 - Odyssey Admin - Customers - Bank Account Name, not accepting apostrophes
Option Explicit

' Force variable declaration.
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
' pgh 1.12.2005 - The lstBrand ListBox does
' not appear to be used anymore. Delete?
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

Dim Loading As Boolean
Dim txtSQL$
Dim cmbTypeLoad As Boolean
Dim cmbSubTypeLoad As Boolean
Dim cmbAgencyChainLoad As Boolean
Dim cmbAgntLoad As Boolean
Dim cmbStatLoad As Boolean
Dim cmbCommLoad As Boolean
Dim cmbCustomerMarketLoad As Boolean
Dim cmbLocCountryLoad As Boolean
Dim cmbPostCountryLoad As Boolean
Dim cmbLocStateLoad As Boolean
Dim cmbPostStateLoad As Boolean
Dim cmbCurrencyLoad As Boolean
Dim cmbClassLoad As Boolean
Dim web_login_old As String
Dim OriginalExcludeFromCRMValue As Integer

Dim sales() As String

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    If Index = 0 Then
        gSAVEAS = False
    End If
    Call flemnu_Click(Index)
End Sub
Private Sub btnThird_Click()
Dim tmpChange As Integer

    tmpChange = gCHANGE
    gCHANGE = False
    LoadVBForm frmFindRefSel
    frmFindRefSel.optRef(1).enabled = False
    frmFindRefSel.optRef(0).Value = True
    frmFindRefSel.Show vbModal
    If gCHANGE Then
        cmbThird.AddItem frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.row * frmFindRefSel.grdRef.Cols + 1)
        cmbThird.ItemData(cmbThird.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        cmbThird.ListIndex = cmbThird.NewIndex
        Unload frmFindRefSel
        Set frmFindRefSel = Nothing
    End If
    gCHANGE = tmpChange
End Sub
Private Sub chk_Click(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub chkFare_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub chkExcludeFromCRM_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub chkHideComm_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbAgencyChain_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbAgencyChain_DropDown()
Dim prevAgencyChain As Integer
    If cmbAgencyChainLoad = False Then
        'Save value of previous entry
        prevAgencyChain = 0
        If cmbAgencyChain.ListIndex > -1 Then
            If cmbAgencyChain.ItemData(cmbAgencyChain.ListIndex) > 0 Then
                prevAgencyChain = cmbAgencyChain.ItemData(cmbAgencyChain.ListIndex)
            End If
        End If
        cmbAgencyChainLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENCY CHAIN' order by description"
        Call LoadBox_wText(cmbAgencyChain, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbAgencyChain, prevAgencyChain)
    End If
End Sub
Private Sub cmbAgencyChain_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevAgencyChain As Integer
    If cmbAgencyChainLoad = False Then
        'Save value of previous entry
        prevAgencyChain = 0
        If cmbAgencyChain.ListIndex > -1 Then
            If cmbAgencyChain.ItemData(cmbAgencyChain.ListIndex) > 0 Then
                prevAgencyChain = cmbAgencyChain.ItemData(cmbAgencyChain.ListIndex)
            End If
        End If
        cmbAgencyChainLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENCY CHAIN' order by description"
        Call LoadBox_wText(cmbAgencyChain, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbAgencyChain, prevAgencyChain)
    End If
End Sub
Private Sub cmbAgnt_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbAgnt_DropDown()
Dim prevAgnt As Integer
    If cmbAgntLoad = False Then
        'Save value of previous entry
        prevAgnt = 0
        If cmbAgnt.ListIndex > -1 Then
            If cmbAgnt.ItemData(cmbAgnt.ListIndex) > 0 Then
                prevAgnt = cmbAgnt.ItemData(cmbAgnt.ListIndex)
            End If
        End If
        cmbAgntLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT TYPE' order by description"
        Call LoadBox_wText(cmbAgnt, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbAgnt, prevAgnt)
    End If
End Sub
Private Sub cmbAgnt_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevAgnt As Integer
    If cmbAgntLoad = False Then
        'Save value of previous entry
        prevAgnt = 0
        If cmbAgnt.ListIndex > -1 Then
            If cmbAgnt.ItemData(cmbAgnt.ListIndex) > 0 Then
                prevAgnt = cmbAgnt.ItemData(cmbAgnt.ListIndex)
            End If
        End If
        cmbAgntLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT TYPE' order by description"
        Call LoadBox_wText(cmbAgnt, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbAgnt, prevAgnt)
    End If
End Sub

Private Sub cmbClass_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbClass_DropDown()
Dim prevClass As Integer
    'If cmbClassLoad = False Then
        'Save value of previous entry
        prevClass = 0
        If cmbClass.ListIndex > -1 Then
            If cmbClass.ItemData(cmbClass.ListIndex) > 0 Then
                prevClass = cmbClass.ItemData(cmbClass.ListIndex)
            End If
        End If
        cmbClassLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'PARTNER CLASS' order by description"
        Call LoadBox_wText(cmbClass, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbClass, prevClass)
    'End If
End Sub

Private Sub cmbComm_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbComm_DropDown()
Dim prevComm As Integer
    If cmbCommLoad = False Then
        'Save value of previous entry
        prevComm = 0
        If cmbComm.ListIndex > -1 Then
            If cmbComm.ItemData(cmbComm.ListIndex) > 0 Then
                prevComm = cmbComm.ItemData(cmbComm.ListIndex)
            End If
        End If
        cmbCommLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'COMMISSION TYPE' order by description"
        Call LoadBox_wText(cmbComm, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbComm, prevComm)
    End If
End Sub
Private Sub cmbComm_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevComm As Integer
    If cmbCommLoad = False Then
        'Save value of previous entry
        prevComm = 0
        If cmbComm.ListIndex > -1 Then
            If cmbComm.ItemData(cmbComm.ListIndex) > 0 Then
                prevComm = cmbComm.ItemData(cmbComm.ListIndex)
            End If
        End If
        cmbCommLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'COMMISSION TYPE' order by description"
        Call LoadBox_wText(cmbComm, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbComm, prevComm)
    End If
End Sub
Private Sub cmbCurrency_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbCurrency_DropDown()
Dim prevCurrency As Integer
    If cmbCurrencyLoad = False Then
        'Save value of previous entry
        prevCurrency = 0
        If cmbCurrency.ListIndex > -1 Then
            If cmbCurrency.ItemData(cmbCurrency.ListIndex) > 0 Then
                prevCurrency = cmbCurrency.ItemData(cmbCurrency.ListIndex)
            End If
        End If
        cmbCurrencyLoad = True
        txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM dbo.curr (nolock) ORDER by currency_code + ' - ' + description"
        Call LoadBox_wText(cmbCurrency, txtSQL, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbCurrency, prevCurrency)
    End If
End Sub
Private Sub cmbCurrency_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevCurrency As Integer
    If cmbCurrencyLoad = False Then
        'Save value of previous entry
        prevCurrency = 0
        If cmbCurrency.ListIndex > -1 Then
            If cmbCurrency.ItemData(cmbCurrency.ListIndex) > 0 Then
                prevCurrency = cmbCurrency.ItemData(cmbCurrency.ListIndex)
            End If
        End If
        cmbCurrencyLoad = True
        txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM dbo.curr (nolock) ORDER by currency_code + ' - ' + description"
        Call LoadBox_wText(cmbCurrency, txtSQL, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbCurrency, prevCurrency)
    End If
End Sub
Private Sub cmbCustomerMarket_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbCustomerMarket_DropDown()
Dim prevCustomerMarket As Integer
    If cmbCustomerMarketLoad = False Then
        'Save value of previous entry
        prevCustomerMarket = 0
        If cmbCustomerMarket.ListIndex > -1 Then
            If cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) > 0 Then
                prevCustomerMarket = cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex)
            End If
        End If
        cmbCustomerMarketLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER MARKET' order by description"
        Call LoadBox_wText(cmbCustomerMarket, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbCustomerMarket, prevCustomerMarket)
    End If
End Sub
Private Sub cmbCustomerMarket_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevCustomerMarket As Integer
    If cmbCustomerMarketLoad = False Then
        'Save value of previous entry
        prevCustomerMarket = 0
        If cmbCustomerMarket.ListIndex > -1 Then
            If cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) > 0 Then
                prevCustomerMarket = cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex)
            End If
        End If
        cmbCustomerMarketLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER MARKET' order by description"
        Call LoadBox_wText(cmbCustomerMarket, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbCustomerMarket, prevCustomerMarket)
    End If
End Sub

Private Sub cmbLocCountry_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbLocCountry_KeyPress(KeyAscii As Integer)
    If Not Loading Then
        If KeyAscii = 13 Then
            If cmbLocCountry.ListIndex >= 0 Then Exit Sub
            If Len(Trim(cmbLocCountry.Text)) <= 0 Then Exit Sub
            txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbLocCountry.Text)) & "%' ORDER by RTRIM(country_name)"
            Call LoadBox(cmbLocCountry, txtSQL$, 0)
            cmbLocState.ListIndex = -1
            cmbLocState.Text = ""
        End If
    End If
End Sub
Private Sub cmbLocCountry_LostFocus()
    If Not Loading Then
        
        If cmbLocCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbLocCountry.Text)) <= 0 Then Exit Sub
        
        txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbLocCountry.Text)) & "%' ORDER by RTRIM(country_name)"
        Call LoadBox(cmbLocCountry, txtSQL$, 0)
        
        If cmbLocCountry.ListCount > 0 Then Load_cmbLocState

'        cmbLocState.ListIndex = -1
'        cmbLocState.Text = ""
    End If
End Sub
Private Sub cmbLocState_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbLocState_KeyDown(KeyCode As Integer, Shift As Integer)
        If Trim(cmbLocCountry.Text) = "UNITED KINGDOM" And KeyCode = 46 Then cmbLocState.clear
        btnsel(0).enabled = True
End Sub

Private Sub cmbLocState_KeyPress(KeyAscii As Integer)
        If Loading Then Exit Sub
        btnsel(0).enabled = True
        If Trim(cmbLocCountry.Text) = "UNITED KINGDOM" Then cmbLocState.clear
        If cmbLocCountry.ListIndex < 0 Then Exit Sub
        If KeyAscii = 13 Then
            If cmbLocState.ListIndex >= 0 Then Exit Sub
            If Len(Trim(cmbLocState.Text)) <= 0 Then Exit Sub
            txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbLocState.Text)) & "%' ORDER BY state_name"
            Call LoadBox(cmbLocState, txtSQL$, 0)
        End If

End Sub
Private Sub cmbLocState_LostFocus()
    If Not Loading Then
        If cmbLocCountry.ListIndex < 0 Then Exit Sub
        If cmbLocState.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbLocState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbLocState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbLocState, txtSQL$, 0)
    End If
End Sub
Private Sub Load_cmbLocState()

        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & "  ORDER BY state_name"
        Call LoadBox(cmbLocState, txtSQL$, 0)

End Sub

Private Sub cmbPostCountry_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbPostCountry_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbPostCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbPostCountry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbPostCountry.Text)) & "%' ORDER by RTRIM(country_name)"
        Call LoadBox(cmbPostCountry, txtSQL$, 0)
        cmbPostState.ListIndex = -1
        cmbPostState.Text = ""
    End If
End Sub
Private Sub cmbPostCountry_LostFocus()

    If Loading Then Exit Sub
    If cmbPostCountry.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbPostCountry.Text)) <= 0 Then Exit Sub
            
    txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbPostCountry.Text)) & "%' ORDER by RTRIM(country_name)"
    Call LoadBox(cmbPostCountry, txtSQL$, 0)
    
    If cmbPostCountry.ListCount > 0 Then Load_cmbPostState
        
'    cmbPostState.ListIndex = -1
'    cmbPostState.Text = ""
End Sub
Private Sub cmbPostState_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbPostState_KeyDown(KeyCode As Integer, Shift As Integer)
    If Trim(cmbPostCountry.Text) = "UNITED KINGDOM" And KeyCode = 46 Then cmbLocState.clear
    btnsel(0).enabled = True
End Sub

Private Sub cmbPostState_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    If Trim(cmbPostCountry.Text) = "UNITED KINGDOM" Then cmbPostState.clear
    If cmbPostCountry.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbPostState.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbPostState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbPostCountry.ItemData(cmbPostCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbPostState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbPostState, txtSQL$, 0)
    End If

End Sub
Private Sub cmbPostState_LostFocus()
    If Loading Then Exit Sub
    If cmbPostCountry.ListIndex < 0 Then Exit Sub
    If cmbPostState.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbPostState.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbPostCountry.ItemData(cmbPostCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbPostState.Text)) & "%' ORDER BY state_name"
    Call LoadBox(cmbPostState, txtSQL$, 0)
End Sub

Private Sub Load_cmbPostState()

        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbPostCountry.ItemData(cmbPostCountry.ListIndex) & "  ORDER BY state_name"
        Call LoadBox(cmbPostState, txtSQL$, 0)

End Sub
Private Sub cmbStat_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbStat_DropDown()
Dim prevStat As Integer
    If cmbStatLoad = False Then
        'Save value of previous entry
        prevStat = 0
        If cmbStat.ListIndex > -1 Then
            If cmbStat.ItemData(cmbStat.ListIndex) > 0 Then
                prevStat = cmbStat.ItemData(cmbStat.ListIndex)
            End If
        End If
        cmbStatLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT STATUS' order by description"
        Call LoadBox(cmbStat, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbStat, prevStat)
    End If
End Sub
Private Sub cmbStat_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevStat As Integer
    If cmbStatLoad = False Then
        'Save value of previous entry
        prevStat = 0
        If cmbStat.ListIndex > -1 Then
            If cmbStat.ItemData(cmbStat.ListIndex) > 0 Then
                prevStat = cmbStat.ItemData(cmbStat.ListIndex)
            End If
        End If
        cmbStatLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT STATUS' order by description"
        Call LoadBox(cmbStat, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbStat, prevStat)
    End If
End Sub
Private Sub cmbSubType_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbSubType_DropDown()
Dim prevSubType As Integer
    If cmbSubTypeLoad = False Then
        'Save value of previous entry
        prevSubType = 0
        If cmbSubType.ListIndex > -1 Then
            If cmbSubType.ItemData(cmbSubType.ListIndex) > 0 Then
                prevSubType = cmbSubType.ItemData(cmbSubType.ListIndex)
            End If
        End If
        cmbSubTypeLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT SUB TYPE' order by description"
        Call LoadBox_wText(cmbSubType, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbSubType, prevSubType)
    End If
End Sub
Private Sub cmbSubType_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevSubType As Integer
    If cmbSubTypeLoad = False Then
        'Save value of previous entry
        prevSubType = 0
        If cmbSubType.ListIndex > -1 Then
            If cmbSubType.ItemData(cmbSubType.ListIndex) > 0 Then
                prevSubType = cmbSubType.ItemData(cmbSubType.ListIndex)
            End If
        End If
        cmbSubTypeLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'AGENT SUB TYPE' order by description"
        Call LoadBox_wText(cmbSubType, txtSQL$, 0, " ")
        'Reset to previous selection
        Call ChooseItem(cmbSubType, prevSubType)
    End If
End Sub
Private Sub cmbThird_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
        If gMODIFY Then
            flemnu(1).enabled = True
        End If
    End If
End Sub
Private Sub cmbType_Click()
    
    If Loading Then Exit Sub

Dim i As Integer

    'only enable save if changes made
    flemnu(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
    If cmbTypeLoad = True Then
        If cmbType.ItemData(cmbType.ListIndex) = 7 Or cmbType.ItemData(cmbType.ListIndex) = 8 Then
            '*** If Customer is Direct Day Tours (7) or Staff (8) then ensure Exclude from CRM flag is set to true.
            chkExcludeFromCRM.Value = 1
        Else
            chkExcludeFromCRM.Value = OriginalExcludeFromCRMValue
        End If
        'Direct/Staff
        If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 8 Then
            'Agency Chain
            If cmbAgencyChain.ListIndex > -1 Then cmbAgencyChain.ListIndex = 0
            If cmbType.ItemData(cmbType.ListIndex) = 1 Then
                cmbAgencyChain.enabled = True
            Else
                cmbAgencyChain.enabled = False
            End If
            
            If cmbType.ItemData(cmbType.ListIndex) = 8 Then
                If cmbAgencyChain.ListIndex > -1 Then
                    cmbAgencyChain.ListIndex = 0
                    cmbAgencyChain.clear
                    cmbAgencyChainLoad = False
                End If
            End If
            
            'Agent Type
            If cmbAgnt.ListIndex > -1 Then
                cmbAgnt.clear
                cmbAgntLoad = False
                'cmbAgnt.ListIndex = 0
            End If
            cmbAgnt.enabled = False
            'Agent Sub Type
            If cmbSubType.ListIndex > -1 Then
                cmbSubType.clear
                cmbSubTypeLoad = False
                'cmbSubType.ListIndex = 0
            End If
            cmbSubType.enabled = False
            'Commission Type
            If cmbType.ItemData(cmbType.ListIndex) = 1 Then
                If cmbComm.ListIndex > -1 Then
                    cmbComm.clear
                    cmbCommLoad = False
                    'cmbComm.ListIndex = 0
                End If
                cmbComm.enabled = False
            ElseIf cmbType.ItemData(cmbType.ListIndex) = 8 Then
                cmbComm.enabled = True
            End If
            'Agency Status
            If cmbStat.ListIndex > -1 Then
                If cmbStat.ItemData(cmbStat.ListIndex) = 4 Then 'On Credit
                    MsgBox "Agency Status cannot be On Credit.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            End If
            txtItem(1).Text = ""            'IATA #
            txtItem(1).enabled = False
            lstAreas.enabled = False
            'Chk(1).Value = 0                   'GST/VAT Applicable flag
            Chk(1).enabled = False
            chkFare.Value = 0                  'Special Fare
            chkFare.enabled = False
            txtItem(17).Text = ""           'ABN/VAT#
            txtItem(17).enabled = False
            cmbThird.enabled = False    'Billing Address
            btnThird.Tag = ""
            btnThird.enabled = False
        Else
            If cmbAgencyChain.ListIndex > -1 Then cmbAgencyChain.ListIndex = 0
            cmbAgencyChain.enabled = True
            cmbAgnt.enabled = True
            cmbSubType.enabled = True
            cmbComm.enabled = True
            txtItem(1).enabled = True
            lstAreas.enabled = True
            Chk(1).enabled = True
            chkFare.enabled = True
            txtItem(17).enabled = True
            cmbThird.enabled = True
            btnThird.enabled = True
        End If
    End If
    btnsel(0).enabled = True

End Sub

Private Sub cmbType_DropDown()
Dim prevType As Integer
    If cmbTypeLoad = False Then
        'Save value of previous entry
        prevType = 0
        If cmbType.ListIndex > -1 Then
            If cmbType.ItemData(cmbType.ListIndex) > 0 Then
                prevType = cmbType.ItemData(cmbType.ListIndex)
            End If
        End If
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER' order by description"
        Call LoadBox(cmbType, txtSQL$, 0)
        cmbTypeLoad = True
        If prevType = 0 Then
            'Default to Travel Agent entry
           Call ChooseItem(cmbType, 2)
        Else
           'Reset to previous selection
            Call ChooseItem(cmbType, prevType)
        End If
    End If
End Sub
Private Sub cmbType_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevType As Integer
    If cmbTypeLoad = False Then
        'Save value of previous entry
        prevType = 0
        If cmbType.ListIndex > -1 Then
            If cmbType.ItemData(cmbType.ListIndex) > 0 Then
                prevType = cmbType.ItemData(cmbType.ListIndex)
            End If
        End If
        cmbTypeLoad = True
        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER' order by description"
        Call LoadBox(cmbType, txtSQL$, 0)
        If prevType = 0 Then
            'Default to Travel Agent entry
            Call ChooseItem(cmbType, 2)
        Else
            'Reset to previous selection
            Call ChooseItem(cmbType, prevType)
        End If
    End If
End Sub
Private Sub cmdCheck_Click()
Dim i As Integer
'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    Select Case cmdCheck.Caption
    Case "Check All"
        For i = 0 To lstBrand.ListCount - 1
            lstBrand.Selected(i) = True
        Next i
        cmdCheck.Caption = "Uncheck All"
    Case "Uncheck All"
        For i = 0 To lstBrand.ListCount - 1
            lstBrand.Selected(i) = False
        Next i
        cmdCheck.Caption = "Check All"
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom$
Dim rval&
Dim vcomma As String
Dim loc_state_id As Integer
Dim loc_country_id As Integer
Dim post_state_id As Integer
Dim post_country_id
Dim customer_code As Integer
Dim agency_code As Integer
Dim agency_subtype_code As Integer
Dim agency_chain_code As Integer
Dim agency_status_code As Integer
Dim commission_code As Integer
'Dim broadcast As Integer
Dim gst_vat_applicable As Integer
Dim third_party_id As Long
'KC Mod 2325, 10 April 2007
'Overflow error, change from int to long
Dim customer_id As Long
Dim currency_code As String
Dim market_code As Integer
Dim specialfare As Integer
Dim paymentMethod As String
Dim hidecomm As Integer
Dim partner_class As Integer
Dim rc As Long
Dim ExcludeFromCRM As Integer
Dim sMessage As String

Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    gCHANGE = False
    
    Select Case Index
    Case 0:  'save
        
        'Validate name is entered
        If Len(Trim(txtItem(0).Text)) <= 0 Then
            MsgBox "Enter a NAME before Saving.", vbExclamation, GetAppTitle
            txtItem(0).SetFocus
            Exit Sub
        End If
        
        'Validate customer type is entered
        If Trim(cmbType.Text) = "" Then
            MsgBox "Select a Customer Type before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If

        If cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 8 Then
            If cmbType.ItemData(cmbType.ListIndex) = 1 Then
                If cmbAgencyChain.Text <> "Direct" Then
                    MsgBox "Agency Chain must be Direct for this customer type.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            Else
                'Validate agency chain is not entered
                If Trim(cmbAgencyChain.Text) <> "" Then
                    MsgBox "Agency Chain must be blank.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            End If
            'Validate agency type is not entered
            If Trim(cmbAgnt.Text) <> "" Then
                MsgBox "Agency Type must be blank.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            'Validate agency sub-type is not entered
            If Trim(cmbSubType.Text) <> "" Then
                MsgBox "Agency Sub-Type must be blank.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            'Validate commission (for direct)
            If cmbType.ItemData(cmbType.ListIndex) = 1 Then
                If Trim(cmbComm.Text) <> "" Then
                    MsgBox "Commission must be blank.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            'Validate commission (for staff)
            ElseIf cmbType.ItemData(cmbType.ListIndex) = 8 Then
                If Trim(cmbComm.Text) = "" Then
                    MsgBox "Commission must be selected.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            End If
            'Validate agency status is not on credit
            If cmbStat.ListIndex > -1 Then
                If cmbStat.ItemData(cmbStat.ListIndex) = 4 Then 'On Credit
                    MsgBox "Agency Status cannot be On Credit.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            End If
        End If

        'Validation for non-direct/staff customer types
        If cmbType.ItemData(cmbType.ListIndex) <> 1 And cmbType.ItemData(cmbType.ListIndex) <> 8 Then
            'Validate agency chain is entered
            If Trim(cmbAgencyChain.Text) = "" Then
                MsgBox "Select an Agency Chain before Saving.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            'Validate agency type is entered
            If Trim(cmbAgnt.Text) = "" Then
                MsgBox "Select an Agency Type before Saving.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            'Validate agency sub-type is entered
            If Trim(cmbSubType.Text) = "" Then
                MsgBox "Select an Agency Sub-Type before Saving.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Validate agency status is entered
        If Trim(cmbStat.Text) = "" Then
            MsgBox "Select a Status before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If

        'Validate customer market is entered
        If Trim(cmbCustomerMarket.Text) = "" Then
            MsgBox "Select a Customer Market before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If

        'Validate currency is entered
        If Trim(cmbCurrency.Text) = "" Then
            MsgBox "Select a Currency before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If

        'Validate location address is entered
        If Trim(txtItem(2).Text) = "" And Trim(txtItem(3).Text) = "" Then
            MsgBox "Enter a LOCATION ADDRESS before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        
        'Validate location city is entered
        If Trim(txtItem(5).Text) = "" Then
            MsgBox "Enter a LOCATION city before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        
        'Validate location state is entered - KT - Feature #1620
        If cmbLocState.ListCount > 0 Then
            If Trim(cmbLocState.Text) = "" Then
                MsgBox "A valid LOCATION State must be selected before Saving.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
        
         'Validate Postal state is entered - KT - Feature #1620
        If cmbPostState.ListCount > 0 Then
            If Trim(cmbPostState.Text) = "" Then
                MsgBox "A valid POSTAL State must be selected before Saving.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Validate country is entered
        If cmbLocCountry.ListIndex < 0 Then
            MsgBox "Enter a location country before saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        
        'Validate phone number is entered
        If Trim(txtItem(12)) = "" Then
            MsgBox "Enter a phone number before saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        
        ' Feature #1620 KT - Validate Contact email address
        If Len(Trim$(txtItem(16))) > 0 Then
            If ValidateEmailAddress(txtItem(16), sMessage) = False Then
                Call MsgBox("Contact Email Address Error - " & sMessage, vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        ' Feature #1620 KT - Validate Accounts email address
         If Len(Trim$(txtItem(28))) > 0 Then
            If ValidateEmailAddress(txtItem(28), sMessage) = False Then
                Call MsgBox("Account Contact Email Address Error - " & sMessage, vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        'Check bank details
        If optPay(1).Value = True Then
            If Trim(txtItem(21).Text) = "" Or Not IsNumeric(txtItem(21).Text) Then
                Call MsgBox("Bank BSB must be numeric", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Trim(txtItem(22).Text) = "" Then
                Call MsgBox("Bank Account No must be entered", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Trim(txtItem(23).Text) = "" Then
                Call MsgBox("Bank Account Title must be entered", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        'Reset web_login and web password to blank when doing a Save As...
        If gSAVEAS = True Then
            txtItem(24).Text = ""
            txtItem(18).Text = ""
        End If
        
        'Validate Web Login
        If txtItem(24).Text <> "" Then
            If gMODIFY Then
                txtSQL$ = "SELECT isnull(count(customer_id), 0) as recCount FROM dbo.customer (nolock) WHERE customer_id <> " & Me.Tag & " AND web_login = '" & FixQuote(Trim(txtItem(24).Text)) & "'"
            Else
                txtSQL$ = "SELECT isnull(count(customer_id), 0) as recCount FROM dbo.customer (nolock) WHERE web_login = '" & FixQuote(Trim(txtItem(24).Text)) & "'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
                If CInt(RECSET(0)("recCount")) > 0 Then
                    Call MsgBox("Web Login must be changed. Another customer already contains this value.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
            'Validate password
            If Not ValidatePassword("", Trim(txtItem(18).Text), "") Then Exit Sub
        End If
        
        'Save location state
        If cmbLocState.ListIndex > -1 Then
            loc_state_id = Format(cmbLocState.ItemData(cmbLocState.ListIndex))
        Else
            loc_state_id = Format(0)
        End If
        
        'Save location country
        If cmbLocCountry.ListIndex > -1 Then
            loc_country_id = Format(cmbLocCountry.ItemData(cmbLocCountry.ListIndex))
        Else
            loc_country_id = Format(0)
        End If
                
        'Save postal state
        If cmbPostState.ListIndex > -1 Then
            post_state_id = Format(cmbPostState.ItemData(cmbPostState.ListIndex))
        Else
            post_state_id = Format(0)
        End If
        
        'Save postal country
        If cmbPostCountry.ListIndex > -1 Then
            post_country_id = Format(cmbPostCountry.ItemData(cmbPostCountry.ListIndex))
        Else
            post_country_id = Format(0)
        End If
                
        'Save customer code
        If cmbType.ListIndex > -1 Then
            customer_code = Format(cmbType.ItemData(cmbType.ListIndex))
        Else
            customer_code = Format(0)
        End If
        
        'Save agency chain code
        If cmbAgencyChain.ListIndex > -1 Then
            agency_chain_code = Format(cmbAgencyChain.ItemData(cmbAgencyChain.ListIndex))
        Else
            agency_chain_code = Format(0)
        End If
        
        'Save agency code
        If cmbAgnt.ListIndex > -1 Then
            agency_code = Format(cmbAgnt.ItemData(cmbAgnt.ListIndex))
        Else
            agency_code = Format(0)
        End If
        
        'Save agency subtype code
        If cmbSubType.ListIndex > -1 Then
            agency_subtype_code = Format(cmbSubType.ItemData(cmbSubType.ListIndex))
        Else
            agency_subtype_code = Format(0)
        End If
        
        'Save agency status code
        If cmbStat.ListIndex > -1 Then
            agency_status_code = Format(cmbStat.ItemData(cmbStat.ListIndex))
        Else
            agency_status_code = Format(0)
        End If
        
        'Save commission code
        If cmbComm.ListIndex > -1 Then
            commission_code = Format(cmbComm.ItemData(cmbComm.ListIndex))
        Else
            commission_code = Format(0)
        End If
        
        'Save customer market code
        If cmbCustomerMarket.ListIndex > -1 Then
            market_code = Format(cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex))
        Else
            market_code = Format(0)
        End If
        
        'Save default selling currency code
        If Trim(cmbCurrency.Text) = "" Then
            currency_code = ""
        ElseIf Len(Trim(cmbCurrency.Text)) = 3 Then
            currency_code = Trim(cmbCurrency.Text)
        Else
            currency_code = mId(cmbCurrency.List(cmbCurrency.ListIndex), 1, InStr(1, cmbCurrency.List(cmbCurrency.ListIndex), "-") - 2)
        End If

        'Save broadcast
        'broadcast = Chk(0).Value
        
        'Save gst/vat applicable flag
        gst_vat_applicable = Chk(1).Value
        
        'Save special fare
        specialfare = chkFare.Value
        
        ExcludeFromCRM = chkExcludeFromCRM.Value
        
        'Save hide reservation commission
        hidecomm = chkHideComm.Value
        
        'Save third party id
        If cmbThird.ListIndex > -1 Then
            third_party_id = Format(cmbThird.ItemData(cmbThird.ListIndex))
        Else
            third_party_id = Format(0)
        End If
        
        'Save Location Addresss into Postal Address if Postal Address is blank
        If Trim(txtItem(7).Text) = "" Then
            txtItem(7).Text = txtItem(2).Text   'Line1
            txtItem(8).Text = txtItem(3).Text   'Line2
            txtItem(9).Text = txtItem(4).Text   'Line3
            txtItem(11).Text = txtItem(6).Text  'Zip
        End If
        If Trim(txtItem(10).Text) = "" Then
            txtItem(10).Text = txtItem(5).Text  'City
        End If
        If post_country_id = 0 Then
            post_country_id = loc_country_id
        End If
        If post_state_id = 0 Then
            post_state_id = loc_state_id
        End If
        
        'Save postal state
        If vb6IsNull(post_country_id) Or post_country_id <= 0 Then
            If cmbPostState.ListIndex > -1 Then
                post_state_id = Format(cmbPostState.ItemData(cmbPostState.ListIndex))
            Else
                post_state_id = Format(0)
            End If
        End If
        
        'Save postal country
        If vb6IsNull(post_country_id) Or post_country_id <= 0 Then
            If cmbPostCountry.ListIndex > -1 Then
                post_country_id = Format(cmbPostCountry.ItemData(cmbPostCountry.ListIndex))
            Else
                post_country_id = Format(0)
            End If
        End If
        
        'Save Payment Method
        If optPay(0).Value = True Then
            paymentMethod = "C"
        Else
            paymentMethod = "E"
        End If
        
        'pgh 2.12.2005 mod1587
        'Save Partner Program Class
        If cmbClass.ListIndex > -1 Then
            partner_class = Format(cmbClass.ItemData(cmbClass.ListIndex))
        Else
            partner_class = Format(0)
        End If
        
        'Save Contact Details into Accounts Contact if the accounts fields are blank
        If Not gMODIFY Then
            If Trim(txtItem(26).Text) = "" Then
                txtItem(26).Text = txtItem(12).Text 'Phone
            End If
            If Trim(txtItem(27).Text) = "" Then
                txtItem(27).Text = txtItem(14).Text 'Fax
            End If
            If Trim(txtItem(28).Text) = "" Then
                txtItem(28).Text = txtItem(16).Text 'email
            End If
        End If
        
        'Update current customer
        ' APP-4061 KT 11/07/16 - Odyssey Admin - Customers - Bank Account Name, not accepting apostrophes
        If gMODIFY Then
            '***build transaction
            txtSQL$ = "UPDATE dbo.customer SET name = '" & FixQuote(Trim(txtItem(0).Text)) & "', agency_chain_code = " & agency_chain_code & ", IATA_number = '" & FixQuote(Trim(txtItem(1).Text)) & "', address_1 = '" & FixQuote(Trim(txtItem(2).Text)) & "', address_2 = '" & FixQuote(Trim(txtItem(3).Text)) & "', address_3 = '" & FixQuote(Trim(txtItem(4).Text)) & "', city = '" & FixQuote(Trim(txtItem(5).Text)) & "', state_id = " & loc_state_id & ", zip = '" & FixQuote(Trim(txtItem(6).Text)) & "', country_id = " & loc_country_id & ", phone_1 = '" & FixQuote(Trim(txtItem(12).Text)) & "', phone_2 = '" & FixQuote(Trim(txtItem(13).Text)) & "', fax = '" & FixQuote(Trim(txtItem(14).Text)) & "', home_phone = '" & FixQuote(Trim(txtItem(15).Text)) & "', e_mail = '" & FixQuote(Trim(txtItem(16).Text)) & "', comment = '" & FixQuote(Trim(txtItem(20).Text)) & "', "
            txtSQL$ = txtSQL$ & "web_passwd = EncryptByPassPhrase('" & gEncryptionPhrase1 & "', '" & FixQuote(Trim(txtItem(18).Text)) & "'), web_login = '" & FixQuote(Trim(txtItem(24).Text)) & "', agency_manager = '" & FixQuote(Trim(txtItem(25).Text)) & "', abn_vat = '" & FixQuote(Trim(txtItem(17).Text)) & "', post_address_1 = '" & FixQuote(Trim(txtItem(7).Text)) & "', post_address_2 = '" & FixQuote(Trim(txtItem(8).Text)) & "', post_address_3 = '" & FixQuote(Trim(txtItem(9).Text)) & "', post_city = '" & FixQuote(Trim(txtItem(10).Text)) & "',"
            txtSQL$ = txtSQL$ & "post_state_id = " & post_state_id & ", post_zip = '" & FixQuote(Trim(txtItem(11).Text)) & "', post_country_id = " & post_country_id & ", customer_code = " & customer_code & ", agency_code = " & agency_code & ", agency_subtype_code = " & agency_subtype_code & ", agency_status_code = " & agency_status_code & ", commission_code = " & commission_code & ", gst_vat_applicable = " & gst_vat_applicable & ", third_party_id = " & third_party_id & ","
            txtSQL$ = txtSQL$ & "market_code = " & market_code & ", currency_code = '" & currency_code & "', "
            txtSQL$ = txtSQL$ & "paymethod = '" & paymentMethod & "', bankbsb = '" & Trim(txtItem(21).Text) & "', bankacctnum = '" & Trim(txtItem(22).Text) & "', bankaccttitle = '" & FixQuote(Trim(txtItem(23).Text)) & "', special_fare = " & specialfare & ", hide_res_comm = " & hidecomm & ", "
            txtSQL$ = txtSQL$ & "modified_id = '" & FixQuote(gUSRID) & "', modified_date = GETDATE(), partner_class_apt = " & partner_class & ","
            txtSQL$ = txtSQL$ & "account_phone = '" & FixQuote(Trim(txtItem(26).Text)) & "', account_fax = '" & FixQuote(Trim(txtItem(27).Text)) & "', account_email = '" & FixQuote(Trim(txtItem(28).Text)) & "', exclude_from_CRM = " & ExcludeFromCRM
            txtSQL$ = txtSQL$ & " WHERE customer_id = " & Me.Tag
            
            'If customer name has changed
            If FixQuote(Trim(txtItem(0).Tag)) <> FixQuote(Trim(txtItem(0).Text)) Then
                txtSQL$ = txtSQL$ & "; exec dbo.usp_customer_name_update " & Me.Tag
            End If
        Else    'Add new customer to database
            'Retrieve next available customer#
            ' APP-4061 KT 11/07/16 - Odyssey Admin - Customers - Bank Account Name, not accepting apostrophes
            rval& = GetId("CUSTOMER")
            If rval& Then
                Me.Tag = rval&
                customer_id = Me.Tag
                txtSQL$ = "INSERT INTO dbo.customer (name, agency_chain_code, IATA_number, address_1, address_2, address_3, city, state_id, zip, country_id, phone_1, phone_2, fax, home_phone, e_mail, comment, web_passwd, web_login, agency_manager, abn_vat, post_address_1, post_address_2, post_address_3, post_city, post_state_id, post_zip, post_country_id, customer_code, agency_code, agency_subtype_code, agency_status_code, commission_code, gst_vat_applicable, third_party_id, customer_id, creator_id, market_code, currency_code, paymethod, bankbsb, bankacctnum, bankaccttitle, special_fare, hide_res_comm, partner_class_apt, creation_date, modified_id, modified_date, account_phone, account_fax, account_email, exclude_from_CRM) "
                txtSQL$ = txtSQL$ & "VALUES ('" & FixQuote(Trim(txtItem(0).Text)) & "', " & agency_chain_code & ", '" & FixQuote(Trim(txtItem(1).Text)) & "', '" & FixQuote(Trim(txtItem(2).Text)) & "', '" & FixQuote(Trim(txtItem(3).Text)) & "', '" & FixQuote(Trim(txtItem(4).Text)) & "', '" & FixQuote(Trim(txtItem(5).Text)) & "', " & loc_state_id & ", '" & FixQuote(Trim(txtItem(6).Text)) & "', " & loc_country_id & ", '" & FixQuote(Trim(txtItem(12).Text)) & "', '" & FixQuote(Trim(txtItem(13).Text)) & "', '" & FixQuote(Trim(txtItem(14).Text)) & "', '" & FixQuote(Trim(txtItem(15).Text)) & "', '" & FixQuote(Trim(txtItem(16).Text)) & "', '" & FixQuote(Trim(txtItem(20).Text)) & "',"
                txtSQL$ = txtSQL$ & " EncryptByPassPhrase('" & gEncryptionPhrase1 & "', '" & FixQuote(Trim(txtItem(18).Text)) & "'), '" & FixQuote(Trim(txtItem(24).Text)) & "', '" & FixQuote(Trim(txtItem(25).Text)) & "', '" & FixQuote(Trim(txtItem(17).Text)) & "', '" & FixQuote(Trim(txtItem(7).Text)) & "', '" & FixQuote(Trim(txtItem(8).Text)) & "', '" & FixQuote(Trim(txtItem(9).Text)) & "', '" & FixQuote(Trim(txtItem(10).Text)) & "', " & post_state_id & ", '" & FixQuote(Trim(txtItem(11).Text)) & "', " & post_country_id & ", " & customer_code & ", " & agency_code & ", " & agency_subtype_code & ", " & agency_status_code & ", " & commission_code & ", " & gst_vat_applicable & ", " & third_party_id & ", " & customer_id & ", '" & FixQuote(gUSRID) & "', " & market_code & ", '" & currency_code & "', '" & paymentMethod & "', '" & Trim(txtItem(21).Text) & "', '" & Trim(txtItem(22).Text) & "', '" & FixQuote(Trim(txtItem(23).Text)) & "', " & specialfare & ", " & hidecomm & ", "
                txtSQL$ = txtSQL$ & " " & partner_class & ", GETDATE(), '" & FixQuote(gUSRID) & "', GETDATE(), '" & FixQuote(Trim(txtItem(26).Text)) & "', '" & FixQuote(Trim(txtItem(27).Text)) & "', '" & FixQuote(Trim(txtItem(28).Text)) & "', " & ExcludeFromCRM & ")"
            Else
                Call MsgBox("Unable to assign an ID.  Your data has NOT been Saved.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
       
        'Save Sales Rep Areas for this customer(if applicable)
        If lstAreas.Visible = True Then
            txtSQL$ = txtSQL$ & "; DELETE FROM dbo.customer_areas WHERE customer_id = " & Val(Me.Tag) & " AND company_code = " & gCoID & " AND office_id = " & gOffID
            For i = 0 To lstAreas.ListCount - 1
                If lstAreas.Selected(i) = True Then
                    txtSQL$ = txtSQL$ & "; INSERT INTO dbo.customer_areas (company_code, office_id, customer_id, area_id) "
                    txtSQL$ = txtSQL$ & "VALUES (" & gCoID & ", " & gOffID & ", " & Val(Me.Tag) & ", " & lstAreas.ItemData(i) & ")"
                End If
            Next i
        End If
        
        '*** Place Customer on the queue to synch data with Salesforce.  This will upload the customer data into the Salesforce database.
        If (cmbType.ItemData(cmbType.ListIndex) = 1 Or cmbType.ItemData(cmbType.ListIndex) = 8) Then
            '*** Direct customer or Staff (Person Account in Salesforce)
            txtSQL$ = txtSQL$ & "; exec dbo.[usp_crm_add_item_to_SFQueue] 'PersonAccount', " & Val(Me.Tag)
        Else
            '*** Retail customer (Business Account in Salesforce)
            txtSQL$ = txtSQL$ & "; exec dbo.[usp_crm_add_item_to_SFQueue] 'BusinessAccount', " & Val(Me.Tag)
        End If
        
        'execute transaction
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
            'Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            gCHANGE = True
        End If
        
        '=== ste: execute sub-transaction
        '=== the customers 'e_mail' and 'market_code' must be saved to any trip_headers associated with this customer
        '=== (this will only be the case where customer is modified, not where added)
        If gMODIFY Then
        
            Dim txtSQL2$
            txtSQL2$ = "UPDATE dbo.trip_header "
            txtSQL2$ = txtSQL2$ & " SET market_code = " & market_code & ""
            txtSQL2$ = txtSQL2$ & " WHERE customer_id = " & Val(Me.Tag)

            If ATTEMPT(0, TRANSACTION, txtSQL2$, False) >= 0 And rval& >= 0 Then
                gCHANGE = True
            Else
                gCHANGE = False
            End If
        End If
        
        If gCHANGE = True Then
            sMessage = "Your data has been successfully Saved."
        Else
            sMessage = "ERROR:  Your data has not saved successfully."
        End If
        Call MsgBox(sMessage, vbExclamation, GetAppTitle)

    Case 1:   'save as
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Name:"
            .BoxDataType = ibxText
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If rcom$ <> "" Then
                'set field value
                txtItem(0).Text = rcom$
                gMODIFY = False
                gSAVEAS = True
                Call flemnu_Click(0)   'save option

            End If
        End If
    End Select
    Me.Hide
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim rcds&

    If Loading Then
        If gMODIFY Then
            flemnu(1).enabled = True
            'NB - If a new field is inserted into this statement it must go into the correct position in the list
            'ie. textbox with index 10 must be the 10th field in the select statement
            'Also, text box entries are placed first within the statement (before 'payment' in this case)
            txtSQL$ = "SELECT name, IATA_number, address_1, address_2, address_3, city, zip, post_address_1, post_address_2, post_address_3, post_city, post_zip, phone_1, phone_2, fax, home_phone, e_mail, abn_vat, convert(varchar(20), DecryptByPassPhrase('" & gEncryptionPhrase1 & "', web_passwd)) as web_passwd, profile, comment, bankbsb, bankacctnum, bankaccttitle, web_login, agency_manager, account_phone, account_fax, account_email, "
            txtSQL$ = txtSQL$ & "paymethod, state_id, state, country_id, country , post_state_id, post_state, post_country_id, post_country, customer_code, customer_code_desc, agency_code, agency_code_desc, agency_status_code, agency_status_code_desc, agency_chain_code, agency_chain_code_desc, agency_subtype_code, agency_subtype_code_desc, commission_code, commission_code_desc, market_code, market_code_desc, currency_code, gst_vat_applicable, third_party_id, thirdpartyname = case when third_party_id > 0 then '(' + rtrim(convert(varchar(6), third_party_id)) + ') ' + thirdpartyname else '' end, special_fare, hide_res_comm, partner_class_apt, partner_class_desc, exclude_from_CRM "
            txtSQL$ = txtSQL$ & "FROM dbo.customer_view (nolock) WHERE customer_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'Store original customer name
                txtItem(0).Tag = FixQuote(Trim(RECSET(0)("name")))
                'store original web_login
                web_login_old = Trim(RECSET(0)("web_login"))
                For i = 0 To 28
                    If i <> 19 Then
                        If vb6IsNull(RECSET(0).fields(i).Value) Then
                            txtItem(i).Text = ""
                        Else
                            txtItem(i).Text = RECSET(0).fields(i).Value
                        End If
                    End If
                Next i
                If RECSET(0)("paymethod") = "C" Then
                    optPay(0).Value = True
                    optPay(1).Value = False
                    txtItem(21).enabled = False
                    txtItem(22).enabled = False
                    txtItem(23).enabled = False
                Else
                    optPay(0).Value = False
                    optPay(1).Value = True
                    txtItem(21).enabled = True
                    txtItem(22).enabled = True
                    txtItem(23).enabled = True
                End If

                If Not vb6IsNull(RECSET(0)("customer_code")) And RECSET(0)("customer_code") <> 0 Then
                    cmbType.AddItem RECSET(0)("customer_code_desc")
                    cmbType.ItemData(cmbType.NewIndex) = RECSET(0)("customer_code")
                    cmbType.ListIndex = cmbType.NewIndex
                    'Call ChooseItem(cmbType, RECSET(0)("customer_code"))
                End If
                If Not vb6IsNull(RECSET(0)("agency_chain_code")) And RECSET(0)("agency_chain_code") <> 0 Then
                    cmbAgencyChain.AddItem RECSET(0)("agency_chain_code_desc")
                    cmbAgencyChain.ItemData(cmbAgencyChain.NewIndex) = RECSET(0)("agency_chain_code")
                    cmbAgencyChain.ListIndex = cmbAgencyChain.NewIndex
                    'Call ChooseItem(cmbAgencyChain, RECSET(0)("agency_chain_code"))
                End If
                If Not vb6IsNull(RECSET(0)("agency_code")) And RECSET(0)("agency_code") <> 0 Then
                    cmbAgnt.AddItem RECSET(0)("agency_code_desc")
                    cmbAgnt.ItemData(cmbAgnt.NewIndex) = RECSET(0)("agency_code")
                    cmbAgnt.ListIndex = cmbAgnt.NewIndex
                    'Call ChooseItem(cmbAgnt, RECSET(0)("agency_code"))
                End If
                If Not vb6IsNull(RECSET(0)("agency_subtype_code")) And RECSET(0)("agency_subtype_code") <> 0 Then
                    cmbSubType.AddItem RECSET(0)("agency_subtype_code_desc")
                    cmbSubType.ItemData(cmbSubType.NewIndex) = RECSET(0)("agency_subtype_code")
                    cmbSubType.ListIndex = cmbSubType.NewIndex
                    'Call ChooseItem(cmbSubType, RECSET(0)("agency_subtype_code"))
                End If
                If Not vb6IsNull(RECSET(0)("agency_status_code")) And RECSET(0)("agency_status_code") <> 0 Then
                    cmbStat.AddItem RECSET(0)("agency_status_code_desc")
                    cmbStat.ItemData(cmbStat.NewIndex) = RECSET(0)("agency_status_code")
                    cmbStat.ListIndex = cmbStat.NewIndex
                    'Call ChooseItem(cmbStat, RECSET(0)("agency_status_code"))
                End If
                If Not vb6IsNull(RECSET(0)("commission_code")) And RECSET(0)("commission_code") <> 0 Then
                    cmbComm.AddItem RECSET(0)("commission_code_desc")
                    cmbComm.ItemData(cmbComm.NewIndex) = RECSET(0)("commission_code")
                    cmbComm.ListIndex = cmbComm.NewIndex
                    'Call ChooseItem(cmbComm, RECSET(0)("commission_code"))
                End If
                If Not vb6IsNull(RECSET(0)("market_code")) And RECSET(0)("market_code") <> 0 Then
                    cmbCustomerMarket.AddItem RECSET(0)("market_code_desc")
                    cmbCustomerMarket.ItemData(cmbCustomerMarket.NewIndex) = RECSET(0)("market_code")
                    cmbCustomerMarket.ListIndex = cmbCustomerMarket.NewIndex
                    'Call ChooseItem(cmbCustomerMarket, RECSET(0)("market_code"))
                End If
                If Not vb6IsNull(RECSET(0)("currency_code")) And RECSET(0)("currency_code") <> "" Then
                    cmbCurrency.AddItem RECSET(0)("currency_code")
                    'cmbCurrency.ItemData(cmbCurrency.NewIndex) = RECSET(0)("currency_code")
                    cmbCurrency.ListIndex = 0
                    'Call ChooseText_wDash(cmbCurrency, RECSET(0)("currency_code"))
                End If
                If Not vb6IsNull(RECSET(0)("country_id")) And RECSET(0)("country_id") <> 0 Then
                    cmbLocCountry.AddItem RECSET(0)("country")
                    cmbLocCountry.ItemData(cmbLocCountry.NewIndex) = RECSET(0)("country_id")
                    cmbLocCountry.ListIndex = cmbLocCountry.NewIndex
                    'Call ChooseItem(cmbLocCountry, RECSET(0)("country_id"))
                End If
                If Not vb6IsNull(RECSET(0)("post_country_id")) And RECSET(0)("post_country_id") <> 0 Then
                    cmbPostCountry.AddItem RECSET(0)("post_country")
                    cmbPostCountry.ItemData(cmbPostCountry.NewIndex) = RECSET(0)("post_country_id")
                    cmbPostCountry.ListIndex = cmbPostCountry.NewIndex
                    'Call ChooseItem(cmbPostCountry, RECSET(0)("post_country_id"))
                End If
                If Not vb6IsNull(RECSET(0)("state_id")) And RECSET(0)("state_id") <> 0 Then
                    cmbLocState.AddItem RECSET(0)("state")
                    cmbLocState.ItemData(cmbLocState.NewIndex) = RECSET(0)("state_id")
                    cmbLocState.ListIndex = cmbLocState.NewIndex
                    'Call ChooseItem(cmbLocstate, RECSET(0)("state_id"))
                End If
                If Not vb6IsNull(RECSET(0)("post_state_id")) And RECSET(0)("post_state_id") <> 0 Then
                    cmbPostState.AddItem RECSET(0)("post_state")
                    cmbPostState.ItemData(cmbPostState.NewIndex) = RECSET(0)("post_state_id")
                    cmbPostState.ListIndex = cmbPostState.NewIndex
                    'Call ChooseItem(cmbPostState, RECSET(0)("post_state_id"))
                End If
                If Not vb6IsNull(RECSET(0)("partner_class_apt")) And RECSET(0)("partner_class_apt") <> 0 Then
                    cmbClass.AddItem RECSET(0)("partner_class_desc")
                    cmbClass.ItemData(cmbClass.NewIndex) = RECSET(0)("partner_class_apt")
                    cmbClass.ListIndex = cmbClass.NewIndex
                End If
                'If Not vb6IsNull(RECSET(0)("currency_code")) Then
                '    Call ChooseText_wDash(cmbCurrency, RECSET(0)("currency_code"))
                'Else
                '    cmbCurrency.ListIndex = 0
                'End If
'                If vb6IsNull(RECSET(0)("broadcast")) Then
'                    Chk(0).Value = 0
'                Else
'                    Chk(0).Value = RECSET(0)("broadcast")
'                End If
                If vb6IsNull(RECSET(0)("gst_vat_applicable")) Then
                    Chk(1).Value = 0
                Else
                    Chk(1).Value = RECSET(0)("gst_vat_applicable")
                End If
                If Not vb6IsNull(RECSET(0)("third_party_id")) Then
                    btnThird.Tag = RECSET(0)("third_party_id")
                    'pgh mod2487 Add empty selection to remove a third party.
                    cmbThird.AddItem ""
                    cmbThird.ItemData(cmbThird.NewIndex) = 0
                    
                    If RECSET(0)("third_party_id") > 0 Then
                        cmbThird.AddItem RECSET(0)("thirdpartyname")
                        cmbThird.ItemData(cmbThird.NewIndex) = btnThird.Tag
                        cmbThird.ListIndex = cmbThird.NewIndex
                    End If
                End If
                If vb6IsNull(RECSET(0)("special_fare")) Then
                    chkFare.Value = 0
                Else
                    chkFare.Value = RECSET(0)("special_fare")
                End If
                If vb6IsNull(RECSET(0)("hide_res_comm")) Then
                    chkHideComm.Value = 0
                Else
                    chkHideComm.Value = RECSET(0)("hide_res_comm")
                End If
                If Not vb6IsNull(RECSET(0)("customer_code")) And RECSET(0)("customer_code") <> 0 Then
                    If RECSET(0)("customer_code") = 8 Then
                        cmbAgencyChain.enabled = False
                        cmbAgnt.enabled = False
                        cmbSubType.enabled = False
                    End If
                End If
                                
                'Select applicable brands in the list
                'txtSQL$ = "SELECT brand_id, brand_name FROM customer_login_brand_view WHERE customer_id = " & Me.Tag
                'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                '    Do Until RECSET(0).EOF
                '        For i = 0 To lstBrand.ListCount - 1
                '            If lstBrand.ItemData(i) = RECSET(0)("brand_id") Then
                '                lstBrand.Selected(i) = True
                '                Exit For
                '            End If
                '        Next i
                '        RECSET(0).MoveNext
                '    Loop
                'End If
                
                lblWebLogin.Visible = False
                lblWebLogin.Caption = ""
                If CInt(RECSET(0)("customer_code")) <> 1 And CInt(RECSET(0)("customer_code")) <> 8 Then
                    lblWebLogin.Visible = True
                    lblWebLogin.Caption = "Customer Login has NOT been setup."
                    If Trim(RECSET(0)("web_login")) <> "" And Trim(RECSET(0)("web_passwd")) <> "" Then
                        txtSQL$ = "select * from dbo.cust_extranet (nolock) where customer_id = " & Me.Tag & " and active = 1"
                        rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                        If rcds& > 0 Then
                            txtSQL$ = "select * from dbo.cust_tour_currency (nolock) where customer_id = " & Me.Tag
                            rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                            If rcds& > 0 Then
                                lblWebLogin.Caption = "Customer Login has been setup."
                            End If
                        End If
                    End If
                End If
                
                'exclude_from_CRM
                 If vb6IsNull(RECSET(0)("exclude_from_CRM")) Then
                    chkExcludeFromCRM.Value = 0
                Else
                    chkExcludeFromCRM.Value = RECSET(0)("exclude_from_CRM")
                End If
                OriginalExcludeFromCRMValue = chkExcludeFromCRM.Value
           End If
        End If

        Loading = False     'form is loaded and now ready to display
    End If

End Sub

Private Sub Form_Load()
Dim i As Integer
       
    Loading = True

    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
    btnsel(0).enabled = False
    
    'setup tab strip control
    fme(1).enabled = True
    fme(1).Visible = True
    For i = 2 To TabStrip.Tabs.count
        fme(i).enabled = False
        fme(i).Visible = False
    Next i
    fme(1).ZOrder 0
    
    'Hide sales rep areas
    lbl(33).Visible = False
    lstAreas.Visible = False
    
    cmbTypeLoad = False
    cmbSubTypeLoad = False
    cmbAgencyChainLoad = False
    cmbAgntLoad = False
    cmbStatLoad = False
    cmbCommLoad = False
    cmbCustomerMarketLoad = False
    cmbLocCountryLoad = False
    cmbPostCountryLoad = False
    cmbLocStateLoad = False
    cmbPostStateLoad = False
    cmbCurrencyLoad = False
    cmbClassLoad = False
    
    optPay(0).Value = True
    txtItem(19).enabled = False
    Chk(0).enabled = False
    txtItem(21).enabled = False
    txtItem(22).enabled = False
    txtItem(23).enabled = False

    lblWebLogin.Caption = ""

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim i As Integer
Dim rc As Integer
Dim rcds&

    If Val(Me.Tag) <= 0 Then
        Call MsgBox("Customer must be saved first!", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If Index = 0 Then
        If lstAreas.Visible = False Then
            'Display sales rep areas
            lbl(33).Visible = True
            lstAreas.Visible = True
            
            
            '=== ste: F1525. For aus (1), show list including NZ(7)
            '=== otherwise list only this office id
            If (gOffID = 1) Then
                txtSQL$ = "SELECT area_id, area_name FROM dbo.area (nolock) WHERE company_code = " & gCoID & " AND office_id in (1,7)ORDER BY area_name"
            Else
                txtSQL$ = "SELECT area_id, area_name FROM dbo.area (nolock) WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " ORDER BY area_name"
            End If
            
            'load sales rep areas
            If gMODIFY Then
                txtSQL$ = txtSQL & ";SELECT area_id FROM dbo.customer_areas_view (nolock) WHERE customer_id = " & Me.Tag & " AND company_code = " & gCoID & " AND office_id = " & gOffID
            End If
            'Load list box with all available areas
            Call LoadBox(lstAreas, txtSQL, 0)
            
            'If this customer is assigned to areas then select them
            If gMODIFY Then
                Set RECSET(4) = RECSET(4).NextRecordset
                Do While Not RECSET(4).EOF
                    For i = 0 To lstAreas.ListCount - 1
                        If lstAreas.ItemData(i) = RECSET(4)("area_id") Then
                            lstAreas.Selected(i) = True
                            Exit For
                        End If
                    Next i
                    RECSET(4).MoveNext
                Loop
            End If
        End If
    ElseIf Index = 1 Then
    
        load frmCustExtranet
        frmCustExtranet.txtName.Tag = Me.Tag
        RunMenuOption (268)
        frmCustExtranet.Show vbModal
        
        lblWebLogin.Visible = False
        lblWebLogin.Caption = ""
        
        If CInt(cmbType.ItemData(cmbType.ListIndex)) <> 1 And CInt(cmbType.ItemData(cmbType.ListIndex)) <> 8 Then
            lblWebLogin.Visible = True
            lblWebLogin.Caption = "Customer Login has NOT been setup."
            If Trim(txtItem(24).Text) <> "" And Trim(txtItem(18).Text) <> "" Then
                txtSQL$ = "select * from dbo.cust_extranet (nolock) where customer_id = " & Me.Tag & " and active = 1"
                rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                If rcds& > 0 Then
                    txtSQL$ = "select * from dbo.cust_tour_currency (nolock) where customer_id = " & Me.Tag
                    rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                    If rcds& > 0 Then
                        lblWebLogin.Caption = "Customer Login has been setup."
                    End If
                End If
            End If
        End If
        
    ElseIf Index = 2 Then
    
        load frmCustExtranetTour
        frmCustExtranetTour.lbl1.Tag = Me.Tag
        frmCustExtranetTour.Show vbModal
        
        lblWebLogin.Visible = False
        lblWebLogin.Caption = ""
        
        If CInt(cmbType.ItemData(cmbType.ListIndex)) <> 1 And CInt(cmbType.ItemData(cmbType.ListIndex)) <> 8 Then
            lblWebLogin.Visible = True
            lblWebLogin.Caption = "Customer Login has NOT been setup."
            If Trim(txtItem(24).Text) <> "" And Trim(txtItem(18).Text) <> "" Then
                txtSQL$ = "select * from dbo.cust_extranet (nolock) where customer_id = " & Me.Tag & " and active = 1"
                rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                If rcds& > 0 Then
                    txtSQL$ = "select * from dbo.cust_tour_currency (nolock) where customer_id = " & Me.Tag
                    rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                    If rcds& > 0 Then
                        lblWebLogin.Caption = "Customer Login has been setup."
                    End If
                End If
            End If
        End If
        
    ElseIf Index = 3 Then   'Create Database Login
    
    '***This option has been disabled
    
    ElseIf Index = 4 Then   'Reset Password in Database

    '***This option has been disabled

    ElseIf Index = 5 Then   'Remove database login

    '***This option has been disabled

    End If
End Sub
Private Sub lstAreas_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub lstBrand_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub optPay_Click(Index As Integer)
    'only enable save if changes made
    If Loading Then Exit Sub
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If Index = 0 Then
        txtItem(21).Text = ""
        txtItem(22).Text = ""
        txtItem(23).Text = ""
        txtItem(21).enabled = False
        txtItem(22).enabled = False
        txtItem(23).enabled = False
    Else
        txtItem(21).enabled = True
        txtItem(22).enabled = True
        txtItem(23).enabled = True
    End If
End Sub
Private Sub tabStrip_Click()
    Dim x As Integer

    fme(TabStrip.SelectedItem.Index).ZOrder 0
    For x = 1 To TabStrip.Tabs.count
        If x = TabStrip.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    ' Feature #1620 KT - No longer validating phone numbers because of SalesForce, comment out code
    Select Case Index
'        '12 - 1st Phone
'        '13 - 2nd Phone
'        '14 - Fax Number
'        '15 - Home Phone
'        '26 - Account Phone
'        '27 - Account Fax
'        Case 12, 13, 14, 15, 26, 27
'            'Allow these keys...
'            'KeyAscii Values :
'            '8 - Backspace
'            '9 - Tab
'            '32 - Space
'            '43 - Plus Sign
'            '48...57 - Numerics(0...9)
'            If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 32 Or KeyAscii = 43 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
'                KeyAscii = KeyAscii
'            Else
'                KeyAscii = 0
'            End If
        Case 5, 6, 10, 11
            KeyAscii = cv.UCaseAscii(KeyAscii)
    End Select
End Sub


' dc-mod #1649
Private Function ValidateEmailAddress(sEmailAddress As String, sError As String) As Boolean

    ' Feature #1620 KT
    ' Validation rules for Email Address

    'Include one and only one ‘@’ character
    'There must be a minimum 1 character in front of the ‘@’
    'There must be a minimum 1 fullstop after the ‘@’
    'There must be a minimum 1 character between the’@’ and the fullstop.
    'No spaces, commas, semicolons, or colons should be allowed

    Dim i       As Integer
    Dim iCount  As Integer
    Dim iCount1 As Integer
    
    ValidateEmailAddress = True
    sError = ""
    
    iCount = 0
    iCount1 = 0
    
    For i = 1 To Len(sEmailAddress)
        If mId(sEmailAddress, i, 1) = "@" Then iCount = iCount + 1
        If iCount > 1 Then
            sError = "More than one @ in address"
            Exit For
        End If
    Next
    
    If iCount = 0 Then
        sError = "Must contain at least one @ sign"
    Else
        'There must be a minimum 1 character in front of the ‘@’
        iCount = InStr(1, sEmailAddress, "@")
        If iCount < 2 Then
            sError = "There must be a minimum 1 character in front of the @ sign"
        End If
        
        'There must be a minimum 1 fullstop after the ‘@’
        If InStr(iCount, sEmailAddress, ".") = 0 Then
            sError = "There must be a minimum 1 fullstop after the @ sign"
        End If
        
        'There must be a minimum 1 character between the’@’ and the fullstop.
         For i = iCount To Len(sEmailAddress)
            If mId(sEmailAddress, i, 1) = "." Then
                If iCount1 = 1 Then
                    sError = "There must be a minimum 1 character between the @ sign and the fullstop"
                    Exit For
                End If
            End If
            iCount1 = iCount1 + 1
        Next
        
        'No spaces, commas, semicolons, or colons should be allowed
        If InStr(Trim(sEmailAddress), " ") > 0 Then
            sError = "Contains spaces"
        End If
    
       If InStr(sEmailAddress, ",") > 0 Then
           sError = "Contains comma"
       End If

        If InStr(sEmailAddress, ":") > 0 Then
            sError = "Contains colon"
        End If
    
        If InStr(sEmailAddress, ";") > 0 Then
            sError = "Contains semicolon"
        End If
    End If
    
    If Not VerifyEmail(sEmailAddress) Then
        sError = "Contains invalid format"
    End If
    
    If Trim(sError) <> "" Then ValidateEmailAddress = False

End Function
Public Function VerifyEmail(email As String) As Boolean
    Dim objRE
    Set objRE = New RegExp
    
    With objRE
        .Pattern = "^[a-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[a-z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$"
        .IgnoreCase = True
        .Global = True
    End With
    
    VerifyEmail = objRE.Test(email)
End Function
' end
