VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmAddPromotion 
   Caption         =   "Promotion / Special Fare"
   ClientHeight    =   8745
   ClientLeft      =   945
   ClientTop       =   1095
   ClientWidth     =   10980
   LinkTopic       =   "Form1"
   ScaleHeight     =   8745
   ScaleWidth      =   10980
   Begin VB.Frame fraMain 
      Caption         =   "Consumer Web Details"
      Height          =   3195
      Index           =   10
      Left            =   360
      TabIndex        =   173
      Top             =   4680
      Width           =   10185
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   23
         Left            =   2385
         TabIndex        =   176
         Text            =   "0"
         Top             =   720
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   22
         Left            =   2385
         MaxLength       =   25
         TabIndex        =   175
         Top             =   330
         Width           =   6615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tier Level:"
         Height          =   255
         Index           =   24
         Left            =   1320
         TabIndex        =   177
         Top             =   750
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Short Description:"
         Height          =   255
         Index           =   21
         Left            =   945
         TabIndex        =   174
         Top             =   390
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      Caption         =   "Promotion Details "
      Height          =   3195
      Index           =   6
      Left            =   360
      TabIndex        =   151
      Top             =   4680
      Width           =   10185
      Begin VB.ComboBox cmbPercentInclusions 
         Height          =   315
         Left            =   1665
         Style           =   2  'Dropdown List
         TabIndex        =   183
         Top             =   1080
         Width           =   3240
      End
      Begin VB.ComboBox cmbPromotionType 
         Height          =   315
         Left            =   6240
         Style           =   2  'Dropdown List
         TabIndex        =   181
         Top             =   2160
         Width           =   3855
      End
      Begin VB.ComboBox cmbPromotionCategory 
         Height          =   315
         Left            =   6240
         Style           =   2  'Dropdown List
         TabIndex        =   180
         Top             =   1845
         Width           =   3855
      End
      Begin VB.CheckBox chkMinorPromotion 
         Caption         =   "Minor Promotion"
         Height          =   255
         Left            =   225
         TabIndex        =   164
         Top             =   2490
         Width           =   1575
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   17
         Left            =   8010
         TabIndex        =   163
         Top             =   690
         Width           =   1095
      End
      Begin VB.TextBox Txt 
         Enabled         =   0   'False
         Height          =   285
         Index           =   16
         Left            =   3585
         MaxLength       =   5
         TabIndex        =   162
         Text            =   "0"
         Top             =   1845
         Width           =   735
      End
      Begin VB.CheckBox chkComm 
         Caption         =   "Use package/contract commission?"
         Height          =   195
         Left            =   225
         TabIndex        =   161
         Top             =   1890
         Value           =   1  'Checked
         Width           =   3015
      End
      Begin VB.ComboBox cmbRType 
         Height          =   315
         Left            =   1665
         Style           =   2  'Dropdown List
         TabIndex        =   160
         Top             =   690
         Width           =   3255
      End
      Begin VB.CheckBox chkNett 
         Caption         =   "Display as Nett?"
         Height          =   195
         Left            =   225
         TabIndex        =   159
         Top             =   1560
         Width           =   2415
      End
      Begin VB.ComboBox cmbAction 
         Height          =   315
         Left            =   1065
         Style           =   2  'Dropdown List
         TabIndex        =   158
         Top             =   330
         Width           =   3855
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   8
         Left            =   7650
         MaxLength       =   10
         TabIndex        =   157
         Top             =   330
         Width           =   1455
      End
      Begin VB.TextBox Txt 
         Enabled         =   0   'False
         Height          =   285
         Index           =   9
         Left            =   8490
         TabIndex        =   156
         Top             =   1365
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CheckBox chkDep 
         Caption         =   "Require Deposit?"
         Enabled         =   0   'False
         Height          =   195
         Left            =   6240
         TabIndex        =   155
         Top             =   2520
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CheckBox chkCombine 
         Caption         =   "Can be combined with Past Passenger Discounts?"
         Height          =   195
         Left            =   225
         TabIndex        =   154
         Top             =   1560
         Value           =   1  'Checked
         Width           =   4095
      End
      Begin VB.CheckBox chkSpecialComm 
         Caption         =   "Assign special commission on promotion"
         Height          =   255
         Left            =   225
         TabIndex        =   153
         Top             =   2160
         Width           =   3255
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   21
         Left            =   3585
         MaxLength       =   5
         TabIndex        =   152
         Text            =   "0"
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label lbl 
         Caption         =   "Percent Inclusions:"
         Height          =   375
         Index           =   18
         Left            =   210
         TabIndex        =   184
         Top             =   1110
         Width           =   1470
      End
      Begin VB.Label lblPromotionType 
         Alignment       =   1  'Right Justify
         Caption         =   "Promo Classification:"
         Height          =   255
         Left            =   4560
         TabIndex        =   179
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label lblPromotionCategory 
         Alignment       =   1  'Right Justify
         Caption         =   "Promo Category:"
         Height          =   255
         Left            =   4920
         TabIndex        =   178
         Top             =   1890
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "eg. 0,  0.10, 0.50, 1.0, 100.00"
         Height          =   255
         Index           =   37
         Left            =   6930
         TabIndex        =   172
         Top             =   1020
         Width           =   2175
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Round Amt:"
         Height          =   255
         Index           =   36
         Left            =   6930
         TabIndex        =   171
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Rate Per Person :"
         Height          =   255
         Index           =   35
         Left            =   6210
         TabIndex        =   170
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "%"
         Height          =   255
         Index           =   34
         Left            =   4425
         TabIndex        =   169
         Top             =   1890
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "No. of Passengers:"
         Height          =   255
         Index           =   28
         Left            =   6930
         TabIndex        =   168
         Top             =   1380
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Rounding Rule:"
         Height          =   255
         Index           =   15
         Left            =   105
         TabIndex        =   167
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Action:"
         Height          =   255
         Index           =   8
         Left            =   225
         TabIndex        =   166
         Top             =   390
         Width           =   495
      End
      Begin VB.Label lbl 
         Caption         =   "%"
         Height          =   255
         Index           =   7
         Left            =   4425
         TabIndex        =   165
         Top             =   2160
         Width           =   255
      End
   End
   Begin VB.Frame fraAffiliate 
      Caption         =   "Affiliate"
      Height          =   735
      Left            =   7200
      TabIndex        =   149
      Top             =   120
      Width           =   3495
      Begin VB.ComboBox cmbAffiliate 
         Height          =   315
         ItemData        =   "frmAddPromotion.frx":0000
         Left            =   120
         List            =   "frmAddPromotion.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   150
         Top             =   270
         Width           =   3255
      End
   End
   Begin VB.CheckBox chkFinalDue 
      Height          =   255
      Left            =   240
      TabIndex        =   147
      Top             =   8280
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Frame fraMain 
      Caption         =   "Payment Rules"
      Height          =   3195
      Index           =   9
      Left            =   360
      TabIndex        =   124
      Top             =   4680
      Width           =   10180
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
         Left            =   5520
         TabIndex        =   138
         Top             =   2520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   79429635
         CurrentDate     =   2958465
      End
      Begin VB.TextBox TextDueDateDays 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   1
         EndProperty
         Height          =   375
         Left            =   7080
         TabIndex        =   137
         Text            =   "0"
         Top             =   2520
         Width           =   495
      End
      Begin VB.TextBox txtFirstDepositAmount 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   1
         EndProperty
         Height          =   285
         Left            =   3240
         MaxLength       =   8
         TabIndex        =   135
         Text            =   "0"
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtFirstDepositDueXdaysAfterBooking 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   1
         EndProperty
         Height          =   285
         Left            =   3240
         TabIndex        =   134
         Text            =   "0"
         Top             =   720
         Width           =   615
      End
      Begin VB.TextBox txtSecondDepositAmount 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   1
         EndProperty
         Height          =   285
         Left            =   3240
         TabIndex        =   133
         Text            =   "0"
         Top             =   1200
         Width           =   615
      End
      Begin VB.CheckBox CheckFirstDeposit 
         Height          =   195
         Left            =   120
         TabIndex        =   132
         Top             =   240
         Width           =   255
      End
      Begin VB.CheckBox CheckSecondDeposit 
         Height          =   255
         Left            =   120
         TabIndex        =   131
         Top             =   1200
         Width           =   255
      End
      Begin VB.CheckBox CheckFinalDeposit 
         Height          =   255
         Left            =   120
         TabIndex        =   130
         Top             =   2520
         Width           =   375
      End
      Begin VB.CheckBox CheckFirstDepositOverride 
         Height          =   195
         Left            =   120
         TabIndex        =   129
         Top             =   720
         Width           =   255
      End
      Begin VB.ComboBox ComboFirstDepositAmount 
         Height          =   315
         Left            =   3960
         TabIndex        =   128
         Text            =   "ComboFirstDepositAmount"
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox ComboSecondDepositAmount 
         Height          =   315
         Left            =   3960
         TabIndex        =   127
         Text            =   "ComboSecondDepositAmount"
         Top             =   1200
         Width           =   1695
      End
      Begin VB.ComboBox ComboSecondDepositDueReason 
         Height          =   315
         Left            =   3240
         TabIndex        =   126
         Text            =   "ComboSecondDepositDueReason"
         Top             =   2040
         Width           =   1935
      End
      Begin VB.ComboBox ComboFinalDueDateType 
         Height          =   315
         Left            =   3240
         TabIndex        =   125
         Text            =   "ComboFinalDueDateType"
         Top             =   2520
         Width           =   2175
      End
      Begin MSComCtl2.DTPicker DTSecondDeposit 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   3
         EndProperty
         Height          =   375
         Left            =   3240
         TabIndex        =   136
         Top             =   1560
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   79429635
         CurrentDate     =   2958465
      End
      Begin VB.Label Label2 
         Caption         =   "Final Due Date:"
         Height          =   255
         Left            =   960
         TabIndex        =   146
         Top             =   2520
         Width           =   1335
      End
      Begin MSForms.Label Label3 
         Height          =   255
         Left            =   7560
         TabIndex        =   145
         Top             =   2640
         Width           =   495
         Caption         =   "days"
         Size            =   "873;450"
         FontHeight      =   165
         FontCharSet     =   0
         FontPitchAndFamily=   2
      End
      Begin VB.Label Label4 
         Caption         =   "First Depost Due Date Override"
         Height          =   255
         Left            =   960
         TabIndex        =   144
         Top             =   720
         Width           =   2295
      End
      Begin VB.Label Label5 
         Caption         =   "days after booking"
         Height          =   255
         Left            =   3960
         TabIndex        =   143
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "Second Deposit Amount :        $"
         Height          =   255
         Left            =   960
         TabIndex        =   142
         Top             =   1200
         Width           =   2295
      End
      Begin VB.Label Label9 
         Caption         =   "Second Deposit Due Date:"
         Height          =   255
         Left            =   960
         TabIndex        =   141
         Top             =   1680
         Width           =   2055
      End
      Begin VB.Label Label10 
         Caption         =   "Second Deposit For:"
         Height          =   255
         Left            =   960
         TabIndex        =   140
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label Label11 
         Caption         =   "First Deposit Amount :              $"
         Height          =   255
         Left            =   960
         TabIndex        =   139
         Top             =   240
         Width           =   2295
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000010&
         X1              =   10080
         X2              =   120
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Line Line5 
         BorderColor     =   &H80000010&
         X1              =   120
         X2              =   10080
         Y1              =   2400
         Y2              =   2400
      End
      Begin VB.Line Line6 
         BorderColor     =   &H80000010&
         X1              =   120
         X2              =   10080
         Y1              =   600
         Y2              =   600
      End
   End
   Begin VB.Frame fraRevenueAll 
      Caption         =   "Revenue Allocation"
      Height          =   975
      Left            =   2600
      TabIndex        =   117
      Top             =   3120
      Width           =   1700
      Begin VB.OptionButton optRevenueAll 
         Caption         =   "Other"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   119
         Top             =   360
         Width           =   735
      End
      Begin VB.OptionButton optRevenueAll 
         Caption         =   "Air"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   118
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.TextBox txtPromo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   116
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame fmeURL 
      Caption         =   "Display on these Trade sites :"
      Height          =   1095
      Left            =   7920
      TabIndex        =   113
      Top             =   1920
      Width           =   2775
      Begin VB.ListBox lstURL 
         Height          =   735
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   114
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.TextBox Txt 
      Height          =   285
      Index           =   10
      Left            =   2640
      MaxLength       =   100
      TabIndex        =   3
      Top             =   2160
      Width           =   5055
   End
   Begin VB.Frame fraSaleType 
      Caption         =   "Applicable for the following sites :"
      Height          =   975
      Left            =   4440
      TabIndex        =   35
      Top             =   3120
      Width           =   6255
      Begin VB.CheckBox ChkSale 
         Caption         =   "Ext. Web (LMS)"
         Height          =   255
         Index           =   6
         Left            =   4320
         TabIndex        =   182
         Top             =   600
         Width           =   1575
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Early Payment Discount"
         Height          =   255
         Index           =   5
         Left            =   2880
         TabIndex        =   148
         Top             =   240
         Width           =   2295
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Int. Web (LMS)"
         Height          =   255
         Index           =   4
         Left            =   1440
         TabIndex        =   123
         Top             =   600
         Width           =   1455
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "External Web"
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   120
         Top             =   600
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Internal Sale"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   38
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Travel Trade"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   37
         Top             =   240
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Internal Web"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   36
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.Frame fraPromoStatus 
      Caption         =   "Promotion Status"
      Height          =   975
      Left            =   240
      TabIndex        =   39
      Top             =   3120
      Width           =   1935
      Begin VB.OptionButton optPromoStatus 
         Caption         =   "Closed"
         Height          =   255
         Index           =   1
         Left            =   960
         TabIndex        =   41
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton optPromoStatus 
         Caption         =   "Open"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   40
         Top             =   360
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   510
      Left            =   0
      ScaleHeight     =   510
      ScaleWidth      =   10980
      TabIndex        =   8
      Top             =   8235
      Width           =   10980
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
   Begin VB.TextBox Txt 
      Height          =   645
      Index           =   1
      Left            =   2640
      MaxLength       =   100
      TabIndex        =   2
      Top             =   1200
      Width           =   8055
   End
   Begin VB.ComboBox cmbPromo 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   3255
   End
   Begin VB.TextBox Txt 
      Height          =   285
      Index           =   0
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   0
      Top             =   480
      Width           =   3615
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Contract/Supplier"
      Height          =   3195
      Index           =   5
      Left            =   360
      TabIndex        =   30
      Top             =   4680
      Width           =   10185
      Begin VB.Frame fraContract 
         Caption         =   "Contract"
         Height          =   1635
         Left            =   0
         TabIndex        =   102
         Top             =   0
         Width           =   10185
         Begin VB.TextBox Txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   12
            Left            =   1665
            TabIndex        =   107
            Top             =   285
            Width           =   495
         End
         Begin VB.TextBox Txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   13
            Left            =   2175
            TabIndex        =   106
            Top             =   285
            Width           =   4935
         End
         Begin VB.CommandButton cmdConType 
            Caption         =   "..."
            Height          =   255
            Left            =   7215
            TabIndex        =   105
            Top             =   285
            Width           =   375
         End
         Begin VB.ComboBox cmbContType 
            Height          =   315
            Left            =   1665
            Style           =   2  'Dropdown List
            TabIndex        =   104
            Top             =   645
            Width           =   4335
         End
         Begin VB.ComboBox cmbMiscType 
            Height          =   315
            Left            =   1665
            Style           =   2  'Dropdown List
            TabIndex        =   103
            Top             =   1005
            Width           =   4335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract ID/Name:"
            Height          =   255
            Index           =   16
            Left            =   135
            TabIndex        =   110
            Top             =   285
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contract Type:"
            Height          =   255
            Index           =   32
            Left            =   375
            TabIndex        =   109
            Top             =   645
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Misc Type:"
            Height          =   255
            Index           =   3
            Left            =   615
            TabIndex        =   108
            Top             =   1005
            Width           =   975
         End
      End
      Begin VB.Frame fraSupplier 
         Caption         =   "Supplier"
         Height          =   1515
         Left            =   0
         TabIndex        =   97
         Top             =   1680
         Width           =   10185
         Begin VB.CommandButton cmdSup 
            Caption         =   "..."
            Height          =   255
            Index           =   1
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   99
            Top             =   450
            Width           =   375
         End
         Begin VB.TextBox Txt 
            Enabled         =   0   'False
            Height          =   285
            Index           =   15
            Left            =   1680
            TabIndex        =   98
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
            TabIndex        =   101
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
            TabIndex        =   100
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
      TabIndex        =   23
      Top             =   4680
      Width           =   10185
      Begin VB.TextBox Txt 
         Height          =   780
         Index           =   7
         Left            =   1800
         MaxLength       =   250
         TabIndex        =   25
         Top             =   1432
         Width           =   7965
      End
      Begin VB.TextBox Txt 
         Height          =   780
         Index           =   18
         Left            =   1800
         MaxLength       =   254
         TabIndex        =   26
         Top             =   2265
         Width           =   7965
      End
      Begin VB.ComboBox cmbSubPckgPromo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1800
         TabIndex        =   31
         Text            =   "cmbSubPckgPromo"
         Top             =   240
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox Txt 
         Height          =   780
         Index           =   6
         Left            =   1800
         MaxLength       =   250
         TabIndex        =   24
         Top             =   600
         Width           =   7965
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Voucher Description:"
         Height          =   375
         Index           =   11
         Left            =   120
         TabIndex        =   28
         Top             =   1425
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Invoice Description :"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   27
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Internal Res. Description:"
         Height          =   555
         Index           =   39
         Left            =   120
         TabIndex        =   44
         Top             =   2265
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Package ID:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   29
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
      TabIndex        =   14
      Top             =   4680
      Width           =   10185
      Begin VB.OptionButton optInv 
         Caption         =   "Allotment"
         Height          =   375
         Index           =   2
         Left            =   5040
         TabIndex        =   18
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optInv 
         Caption         =   "On Request"
         Height          =   375
         Index           =   1
         Left            =   3360
         TabIndex        =   17
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optInv 
         Caption         =   "Freesale"
         Height          =   375
         Index           =   0
         Left            =   1800
         TabIndex        =   16
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   4
         Left            =   4440
         TabIndex        =   34
         Top             =   1800
         Width           =   735
      End
      Begin VB.CommandButton cmdAllot 
         Caption         =   "Go To Inventory"
         Height          =   285
         Left            =   5040
         TabIndex        =   32
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   3
         Left            =   1920
         TabIndex        =   21
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox Txt 
         Height          =   285
         Index           =   2
         Left            =   1920
         MaxLength       =   20
         TabIndex        =   19
         Top             =   960
         Width           =   3015
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "No. of days(+/-) offset to Pre-Cursor Tour Departure Date:"
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   1800
         Width           =   4215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Maximum Allotment:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   22
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Allotment ID:"
         Height          =   255
         Index           =   22
         Left            =   600
         TabIndex        =   20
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
      Top             =   4680
      Width           =   10185
      Begin MSFlexGridLib.MSFlexGrid grdDates 
         Height          =   2685
         Left            =   60
         TabIndex        =   45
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
         TabIndex        =   96
         Top             =   60
         Width           =   885
      End
      Begin VB.CommandButton cmdDates 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8130
         TabIndex        =   95
         Top             =   60
         Width           =   885
      End
      Begin VB.CommandButton cmdDates 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   7050
         TabIndex        =   46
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
      Top             =   4680
      Width           =   10185
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   71
         Top             =   420
         Width           =   9945
         Begin VB.CommandButton cmdPackage 
            Caption         =   "Add"
            Height          =   315
            Index           =   0
            Left            =   7920
            TabIndex        =   89
            Top             =   0
            Width           =   885
         End
         Begin VB.CommandButton cmdPackage 
            Caption         =   "Delete"
            Height          =   315
            Index           =   1
            Left            =   9045
            TabIndex        =   88
            Top             =   0
            Width           =   885
         End
         Begin VB.ComboBox cmbPackage 
            Height          =   315
            Left            =   30
            TabIndex        =   72
            Text            =   "cmbPackage"
            Top             =   0
            Width           =   7710
         End
         Begin MSFlexGridLib.MSFlexGrid grdPackage 
            Height          =   2220
            Left            =   0
            TabIndex        =   90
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
         TabIndex        =   67
         Top             =   0
         Width           =   10140
         _ExtentX        =   17886
         _ExtentY        =   5556
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   7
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
            BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Cabin Category"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   6
         Left            =   90
         TabIndex        =   68
         Top             =   405
         Width           =   9945
         Begin VB.TextBox Txt 
            Height          =   315
            Index           =   14
            Left            =   4470
            TabIndex        =   86
            Top             =   765
            Width           =   615
         End
         Begin VB.ComboBox cmbTourLen 
            Height          =   315
            Left            =   1590
            Style           =   2  'Dropdown List
            TabIndex        =   70
            Top             =   765
            Width           =   2775
         End
         Begin VB.TextBox Txt 
            Height          =   315
            Index           =   5
            Left            =   5190
            TabIndex        =   69
            Top             =   765
            Width           =   615
         End
         Begin VB.Label lbl 
            Caption         =   "Min:"
            Height          =   225
            Index           =   6
            Left            =   4470
            TabIndex        =   87
            Top             =   480
            Width           =   435
         End
         Begin VB.Label lbl 
            Caption         =   "Max:"
            Height          =   225
            Index           =   9
            Left            =   5190
            TabIndex        =   85
            Top             =   480
            Width           =   435
         End
         Begin VB.Label lbl 
            Caption         =   "Tour Length:"
            Height          =   225
            Index           =   4
            Left            =   1590
            TabIndex        =   84
            Top             =   480
            Width           =   1035
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   5
         Left            =   90
         TabIndex        =   76
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstTourClass 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   77
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   74
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstPackageType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   79
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   75
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstTourMarket 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   78
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   73
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstBrand 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   80
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraPackage 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   7
         Left            =   90
         TabIndex        =   121
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCabinCategory 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   122
            Top             =   15
            Width           =   9885
         End
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Customer Details"
      Height          =   3195
      Index           =   3
      Left            =   360
      TabIndex        =   13
      Top             =   4680
      Width           =   10185
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   6
         Left            =   90
         TabIndex        =   60
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgentSubType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   65
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   5
         Left            =   90
         TabIndex        =   59
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgentType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   64
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   58
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstAgencyChain 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   63
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   61
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCustomerMarket 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   66
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   57
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCustomerType 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   62
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraCustomer 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   55
         Top             =   405
         Width           =   9945
         Begin VB.CommandButton cmdCustomer 
            Caption         =   "Delete"
            Height          =   315
            Index           =   1
            Left            =   9045
            TabIndex        =   82
            Top             =   15
            Width           =   885
         End
         Begin VB.CommandButton cmdCustomer 
            Caption         =   "Add"
            Height          =   315
            Index           =   0
            Left            =   7920
            TabIndex        =   56
            Top             =   15
            Width           =   885
         End
         Begin MSFlexGridLib.MSFlexGrid grdCustomer 
            Height          =   2220
            Left            =   0
            TabIndex        =   81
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
         TabIndex        =   53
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
         TabIndex        =   54
         Top             =   2100
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BorderStyle     =   0  'None
      Caption         =   "Market Details"
      Height          =   3195
      Index           =   2
      Left            =   360
      TabIndex        =   15
      Top             =   4680
      Width           =   10185
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   2
         Left            =   90
         TabIndex        =   49
         Top             =   405
         Width           =   9945
         Begin VB.ComboBox cmbCurrency 
            Height          =   315
            Left            =   2115
            TabIndex        =   93
            Text            =   "Combo1"
            Top             =   900
            Width           =   3360
         End
         Begin VB.ListBox lstCurrency 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   52
            Top             =   15
            Width           =   9885
         End
         Begin VB.Label lbl 
            Caption         =   "Sale Currency:"
            Height          =   360
            Index           =   12
            Left            =   2115
            TabIndex        =   94
            Top             =   585
            Width           =   3375
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   1
         Left            =   90
         TabIndex        =   48
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstCompany 
            Columns         =   2
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   83
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   4
         Left            =   90
         TabIndex        =   51
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstDepartment 
            Columns         =   2
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   92
            Top             =   15
            Width           =   9885
         End
      End
      Begin VB.Frame fraMarket 
         BorderStyle     =   0  'None
         Height          =   2655
         Index           =   3
         Left            =   90
         TabIndex        =   50
         Top             =   405
         Width           =   9945
         Begin VB.ListBox lstOffice 
            Columns         =   3
            Height          =   2535
            Left            =   15
            Style           =   1  'Checkbox
            TabIndex        =   91
            Top             =   15
            Width           =   9885
         End
      End
      Begin MSComctlLib.TabStrip tabMarket 
         Height          =   3150
         Left            =   0
         TabIndex        =   47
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
   Begin MSComctlLib.TabStrip tabMain 
      Height          =   3700
      Left            =   240
      TabIndex        =   7
      Top             =   4320
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   6535
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   10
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
         BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Payment Rules"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab10 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Consumer Web"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lblPromo 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion# :"
      Height          =   255
      Left            =   1320
      TabIndex        =   115
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Document Hyperlink"
      Height          =   255
      Index           =   14
      Left            =   2640
      TabIndex        =   112
      Top             =   1920
      Width           =   5055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion Document Name:"
      Height          =   255
      Index           =   13
      Left            =   120
      TabIndex        =   111
      Top             =   2160
      Width           =   2295
   End
   Begin VB.Label lblCreation 
      Height          =   255
      Left            =   2640
      TabIndex        =   43
      Top             =   2520
      Width           =   5055
   End
   Begin VB.Label lbl 
      Caption         =   "Creation Details :"
      Height          =   255
      Index           =   38
      Left            =   1080
      TabIndex        =   42
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      X1              =   5640
      X2              =   16560
      Y1              =   15
      Y2              =   0
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   11160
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

' ****************************************************************
' dc-mod APP-304    2014-02-15  Revelex API
' dc-mod LMS-13     2014-08-25  Development of Odyssey and Cache changes for LMS
' dc-mod APP-395    2014-11-18  Promotions add additional deposit and final fields
' dc-mod APP-2019   2015-02-24  Promotions - RuntimeOverflow
' dc-mod APP-2647   2015-05-29  (Ref: APP-395) Add an Early Payment Discount check box to Promotions screen
' dc-mod APP-2719   2015-06-04  (Ref: APP-395) Existing Overriding deposit field under promotions tab
' dc-mod APP-2152   2015-08-04  Manage Affiliate Partner Bookings
' kt-mod APP-3336   2015-11-26  Promotion Run Time Error when adding a Contract due to the field being an integer
' kt-mod APP-4070   2016-07-15  Promotion Special Comission
' dc-mod APP-4265   2016-09-08  Promotions - Add two new fields to assist with Phoenix Project
' kt-mod APP-4081   2016-09-22  Promotions - Add two new fields to assist with BI
' kt-mod APP-4478   2016-12-08  Change Short Description Logic for Air Credit
' kt-mod APP-4482   2016-12-12  Air Credit Rule Test Issues
' kt-mod APP-4618   2017-03-02  Remove Automatic Population of Promotion Consumer Web Tick Box
' kt-mod APP-4750 - 2017-04-13  Incorrectly Displayed Promo Classification Online
' kt-mod API-43     2018-05-11  Extend APTLink to expose the monthly hot deals
' ****************************************************************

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
    Brand As String
    PackageType As String
    TourMarket As String
    TourClass As String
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
    Package As String
    Allotment As String
    contract As Long ' APP-3336
    Supplier As Integer
    SubPackage As Long ' APP-3336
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
    Office As String
    Department As String
    document_hyperlink As String
    document_name As String
    url_id As String
    depositAmount As Currency
    'TravelCashEarned As Currency
    'TravelCashRedeemed As Currency
    MinorPromotion As Integer
    CabinCategory As String ' dc-mod LMS-13
    '===ste: new fields for Promotion ammendments (job F1499)
    final_due_days As Integer
    final_due_flag As Integer
    deposit_amount_flag As Integer
    deposit_due_days_after_booking As Integer
    deposit_due_flag  As Integer
    second_deposit_due_date As Date
    second_deposit_amount  As Integer
    second_deposit_amount_flag  As Integer
    second_deposit_amount_for As Integer
    '===is each area active?
    first_deposit_active As Integer
    first_deposit_override_active As Integer
    second_deposit_active As Integer
    final_deposit_active As Integer
    AffiliateId As Integer ' APP-2152
    Commission_override_rate As Double ' APP-4070
    Commission_override_flag As Integer ' APP-4070
    consumer_web_short_desc  As String ' APP-4265
    consumer_web_priority_tier As Integer ' APP-4265
    PromotionCategory   As Integer ' APP-4081
    PromotionCategoryType   As Integer ' APP-4081
    promo_action_percent As Integer ' DP-90
    
End Type
Dim promo As Promotion

Dim dblPromoAmount ' APP-4265

Const vNone As String = "[None]"

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub CheckFirstDeposit_Click()
    CheckFirstDepositChange
End Sub

Private Sub CheckFirstDepositChange()

    If (CheckFirstDeposit.Value <> 1) Then
    
        '=== disable first deposit fields
        txtFirstDepositAmount.enabled = False
        ComboFirstDepositAmount.enabled = False
        
        '=== don't allow first deposit override when there is no first deposit
        'CheckFirstDepositOverride.Value = 0
        'CheckFirstDepositOverride.enabled = False
        'txtFirstDepositDueXdaysAfterBooking.enabled = False
        
        '=== don't allow second deposit when there is no first deposit
        'CheckSecondDeposit.Value = 0
        'CheckSecondDeposit.enabled = False
        'txtSecondDepositAmount.enabled = False
        'ComboSecondDepositAmount.enabled = False
        'DTSecondDeposit.enabled = False
        'ComboSecondDepositDueReason.enabled = False
        
    Else
    
        '=== enable first deposit fields
        txtFirstDepositAmount.enabled = True
        ComboFirstDepositAmount.enabled = True
        
        '=== enable first deposit checkbox field
        'CheckFirstDepositOverride.enabled = True
         
        '=== enable second deposit checkbox field
        'CheckSecondDeposit.enabled = True

    End If

End Sub

Private Sub CheckFirstDepositOverride_Click()
    CheckFirstDepositOverrideChange
End Sub

Private Sub CheckFirstDepositOverrideChange()
    
    If (CheckFirstDepositOverride.Value <> 1) Then
        txtFirstDepositDueXdaysAfterBooking.enabled = False
    Else
        txtFirstDepositDueXdaysAfterBooking.enabled = True
    End If
    
End Sub

Private Sub CheckSecondDeposit_Click()
    CheckSecondDepositChange
End Sub

Private Sub CheckSecondDepositChange()
    
    If (CheckSecondDeposit.Value <> 1) Then
        txtSecondDepositAmount.enabled = False
        ComboSecondDepositAmount.enabled = False
        DTSecondDeposit.enabled = False
        ComboSecondDepositDueReason.enabled = False
    Else
        txtSecondDepositAmount.enabled = True
        ComboSecondDepositAmount.enabled = True
        DTSecondDeposit.enabled = True
        ComboSecondDepositDueReason.enabled = True
    End If
    
End Sub

Private Sub CheckFinalDeposit_Click()
    CheckFinalDepositChange
End Sub

Private Sub CheckFinalDepositChange()

    If (CheckFinalDeposit.Value <> 1) Then
        ComboFinalDueDateType.enabled = False
        DTDueDate.enabled = False
        TextDueDateDays.enabled = False
    Else
        ComboFinalDueDateType.enabled = True
        If (ComboFinalDueDateType.ListIndex < 1) Then
            DTDueDate.enabled = False
            TextDueDateDays.enabled = True
        Else
            If (ComboFinalDueDateType.ItemData(ComboFinalDueDateType.ListIndex) < 3) Then
                DTDueDate.enabled = False
                TextDueDateDays.enabled = True
            Else
                DTDueDate.enabled = True
                TextDueDateDays.enabled = False
            End If
        End If
    End If

    If ChkSale(5).Value = 1 Then ComboFinalDueDateType.enabled = False
    
End Sub

Private Sub chkSpecialComm_Click()

    ' APP-4070
    If chkSpecialComm.Value = 0 Then
        Txt(21).Text = "0"
        Txt(21).enabled = False
    Else
        Txt(21).enabled = True
    End If

End Sub

' DP-90
Private Sub cmbAction_Click()

    If cmbAction.ItemData(cmbAction.ListIndex) = 3 Then
        ' Percent Promo
        cmbPercentInclusions.enabled = True
        If promo.promo_action_percent < 1 Then
            Call ChooseItem(cmbPercentInclusions, 1)
        Else
            Call ChooseItem(cmbPercentInclusions, promo.promo_action_percent)
        End If
    Else
        ' Other
        cmbPercentInclusions.enabled = False
        Call ChooseItem(cmbPercentInclusions, 0)
    End If
    
End Sub
' END

Private Sub cmbPromotionCategory_LostFocus()
    cmbPromotionType_LostFocus
End Sub

' APP-4265
Private Sub cmbPromotionType_LostFocus()
Dim txtSQL$
Dim txtShortLabel
Dim txtTemp ' APP-4478
Dim iLoop ' APP-4478
Dim sField ' APP-4478
    txtSQL$ = "SELECT programmer_comments FROM dbo.lookup (nolock) WHERE type = 'PROMOTION CLASSIFICATION' AND id =" & cmbPromotionType.ItemData(cmbPromotionType.ListIndex) & "" ' APP-4750
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        txtShortLabel = RECSET(1)("programmer_comments")
        dblPromoAmount = ""
        If InStr(txtShortLabel, "{AMOUNT}") > 0 Then
            ' currency symbol
            Dim cust_market, curr_symbol
            If lstCustomerMarket.ListCount > 0 Then
                cust_market = GetListItems(lstCustomerMarket)
            Else
                cust_market = promo.CustomerMarket
            End If
            If cust_market = "7" Then
                curr_symbol = "£"
            ElseIf InStr(cust_market, "7") > 0 And InStr(cust_market, "8") > 0 Then
                curr_symbol = "£"
            Else
                curr_symbol = "$"
            End If
            ' End
            ' promo rate
            ' APP-4478 Start
            txtTemp = ""
            If cmbPromotionType.ListIndex = 6 Then
                ' Need to check for $ and £ because we might be changing from one to the other
                If InStr(1, Txt(1).Text, "$") > 0 Then
                    txtTemp = mId(Txt(1).Text, InStr(1, Txt(1).Text, "$")) & " "
                Else
                    If InStr(1, Txt(1).Text, "£") > 0 Then
                        txtTemp = mId(Txt(1).Text, InStr(1, Txt(1).Text, "£")) & " "
                    End If
                End If
                
                If Trim(txtTemp) = "" Then
                    dblPromoAmount = "0"
                Else
                    dblPromoAmount = mId(txtTemp, 2, InStr(1, txtTemp, " "))
                    For iLoop = 1 To Len(dblPromoAmount)
                        If Not IsNumeric(mId(dblPromoAmount, iLoop, 1)) Then Mid(dblPromoAmount, iLoop, 1) = " "
                    Next iLoop
                End If
                
            Else
                If Txt(8).Text <> "" Then
                    dblPromoAmount = Txt(8).Text
                Else
                    dblPromoAmount = promo.PromoRate
                End If
            End If
            ' APP-4478 End
            
            If Len(Trim(dblPromoAmount)) = 0 Then
                Call MsgBox("Description has a " & curr_symbol & " sign in it but does not have a value", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            dblPromoAmount = FormatNumber(Replace(dblPromoAmount, "-", ""), 0, vbTrue, vbTrue, vbTrue)
            txtShortLabel = Replace(txtShortLabel, "{AMOUNT}", curr_symbol + dblPromoAmount)
        End If
        promo.consumer_web_short_desc = txtShortLabel
        Txt(22).Text = txtShortLabel
        
        ' APP-4618 Start
        ' Set the consumer Web check box if necessary
'        sField = CStr(cmbPromotionType.ListIndex)
'        If Len(sField) = 1 Then sField = "0" & sField
'        If InStr(1, "6,7,8", CStr(cmbPromotionCategory.ListIndex)) > 0 And _
'           InStr(1, "01,06,12,13,17,23,24,26,27,28,30,31", sField) Then
'            ChkSale(2).Value = 1
'        End If
        ' APP-4618 End
        
    End If
End Sub
' END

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
        Txt(16).Text = "0"
        Txt(16).enabled = False
    Else
        Txt(16).enabled = True
    End If
End Sub

Private Sub chkFinalDue_Click()
    If chkFinalDue.Value = vbChecked Then
        DTDueDate.enabled = True
    Else
        DTDueDate.enabled = False
    End If
End Sub

' dc-mod APP-304
Private Sub ChkSale_Click(Index As Integer)

    If ChkSale(4) <> 1 Then
        tabPackage.SelectedItem = tabPackage.tabs(1)
    End If

    ' kt-mod APP-2950 - Promotions & Special Fares in Odyssey Admin requires a new form validation when EPD is ticked
    If ChkSale(5).Value = 1 Then
        CheckFinalDeposit.Value = 1
        DTDueDate.enabled = False
        If ComboFinalDueDateType.ListIndex <> -1 Then ComboFinalDueDateType.ListIndex = 1
        ComboFinalDueDateType.enabled = False
        Label2.enabled = False
        CheckFinalDeposit.enabled = False
    Else
        'CheckFinalDeposit.Value = 0
        ComboFinalDueDateType.enabled = True
        Label2.enabled = True
        CheckFinalDeposit.enabled = True
    End If
    
End Sub
' end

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
    Dim i As Integer ' APP-2647
    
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
        Txt(14).Visible = False
        Txt(5).Visible = False
        '***********************
        'Promotion Action and Rate
        'lbl(7).Visible = False
        cmbAction.Visible = False
        lbl(35).Visible = False
        Txt(8).Visible = False
        lbl(15).Visible = False
        'Txt(11).Visible = False
        'Supplier
        fraSupplier.Visible = False
        'Currency
        cmbCurrency.Visible = True
        lbl(12).Visible = True
        lstCurrency.Visible = False
        'Disable Sale Source Options
        ' APP-2647
        For i = 0 To 6 ' API-43
            ChkSale(i).enabled = False
            ChkSale(i).Value = vbUnchecked
        Next i
        'ChkSale(0).enabled = False
        'ChkSale(1).enabled = False
        'ChkSale(2).enabled = False
        'ChkSale(3).enabled = False
        'ChkSale(4).enabled = False
        'ChkSale(0).Value = vbUnchecked
        'ChkSale(1).Value = vbUnchecked
        'ChkSale(2).Value = vbUnchecked
        'ChkSale(3).Value = vbUnchecked
        'ChkSale(4).Value = vbUnchecked
        ' END
        'flemnu(1).enabled = False
        lstURL.Visible = False
        ' DP-90
        lbl(8).Visible = False
        cmbRType.Visible = False
        lbl(36).Visible = False
        Txt(17).Visible = False
        lbl(37).Visible = False
        ' END
    Else
        'General/Passenger Promotions
        chkNett.Visible = False
        chkCombine.Visible = True
        '***********************
        'pgh - Change this to disallow the tab
        'lbl(15).Visible = True
        cmbTourLen.Visible = True
        Txt(14).Visible = True
        Txt(5).Visible = True
        '***********************
        'Promotion Action and Rate
        'lbl(7).Visible = True
        cmbAction.Visible = True
        lbl(35).Visible = True
        Txt(8).Visible = True
        lbl(15).Visible = True
        'Txt(11).Visible = True
        'Supplier
        fraSupplier.Visible = True
        'Currency
        cmbCurrency.Visible = False
        lbl(12).Visible = False
        lstCurrency.Visible = True
        'flemnu(1).enabled = True
        'Enable Sale Source Options
        ' APP-2647
        For i = 0 To 6 ' API-43
            ChkSale(i).enabled = True
        Next i
        'ChkSale(0).enabled = True
        'ChkSale(1).enabled = True
        'ChkSale(2).enabled = True
        'ChkSale(3).enabled = True
        'ChkSale(4).enabled = True
        ' END
        lstURL.Visible = True
        ' DP-90
        lbl(8).Visible = True
        cmbRType.Visible = True
        lbl(36).Visible = True
        Txt(17).Visible = True
        lbl(37).Visible = True
        ' END
    End If
    
End Sub

Private Sub cmdAllot_Click()
Dim rcds&

    LoadVBForm frmInv
    frmInv.Tag = "YYY"
    If optInv(2).Value = True And Len(Txt(2).Text) Then
        frmInv.Txt.Tag = Txt(2).Text
    End If
    frmInv.Show vbModal
End Sub

Private Sub cmdConType_Click()

    LoadVBForm frmAddLay2
    gCHANGEITEM = False
    Call ChooseItem(frmAddLay2.cmbType, cmbContType.ItemData(cmbContType.ListIndex))
    frmAddLay2.Show vbModal
    If gCHANGEITEM Then
        Txt(12).Text = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
        Txt(13).Text = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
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
    ' dc-mod LMS-13
    Call lstCabinCategory_Init
    ' end
End Sub

Private Sub cmdSup_Click(Index As Integer)
    LoadVBForm frmFindRefSel
    frmFindRefSel.optRef(0).enabled = False
    frmFindRefSel.optRef(1).Value = True
    gCHANGEITEM = False
    frmFindRefSel.Show vbModal
    If gCHANGE Then
        Txt(15).Text = frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.row * frmFindRefSel.grdRef.Cols + 1)
        Txt(15).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        Unload frmFindRefSel
        Set frmFindRefSel = Nothing
    Else
        Txt(15).Text = ""
        Txt(15).Tag = 0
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

'=== ste: new function to decide enable only one of the fixed date box or the X days box for FinalDueDateType
Private Sub ComboFinalDueDateType_Click()
        ComboFinalDueDateTypeChange
End Sub

Private Sub ComboFinalDueDateTypeChange()

        '=== get the dropdown value
        Dim ComboFinalDueDateTypeSelectedIndex As Integer
        If ComboFinalDueDateType.ListIndex >= 0 Then
            ComboFinalDueDateTypeSelectedIndex = ComboFinalDueDateType.ItemData(ComboFinalDueDateType.ListIndex)
        Else
            ComboFinalDueDateTypeSelectedIndex = -1
        End If
        '=== enable only one of the fixed date box or the X days box
        If (ComboFinalDueDateTypeSelectedIndex = 3) Then
            DTDueDate.enabled = True
            TextDueDateDays.enabled = False
        Else
            DTDueDate.enabled = False
            TextDueDateDays.enabled = True
        End If

        If ChkSale(5).Value = 1 Then ComboFinalDueDateType.enabled = False
        
End Sub

Private Sub ComboFinalDueDateType2_Change()

End Sub

Private Sub cusmnu_Click(Index As Integer)
    cmdCustomer_Click (Index + 1)
End Sub

Private Sub datmnu_Click(Index As Integer)
    Call cmdDates_Click(Index + 1)
End Sub



Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim rcds&
Dim iInternalSale As Integer, iTravelTrade As Integer, iConsumerWeb As Integer, iConsumerWebApi As Integer, iLastMinuteSale As Integer ' dc-mod LMS-13
Dim iEarlyPaymentDiscount As Integer ' APP-2647
Dim iExtWebLMS As Integer ' API-43
Dim i As Integer, j As Integer, chkSelected As Boolean, iPromoStatus As Integer, iRevenueAll As Integer
Dim result As VbMsgBoxResult
Dim save_code As String
Dim save_description As String
Dim intPromoId As Long ' dc-mod APP-2019
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult


    Select Case Index:
    Case 0: 'Save
        
        '***********************************************
        'Perform Validation of required fields.
        '***********************************************
                
        '=== Must have a SecondDepositReasonFor selected when second deposit is active
                'Only check this if we are on the promotin tab
        If fraMain(9).Tag = "1" Then
            If (CheckSecondDeposit.Value = 1) Then
                If DTSecondDeposit.Value = "31/12/9999" Then
                    Call MsgBox("Please update the Second Deposit Due Date.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
                If (ComboSecondDepositDueReason.ListIndex < 1) Then  '=== i.e is -1 (is not set?) or zero (is not selected)
                    Call MsgBox("If Second Deposit is active then you must select a Second Deposit For option.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
            
            If (CheckFinalDeposit.Value = 1) Then
                If ComboFinalDueDateType.Text = "Fixed Date" And DTDueDate.Value = "31/12/9999" Then
                    Call MsgBox("Please update the Final Due Date.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        
        
        'Must have a sale_code for passenger and general promotions.
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If Len(Txt(0).Text) < 1 Then
                Call MsgBox("You must enter a Promotion Code.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If

        If Len(Txt(1).Text) < 1 Then
            Call MsgBox("You must enter a Promotion Description.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        'If not a Special Fare
        If cmbPromo.ItemData(cmbPromo.ListIndex) <> 3 Then
            chkSelected = False
            ' APP-2647
            For i = 0 To 6 ' API-43
                If ChkSale(i).Value = 1 Then
                    chkSelected = True
                    Exit For
                End If
            Next i
            ' END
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
                If Len(Txt(14).Text) < 1 Then
                    Call MsgBox("Please enter a valid number of days for the minimum Tour Length", vbOKOnly, GetAppTitle)
                    fraMain(1).ZOrder 0
                    Txt(14).SetFocus
                    Exit Sub
                End If
                If Len(Txt(5).Text) < 1 Then
                    Call MsgBox("Please enter a valid number of days for the maximum Tour Length", vbOKOnly, GetAppTitle)
                    fraMain(1).ZOrder 0
                    Txt(15).SetFocus
                    Exit Sub
                End If
            End If
            
            'Check Promotion Action
            If cmbAction.ListIndex < 0 And Len(Txt(7).Text) < 1 And Not gMODIFY2 Then
                MsgBox "Please select a Promotion Action.", vbOKOnly, GetAppTitle
                cmbAction.SetFocus
                Exit Sub
            ElseIf cmbAction.ListIndex >= 0 Then
                promo.PromoAction = cmbAction.ItemData(cmbAction.ListIndex)
                If Len(Txt(8).Text) < 1 Then
                    Call MsgBox("Please enter a Promotion Rate.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If

            ' kt-mod APP-4081 - Promotions - Add two new fields to assist with BI
            If cmbPromotionCategory.ListIndex < 1 Then
                Call MsgBox("A Promotion Category must be selected from the Promotion Tab", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            If cmbPromotionType.ListIndex < 1 Then
                Call MsgBox("A Promotion Classification must be selected from the Promotion Tab", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
                    
        End If
        
        If grdDates.Rows <= grdDates.FixedRows + 1 Then
            Call MsgBox("Please select booking and departure dates.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        ' kt-mod APP-2950 - Promotions & Special Fares in Odyssey Admin requires a new form validation when EPD is ticked
        If ChkSale(5).Value = 1 And Val(TextDueDateDays.Text) = 0 Then
            Call MsgBox("Payment Rules, Days must be greater than zero", vbOKOnly, GetAppTitle)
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
            promo.Office = GetListItems(lstOffice)
            promo.Department = GetListItems(lstDepartment)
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
            promo.Package = ""
            For i = 2 To grdPackage.Rows - 1
                promo.Package = promo.Package & grdPackage.TextMatrix(i, 1) & ","
            Next i
            If Len(promo.Package) = 0 Then promo.Package = "0,"
            promo.Package = Left(promo.Package, Len(promo.Package) - 1)
            If promo.Package <> "0" Then
                promo.Brand = "0"
                promo.PackageType = "0"
                promo.TourMarket = "0"
                promo.TourClass = "0"
                promo.TourLengthType = ""
                promo.TourLengthMin = 0
                promo.TourLengthMax = 0
                promo.CabinCategory = GetListItems(lstCabinCategory) ' dc-mod LMS-13
            Else
                promo.Brand = GetListItems(lstBrand)
                promo.PackageType = GetListItems(lstPackageType)
                promo.TourMarket = GetListItems(lstTourMarket)
                promo.TourClass = GetListItems(lstTourClass)
                promo.TourLengthMin = Val(Txt(14).Text)
                promo.TourLengthMax = Val(Txt(5).Text)
                promo.CabinCategory = "0" ' dc-mod LMS-13
            End If
        End If
        
        If fraMain(5).Tag = "1" Then   'Contract
            promo.contract = Val(Txt(12).Text)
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
            promo.Supplier = Val(Txt(15).Tag)
        End If
        
        If IsNumeric(Trim$(Txt(16).Text)) = False Or Val(Trim$(Txt(16).Text)) < 0 Or Val(Trim$(Txt(16).Text)) > 99 Then
            MsgBox "Invalid commission rate", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        ' APP-4070
        If IsNumeric(Trim$(Txt(21).Text)) = False Or Val(Trim$(Txt(21).Text)) < 0 Or Val(Trim$(Txt(21).Text)) > 99 Then
            MsgBox "Invalid special commission rate", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If fraMain(6).Tag = "1" Then   'Promotions
            promo.PromoRate = Txt(8).Text
            promo.NumberPax = Txt(9).Text
            promo.Combine = chkCombine.Value
            promo.CommissionRate = Txt(16).Text
            promo.commission = chkComm.Value
            promo.Deposit = chkDep.Value
            'promo.depositAmount = Val(Txt(11).Text)
            promo.Nett = chkNett.Value
            promo.RoundingRule = cmbRType.ItemData(cmbRType.ListIndex)
            promo.RoundingAmount = Val(Txt(17).Text)
            'promo.TravelCashEarned = Val(Txt(19).Text)
            'promo.TravelCashRedeemed = Val(Txt(20).Text)
            promo.MinorPromotion = chkMinorPromotion.Value
            promo.Commission_override_flag = chkSpecialComm.Value ' APP-4070
            promo.Commission_override_rate = Val(Txt(21).Text) ' APP-4070
            promo.PromotionCategory = cmbPromotionCategory.ItemData(cmbPromotionCategory.ListIndex) ' APP-4081
            promo.PromotionCategoryType = cmbPromotionType.ItemData(cmbPromotionType.ListIndex) ' APP-4081
            
            ' DP-90
            promo.promo_action_percent = cmbPercentInclusions.ItemData(cmbPercentInclusions.ListIndex)
            If promo.PromoAction = 3 And promo.promo_action_percent < 1 Then
                Call MsgBox("A Percent Inclusions must be selected from the Promotion Tab.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            ' END
        End If
        
        If fraMain(7).Tag = "1" Then   'Allotment
            promo.Allotment = Txt(2).Text
            promo.MaxAllotment = Txt(3).Text
            promo.offset = Txt(4).Text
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
            promo.DisplayComment = Txt(6).Text
            promo.VoucherComment = Txt(7).Text
            promo.InternalComment = Txt(18).Text
        End If
        
        If fraMain(9).Tag = "1" Then   'Payment Rules
         
            '===ste: new fields for Promotion ammendments (job F1499)
            promo.depositAmount = txtFirstDepositAmount.Text
            promo.FinalDueDate = DTDueDate.Value
            promo.deposit_due_days_after_booking = txtFirstDepositDueXdaysAfterBooking
            promo.final_due_days = TextDueDateDays.Text
            promo.final_due_flag = ComboFinalDueDateType.ItemData(ComboFinalDueDateType.ListIndex)
            promo.deposit_amount_flag = ComboFirstDepositAmount.ItemData(ComboFirstDepositAmount.ListIndex) & ", "
            promo.deposit_due_days_after_booking = txtFirstDepositDueXdaysAfterBooking.Text
            
            '===ste: set the flag saying if First Deposit Due Date is to be overridden
            If (txtFirstDepositDueXdaysAfterBooking.Text = 0) Then
                promo.deposit_due_flag = 0
            Else
                promo.deposit_due_flag = 1
            End If
            
            promo.second_deposit_due_date = DTSecondDeposit.Value
            promo.second_deposit_amount = txtSecondDepositAmount.Text
            promo.second_deposit_amount_flag = ComboSecondDepositAmount.ItemData(ComboSecondDepositAmount.ListIndex)
            promo.second_deposit_amount_for = ComboSecondDepositDueReason.ItemData(ComboSecondDepositDueReason.ListIndex)
            
            '===ste: if each area is vaild or not
            promo.first_deposit_active = CheckFirstDeposit.Value
            promo.first_deposit_override_active = CheckFirstDepositOverride.Value
            promo.second_deposit_active = CheckSecondDeposit.Value
            promo.final_deposit_active = CheckFinalDeposit.Value
            
            ' dc-mod APP-395
            chkFinalDue.Value = CheckFinalDeposit.Value
            ' end
                        
        End If
        
        ' APP-4265
        If cmbAction.ListIndex = 2 And dblPromoAmount <> "" Then
            Call MsgBox("Promotion action cannot be a % for the selected classification, either change the action to '$ - Dollar Amount' or change the Promo Classification.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If fraMain(10).Tag = "1" Then   'Consumer Web
            If CalcLen(Txt(22).Text) = 0 And CalcLen(promo.consumer_web_short_desc) > 0 Then
                Call MsgBox("A Short Description must be added under the Consumer Web Tab.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        
            promo.consumer_web_short_desc = Txt(22).Text
            promo.consumer_web_priority_tier = Txt(23).Text
        End If
        ' END
                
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

        ' KT 27/11/13 # 1686 - Add a Flag to Promotions to enable certain ones to be allocated to Air Revenue
        If optRevenueAll(0).Value = False And optRevenueAll(1).Value = False Then
            Call MsgBox("Please select a Revenue Allocation.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If optRevenueAll(0).Value = True Then
            iRevenueAll = 1    ' Air
        Else
            iRevenueAll = 0    ' Land
        End If
        
        iInternalSale = CInt(ChkSale(0).Value)
        iTravelTrade = CInt(ChkSale(1).Value)
        iConsumerWeb = CInt(ChkSale(2).Value)
        iConsumerWebApi = CInt(ChkSale(3).Value)
        iLastMinuteSale = CInt(ChkSale(4).Value) ' dc-mod LMS-13
        iEarlyPaymentDiscount = CInt(ChkSale(5).Value) ' APP-2647
        iExtWebLMS = CInt(CInt(ChkSale(6).Value)) ' API-43
        promo.AffiliateId = cmbAffiliate.ItemData(cmbAffiliate.ListIndex) ' APP-2152
        
        If iLastMinuteSale = 1 And promo.Package = "0" Then
            Call MsgBox("You have selected the Last Minute Sale option, please add at least one package.", vbOKOnly, GetAppTitle)
            tabMain.SelectedItem = tabMain.tabs(4)
            Exit Sub
        End If
        
        If lstURL.selCount <= 0 Then
            promo.url_id = ""
        Else
'            promo.url_id = GetListItems(lstURL)
            promo.url_id = ""
            For i = 0 To lstURL.ListCount - 1
                If lstURL.Selected(i) = True Then
                    If Len(promo.url_id) = 0 Then
                        promo.url_id = lstURL.ItemData(i)
                    Else
                        promo.url_id = promo.url_id & "," & lstURL.ItemData(i)
                    End If
                End If
            Next i
        End If
        
        'Final Due Date only applicable for General Promotion Types
        If cmbPromo.ItemData(cmbPromo.ListIndex) <> 2 And chkFinalDue.Value = vbChecked Then
            Call MsgBox("Final Due Date is only applicable for General Promotion Types.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If chkFinalDue.Value = vbUnchecked Then
            DTDueDate.Value = "31 Dec 9999"
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 And Len(Txt(10).Text) > 0 Then
            Call MsgBox("A Promotion Document is only applicable for Passenger/General Promotions.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            promo.document_hyperlink = gMRKTDIR
            promo.document_name = Txt(10).Text
        Else
            promo.document_hyperlink = ""
            promo.document_name = ""
        End If
        
'        If promo.TravelCashEarned <> 0 And promo.TravelCashRedeemed <> 0 Then
'            Call MsgBox("Only one of TravelCash Earned or Redeemed can be entered.", vbOKOnly, GetAppTitle)
'            Exit Sub
'        End If
        
        If ChkSale(1).Value = 0 And lstURL.selCount > 0 Then
            Call MsgBox("You have selected a Trade Site, please select the Travel Trade option.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If ChkSale(1).Value = 1 And lstURL.selCount <= 0 Then
            Call MsgBox("You have selected the Travel Trade option, please select a Trade display site.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If gMODIFY2 = False And cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            txtSQL$ = "SELECT * FROM dbo.promotion WHERE sale_code = '" & FixQuote(Trim$(Txt(0).Text)) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If MsgBox("Promotion Code already exists. Do you wish to continue and save?", vbYesNo, "Save Promotion") = vbNo Then
                    Exit Sub
                End If
            End If
        End If
        
        gDB.BeginTrans
        If gMODIFY2 Then    'Confirm update
            If MsgBox("This will overwrite [" & Trim$(Txt(1).Text) & "]! Proceed?", vbYesNo, "Update Promotion") = vbYes Then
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
        txtSQL$ = "INSERT INTO dbo.promotion(promotion_number, sale_code, description, company_code, market_code, "
        txtSQL$ = txtSQL$ & "pckg_type, contract_type, misc_type, deposit, deposit_amount, curr, combine, comm_flag, "
        txtSQL$ = txtSQL$ & "comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, promo_type, "
        txtSQL$ = txtSQL$ & "customer_id, no_pax, customer_type, agency_chain_code, agency_code, agency_subcode, "
        txtSQL$ = txtSQL$ & "brand_id, tour_market_id, tour_classification, display_comment, voucher_comments, "
        txtSQL$ = txtSQL$ & "max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, supplier_id, "
        txtSQL$ = txtSQL$ & "offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, consumer_web_api,"
        txtSQL$ = txtSQL$ & "promotion_status, creator_id, creation_date, final_due_date, internal_comment, "
        txtSQL$ = txtSQL$ & "office, department, document_hyperlink, document_name, url_id, "
        txtSQL$ = txtSQL$ & " Minor_Promotion, "
        
            '===ste: new fields for Promotion ammendments (job F1499)
            txtSQL$ = txtSQL$ & "final_due_days ,"
            txtSQL$ = txtSQL$ & "final_due_flag ,"
            txtSQL$ = txtSQL$ & "deposit_amount_flag ,"
            txtSQL$ = txtSQL$ & "deposit_due_days_after_booking ,"
            txtSQL$ = txtSQL$ & "deposit_due_flag ,"
            txtSQL$ = txtSQL$ & "second_deposit_due_date ,"
            txtSQL$ = txtSQL$ & "second_deposit_amount ,"
            txtSQL$ = txtSQL$ & "second_deposit_amount_flag ,"
            txtSQL$ = txtSQL$ & "second_deposit_amount_for, "
            txtSQL$ = txtSQL$ & "first_deposit_active, "
            txtSQL$ = txtSQL$ & "first_deposit_override_active, "
            txtSQL$ = txtSQL$ & "second_deposit_active, "
            txtSQL$ = txtSQL$ & "final_deposit_Active,"
        
        ' dc-md LMS-13
        txtSQL$ = txtSQL$ & "last_minute_special,"
        txtSQL$ = txtSQL$ & "Cabin_Category_Id,"
        txtSQL$ = txtSQL$ & "Revenue_Allocation,"
        ' end
        ' APP-2647
        txtSQL$ = txtSQL$ & "early_payment_discount,"
        ' END
        ' APP-2152
        'txtSQL$ = txtSQL$ & "affiliate_id"
        ' END
        ' APP-4070
        txtSQL$ = txtSQL$ & "affiliate_id, "
        txtSQL$ = txtSQL$ & "Commission_override_rate, "
        txtSQL$ = txtSQL$ & "Commission_override_flag,"
        ' End
        ' APP-4265
        txtSQL$ = txtSQL$ & "consumer_web_short_desc, "
        txtSQL$ = txtSQL$ & "consumer_web_priority_tier, "
        ' END
        ' APP-4018
        txtSQL$ = txtSQL$ & "PromoCategory, "
        txtSQL$ = txtSQL$ & "PromoCategoryType, consumer_web_api_lms, "
        ' END
        ' DP-90
        txtSQL$ = txtSQL$ & "promo_action_percent "
        ' END
        txtSQL$ = txtSQL$ & ")"
        txtSQL$ = txtSQL$ & " VALUES ("
        txtSQL$ = txtSQL$ & intPromoId & ", "                                       'promotion number
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim$(Txt(0).Text)) & "', "              'sale_code
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim$(Txt(1).Text)) & "', "              'description
        txtSQL$ = txtSQL$ & promo.Company & ", "                                    'company_code
        txtSQL$ = txtSQL$ & "'" & promo.CustomerMarket & "', "                      'market_code
        txtSQL$ = txtSQL$ & "'" & promo.PackageType & "', "                         'pckg_type
        txtSQL$ = txtSQL$ & promo.contractType & ", "                               'contract_type
        txtSQL$ = txtSQL$ & promo.miscType & ", "                                   'miscellaneous_type
        txtSQL$ = txtSQL$ & promo.Deposit & ", "                                    'deposit
        txtSQL$ = txtSQL$ & "Round('" & promo.depositAmount & "', 2), "             'deposit amount
        txtSQL$ = txtSQL$ & "'" & promo.Currency & "', "                            'curr
        txtSQL$ = txtSQL$ & promo.Combine & ", "                                    'combine
        txtSQL$ = txtSQL$ & promo.commission & ", "                                 'Use package/contract commission rate
        txtSQL$ = txtSQL$ & promo.CommissionRate & ", "                             'Commission Rate
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthType & "', "                      'tour_length_type
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthMin & "', "                       'tour_length_type
        txtSQL$ = txtSQL$ & "'" & promo.TourLengthMax & "', "                       'tour_length_type
        txtSQL$ = txtSQL$ & promo.PromoAction & ", "                                'promo_action
        txtSQL$ = txtSQL$ & "Round('" & promo.PromoRate & "', 2), "                 'promo_rate
        If cmbPromo.ListIndex >= 0 Then
            txtSQL$ = txtSQL$ & cmbPromo.ItemData(cmbPromo.ListIndex) & ", "        'promo_type
        Else
            txtSQL$ = txtSQL$ & "0, "                                               'promo_type
        End If
        txtSQL$ = txtSQL$ & "'" & promo.Customer & "', "                            'customer_id
        txtSQL$ = txtSQL$ & promo.NumberPax & ", "                                  'no_pax
        txtSQL$ = txtSQL$ & "'" & promo.CustomerType & "', "                        'customer_type
        txtSQL$ = txtSQL$ & "'" & promo.AgencyChain & "', "                         'agency_chain_code
        txtSQL$ = txtSQL$ & "'" & promo.AgentType & "', "                           'agency_code
        txtSQL$ = txtSQL$ & "'" & promo.AgentSubType & "' , "                       'agency_subcode
        txtSQL$ = txtSQL$ & "'" & promo.Brand & "', "                               'brand_id
        txtSQL$ = txtSQL$ & "'" & promo.TourMarket & "', "                          'tour_market_id
        txtSQL$ = txtSQL$ & "'" & promo.TourClass & "', "                           'tour_classification
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.DisplayComment)) & "', "      'display_comment
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.VoucherComment)) & "', "      'voucher_comments
        txtSQL$ = txtSQL$ & promo.MaxAllotment & ", "                               'max_fld
        txtSQL$ = txtSQL$ & "'" & promo.Package & "', "                             'package_id
        txtSQL$ = txtSQL$ & promo.SubPackage & ", "                                 'sub_package_id
        txtSQL$ = txtSQL$ & "'" & promo.Allotment & "', "                           'allotment_id
        txtSQL$ = txtSQL$ & promo.contract & ", "                                   'contract_id
        txtSQL$ = txtSQL$ & promo.Supplier & ", "                                   'supplier_id
        txtSQL$ = txtSQL$ & promo.offset & ", "                                     'offset
        txtSQL$ = txtSQL$ & promo.Nett & ", "                                       'Nett
        txtSQL$ = txtSQL$ & promo.RoundingRule & ", "                               'Round Rule
        txtSQL$ = txtSQL$ & promo.RoundingAmount & ", "                             'Round Amount
        txtSQL$ = txtSQL$ & iInternalSale & ", "                                    'Internal sale
        txtSQL$ = txtSQL$ & iTravelTrade & ", "                                     'Travel Trade
        txtSQL$ = txtSQL$ & iConsumerWeb & ", "                                     'consumer web
        txtSQL$ = txtSQL$ & iConsumerWebApi & ", "                                  'consumer web api
        txtSQL$ = txtSQL$ & iPromoStatus & ", "                                     'promotion status
        txtSQL$ = txtSQL$ & "'" & FixQuote(promo.CreatorId) & "', "                 'creator_id
        txtSQL$ = txtSQL$ & "'" & promo.CreationDate & "', "                        'creation_date
        txtSQL$ = txtSQL$ & "'" & Format(DTDueDate.Value, gDateFmt) & "', "         'final due date
        txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(promo.InternalComment)) & "', "     'internal res comment
        txtSQL$ = txtSQL$ & "'" & promo.Office & "', "                              'office
        txtSQL$ = txtSQL$ & "'" & promo.Department & "', "                          'department
        txtSQL$ = txtSQL$ & "'" & promo.document_hyperlink & "', "                  'document hyperlink
        txtSQL$ = txtSQL$ & "'" & promo.document_name & "', "                       'document name
        txtSQL$ = txtSQL$ & "'" & promo.url_id & "', "                              'url_id
        'txtSQL$ = txtSQL$ & promo.TravelCashEarned & ", "                           'travelcashearned
        'txtSQL$ = txtSQL$ & promo.TravelCashRedeemed & ", "                         'travelcashredeemed
        txtSQL$ = txtSQL$ & promo.MinorPromotion & ","                              'Minor_Promotion
                    
            '===ste: new fields for Promotion ammendments (job F1499)
            txtSQL$ = txtSQL$ & promo.final_due_days & ","
            txtSQL$ = txtSQL$ & promo.final_due_flag & ","
            txtSQL$ = txtSQL$ & promo.deposit_amount_flag & ","
            txtSQL$ = txtSQL$ & promo.deposit_due_days_after_booking & ","
            txtSQL$ = txtSQL$ & promo.deposit_due_flag & ","
            txtSQL$ = txtSQL$ & "'" & Format(DTSecondDeposit.Value, gDateFmt) & "',"
            txtSQL$ = txtSQL$ & promo.second_deposit_amount & ","
            txtSQL$ = txtSQL$ & promo.second_deposit_amount_flag & ","
            txtSQL$ = txtSQL$ & promo.second_deposit_amount_for & ","
            txtSQL$ = txtSQL$ & promo.first_deposit_active & ","
            txtSQL$ = txtSQL$ & promo.first_deposit_override_active & ","
            txtSQL$ = txtSQL$ & promo.second_deposit_active & ","
            txtSQL$ = txtSQL$ & promo.final_deposit_active & ","
            
        ' dc-md LMS-13
        txtSQL$ = txtSQL$ & iLastMinuteSale & ", "                                  'last minute sale
        txtSQL$ = txtSQL$ & "'" & promo.CabinCategory & "', "                       'cabin category
        ' end
        ' KT 27/11/13 # 1686 - Add a Flag to Promotions to enable certain ones to be allocated to Air Revenue
        txtSQL$ = txtSQL$ & iRevenueAll & ", "                                       'Revenue Allocation
        ' APP-2647
        txtSQL$ = txtSQL$ & iEarlyPaymentDiscount & ", "
        ' END
        ' APP-2152
        ' APP-4070
        txtSQL$ = txtSQL$ & promo.AffiliateId & ", "
        txtSQL$ = txtSQL$ & promo.Commission_override_rate & ", "
        txtSQL$ = txtSQL$ & promo.Commission_override_flag & ", "
        ' END
        ' END
        ' APP-4265
        txtSQL$ = txtSQL$ & "'" & FixQuote(promo.consumer_web_short_desc) & "', "
        txtSQL$ = txtSQL$ & promo.consumer_web_priority_tier & ", "
        ' END
        ' APP-4081
        txtSQL$ = txtSQL$ & cmbPromotionCategory.ItemData(cmbPromotionCategory.ListIndex) & ", " ' APP-4750
        txtSQL$ = txtSQL$ & cmbPromotionType.ItemData(cmbPromotionType.ListIndex) & ", " & iExtWebLMS & ", " ' APP-4750
        ' END
        ' DP-90
        txtSQL$ = txtSQL$ & promo.promo_action_percent & ")"
        ' END
        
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
        
        ' kt-mod APP-4081 - Promotions - Add two new fields to assist with BI
        'BUG Fix - Must have a sale_code for passenger and general promotions.
        If cmbPromo.ItemData(cmbPromo.ListIndex) < 3 Then
            If cmbPromotionCategory.ListIndex < 1 Then
                Call MsgBox("A Promotion Category must be selected from the Promotion Tab", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            If cmbPromotionType.ListIndex < 1 Then
                Call MsgBox("A Promotion Classification must be selected from the Promotion Tab", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
            
        If m = vbCancel Then Exit Sub
        If Len(save_code) > 0 Or Len(save_description) > 0 Then
                
            If Len(save_code) = 0 Then
                save_code = Trim(Txt(0).Text)
            End If
            If Len(save_description) = 0 Then
                save_description = Trim(Txt(1).Text)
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
            ' dc-md LMS-13, APP-2647, APP-2152, APP-4265, DP-90
            txtSQL$ = "INSERT INTO dbo.promotion (promotion_number, sale_code, description, company_code, market_code, pckg_type, contract_type, " & _
                      "misc_type, deposit, deposit_amount, curr, combine, comm_flag, comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, " & _
                      "promo_type, customer_id, no_pax, customer_type, agency_chain_code, agency_code, agency_subcode, brand_id, tour_market_id, " & _
                      "tour_classification, display_comment, voucher_comments, max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, " & _
                      "supplier_id, offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, promotion_status, " & _
                      "creator_id, creation_date, final_due_date, internal_comment, office, department, document_hyperlink, document_name, url_id, " & _
                      " last_minute_special, Cabin_Category_Id, Revenue_Allocation, " & _
                      "final_due_days ,final_due_flag ,deposit_amount_flag ,deposit_due_days_after_booking ,deposit_due_flag ,second_deposit_due_date ," & _
                      "second_deposit_amount ,second_deposit_amount_flag ,second_deposit_amount_for, first_deposit_active, first_deposit_override_active, second_deposit_active, final_deposit_active, " & _
                      "early_payment_discount, affiliate_id, consumer_web_short_desc, consumer_web_priority_tier, PromoCategory, PromoCategoryType, consumer_web_api_lms, promo_action_percent) " & _
                      " SELECT " & intPromoId & ", '" & FixQuote(Trim(save_code)) & "', '" & FixQuote(Trim(save_description)) & "'," & _
                      "company_code, market_code, pckg_type, contract_type, misc_type, deposit, deposit_amount, curr, combine, comm_flag, " & _
                      "comm_rate, tour_length_type, min_days, max_days, promo_action, promo_rate, promo_type, customer_id, no_pax, " & _
                      "customer_type, agency_chain_code, agency_code, agency_subcode, brand_id, tour_market_id, tour_classification, " & _
                      "display_comment, voucher_comments, max_fld, package_id, sub_package_id_promo, allotment_id, contract_id, " & _
                      "supplier_id, offset, nett, rounding_rule, rounding_amount, internal_sale, travel_trade, consumer_web, " & _
                      "promotion_status, '" & FixQuote(gUSRID) & "', getdate(), final_due_date, internal_comment, office, department, " & _
                      "document_hyperlink, document_name, url_id, last_minute_special, Cabin_Category_Id, Revenue_Allocation, " & _
                      "final_due_days ,final_due_flag ,deposit_amount_flag ,deposit_due_days_after_booking ,deposit_due_flag ,second_deposit_due_date ," & _
                      "second_deposit_amount ,second_deposit_amount_flag ,second_deposit_amount_for, first_deposit_active, first_deposit_override_active, second_deposit_active, final_deposit_active, " & _
                      "early_payment_discount, affiliate_id, consumer_web_short_desc, consumer_web_priority_tier, PromoCategory, PromoCategoryType, consumer_web_api_lms, promo_action_percent FROM dbo.promotion WHERE promotion_number = " & Val(frmAddPromotion.Tag)
            ' end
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
Dim url_split() As String
Dim x As Integer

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
                        Txt(16).enabled = False
                    Else
                        Txt(16).enabled = True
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
                    ' APP-4070 STart
                    If IsNull(RECSET(0)("Commission_override_flag")) Then
                        promo.Commission_override_flag = 0
                    Else
                        promo.Commission_override_flag = RECSET(0)("Commission_override_flag")
                    End If
                    If IsNull(RECSET(0)("Commission_override_rate")) Then
                        promo.Commission_override_rate = 0
                    Else
                        promo.Commission_override_rate = Val(RECSET(0)("Commission_override_rate"))
                    End If
                    ' APP-4070 End
                    promo.PromoType = RECSET(0)("promo_type")
                    promo.CustomerType = RECSET(0)("customer_type")
                    promo.AgencyChain = RECSET(0)("agency_chain_code")
                    promo.AgentType = RECSET(0)("agency_code")
                    promo.AgentSubType = RECSET(0)("agency_subcode")
                    promo.Brand = RECSET(0)("brand_id")
                    promo.TourMarket = RECSET(0)("tour_market_id")
                    promo.TourClass = RECSET(0)("tour_classification")
                    promo.DisplayComment = RECSET(0)("display_comment")
                    promo.VoucherComment = RECSET(0)("voucher_comments")
                    promo.MaxAllotment = RECSET(0)("max_fld")
                    promo.Package = RECSET(0)("package_id")
                    promo.Allotment = RECSET(0)("allotment_id")
                    If Trim$(RECSET(0)("allotment_id")) = "FREESALE" Then
                        optInv(0).Value = True
                        Txt(2).enabled = False
                    ElseIf Trim$(RECSET(0)("allotment_id")) = "ONREQUEST" Then
                        optInv(1).Value = True
                        Txt(2).enabled = False
                    Else
                        optInv(2).Value = True
                        Txt(2).enabled = True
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
                    promo.Office = RECSET(0)("office")
                    promo.Department = RECSET(0)("department")
                    promo.document_hyperlink = RECSET(0)("document_hyperlink")
                    promo.document_name = RECSET(0)("document_name")
                    promo.url_id = RECSET(0)("url_id")
                    
                    
                    
                    
                        '===ste: new fields for Promotion ammendments (job F1499)
                        If (IsNull(RECSET(0)("final_due_days"))) Then
                            promo.final_due_days = 0
                        Else
                            promo.final_due_days = RECSET(0)("final_due_days")
                        End If
                        
                        If (IsNull(RECSET(0)("final_due_flag"))) Then
                            promo.final_due_flag = 0
                        Else
                            promo.final_due_flag = RECSET(0)("final_due_flag")
                        End If
                        
                        If (IsNull(RECSET(0)("deposit_amount_flag"))) Then
                            promo.deposit_amount_flag = 0
                        Else
                            promo.deposit_amount_flag = RECSET(0)("deposit_amount_flag")
                        End If
                        
                        If (IsNull(RECSET(0)("deposit_due_days_after_booking"))) Then
                            promo.deposit_due_days_after_booking = 0
                        Else
                            promo.deposit_due_days_after_booking = RECSET(0)("deposit_due_days_after_booking")
                        End If
                        
                        If (IsNull(RECSET(0)("deposit_due_flag"))) Then
                            promo.deposit_due_flag = 0
                        Else
                            promo.deposit_due_flag = RECSET(0)("deposit_due_flag")
                        End If
                        
                        If (IsNull(RECSET(0)("second_deposit_amount"))) Then
                            promo.second_deposit_amount = 0
                        Else
                            promo.second_deposit_amount = RECSET(0)("second_deposit_amount")
                        End If
                        
                        If (IsNull(RECSET(0)("second_deposit_amount_flag"))) Then
                            promo.second_deposit_amount_flag = 0
                        Else
                            promo.second_deposit_amount_flag = RECSET(0)("second_deposit_amount_flag")
                        End If
                        
                        If (IsNull(RECSET(0)("second_deposit_amount_for"))) Then
                            promo.second_deposit_amount_for = 0
                        Else
                            promo.second_deposit_amount_for = RECSET(0)("second_deposit_amount_for")
                        End If
                        
                        If (IsNull(RECSET(0)("second_deposit_due_date"))) Then
                            promo.second_deposit_due_date = "31/12/9999"
                        Else
                            promo.second_deposit_due_date = RECSET(0)("second_deposit_due_date")
                        End If
                        
                        If (IsNull(RECSET(0)("first_deposit_active"))) Then
                            promo.first_deposit_active = 0
                        Else
                            promo.first_deposit_active = RECSET(0)("first_deposit_active")
                        End If
                                                                      
                        If (IsNull(RECSET(0)("first_deposit_override_active"))) Then
                            promo.first_deposit_override_active = 0
                        Else
                            promo.first_deposit_override_active = RECSET(0)("first_deposit_override_active")
                        End If
                        
                        If (IsNull(RECSET(0)("second_deposit_active"))) Then
                            promo.second_deposit_active = 0
                        Else
                            promo.second_deposit_active = RECSET(0)("second_deposit_active")
                        End If
                        
                        If (IsNull(RECSET(0)("final_deposit_active"))) Then
                            promo.final_deposit_active = 0
                        Else
                            promo.final_deposit_active = RECSET(0)("final_deposit_active")
                        End If
  
                   
                    'Set the form values for the promotion requiring modifications.
                    Call ChooseItem(cmbPromo, RECSET(0)("promo_type"))
                    
                    '===ste: set form fields for Promotion ammendments (job F1499)
                    TextDueDateDays.Text = promo.final_due_days
                    Call ChooseItem(ComboFinalDueDateType, promo.final_due_flag)
                    Call ChooseItem(ComboFirstDepositAmount, promo.deposit_amount_flag)
                    txtFirstDepositDueXdaysAfterBooking.Text = promo.deposit_due_days_after_booking
                    DTSecondDeposit.Value = Format(promo.second_deposit_due_date, "dd mmm yyyy")
                    txtSecondDepositAmount.Text = promo.second_deposit_amount
                    Call ChooseItem(ComboSecondDepositAmount, promo.second_deposit_amount_flag)
                    Call ChooseItem(ComboSecondDepositDueReason, promo.second_deposit_amount_for)
                    txtFirstDepositAmount.Text = promo.depositAmount
                    
                    CheckFirstDeposit = promo.first_deposit_active
                    CheckFirstDepositOverride = promo.first_deposit_override_active
                    CheckSecondDeposit = promo.second_deposit_active
                    CheckFinalDeposit = promo.final_deposit_active
                    
                    url_split = Split(Trim(promo.url_id), ",")
                    For x = 0 To UBound(url_split)
                        For i = 0 To lstURL.ListCount - 1
                            If lstURL.ItemData(i) = CInt(url_split(x)) Then
                                lstURL.Selected(i) = True
                            End If
                        Next i
                    Next x
                                                         
                    lbl(14).Caption = RECSET(0)("document_hyperlink")
                    Txt(1).Text = RECSET(0)("description")
                    lbl(14).Caption = RECSET(0)("document_hyperlink")
                    Txt(10).Text = RECSET(0)("document_name")
                    ChkSale(0).Value = RECSET(0)("internal_sale")
                    ChkSale(1).Value = RECSET(0)("travel_trade")
                    ChkSale(2).Value = RECSET(0)("consumer_web")
                    ' dc-mod APP-304
                    If Not IsNull(RECSET(0)("consumer_web_api")) Then
                        ChkSale(3).Value = RECSET(0)("consumer_web_api")
                    End If
                    ' end
                    ' API-43 Start
                    If Not IsNull(RECSET(0)("consumer_web_api_lms")) Then
                        ChkSale(6).Value = RECSET(0)("consumer_web_api_lms")
                    End If
                    ' API-43 End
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
                        'DTDueDate.enabled = False
                    Else
                        chkFinalDue.Value = vbChecked
                        DTDueDate.enabled = True
                    End If
                    'promo.TravelCashEarned = RECSET(0)("TravelCashEarned")
                    'promo.TravelCashRedeemed = RECSET(0)("TravelCashRedeemed")
                    'Txt(19).Text = RECSET(0)("TravelCashEarned")
                    'Txt(20).Text = RECSET(0)("TravelCashRedeemed")
                    promo.MinorPromotion = RECSET(0)("Minor_Promotion")
                    
                    ' dc-mod LMS-13
                    If Not IsNull(RECSET(0)("last_minute_special")) Then
                        ChkSale(4).Value = RECSET(0)("last_minute_special")
                    End If
                    If Not IsNull(RECSET(0)("cabin_category_id")) Then
                        promo.CabinCategory = RECSET(0)("cabin_category_id")
                    Else
                        promo.CabinCategory = "0"
                    End If
                    ' end
                    
                    ' KT 27/11/13 # 1686 - Add a Flag to Promotions to enable certain ones to be allocated to Air Revenue
                    If RECSET(0)("Revenue_Allocation") = 1 Then
                        optRevenueAll(0).Value = True
                        optRevenueAll(1).Value = False
                    Else
                        optRevenueAll(0).Value = False
                        optRevenueAll(1).Value = True
                    End If
                    
                    ' APP-2647
                    If Not IsNull(RECSET(0)("early_payment_discount")) Then
                        ChkSale(5).Value = RECSET(0)("early_payment_discount")
                        If ChkSale(5).Value = 1 Then ComboFinalDueDateType.enabled = False
                    End If
                    ' end
                    
                    ' APP-2152
                    If Not IsNull(RECSET(0)("affiliate_id")) Then
                        promo.AffiliateId = RECSET(0)("affiliate_id")
                        Call ChooseItem(cmbAffiliate, promo.AffiliateId)
                    End If
                    ' END
                    ' APP-4070 Start
                    Txt(21).enabled = False
                    If Not IsNull(RECSET(0)("Commission_override_flag")) Then
                        chkSpecialComm.Value = RECSET(0)("Commission_override_flag")
                        If chkSpecialComm.Value = 1 Then
                            Txt(21).enabled = True
                        End If
                    End If
                    ' APP-4070 End
                    
                    'APP-4265
                    If Not IsNull(RECSET(0)("consumer_web_short_desc")) Then
                        promo.consumer_web_short_desc = RECSET(0)("consumer_web_short_desc")
                    Else
                        promo.consumer_web_short_desc = ""
                    End If
                    If Not IsNull(RECSET(0)("consumer_web_priority_tier")) Then
                        promo.consumer_web_priority_tier = RECSET(0)("consumer_web_priority_tier")
                    Else
                        promo.consumer_web_priority_tier = 0
                    End If
                    ' END
                    ' APP-4081 Start
                    If Not IsNull(RECSET(0)("PromoCategory")) Then
                        promo.PromotionCategory = RECSET(0)("PromoCategory")
                    Else
                        promo.PromotionCategory = 0
                    End If
                    If Not IsNull(RECSET(0)("PromoCategoryType")) Then
                        promo.PromotionCategoryType = RECSET(0)("PromoCategoryType")
                    Else
                        promo.PromotionCategoryType = 0
                    End If
                    ' APP-4750 Start
                    For i = 1 To cmbPromotionCategory.ListCount - 1
                        cmbPromotionCategory.ListIndex = i
                        If cmbPromotionCategory.ItemData(i) = promo.PromotionCategory Then Exit For
                        cmbPromotionCategory.ListIndex = 0
                    Next
                    'cmbPromotionCategory.ListIndex = cmbPromotionCategory.ItemData(promo.PromotionCategory)
                    For i = 1 To cmbPromotionType.ListCount - 1
                        cmbPromotionType.ListIndex = i
                        If cmbPromotionType.ItemData(i) = promo.PromotionCategoryType Then Exit For
                        cmbPromotionType.ListIndex = 0
                    Next
                    'cmbPromotionType.ListIndex = cmbPromotionType.ItemData(promo.PromotionCategoryType)
                        'cmbPromotionCategory.ListIndex = cmbPromotionCategory.ItemData(promo.PromotionCategory)
                        'cmbPromotionType.ListIndex = cmbPromotionType.ItemData(promo.PromotionCategoryType)
                        ' APP-4081 End
                    ' APP-4750 End
                    ' DP-90
                    If Not IsNull(RECSET(0)("promo_action_percent")) Then
                        promo.promo_action_percent = RECSET(0)("promo_action_percent")
                        Call ChooseItem(cmbPercentInclusions, promo.promo_action_percent)
                    Else
                        promo.promo_action_percent = 0
                    End If
                    ' END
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
           promo.Brand = 0
           promo.TourMarket = 0
           promo.TourClass = 0
           promo.DisplayComment = ""
           promo.VoucherComment = ""
           promo.MaxAllotment = 0
           promo.Package = 0
           promo.Allotment = "FREESALE"
           optInv(0).Value = True
           Txt(2).Text = "FREESALE"
           Txt(2).enabled = False
           promo.contract = 0
           promo.Supplier = 0
           promo.SubPackage = 0
           promo.offset = 0
           promo.Nett = 0
           promo.RoundingRule = 0
           promo.RoundingAmount = 0
           promo.FinalDueDate = Date
           promo.InternalComment = ""
           promo.Office = 0
           promo.Department = 0
           promo.document_hyperlink = ""
           promo.document_name = ""
           promo.url_id = ""
           'promo.TravelCashEarned = 0
           'promo.TravelCashRedeemed = 0
           promo.MinorPromotion = 0
           promo.CabinCategory = "0" ' dc-mod LMS-13
           promo.AffiliateId = -1 ' APP-2152
           ' KT 27/11/13 # 1686 - Add a Flag to Promotions to enable certain ones to be allocated to Air Revenue
           optRevenueAll(1).Value = False
           promo.Commission_override_flag = 0 ' APP-4070
           promo.Commission_override_rate = 0 ' APP-4070
           promo.consumer_web_short_desc = "" ' APP-4265
           promo.consumer_web_priority_tier = 0 ' APP-4265
           promo.PromotionCategory = 0 ' APP-4081
           promo.PromotionCategoryType = 0 ' APP-4081
           promo.promo_action_percent = 0 ' DP-90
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
    'Call LoadBox_wText(lstURL, txtSQL$, 0, vALL)
    Call LoadBox(lstURL, txtSQL$, 0)
    
    optPromoStatus(0).Value = True
    optPromoStatus(1).Value = False
    chkFinalDue.Value = vbUnchecked
    'DTDueDate.enabled = False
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
    
    ' APP-2152
    txtSQL$ = "SELECT -1 as id, ' ' as description UNION ALL "
    txtSQL$ = txtSQL$ & "SELECT affiliateid as id, affiliatename as description from dbo.affiliate_view (nolock) where status = 1 AND affiliateid > 0 order by id"
    Call LoadBox(cmbAffiliate, txtSQL$, 0)
    ' END

    ' APP-4081
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 and type = 'PROMOTION CATEGORY' ORDER BY description"
    Call LoadBox_wText(cmbPromotionCategory, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 AND type = 'PROMOTION CLASSIFICATION' ORDER BY description"
    Call LoadBox_wText(cmbPromotionType, txtSQL$, 0, "[None]")
    ' END
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdCustomer_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        If grdCustomer.row > grdCustomer.FixedRows Then
            PopupMenu edtmnu(1)
        End If
    End If
End Sub

Private Sub grdDates_DblClick()
    Call cmdDates_Click(2)
End Sub

Private Sub grdDates_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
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

Private Sub grdPackage_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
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
    'Call ToggleSelectAll(lstURL)
End Sub
' dc-mod LMS-13
Private Sub lstCabinCategory_Click()
    Call ToggleSelectAll(lstCabinCategory)
End Sub
' end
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

' APP-4265
Private Sub lstCustomerMarket_LostFocus()
    Call cmbPromotionType_LostFocus
End Sub
' END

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
        Txt(2).Text = "FREESALE"
        Txt(2).enabled = False
    ElseIf Index = 1 Then
        Txt(2).Text = "ONREQUEST"
        Txt(2).enabled = False
    Else
        Txt(2).Text = ""
        Txt(2).enabled = True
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
            Call SelectListItems(lstOffice, promo.Office)
            
            'KC D45, 12 Aug 2008
            'Ensure correct department is selected.
            
            txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) WHERE office_id IN (" & GetListItems(lstOffice) & ") ORDER BY department"
            Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
            Call SelectListItems(lstDepartment, promo.Department)
                   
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
            Call SelectListItems(lstBrand, promo.Brand)
            'pgh - All Listboxes dependant on the brand are loaded automatically using CheckDependencies()
            Call SelectListItems(lstTourMarket, promo.TourMarket)
            Call SelectListItems(lstPackageType, promo.PackageType)
            Call SelectListItems(lstTourClass, promo.TourClass)
    
            cmbTourLen.clear
            Call cmbTourLen.AddItem("TD - Tour Days", 0)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 1
            Call cmbTourLen.AddItem("DP - Days Prior To Departure", 1)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 2
            Call cmbTourLen.AddItem("CD - Coach Days", 2)
            cmbTourLen.ItemData(cmbTourLen.NewIndex) = 3
        
            If gMODIFY2 Then
                If InStr(promo.Package, ",") > 0 Then
                    aryPackage = Split(promo.Package, ",")
                Else
                    ReDim aryPackage(0)
                    aryPackage(0) = promo.Package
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
                    Txt(14).Text = promo.TourLengthMin
                    Txt(5).Text = promo.TourLengthMax
                End If
            End If
            
            ' dc-mod LMS-13
            Call lstCabinCategory_Init
            ' end
                           
        Case 5:  'Contract
            'Load contract frame
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id NOT IN (0, 3, 6, 9, 11) AND type = 'CONTRACT TYPE' ORDER BY description"
            Call LoadBox_wText(cmbContType, txtSQL$, 0, vALL)
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 AND type = 'MISC CATEGORY' ORDER BY description"
            Call LoadBox_wText(cmbMiscType, txtSQL$, 0, vALL)
            Txt(12).Text = 0    'contract_id
            
            If gMODIFY2 Then
                'Load Contracts Frame
                Txt(12).Text = promo.contract
                txtSQL$ = "SELECT description FROM dbo.contract (nolock) WHERE contract_id = " & promo.contract
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    Txt(13).Text = RECSET(1)("description")
                End If
                Call ChooseItem(cmbContType, promo.contractType)
                Call ChooseItem(cmbMiscType, promo.miscType)
                'Load Supplier
                Txt(15).Tag = promo.Supplier
                txtSQL$ = "SELECT name FROM dbo.supplier (nolock) WHERE supplier_id = " & promo.Supplier
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    Txt(15).Text = RECSET(1)("name")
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
            
            ' DP-90
            cmbPercentInclusions.clear
            txtSQL$ = "SELECT ID, Description FROM Lookup WHERE Type = 'PROMOTION % INCLUSIONS' ORDER BY ID"
            Call LoadBox(cmbPercentInclusions, txtSQL$, 0)
            Call ChooseItem(cmbPercentInclusions, promo.promo_action_percent)
            ' END
            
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
            
            Txt(17).Text = "0.00"

            Txt(8).Text = 0     'promo_rate
            Txt(9).Text = 0     'no_pax
            ' APP-4070
            chkSpecialComm.Value = promo.Commission_override_flag
            Txt(21).Text = promo.Commission_override_rate
            
            chkFinalDue.Value = vbUnchecked
            'DTDueDate.enabled = False
            
            ' APP-4081 Start
            If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
                cmbPromotionCategory.Visible = False
                cmbPromotionType.Visible = False
                lblPromotionCategory.Visible = False
                lblPromotionType.Visible = False
            Else
                cmbPromotionCategory.Visible = True
                cmbPromotionType.Visible = True
                lblPromotionCategory.Visible = True
                lblPromotionType.Visible = True
                txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 and type = 'PROMOTION CATEGORY' ORDER BY description"
                Call LoadBox_wText(cmbPromotionCategory, txtSQL$, 0, "[None]")
                ' APP-4750 Start
                For i = 1 To cmbPromotionCategory.ListCount - 1
                    cmbPromotionCategory.ListIndex = i
                    If cmbPromotionCategory.ItemData(i) = promo.PromotionCategory Then Exit For
                    cmbPromotionCategory.ListIndex = 0
                Next
                'cmbPromotionCategory.ListIndex = cmbPromotionCategory.ItemData(promo.PromotionCategory)
                txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id > 0 AND type = 'PROMOTION CLASSIFICATION' ORDER BY description"
                Call LoadBox_wText(cmbPromotionType, txtSQL$, 0, "[None]")
                For i = 1 To cmbPromotionType.ListCount - 1
                    cmbPromotionType.ListIndex = i
                    If cmbPromotionType.ItemData(i) = promo.PromotionCategoryType Then Exit For
                    cmbPromotionType.ListIndex = 0
                Next
                'cmbPromotionType.ListIndex = cmbPromotionType.ItemData(promo.PromotionCategoryType)
                ' APP-4750 End
            End If
            ' APP-4081 End
            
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
                    Txt(8).Text = Round(promo.PromoRate, 2)
                'Else
                '    txt(8).Text = promo.PromoRate
                'End If
                chkDep.Value = promo.Deposit
                'Txt(11).Text = promo.depositAmount
                chkCombine.Value = promo.Combine
                chkComm.Value = promo.commission
                Txt(16).Text = promo.CommissionRate
                chkNett = promo.Nett
                Txt(9).Text = promo.NumberPax
                cmbRType.ListIndex = promo.RoundingRule
                Txt(17).Text = Format(promo.RoundingAmount, "##0.00")
                DTDueDate.Value = promo.FinalDueDate
                If Format(promo.FinalDueDate, "dd mmm yyyy") = "31 Dec 9999" Then
                    chkFinalDue.Value = vbUnchecked
                    DTDueDate.enabled = False
                Else
                    chkFinalDue.Value = vbChecked
                    DTDueDate.enabled = True
                End If
                chkMinorPromotion.Value = promo.MinorPromotion
            End If
            
            ' APP-2719
            'Txt(11).enabled = False
            ' END
        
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
        
            Txt(3).Text = 0     'max_fld
            Txt(4).Text = 0     'offset
            
            If gMODIFY2 Then
                'Load allotment frame
                Txt(2).Text = promo.Allotment
                Txt(3).Text = promo.MaxAllotment
                Txt(4).Text = promo.offset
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
                Txt(6).Text = promo.DisplayComment
                Txt(7).Text = promo.VoucherComment
                Txt(18).Text = promo.InternalComment
            End If
            
        Case 9: 'Payment Rules
            If cmbPromo.ItemData(cmbPromo.ListIndex) = 3 Then
                Call MsgBox("Payment Rules Section is not applicable to Special Fare promotions.", vbOKOnly, GetAppTitle)
                'pgh - Set selected tab to last active tab
                For i = 1 To tabMain.tabs.count
                    If tabMain.tabs(i).Key = "L" Then
                        tabMain.SelectedItem = tabMain.tabs(i)
                        Exit For
                    End If
                Next
                Exit Sub
            End If
            '=== setup dropdown values
            '=== N.B. for each dropdown vlaue it must be set to item index= zero (LoadBox, last param)
            '=== and then ChooseItem is called to correctly set the VALUE (not INDEX, or TEXT) of the dropdown
                                    
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id <>0 AND type = 'DEPOSIT AMOUNT TYPE' ORDER BY description"
            Call LoadBox(ComboFirstDepositAmount, txtSQL$, 0)
            Call ChooseItem(ComboFirstDepositAmount, promo.deposit_amount_flag)
            
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id <>0 AND type = 'DEPOSIT AMOUNT TYPE' ORDER BY description"
            Call LoadBox(ComboSecondDepositAmount, txtSQL$, 0)
            Call ChooseItem(ComboSecondDepositAmount, promo.second_deposit_amount_flag)
            
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CONTRACT TYPE' AND id IN (1, 5, 9, 10, 12) ORDER BY description"
            Call LoadBox_wText(ComboSecondDepositDueReason, txtSQL$, 0, "Not Applicable")
            Call ChooseItem(ComboSecondDepositDueReason, promo.second_deposit_amount_for)
            
            txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE id <>0 AND type = 'DEPOSIT DUE TYPE' ORDER BY description"
            Call LoadBox(ComboFinalDueDateType, txtSQL$, 0)
            Call ChooseItem(ComboFinalDueDateType, promo.final_due_flag)
            
            '=== enable only one of the fixed date box or the X days box
            ComboFinalDueDateTypeChange
            
            '=== enable or disable subsections
            CheckFirstDepositChange
            CheckFirstDepositOverrideChange
            CheckSecondDepositChange
            CheckFinalDepositChange
                        
            'If gMODIFY2 Then
        
             '   DTDueDate.Value = promo.FinalDueDate
              '  If Format(promo.FinalDueDate, "dd mmm yyyy") = "31 Dec 9999" Then
                    'DTDueDate.enabled = False
              '  Else
             '       DTDueDate.enabled = True
             '   End If
                'txtFirstDepositAmount.Text = promo.depositAmount
            'End If
            
        Case 10: 'Payment Rules
        
            If gMODIFY2 Then
                'Load comments frane
                Txt(22).Text = promo.consumer_web_short_desc
                Txt(23).Text = promo.consumer_web_priority_tier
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
    
    ' dc-mod LMS-13
    If tabPackage.SelectedItem.Index > 1 And tabPackage.SelectedItem.Index <= 6 And grdPackage.Rows > grdPackage.FixedRows + 1 Then
        Call MsgBox("Package filtering is not applicable when a specific package has been selected.", vbOKOnly, GetAppTitle)
        'Set selected tab to last active tab
        For i = 1 To tabPackage.tabs.count
            If tabPackage.tabs(i).Key = "L" Then
                tabPackage.SelectedItem = tabPackage.tabs(i)
                Exit For
            End If
        Next
    Else
        'If tabPackage.SelectedItem.Index = 7 And ChkSale(4) <> 1 Then
        '    Call MsgBox("Cabin category is not applicable when last minute sale is not checked.", vbOKOnly, GetAppTitle)
            'Set selected tab to last active tab
        '    For i = 1 To tabPackage.tabs.count
        '        If tabPackage.tabs(i).Key = "L" Then
        '            tabPackage.SelectedItem = tabPackage.tabs(i)
        '            Exit For
        '        End If
        '    Next
        'Else
            If tabPackage.SelectedItem.Index = 7 And grdPackage.Rows = grdPackage.FixedRows + 1 Then
                Call MsgBox("Cabin category is not applicable when no package has been selected.", vbOKOnly, GetAppTitle)
                'Set selected tab to last active tab
                tabPackage.SelectedItem = tabPackage.tabs(1)
           Else
                'Flag this package as the last active tab.
                For i = 1 To tabPackage.tabs.count
                    tabPackage.tabs(i).Key = ""
                Next
                tabPackage.SelectedItem.Key = "L"
                fraPackage(tabPackage.SelectedItem.Index).ZOrder 0
             End If
        'End If
    End If
    ' end
    
End Sub

Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 2
            KeyAscii = cv.UCaseAscii(KeyAscii)
        Case 8, 11, 17, 19, 20
            KeyAscii = cv.DecimalChar(KeyAscii)
        Case 3, 4, 5, 9, 14, 23 ' APP-4265
            KeyAscii = cv.IntChar(KeyAscii)
    End Select
End Sub

' APP-4265
Private Sub txt_LostFocus(Index As Integer)
' APP-4482
    If Index = 8 Or Index = 1 Then
        Call cmbPromotionType_LostFocus
    End If
End Sub
' END

Private Sub txtFirstDepositAmount_KeyPress(KeyAscii As Integer)
    'Accepts only numeric input
    Select Case KeyAscii
      Case vbKey0 To vbKey9
      Case vbKeyBack, vbKeyClear, vbKeyDelete
      Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown, vbKeyTab
      Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub

Private Sub txtFirstDepositDueXdaysAfterBooking_KeyPress(KeyAscii As Integer)
    'Accepts only numeric input
    Select Case KeyAscii
      Case vbKey0 To vbKey9
      Case vbKeyBack, vbKeyClear, vbKeyDelete
      Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown, vbKeyTab
      Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub

Private Sub txtSecondDepositAmount_KeyPress(KeyAscii As Integer)
    'Accepts only numeric input
    Select Case KeyAscii
      Case vbKey0 To vbKey9
      Case vbKeyBack, vbKeyClear, vbKeyDelete
      Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown, vbKeyTab
      Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub

Private Sub TextDueDateDays_KeyPress(KeyAscii As Integer)
    'Accepts only numeric input
    Select Case KeyAscii
      Case vbKey0 To vbKey9
      Case vbKeyBack, vbKeyClear, vbKeyDelete
      Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown, vbKeyTab
      Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub

' dc-mod LMS-13
Private Sub lstCabinCategory_Init()
Dim i As Integer
Dim txtSQL$
Dim pckg
    For i = 2 To grdPackage.Rows - 1
        pckg = pckg & grdPackage.TextMatrix(i, 1) & ","
    Next i
    If Len(pckg) = 0 Then pckg = "0,"
    pckg = Left(pckg, Len(pckg) - 1)
    txtSQL$ = "select distinct " & _
        "pds.room_type_id , lk.Description " & _
    "From " & _
        "package_detail_supplier_view2_te pds " & _
        "inner join [lookup] lk ON pds.room_type_id = lk.id AND lk.type = 'CRUISE CATEGORY' " & _
    "Where " & _
        "pds.package_id in (select value from udf_split('" & pckg & "', ',')) and " & _
        "pds.contract_id > 0 and " & _
        "pds.supplier_id > 0 and " & _
        "pds.supplier_type = 10 " & _
    "order by description"
    Call LoadBox_wText(lstCabinCategory, txtSQL$, 0, vALL)
    Call SelectListItems(lstCabinCategory, promo.CabinCategory)
End Sub
' end

