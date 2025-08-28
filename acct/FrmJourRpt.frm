VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmJourRpt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reports"
   ClientHeight    =   6630
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   5565
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstCurrency 
      Height          =   1410
      Left            =   1080
      Style           =   1  'Checkbox
      TabIndex        =   112
      Top             =   1920
      Visible         =   0   'False
      Width           =   4215
   End
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   240
      TabIndex        =   111
      Top             =   1200
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.ListBox lstOffice 
      Height          =   1410
      Left            =   1080
      Style           =   1  'Checkbox
      TabIndex        =   109
      Top             =   480
      Width           =   4215
   End
   Begin VB.ComboBox cmbComp 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   4095
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   3
      Left            =   3720
      TabIndex        =   95
      Top             =   6120
      Width           =   1215
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&View Report"
      Height          =   375
      Index           =   0
      Left            =   480
      TabIndex        =   94
      Top             =   6120
      Width           =   1215
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "5"
      Height          =   2175
      Index           =   1
      Left            =   240
      TabIndex        =   13
      Top             =   3600
      Width           =   5055
      Begin VB.OptionButton Opt 
         Caption         =   "Include Details"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   19
         Top             =   1200
         Width           =   1695
      End
      Begin VB.OptionButton Opt 
         Caption         =   "Summary Only"
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   18
         Top             =   1200
         Width           =   1695
      End
      Begin VB.TextBox txtCheckNum 
         Height          =   285
         Left            =   1320
         TabIndex        =   15
         Top             =   240
         Width           =   3495
      End
      Begin VB.TextBox txtItem1 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   17
         Top             =   720
         Width           =   3465
      End
      Begin MSComCtl2.DTPicker dtPick1 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   21
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick1 
         Height          =   285
         Index           =   1
         Left            =   3360
         TabIndex        =   23
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Account # Starts From:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   16
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lbl1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Cheque Number:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   14
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lbl1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Date &Range:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   20
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "t&o"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   22
         Top             =   1680
         Width           =   255
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "0"
      Height          =   2175
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   3600
      Width           =   5055
      Begin VB.TextBox txtItem0 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1200
         Width           =   3465
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   720
         Width           =   3495
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   3495
      End
      Begin MSComCtl2.DTPicker dtPick0 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   10
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick0 
         Height          =   285
         Index           =   1
         Left            =   3360
         TabIndex        =   12
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl0 
         Alignment       =   1  'Right Justify
         Caption         =   "Date From:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   9
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl0 
         Alignment       =   1  'Right Justify
         Caption         =   "Ref. Name:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lbl0 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal Type:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl0 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   3
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl0 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   2880
         TabIndex        =   11
         Top             =   1680
         Width           =   255
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Height          =   2175
      Index           =   8
      Left            =   240
      TabIndex        =   89
      Top             =   3600
      Width           =   5055
      Begin VB.OptionButton Opt8 
         Caption         =   "Summary Only"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   92
         Top             =   1560
         Width           =   1695
      End
      Begin VB.OptionButton Opt8 
         Caption         =   "Include Details"
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   93
         Top             =   1560
         Width           =   1695
      End
      Begin VB.ComboBox cmbAcct8 
         Height          =   315
         Left            =   1320
         TabIndex        =   91
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lbl8 
         Caption         =   "Account #:"
         Height          =   375
         Left            =   480
         TabIndex        =   90
         Top             =   840
         Width           =   855
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "6"
      Height          =   2175
      Index           =   6
      Left            =   240
      TabIndex        =   68
      Top             =   3600
      Width           =   5055
      Begin VB.TextBox txtItem6 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   74
         Top             =   1200
         Width           =   3465
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   70
         Top             =   0
         Width           =   3495
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   72
         Top             =   360
         Width           =   3495
      End
      Begin VB.TextBox txtItem6 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   73
         Top             =   840
         Width           =   3465
      End
      Begin MSComCtl2.DTPicker dtPick6 
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   77
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick6 
         Height          =   315
         Index           =   1
         Left            =   3360
         TabIndex        =   79
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl6 
         Alignment       =   1  'Right Justify
         Caption         =   "Account # End:"
         Height          =   375
         Index           =   5
         Left            =   120
         TabIndex        =   108
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lbl6 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   2880
         TabIndex        =   78
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lbl6 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   69
         Top             =   0
         Width           =   735
      End
      Begin VB.Label lbl6 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal Type:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   71
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lbl6 
         Alignment       =   1  'Right Justify
         Caption         =   "Account # Starts From:"
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   75
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lbl6 
         Alignment       =   1  'Right Justify
         Caption         =   "Date From:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   76
         Top             =   1680
         Width           =   975
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "(2)"
      Height          =   2175
      Index           =   2
      Left            =   240
      TabIndex        =   24
      Top             =   3600
      Width           =   5055
      Begin VB.TextBox txtItem2 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   25
         Top             =   120
         Width           =   3465
      End
      Begin VB.ComboBox cmb2 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtItem2 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   3000
         MaxLength       =   50
         TabIndex        =   30
         Top             =   1200
         Width           =   705
      End
      Begin VB.TextBox txtItem2 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   27
         Top             =   600
         Width           =   3465
      End
      Begin MSComCtl2.DTPicker dtPick2 
         Height          =   315
         Left            =   1440
         TabIndex        =   32
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Account # End:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   107
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Beg Month/Year:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   0
         TabIndex        =   28
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label lbl2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "End Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   31
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Account # Starts From:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   26
         Top             =   120
         Width           =   855
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "7"
      Height          =   2175
      Index           =   7
      Left            =   240
      TabIndex        =   80
      Top             =   3600
      Width           =   5055
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   7
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   84
         Top             =   960
         Width           =   3495
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   7
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   82
         Top             =   240
         Width           =   3495
      End
      Begin MSComCtl2.DTPicker dtPick7 
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   86
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick7 
         Height          =   315
         Index           =   1
         Left            =   3360
         TabIndex        =   88
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl7 
         Alignment       =   1  'Right Justify
         Caption         =   "Date From:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   85
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl7 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal Type:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   83
         Top             =   960
         Width           =   975
      End
      Begin VB.Label lbl7 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   81
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   87
         Top             =   1680
         Width           =   255
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "5"
      Height          =   2175
      Index           =   5
      Left            =   240
      TabIndex        =   59
      Top             =   3600
      Width           =   5055
      Begin VB.OptionButton opt5 
         Caption         =   "Group By Res Operator"
         Height          =   375
         Index           =   1
         Left            =   3000
         TabIndex        =   65
         Top             =   1320
         Width           =   1695
      End
      Begin VB.OptionButton opt5 
         Caption         =   "Group By Journal"
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   64
         Top             =   1320
         Value           =   -1  'True
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtItem 
         Height          =   315
         Index           =   5
         Left            =   1320
         TabIndex        =   67
         Top             =   1680
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58982401
         CurrentDate     =   36922
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   61
         Top             =   360
         Width           =   3495
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   63
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lbl5 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal:"
         Height          =   255
         Index           =   8
         Left            =   480
         TabIndex        =   60
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lbl5 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal Type:"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   62
         Top             =   840
         Width           =   975
      End
      Begin VB.Label lbl5 
         Alignment       =   1  'Right Justify
         Caption         =   "&Deposit Date:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   66
         Top             =   1680
         Width           =   975
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "(4)"
      Height          =   2175
      Index           =   9
      Left            =   360
      TabIndex        =   96
      Top             =   3600
      Width           =   5055
      Begin MSComCtl2.UpDown UpDown9 
         Height          =   285
         Left            =   1920
         TabIndex        =   99
         Top             =   240
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   503
         _Version        =   393216
         Value           =   1980
         BuddyControl    =   "Text9"
         BuddyDispid     =   196634
         OrigLeft        =   2160
         OrigTop         =   120
         OrigRight       =   2400
         OrigBottom      =   405
         Max             =   2099
         Min             =   1980
         SyncBuddy       =   -1  'True
         BuddyProperty   =   65547
         Enabled         =   -1  'True
      End
      Begin VB.TextBox Text9 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   98
         Top             =   240
         Width           =   585
      End
      Begin VB.ComboBox cmbMonth9 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   101
         Top             =   240
         Width           =   1575
      End
      Begin VB.Frame Frame9 
         Caption         =   "&Account Range"
         Height          =   1215
         Left            =   240
         TabIndex        =   102
         Top             =   720
         Width           =   4575
         Begin VB.TextBox txtItem9 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   1
            Left            =   960
            MaxLength       =   50
            TabIndex        =   106
            Top             =   720
            Width           =   3465
         End
         Begin VB.TextBox txtItem9 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   0
            Left            =   960
            MaxLength       =   50
            TabIndex        =   104
            Top             =   360
            Width           =   3465
         End
         Begin VB.Label lbl9 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&To:"
            ForeColor       =   &H80000008&
            Height          =   375
            Index           =   2
            Left            =   0
            TabIndex        =   105
            Top             =   720
            Width           =   855
         End
         Begin VB.Label lbl9 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fro&m:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   0
            TabIndex        =   103
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Label lbl9 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fiscal &Year:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   5
         Left            =   360
         TabIndex        =   97
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl9 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Mo&nth:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   2520
         TabIndex        =   100
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "(4)"
      Height          =   2175
      Index           =   4
      Left            =   240
      TabIndex        =   45
      Top             =   3600
      Width           =   5055
      Begin MSComCtl2.UpDown UpDown1 
         Height          =   285
         Left            =   1906
         TabIndex        =   48
         Top             =   120
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   503
         _Version        =   393216
         Value           =   1980
         AutoBuddy       =   -1  'True
         BuddyControl    =   "txtFY4"
         BuddyDispid     =   196644
         OrigLeft        =   2160
         OrigTop         =   120
         OrigRight       =   2400
         OrigBottom      =   405
         Max             =   2099
         Min             =   1980
         SyncBuddy       =   -1  'True
         BuddyProperty   =   65547
         Enabled         =   -1  'True
      End
      Begin VB.OptionButton optAcct 
         Caption         =   "By Account #"
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   52
         Top             =   480
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optAcct 
         Caption         =   "By Month"
         Height          =   255
         Index           =   1
         Left            =   2760
         TabIndex        =   53
         Top             =   480
         Width           =   1095
      End
      Begin VB.Frame Frame1 
         Caption         =   "&Account Range"
         Height          =   1215
         Left            =   240
         TabIndex        =   54
         Top             =   840
         Width           =   4575
         Begin VB.TextBox txtItem4 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   2
            Left            =   960
            MaxLength       =   50
            TabIndex        =   56
            Top             =   360
            Width           =   3465
         End
         Begin VB.TextBox txtItem4 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   3
            Left            =   960
            MaxLength       =   50
            TabIndex        =   58
            Top             =   720
            Width           =   3465
         End
         Begin VB.Label lbl4 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fro&m:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   21
            Left            =   0
            TabIndex        =   55
            Top             =   360
            Width           =   855
         End
         Begin VB.Label lbl4 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&To:"
            ForeColor       =   &H80000008&
            Height          =   375
            Index           =   20
            Left            =   0
            TabIndex        =   57
            Top             =   720
            Width           =   855
         End
      End
      Begin VB.ComboBox cmbMonth 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   120
         Width           =   1575
      End
      Begin VB.TextBox txtFY4 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   47
         Top             =   120
         Width           =   825
      End
      Begin VB.Label lbl4 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "View Balances:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   51
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lbl4 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Mo&nth:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   19
         Left            =   2520
         TabIndex        =   49
         Top             =   120
         Width           =   615
      End
      Begin VB.Label lbl4 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fiscal &Year:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   18
         Left            =   360
         TabIndex        =   46
         Top             =   120
         Width           =   855
      End
   End
   Begin VB.Frame fraRpt 
      BorderStyle     =   0  'None
      Caption         =   "(3)"
      Height          =   2175
      Index           =   3
      Left            =   240
      TabIndex        =   33
      Top             =   3720
      Width           =   5055
      Begin VB.CommandButton cmdCust_Supp 
         Caption         =   "..."
         Height          =   375
         Left            =   4440
         TabIndex        =   40
         Top             =   1200
         Width           =   375
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   240
         Width           =   3495
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   720
         Width           =   3495
      End
      Begin MSComCtl2.DTPicker dtPick3 
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   42
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick3 
         Height          =   315
         Index           =   1
         Left            =   3360
         TabIndex        =   44
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   58982403
         CurrentDate     =   36942
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cust/Supp  Name:"
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   4
         Left            =   0
         TabIndex        =   38
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label lblCust_Supp 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   375
         Left            =   1320
         TabIndex        =   39
         Top             =   1200
         Width           =   3135
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Journal Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   36
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Date &Range:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   41
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   34
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2880
         TabIndex        =   43
         Top             =   1680
         Width           =   255
      End
   End
   Begin VB.Label lblCurrency 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency :"
      Height          =   255
      Left            =   240
      TabIndex        =   113
      Top             =   1920
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Office:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   110
      Top             =   600
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Compa&ny:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&View Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print Report"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmJourRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iFr As Integer
Dim Loading As Boolean

Private Sub cmb2_Click()
    dtPick2.Value = Format(DateAdd("d", -1, DateAdd("m", 1, CDate("1 " & MonthName(cmb2.ListIndex + 1, True) & " " & Val(txtItem2(0).Text)))), gDateFmt)
End Sub
Private Sub cmbComp_Click()

Dim txtSQL  As String
Dim i       As Integer

    If Loading Then Exit Sub
    
    'Load office
    txtSQL = "SELECT office_id, office_name FROM office WHERE office.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL, 0, vALL)
    lstOffice.Selected(0) = True
      
      If iFr = 0 Or iFr = 3 Or iFr = 5 Or iFr = 6 Or iFr = 7 Then
        i = iFr
        cmbJour(i).clear
        If cmbComp.ListIndex > -1 Then
            Select Case Me.tagData
            Case "R", "P", "D":
                txtSQL = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = '" & Me.tagData & "' ORDER by journal_code"
            Case "G2", "ADJ":
                txtSQL = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER by journal_code"
            Case "H":
                txtSQL = "SELECT 0, journal_code + '-' + description "
                txtSQL = txtSQL & " FROM journal "
                txtSQL = txtSQL & " WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
                txtSQL = txtSQL & " and type = 'R' ORDER by journal_code"
            Case "C", "TB", "AAR", "CS":
                txtSQL = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER by journal_code"
            End Select
            Call LoadBox(cmbJour(i), txtSQL, 0)
            If Not (Me.tagData = "H" And opt5(0).Value = True) Then
                cmbJour(i).AddItem vALL, 0
            End If
            cmbJour(i).ListIndex = 0
        End If
    ElseIf iFr = 8 Then
        txtSQL = "SELECT DISTINCT 0, account_number + '- ' + description FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND active=1"
        txtSQL = txtSQL & " AND Len(bank_account_no) >0"
        Call LoadBox(cmbAcct8, txtSQL, 0)
    End If

End Sub

Private Sub cmbJour_Click(Index As Integer)
Dim txtSQL      As String
Dim iJ          As Integer
Dim iJT         As Integer
 On Error Resume Next
 If iFr = 0 Or iFr = 3 Or iFr = 5 Or iFr = 6 Or iFr = 7 Then
    iJ = iFr
    iJT = iFr
       cmbJType(iJT).clear
    If cmbJour(iJ).ListIndex > -1 And cmbJour(iJ).Text <> vALL Then
        txtSQL = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour(iJ).Text, (InStr(cmbJour(iJ).Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType(iJT), txtSQL, 0)
    End If
    cmbJType(iJT).AddItem vALL, 0
    cmbJType(iJT).ListIndex = 0
End If

End Sub

Private Sub cmdCust_Supp_Click()
Dim txtSQL      As String

    lblCust_Supp.Caption = ""
    LoadVBForm frmFindRef
    gCHANGE = False
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If frmFindRef.optRef(0).Value = True Then   'Customer
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL = "Select customer_id,name FROM customer "
                txtSQL = txtSQL & " WHERE customer_id= " & Val(frmFindRef.Tag) & ""
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    lblCust_Supp.Visible = True
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = RECSET(0)("customer_id")
                End If
                cmdCust_Supp.Tag = "C"
            End If
        Else    'Supplier
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL = "Select supplier_id,name FROM supplier "
                txtSQL = txtSQL & " WHERE supplier_id= " & Val(frmFindRef.Tag) & ""
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    lblCust_Supp.Visible = True
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = RECSET(0)("supplier_id")
                End If
                cmdCust_Supp.Tag = "S"
            End If
        
        End If
    End If
    Unload frmFindRef
    Set frmFindRef = Nothing
    
End Sub

Private Sub cmdMain_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim offices As String
Dim sort() As String
Dim stDate As String
Dim endDate As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim i   As Integer
Dim currencies As String

    Select Case Index
    Case 0:   'Run/Print report
        
        'select formula
        Select Case Me.tagData
        Case "ADJ": 'adjustment register
            stDate = "Date(" & Year(dtPick7(0).Value) & ", " & Month(dtPick7(0).Value) & ", " & day(dtPick7(0).Value) & ")"
            endDate = "Date(" & Year(dtPick7(1).Value + 1) & ", " & Month(dtPick7(1).Value + 1) & ", " & day(dtPick7(1).Value + 1) & ")"
      
            frmTxt$ = "{transaction_file.transaction_date} >= " & stDate & " AND {transaction_file.transaction_date} < " & endDate
            frmTxt$ = frmTxt$ & " AND {company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            If cmbJour(7) <> vALL Then
                frmTxt$ = frmTxt$ & " AND {journal.journal_code} = '" & Left$(cmbJour(7).Text, (InStr(cmbJour(7).Text, "-")) - 1) & "' "
            End If
            If cmbJType(7) <> vALL Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.journal_type} = '" & Left$(cmbJType(7).Text, 3) & "' "
            End If
       
            ReDim param(4)
            param(1) = Format(dtPick7(0).Value, gDateFmt)
            param(2) = Format(dtPick7(1).Value, gDateFmt)
            param(3) = Trim$(cmbJour(7).Text)
            param(4) = Trim$(cmbJType(7).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Adjust Register Report"
            rptName = gRPTDIR & "Adjust_reg.rpt"

        Case "R", "P", "D":     'AR, AP, Disb Daily Journal
            'Validate office
            If lstOffice.selCount = 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Determine office selection criteria
            offices = ""
            If lstOffice.Selected(0) = True Then  'All offices are selected
                For i = 1 To lstOffice.ListCount - 1
                    If i = 1 Then
                        offices = lstOffice.ItemData(i)
                    Else
                        offices = offices & ", " & lstOffice.ItemData(i)
                    End If
                Next i
            Else    'only include selected offices
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(offices) = 0 Then
                            offices = lstOffice.ItemData(i)
                        Else
                            offices = offices & ", " & lstOffice.ItemData(i)
                        End If
                    End If
                Next i
            End If
            
            'convert date formats to crystal rpts date format
            stDate = "Date(" & Year(dtPick0(0).Value) & ", " & Month(dtPick0(0).Value) & ", " & day(dtPick0(0).Value) & ")"
            endDate = "Date(" & Year(dtPick0(1).Value + 1) & ", " & Month(dtPick0(1).Value + 1) & ", " & day(dtPick0(1).Value + 1) & ")"
            frmTxt$ = "{daily_transaction_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
            
            frmTxt$ = frmTxt$ & " AND {daily_transaction_view.transaction_date} >= " & stDate & " AND {daily_transaction_view.transaction_date} < " & endDate
            If offices <> "" Then
                frmTxt$ = frmTxt$ & " AND {users_view.office_id} IN [" & offices & "]"
            End If
            
            If Me.tagData = "R" Then
                frmTxt$ = frmTxt$ & " AND {daily_transaction_view.type} = ""R"""
                rptTitle = "Daily Receivables Transaction Journal"
            ElseIf Me.tagData = "P" Then
                frmTxt$ = frmTxt$ & " AND {daily_transaction_view.type} = ""P"""
                rptTitle = "Daily Payable Transaction Journal"
            ElseIf Me.tagData = "D" Then
                frmTxt$ = frmTxt$ & " AND {daily_transaction_view.type}= ""D"""
                rptTitle = "Daily Disbursement Transaction Journal"
            End If
            If cmbJour(0) <> vALL Then
                If cmbJour(0) <> "" Then
                    frmTxt$ = frmTxt$ & " AND {daily_transaction_view.journal_code} = '" & Left$(cmbJour(0).Text, (InStr(cmbJour(0).Text, "-")) - 1) & "' "
                End If
            End If
            If cmbJType(0) <> vALL Then
                frmTxt$ = frmTxt$ & " AND {daily_transaction_view.journal_type} = '" & Left$(cmbJType(0).Text, 3) & "' "
            End If
            If Len(txtItem0(2).Text) > 0 Then
                frmTxt$ = frmTxt$ & " AND {daily_transaction_view.name} startswith """ & txtItem0(2).Text & """"
            End If
            
            ReDim param(5)
            param(1) = Format(dtPick0(0).Value, gDateFmt)
            param(2) = Format(dtPick0(1).Value, gDateFmt)
            param(3) = Trim$(cmbJour(0).Text)
            param(4) = Trim$(cmbJType(0).Text)
            param(5) = Trim$(txtItem0(2).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptName = gRPTDIR & "daily_trans_journal.rpt"
             
        Case "G2":
            If dtPick6(0).Value > dtPick6(1).Value Then
                MsgBox "Please check the date range", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            
            stDate = "Date(" & Year(dtPick6(0).Value) & ", " & Month(dtPick6(0).Value) & ", " & day(dtPick6(0).Value) & ")"
            endDate = "Date(" & Year(dtPick6(1).Value + 1) & ", " & Month(dtPick6(1).Value + 1) & ", " & day(dtPick6(1).Value + 1) & ")"
            
            frmTxt$ = "{EOP_month_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
            If cmbJour(6) <> vALL Then
                frmTxt$ = frmTxt$ & " AND {EOP_month_view.journal_code} = '" & Left$(cmbJour(6).Text, (InStr(cmbJour(6).Text, "-")) - 1) & "' "
            End If
            If cmbJType(6) <> vALL Then
                frmTxt$ = frmTxt$ & " AND {EOP_month_view.journal_type} = '" & Left$(cmbJType(6).Text, (InStr(cmbJType(6).Text, "-")) - 1) & "' "
            End If
            If txtItem6(0).Text <> "" Then
                 frmTxt$ = frmTxt$ & " AND {EOP_month_view.account_number} >= '" & Trim$(txtItem6(0).Text) & "'"
            End If
            If txtItem6(1).Text <> "" Then
                 frmTxt$ = frmTxt$ & " AND {EOP_month_view.account_number} <= '" & Trim$(txtItem6(1).Text) & "'"
            End If
            frmTxt$ = frmTxt$ & " AND {EOP_month_view.transaction_date} >= " & stDate & " AND {EOP_month_view.transaction_date} < " & endDate

            ReDim param(7)
            param(1) = Format(dtPick6(0).Value, gDateFmt)
            param(2) = Format(dtPick6(1).Value, gDateFmt)
            param(3) = Int(Month(dtPick6(1).Value))
            param(4) = Str$(Year(dtPick6(1).Value))
            param(5) = Trim$(cmbJour(6).Text)
            param(6) = Trim$(cmbJType(6).Text)
            param(7) = Trim$(txtItem6(0).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "G/L Distribution"
            rptName = gRPTDIR & "gl_dist.rpt"
        
        Case "C": 'check register
        
            'Validate office
            If lstOffice.selCount = 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            If lstCurrency.ListCount > 0 Then
                If lstCurrency.selCount <= 0 Then
                    Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
            
            If dtPick1(0).Value > dtPick1(1).Value Then
                MsgBox "Please check the date range", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            
            'Determine office selection criteria
            offices = ""
            If lstOffice.Selected(0) = True Then  'All offices are selected
                For i = 1 To lstOffice.ListCount - 1
                    If i = 1 Then
                        offices = lstOffice.ItemData(i)
                    Else
                        offices = offices & ", " & lstOffice.ItemData(i)
                    End If
                Next i
            Else    'only include selected offices
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(offices) = 0 Then
                            offices = lstOffice.ItemData(i)
                        Else
                            offices = offices & ", " & lstOffice.ItemData(i)
                        End If
                    End If
                Next i
            End If
            
            'Determine currency selection criteria
            currencies = ""
            If lstCurrency.Selected(0) = False Then
                For i = 1 To lstCurrency.ListCount - 1
                    If lstCurrency.Selected(i) = True Then
                        If Len(currencies) = 0 Then
                            currencies = "'" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        Else
                            currencies = currencies & ", '" & Trim(Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1)) & "'"
                        End If
                    End If
                Next i
            End If
            
            stDate = "Date(" & Year(dtPick1(0).Value) & ", " & Month(dtPick1(0).Value) & ", " & day(dtPick1(0).Value) & ")"
            endDate = "Date(" & Year(dtPick1(1).Value + 1) & ", " & Month(dtPick1(1).Value + 1) & ", " & day(dtPick1(1).Value + 1) & ")"
            frmTxt$ = "{transaction_file.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
            frmTxt$ = frmTxt$ & " AND {transaction_file.transaction_date} >= " & stDate & " AND {transaction_file.transaction_date} < " & endDate & " "
            If offices <> "" Then
                frmTxt$ = frmTxt$ & " AND {users_view.office_id} IN [" & offices & "]"
            End If
            If txtCheckNum.Text <> "" Then
                 frmTxt$ = frmTxt$ & " AND {transaction_file.check_MCO} LIKE '" & Trim$(FixQuote(txtCheckNum.Text)) & "*' "
            End If
            If txtItem1(2).Text <> "" Then
                frmTxt$ = frmTxt$ & " AND {transaction_detail.account_number} LIKE '" & Trim$(FixQuote(txtItem1(2).Text)) & "*'"
            End If
            If currencies <> "" Then
                frmTxt$ = frmTxt$ & " AND {transaction_file.currency_code} IN [" & currencies & "]"
            End If
            ReDim param(4)
            param(1) = Format(dtPick1(0).Value, gDateFmt)
            param(2) = Format(dtPick1(1).Value, gDateFmt)
            param(3) = Trim$(txtCheckNum.Text)
            param(4) = Trim$(txtItem1(2).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            If Opt(0).Value = False Then
                rptTitle = "Cheque Register Detail"
                rptName = gRPTDIR & "Check_Reg.rpt"
            Else
                rptTitle = "Cheque Register"
                rptName = gRPTDIR & "Check_Reg_A.rpt"
            End If
        
        Case "O", "OD": 'outstanding checks/deposits
            'Validate office
            If lstOffice.selCount = 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Determine office selection criteria
            offices = ""
            If lstOffice.Selected(0) = True Then  'All offices are selected
                For i = 1 To lstOffice.ListCount - 1
                    If i = 1 Then
                        offices = lstOffice.ItemData(i)
                    Else
                        offices = offices & ", " & lstOffice.ItemData(i)
                    End If
                Next i
            Else    'only include selected offices
                For i = 1 To lstOffice.ListCount - 1
                    If lstOffice.Selected(i) = True Then
                        If Len(offices) = 0 Then
                            offices = lstOffice.ItemData(i)
                        Else
                            offices = offices & ", " & lstOffice.ItemData(i)
                        End If
                    End If
                Next i
            End If
            
            frmTxt$ = "{transaction_file.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
            If offices <> "" Then
                frmTxt$ = frmTxt$ & " AND {users_view.office_id} IN [" & offices & "]"
            End If
            If InStr(cmbAcct8.Text, "-") > 0 Then
                frmTxt$ = frmTxt$ & " AND {journal.account_number} = '" & Trim$(Left$(cmbAcct8.Text, InStr(cmbAcct8.Text, "-") - 1)) & "'"
            Else
                frmTxt$ = frmTxt$ & " AND {journal.account_number} = '" & Trim$(cmbAcct8.Text) & "'"
            End If

            ReDim param(2)
            param(1) = Format(Now, gDateFmt)
            param(2) = Trim$(cmbAcct8.Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            If Me.tagData = "O" Then
                If Opt8(1).Value = True Then
                    rptTitle = "Check Register Detail"
                    rptName = gRPTDIR & "Out_Check_Reg.rpt"
                Else
                    rptTitle = "Outstanding Checks Register"
                    rptName = gRPTDIR & "Out_Check_Reg_A.rpt"
                End If
            ElseIf Me.tagData = "OD" Then
                rptTitle = "Outstanding Deposits"
                rptName = gRPTDIR & "Out_Deposit.rpt"
            End If
        
        Case "H"   'for deposit slips report
            stDate = "Date(" & Year(dtItem(5).Value) & ", " & Month(dtItem(5).Value) & ", " & day(dtItem(5).Value) & ")"

            If opt5(0).Value = True Then
                frmTxt$ = "{company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {transaction_file.transaction_date} = " & stDate
                If cmbJour(5) <> vALL Then
                    frmTxt$ = frmTxt$ & " AND {transaction_file.journal_code} = '" & Left$(cmbJour(5).Text, (InStr(cmbJour(5).Text, "-")) - 1) & "'"
                End If
                If cmbJType(5) <> vALL Then
                    frmTxt$ = frmTxt$ & " AND {transaction_file.journal_type} = '" & Left$(cmbJType(5).Text, 3) & "'"
                End If
                ReDim param(3)
                param(1) = Format(dtItem(5).Value, gDateFmt)
                param(2) = Trim$(cmbJour(5).Text)
                param(3) = Trim$(cmbJType(5).Text)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                frmGrpTxt = ""
                rptTitle = "Deposit Slip Report"
                rptName = gRPTDIR & "DepositSlip.rpt"
            Else
                If cmbJour(5).Text <> vALL Then
                    frmTxt$ = "{company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {transaction_file.transaction_date} = " & stDate & " AND {transaction_file.journal_code} = '" & Left$(cmbJour(5).Text, (InStr(cmbJour(5).Text, "-")) - 1) & "'"
                Else
                    frmTxt$ = "{company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {transaction_file.transaction_date} = " & stDate
                End If
                ReDim param(1)
                param(1) = Format(dtItem(5).Value, gDateFmt)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                frmGrpTxt = ""
                rptTitle = "Deposits by Res Operator"
                rptName = gRPTDIR & "DepositSlip_Res.rpt"
            End If
            
            
        Case "CS"   'Customer/Supplier History Report
            If dtPick3(0).Value > dtPick3(1).Value Then
                MsgBox "Please check the date range", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            stDate = "Date(" & Year(dtPick3(0).Value) & ", " & Month(dtPick3(0).Value) & ", " & day(dtPick3(0).Value) & ")"

            endDate = "Date(" & Year(dtPick3(1).Value) & ", " & Month(dtPick3(1).Value) & ", " & day(dtPick3(1).Value) & ")"

            frmTxt$ = "{transaction_file.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
             If cmbJour(3) <> vALL Then
                If cmbJour(3) <> "" Then
                   frmTxt$ = frmTxt$ & " AND {transaction_file.journal_code} = '" & Left$(cmbJour(3).Text, (InStr(cmbJour(3).Text, "-")) - 1) & "' "
                End If
            End If
            If cmbJType(3) <> vALL Then
                If cmbJType(3) <> "" Then

                    frmTxt$ = frmTxt$ & " AND {transaction_file.journal_type} = '" & Left$(cmbJType(3).Text, 3) & "' "
                End If
            End If
            frmTxt$ = frmTxt$ & " AND {transaction_file.transaction_date} in " & stDate & " to " & endDate & " "
 
            If lblCust_Supp.Tag <> "" Then
                If cmdCust_Supp.Tag = "C" Then  'customer
                    frmTxt$ = frmTxt$ & " AND {transaction_file.customer}= " & lblCust_Supp.Tag & ""
                Else
                    frmTxt$ = frmTxt$ & " AND {transaction_file.supplier}= " & lblCust_Supp.Tag & ""
                End If
            End If
                      
            ReDim param(4)
            param(1) = Format(dtPick3(0).Value, gDateFmt)
            param(2) = Format(dtPick3(1).Value, gDateFmt)
            param(3) = Trim$(cmbJour(3).Text)
            param(4) = Trim$(cmbJType(3).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = Me.Caption
            rptName = gRPTDIR & "Cust_Supp_Trans.rpt"
        
        Case "AAR" 'for Account Activity Report
            frmTxt$ = "{company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            frmTxt$ = frmTxt$ & " AND {account_activity_view.fiscal_year}= '" & Trim$(txtFY4.Text) & "' "
            
            If Len(Trim$(txtItem4(2).Text)) > 0 Then
                If Len(Trim$(txtItem4(3).Text)) > 0 Then
                    frmTxt$ = frmTxt$ & " and {account_activity_view.account_number}  >=  '" & Trim$(txtItem4(2).Text) & "' and {account_activity_view.account_number}  <= '" & Trim$(txtItem4(3).Text) & "'"
                Else
                    frmTxt$ = frmTxt$ & " and {account_activity_view.account_number} LIKE '" & Trim$(FixQuote(txtItem4(2).Text)) & "%'"
                End If
            End If

            If cmbMonth.ListIndex > 0 Then
                frmTxt$ = frmTxt$ & " and {account_activity_view.bal_month} = " & cmbMonth.ItemData(cmbMonth.ListIndex)
            End If
            ReDim param(3)
            param(1) = Trim$(cmbMonth.Text)
            param(2) = Trim$(txtItem4(2).Text)
            param(3) = Trim$(txtItem4(3).Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Account Activity"
            If optAcct(0).Value = True Then     'By Account
                rptName = gRPTDIR & "Acct_Activ_Analys.rpt"
            Else        'By Month
                rptName = gRPTDIR & "Acct_Activ_Analys1.rpt"
            End If
        
        Case "TB":      'Trial Balance Report
            If Not IsNumeric(txtItem2(0).Text) Then
                MsgBox "Please enter a Valid Year.", vbOKOnly, GetAppTitle
                txtItem2(0).SetFocus
                Exit Sub
            End If
            ReDim param(7)
            param(1) = cmbComp.ItemData(cmbComp.ListIndex)
            param(2) = Trim$(txtItem2(0).Text)
            param(3) = cmb2.ListIndex + 1
            param(4) = Trim$(txtItem2(1).Text)
            param(5) = Trim$(txtItem2(2).Text)
            param(6) = Format("01 " & cmb2.ListIndex + 1 & " " & Val(txtItem2(0).Text), gDateFmt)
            param(7) = Format(dtPick2.Value, gDateFmt)
            
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Trial Balance Report"
            rptName = gRPTDIR & "Trial_Balance.rpt"

        Case "ABM" 'Account Balances by Month
            frmTxt$ = "{transaction_detail_view.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
            stDate = "Date(" & Text9.Text & "," & Format(cmbMonth9.ItemData(cmbMonth9.ListIndex), "00") & ",01)"
            endDate = "Date(" & Text9.Text & "," & Format(cmbMonth9.ItemData(cmbMonth9.ListIndex), "00") & "," & Format(day(DateAdd("d", -1, DateAdd("m", 1, "1 " & MonthName(cmbMonth9.ItemData(cmbMonth9.ListIndex), True) & " " & Text9.Text))), "00") & ")"
            frmTxt$ = frmTxt$ & " and {transaction_detail_view.transaction_date} IN " & stDate & " to " & endDate
            
            ReDim param(3)
            param(1) = Trim$(Text9.Text)
            param(2) = cmbMonth9.ItemData(cmbMonth9.ListIndex)
            param(3) = Trim$(cmbMonth9.Text)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Account Balances by Month"
            rptName = gRPTDIR & "Acct_month.rpt"
            
        End Select
        
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
        Exit Sub
    Case 3:   'close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL As String

    lbl(0).Visible = False
    lstOffice.Visible = False
    
    If CalcLen(Me.tagData) < 1 Then Me.tagData = "CS"
    
    'Call cmbComp_Click
    Select Case Me.tagData
    
    Case "ADJ" 'adjustment register
        dtPick7(0).Value = Format(Now, gDateFmt)
        dtPick7(1).Value = Format(Now, gDateFmt)
        fraRpt(7).ZOrder 0
        iFr = 7
    
    Case "G2": 'monthly GL Dist
        dtPick6(0).Value = Format(Now, gDateFmt)
        dtPick6(1).Value = Format(Now, gDateFmt)
        fraRpt(6).ZOrder 0
        iFr = 6
        cmbComp.Text = frmEOP.cmbComp.Text
    
    Case "H": 'deposip slip
        Call ChooseItem(cmbComp, frmARTrans.cmbComp.ItemData(frmARTrans.cmbComp.ListIndex))
        dtItem(5).Format = dtpCustom
        dtItem(5).CustomFormat = gDateFmt
        dtItem(5).Value = Now
        fraRpt(5).ZOrder 0
        iFr = 5
        
    Case "C":   'cheque Register
        Call ChooseItem(cmbComp, frmDisb.cmbComp.ItemData(frmDisb.cmbComp.ListIndex))
        Opt(0).Value = True
        fraRpt(1).ZOrder 0
        dtPick1(0).Value = Format(Now, gDateFmt)
        dtPick1(1).Value = Format(Now, gDateFmt)
        iFr = 1
        lbl(0).Visible = True
        lstOffice.Visible = True
        lblCurrency.Visible = True
        lstCurrency.Visible = True
        txtSQL = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
        Call LoadBox_wText(lstCurrency, txtSQL, 0, vALL)
        lstCurrency.Selected(0) = True
        
        
    Case "TB": 'trial balance
        Call ChooseItem(cmbComp, frmEOP.cmbComp.ItemData(frmEOP.cmbComp.ListIndex))
        cmb2.clear
        For i = 1 To 12
            cmb2.AddItem MonthName(i)
        Next i
        Call ChooseText(cmb2, MonthName(Month(Now)))
        txtItem2(0).Text = Format(Now, "yyyy")
        dtPick2.Value = Format(DateAdd("d", -1, DateAdd("m", 1, Format(Now, "1 MMM YY"))), gDateFmt)
        fraRpt(2).ZOrder 0
        iFr = 2
        
    Case "AAR": 'account activity report
        UpDown1.Value = Year(Now)
        
        cmbMonth.AddItem vALL
        cmbMonth.ItemData(cmbMonth.NewIndex) = 0
        For i = 1 To 12
            cmbMonth.AddItem MonthName(i)
            cmbMonth.ItemData(cmbMonth.NewIndex) = i
        Next i
        cmbMonth.ListIndex = 0
        fraRpt(4).ZOrder 0
        iFr = 4
        cmbComp.Text = frmEOP.cmbComp.Text
        
    Case "O", "OD": 'outstanding checks/deposits
        Opt8(0).Value = True
        fraRpt(8).ZOrder 0
        iFr = 8
        lbl(0).Visible = True
        lstOffice.Visible = True
       
    Case "CS": 'transactions by cust/supp
        frmJourRpt.Caption = "Customer/Supplier History Report"
        fraRpt(3).ZOrder 0
        iFr = 3
        dtPick3(0).Value = Format(Now, gDateFmt)
        dtPick3(1).Value = Format(Now, gDateFmt)
    
    Case "R", "P", "D": 'receivable,payable,disb daily journals
        dtPick0(0).Value = Format(Now, gDateFmt)
        dtPick0(1).Value = Format(Now, gDateFmt)
        fraRpt(0).ZOrder 0
        iFr = 0
        lbl(0).Visible = True
        lstOffice.Visible = True
        If Me.tagData = "R" Then
            cmbComp.Text = frmARTrans.cmbComp.Text
        ElseIf Me.tagData = "P" Then
            cmbComp.Text = frmAPTrans.cmbComp.Text
        ElseIf Me.tagData = "D" Then
            cmbComp.Text = frmDisb.cmbComp.Text
        End If
        
    Case "ABM": 'Account Balances By Month
        UpDown9.Value = Year(Now)
        For i = 1 To 12
            cmbMonth9.AddItem MonthName(i)
            cmbMonth9.ItemData(cmbMonth9.NewIndex) = i
        Next i
        cmbMonth9.ListIndex = 0
        fraRpt(9).ZOrder 0
        iFr = 9
        cmbComp.Text = frmEOP.cmbComp.Text
        
    End Select
    
    For i = 0 To 9
        If i <> iFr Then
            fraRpt(i).enabled = False
        End If
    Next i
    
    Call cmbComp_Click
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL As String

    Loading = True
    txtSQL = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    Loading = False
    
End Sub

Private Sub lstCurrency_Click()
Dim i As Integer
    
    'Select/Deselect appropriate currencies within the list
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If
End Sub

Private Sub lstOffice_Click()
Dim i As Integer
Dim txtSQL As String

    If Loading Then Exit Sub

    'Select/Deselect appropriate offices within the list
    If lstOffice.ListIndex = 0 Then
        For i = 1 To lstOffice.ListCount - 1
            lstOffice.Selected(i) = False
        Next i
    Else
        lstOffice.Selected(0) = False
    End If
    
End Sub

Private Sub opt5_Click(Index As Integer)

    Call cmbComp_Click
    If Index = 0 Then
        cmbJType(5).enabled = True
    Else
        cmbJType(5).enabled = False
    End If
    
End Sub
Private Sub txtItem0_GotFocus(Index As Integer)
    txtItem0(Index).SelStart = 0
    txtItem0(Index).SelLength = Len(txtItem0(Index))
End Sub
Private Sub txtItem1_GotFocus(Index As Integer)
    txtItem1(Index).SelStart = 0
    txtItem1(Index).SelLength = Len(txtItem1(Index))
End Sub
Private Sub txtItem2_GotFocus(Index As Integer)
    txtItem2(Index).SelStart = 0
    txtItem2(Index).SelLength = Len(txtItem2(Index))
End Sub
Private Sub txtItem2_LostFocus(Index As Integer)
    If Me.tagData = "TB" Then
        If Index = 0 Then
            If Val(txtItem2(0).Text) > 0 Then
                dtPick2.Value = Format(DateAdd("d", -1, DateAdd("m", 1, CDate("1 " & MonthName(cmb2.ListIndex + 1) & " " & Val(txtItem2(0).Text)))), gDateFmt)
            End If
        End If
    ElseIf Index < 2 Then
        txtItem2(Index).Text = Format(txtItem2(Index).Text, gDateFmt)
    End If
End Sub
Private Sub txtItem4_GotFocus(Index As Integer)
    txtItem4(Index).SelStart = 0
    txtItem4(Index).SelLength = Len(txtItem4(Index))
End Sub
Private Sub txtItem6_GotFocus(Index As Integer)
    txtItem6(Index).SelStart = 0
    txtItem6(Index).SelLength = Len(txtItem6(Index))
End Sub


