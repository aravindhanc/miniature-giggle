VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCustomer 
   Caption         =   "Customers"
   ClientHeight    =   9795
   ClientLeft      =   210
   ClientTop       =   780
   ClientWidth     =   12975
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9795
   ScaleWidth      =   12975
   Tag             =   "Company"
   Begin VB.Frame fme 
      Caption         =   "Customer Information Details"
      Height          =   6255
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   3480
      Width           =   12795
      Begin VB.CheckBox chkExcludeFromCRM 
         Caption         =   "Exclude from CRM"
         Enabled         =   0   'False
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6525
         TabIndex        =   100
         Top             =   2190
         Width           =   1890
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   37
         Left            =   1800
         TabIndex        =   92
         Top             =   240
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   39
         Left            =   1800
         TabIndex        =   83
         Top             =   2190
         Width           =   2500
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   38
         Left            =   6525
         TabIndex        =   81
         Top             =   1870
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   31
         Left            =   7305
         TabIndex        =   79
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   30
         Left            =   6525
         TabIndex        =   78
         Top             =   560
         Width           =   4065
      End
      Begin VB.CheckBox chkFare 
         Caption         =   "Special Fares"
         Enabled         =   0   'False
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9285
         TabIndex        =   67
         Top             =   240
         Width           =   1305
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   35
         Left            =   6525
         TabIndex        =   66
         Top             =   1220
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   1065
         Index           =   50
         Left            =   495
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   38
         Top             =   5040
         Visible         =   0   'False
         Width           =   5025
      End
      Begin VB.ListBox lstBrand 
         Height          =   1035
         Left            =   6000
         TabIndex        =   35
         Top             =   5040
         Visible         =   0   'False
         Width           =   4215
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   0
         Left            =   1800
         TabIndex        =   6
         Top             =   560
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   20
         Left            =   1800
         TabIndex        =   15
         Top             =   1870
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   18
         Left            =   1800
         TabIndex        =   14
         Top             =   1550
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   17
         Left            =   6525
         TabIndex        =   12
         Top             =   1550
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   16
         Left            =   1800
         TabIndex        =   11
         Top             =   1220
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   1
         Left            =   1800
         TabIndex        =   8
         Top             =   890
         Width           =   4065
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H8000000F&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00FF0000&
         Height          =   285
         Index           =   2
         Left            =   6525
         TabIndex        =   9
         Top             =   890
         Width           =   2500
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   9
         Left            =   480
         TabIndex        =   68
         Top             =   2880
         Width           =   8655
         Begin VB.CheckBox chk 
            Enabled         =   0   'False
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   2
            Left            =   4920
            TabIndex        =   90
            Top             =   255
            Width           =   255
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   41
            Left            =   2040
            TabIndex        =   89
            Top             =   600
            Width           =   2655
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   36
            Left            =   2040
            TabIndex        =   73
            Top             =   240
            Width           =   2655
         End
         Begin VB.CheckBox chk 
            Enabled         =   0   'False
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   7320
            TabIndex        =   70
            Top             =   960
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   19
            Left            =   5760
            TabIndex        =   69
            Top             =   1320
            Visible         =   0   'False
            Width           =   2655
         End
         Begin VB.Label lbl 
            Caption         =   "Hide Commission on Web Booking Screen"
            Height          =   255
            Index           =   24
            Left            =   5280
            TabIndex        =   91
            Top             =   255
            Width           =   3135
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Password:"
            Height          =   255
            Index           =   21
            Left            =   960
            TabIndex        =   88
            Top             =   615
            Width           =   975
         End
         Begin VB.Label lblWebLogin 
            Caption         =   "Database Login exists"
            Height          =   255
            Left            =   2040
            TabIndex        =   87
            Top             =   960
            Visible         =   0   'False
            Width           =   4695
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Web Login:"
            Height          =   255
            Index           =   22
            Left            =   960
            TabIndex        =   74
            Top             =   255
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&Web Broadcast?"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   17
            Left            =   7080
            TabIndex        =   72
            Top             =   960
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Profile:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   19
            Left            =   4920
            TabIndex        =   71
            Top             =   1335
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   3
         Left            =   480
         TabIndex        =   40
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   29
            Left            =   1440
            TabIndex        =   41
            Top             =   480
            Width           =   4785
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   1
         Left            =   480
         TabIndex        =   18
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   6
            Left            =   120
            TabIndex        =   33
            Top             =   1030
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   7
            Left            =   120
            TabIndex        =   24
            Top             =   1340
            Width           =   1065
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   8
            Left            =   1440
            TabIndex        =   23
            Top             =   1340
            Width           =   1545
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   9
            Left            =   3240
            TabIndex        =   22
            Top             =   1340
            Width           =   2025
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   5
            Left            =   120
            TabIndex        =   21
            Top             =   740
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   20
            Top             =   480
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   3
            Left            =   120
            TabIndex        =   19
            Top             =   180
            Width           =   5145
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   8
         Left            =   480
         TabIndex        =   63
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   1095
            Index           =   21
            Left            =   1320
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   64
            Top             =   360
            Width           =   6225
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&Comment:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   11
            Left            =   240
            TabIndex        =   65
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   7
         Left            =   480
         TabIndex        =   93
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   44
            Left            =   2040
            TabIndex        =   96
            Top             =   870
            Width           =   4905
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   43
            Left            =   2040
            TabIndex        =   95
            Top             =   540
            Width           =   2385
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   42
            Left            =   2040
            TabIndex        =   94
            Top             =   240
            Width           =   2385
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&E-Mail Address:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   27
            Left            =   720
            TabIndex        =   99
            Top             =   885
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fax :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   26
            Left            =   480
            TabIndex        =   98
            Top             =   540
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Phone :"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   25
            Left            =   720
            TabIndex        =   97
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   6
         Left            =   480
         TabIndex        =   42
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   34
            Left            =   1920
            TabIndex        =   50
            Top             =   1080
            Width           =   3105
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   33
            Left            =   1920
            TabIndex        =   49
            Top             =   760
            Width           =   3105
         End
         Begin VB.OptionButton optPay 
            Caption         =   "EFT"
            Enabled         =   0   'False
            Height          =   255
            Index           =   1
            Left            =   3240
            TabIndex        =   45
            Top             =   230
            Width           =   855
         End
         Begin VB.OptionButton optPay 
            Caption         =   "Cheque"
            Enabled         =   0   'False
            Height          =   255
            Index           =   0
            Left            =   1920
            TabIndex        =   44
            Top             =   230
            Width           =   855
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   32
            Left            =   1920
            TabIndex        =   43
            Top             =   480
            Width           =   3105
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bank Acct Title:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   16
            Left            =   240
            TabIndex        =   48
            Top             =   1080
            Width           =   1335
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bank Acct Num:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   15
            Left            =   360
            TabIndex        =   47
            Top             =   760
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bank BSB:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   4
            Left            =   720
            TabIndex        =   46
            Top             =   480
            Width           =   855
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   5
         Left            =   480
         TabIndex        =   60
         Top             =   2880
         Width           =   8655
         Begin VB.CheckBox chk 
            Enabled         =   0   'False
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   6360
            TabIndex        =   75
            Top             =   360
            Width           =   255
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   15
            Left            =   1680
            TabIndex        =   61
            Top             =   345
            Width           =   2625
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "GST Applicable?"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   18
            Left            =   4680
            TabIndex        =   76
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ABN-VAT:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   10
            Left            =   720
            TabIndex        =   62
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   4
         Left            =   480
         TabIndex        =   51
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   10
            Left            =   2040
            TabIndex        =   56
            Top             =   240
            Width           =   2385
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   11
            Left            =   4680
            TabIndex        =   55
            Top             =   240
            Width           =   2265
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   12
            Left            =   2040
            TabIndex        =   54
            Top             =   540
            Width           =   2385
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   13
            Left            =   4680
            TabIndex        =   53
            Top             =   540
            Width           =   2265
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   14
            Left            =   2040
            TabIndex        =   52
            Top             =   870
            Width           =   4905
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&Phone 1st/2nd:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   5
            Left            =   720
            TabIndex        =   59
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "FA&X/Home Phone:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   6
            Left            =   480
            TabIndex        =   58
            Top             =   560
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&E-Mail Address:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   7
            Left            =   720
            TabIndex        =   57
            Top             =   885
            Width           =   1215
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   2
         Left            =   480
         TabIndex        =   25
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   25
            Left            =   120
            TabIndex        =   34
            Top             =   1030
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   28
            Left            =   3240
            TabIndex        =   32
            Top             =   1340
            Width           =   2025
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   27
            Left            =   1440
            TabIndex        =   30
            Top             =   1340
            Width           =   1545
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   26
            Left            =   120
            TabIndex        =   29
            Top             =   1340
            Width           =   1065
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   24
            Left            =   120
            TabIndex        =   28
            Top             =   740
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   23
            Left            =   120
            TabIndex        =   27
            Top             =   480
            Width           =   5145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Index           =   22
            Left            =   120
            TabIndex        =   26
            Top             =   180
            Width           =   5145
         End
      End
      Begin VB.Frame fme 
         Height          =   1665
         Index           =   10
         Left            =   480
         TabIndex        =   84
         Top             =   2880
         Width           =   8655
         Begin VB.TextBox txtItem 
            BackColor       =   &H8000000F&
            DataField       =   "SIC"
            DataSource      =   "DataCtl(0)"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   40
            Left            =   2265
            TabIndex        =   85
            Top             =   480
            Width           =   3960
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "APT Partner Class: "
            Height          =   330
            Left            =   300
            TabIndex        =   86
            Top             =   495
            Width           =   1875
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   2175
         Left            =   165
         TabIndex        =   39
         Top             =   2520
         Width           =   12315
         _ExtentX        =   21722
         _ExtentY        =   3836
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   10
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Location Address"
               Key             =   "LOC"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Postal Address"
               Key             =   "POST"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Bill To Address"
               Key             =   "BILL"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Contact Details"
               Key             =   "CONT"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "&Gen. Details"
               Key             =   "GEN"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Payment Method"
               Key             =   "PAY"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Accounts Contact"
               Key             =   "ACCT"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Comments"
               Key             =   "CMNT"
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
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Login Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   20
         Left            =   300
         TabIndex        =   82
         Top             =   2190
         Width           =   1395
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Currency:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   6525
         TabIndex        =   80
         Top             =   240
         Width           =   675
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Agency Mgr:"
         Height          =   255
         Index           =   23
         Left            =   495
         TabIndex        =   77
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Sales Rep Areas:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   14
         Left            =   495
         TabIndex        =   37
         Top             =   4800
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Available &Brands:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   6000
         TabIndex        =   36
         Top             =   4800
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Created/Modified:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   180
         TabIndex        =   31
         Top             =   1885
         Width           =   1515
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Co&mmission/Status:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   13
         Top             =   1565
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Agent T&ype/SubType:"
         ForeColor       =   &H80000008&
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   10
         Top             =   1245
         Width           =   1590
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "A&gency Chain/IATA#:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   60
         TabIndex        =   7
         Top             =   915
         Width           =   1650
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Type/Market:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   615
         TabIndex        =   5
         Top             =   575
         Width           =   1095
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdLdr 
      Height          =   2535
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   12780
      _ExtentX        =   22543
      _ExtentY        =   4471
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   315
      Index           =   2
      Left            =   4920
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3000
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   315
      Index           =   1
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3000
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   315
      Index           =   0
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3000
      Width           =   1095
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   3
      Left            =   11760
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   3000
      Width           =   1095
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   10845
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      AddressEditFieldCount=   1
      AddressModifiable=   0   'False
      AddressResolveUI=   0   'False
      FetchSorted     =   0   'False
      FetchUnreadOnly =   0   'False
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   10245
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   12840
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   12840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Select a Customer:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find ..."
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
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu ldrmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "Send &Message to Customer"
         Index           =   4
         Begin VB.Menu msgmnu 
            Caption         =   "&Email"
            Index           =   0
         End
         Begin VB.Menu msgmnu 
            Caption         =   "&Fax"
            Index           =   1
         End
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Brochure Requests"
         Index           =   6
         Visible         =   0   'False
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Passenger Profile"
         Index           =   7
         Visible         =   0   'False
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Sales Rep Areas"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   3
      Begin VB.Menu srtmnu 
         Caption         =   "By &Name"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &IATA Number"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Type"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Commissions"
      Index           =   4
      Begin VB.Menu commnu 
         Caption         =   "Commissions by Customer &Type ..."
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   5
      Begin VB.Menu rptmnu 
         Caption         =   "&Customer List ..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Customer &Activity ..."
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&New Customer(s)"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&View Reservations ..."
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&List of Customers and their Sales Area"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&List of Customers Unassigned to Sales Areas"
         Index           =   8
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Reload Summary Grouping Tables"
         Index           =   10
      End
   End
End
Attribute VB_Name = "frmCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #749 2013-06-05 change clipcontrols to true in order for screen repaint correctly in windows 7

Option Explicit

Dim saveFindTxt     As String
Dim clp             As String
Dim prvRead         As Boolean
Dim prvModify       As Boolean
Dim prvDelete       As Boolean
Const FLDS          As Integer = 44       'Number of text box fields to update
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub AddToGrid()
Dim i As Integer
Dim clp As String

    If grdLdr.Rows > 2 Then
        grdLdr.Rows = grdLdr.Rows + 1
    Else
        If grdLdr.Rows = 1 Then
            grdLdr.Rows = 2
        End If
    End If
    
    grdLdr.RowData(grdLdr.Rows - 1) = frmAddCustomer.Tag
    clp = frmAddCustomer.Tag & vbTab & frmAddCustomer.txtItem(0).Text & vbTab & frmAddCustomer.txtItem(1).Text & vbTab & frmAddCustomer.cmbType.List(frmAddCustomer.cmbType.ListIndex) & vbTab & frmAddCustomer.cmbLocCountry.List(frmAddCustomer.cmbLocCountry.ListIndex) & vbTab & frmAddCustomer.txtItem(5) & vbTab & frmAddCustomer.cmbStat.List(frmAddCustomer.cmbStat.ListIndex)
    grdLdr.row = grdLdr.Rows - 1
    grdLdr.TopRow = grdLdr.Rows - 1
    grdLdr.col = 1
    grdLdr.ColSel = grdLdr.Cols - 1
    grdLdr.clip = clp
    Call grdLdr_click

End Sub
Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call ldrmnu_click(Index)
End Sub
Private Sub commnu_Click(Index As Integer)
    Select Case Index
    Case 0:     'Comm by Type
        LoadVBForm frmComm
        frmComm.Tag = Me.Tag
        frmComm.Show vbModal
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0: 'open
        gCHANGE = False
        With cib
            .BoxCaption = "Open Customer Info"
            .BoxPromptText = "Enter Customer ID #:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", rcom, m
        End With
        If m <> vbCancel Then
            saveFindTxt = "SELECT customer_id, customer_id as id, name, iata_number, customer_code_desc, country, city, agency_status_code_desc FROM dbo.customer_view (nolock) WHERE customer_id = " & rcom
            Call LoadLDR(saveFindTxt)
            mnu(3).enabled = False
            For i = 0 To FLDS
                txtItem(i).Text = ""
            Next i
            Call grdLdr_click
        End If
    Case 1:   'find
        gCHANGE = False
        LoadVBForm frmSearch
        frmSearch.Caption = "Search for Customer"
        frmSearch.optRef(0).Value = True
        frmSearch.optRef(1).enabled = False
        frmSearch.Show vbModal
        
        If gCHANGE Then
            saveFindTxt = frmSearch.btnSel(0).Tag
            Unload frmSearch
            Set frmSearch = Nothing
            Call LoadLDR(saveFindTxt)
            For i = 0 To FLDS
                txtItem(i).Text = ""
            Next i
            Call grdLdr_click
        End If
    Case 3:   'exit
        Unload Me
    End Select

End Sub

Private Sub Form_Activate()
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(2).enabled = prvModify
    Me.ldrmnu(0).enabled = prvModify
    Me.ldrmnu(2).enabled = prvModify
    Me.commnu(0).enabled = prvRead
    Me.btnSel(1).enabled = prvDelete
    Me.ldrmnu(1).enabled = prvDelete
    Me.rptmnu(9).Visible = secUsrAdmin
    Me.rptmnu(1).Visible = secUsrAdmin

    TabStrip1_Click
End Sub

Private Sub Form_Initialize()

    ' Force the text boxes on the frame to be visable when the form is first loaded
    fme(TabStrip1.SelectedItem.Index).ZOrder 1
    fme(2).enabled = True
    fme(2).Visible = True

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If TypeOf Screen.ActiveControl Is TextBox Then
        KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
Dim i As Integer
   
    msgmnu(1).enabled = False
    rptmnu(4).Visible = False
    rptmnu(5).Visible = False
    
    'initialize grid
    grdLdr.Cols = 8
    grdLdr.row = 0
    
    grdLdr.ColWidth(0) = 0
    grdLdr.ColWidth(1) = 700
    grdLdr.ColWidth(2) = 4350
    grdLdr.ColWidth(3) = 1000
    grdLdr.ColWidth(4) = 2500
    grdLdr.ColWidth(5) = 2000   'pgh - Country
    grdLdr.ColWidth(6) = 2000   'City
    grdLdr.ColWidth(7) = 1000   'Status
    
    clp = "ID" & vbTab & "Name" & vbTab & "IATA #" & vbTab & "Type" & vbTab & "Country" & vbTab & "City" & vbTab & "Status"
    grdLdr.col = 1
    grdLdr.ColSel = 7
    grdLdr.clip = clp
    
    grdLdr.row = 1
    
    'setup tab strip control
    fme(1).enabled = True
    fme(1).Visible = True
    For i = 2 To TabStrip1.tabs.count
        fme(i).enabled = False
        fme(i).Visible = False
    Next i
    fme(1).ZOrder 0
    
    lblWebLogin.Caption = ""
    
    Call InitForm(Me)
    
    DoEvents
    Me.Refresh
                
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdLdr_click()
Dim i As Integer
Dim txtSQL As String
Dim rcds&

    grdLdr.col = 1
    If grdLdr.rowsel <= 1 Then
        grdLdr.row = grdLdr.rowsel
    End If
    If Len(Trim(grdLdr.Text)) = 0 Then Exit Sub
            
    'hide sales rep areas
    lbl(14).Visible = False
    txtItem(50).Visible = False
    
    'highlight row
    grdLdr.col = grdLdr.Cols - 1
    grdLdr.ColSel = 1
    
    'NB - When adding fields to the query always have the text boxes first, then list boxes, then checkboxes.
    ' Remember to increment constant variable FLDS
    txtSQL = "select customer_code_desc, agency_chain_code_desc, IATA_number, address_1, address_2, address_3, city, state, zip, country, "
    txtSQL = txtSQL & "phone_1, phone_2, fax, home_phone, e_mail, abn_vat, agency_code_desc, agency_status_code_desc, commission_code_desc, "
    txtSQL = txtSQL & "profile, creator_id, comment, post_address_1, post_address_2, post_address_3, post_city, post_state, post_zip, post_country, "
    txtSQL = txtSQL & "thirdpartyname = case when third_party_id > 0 then '(' + rtrim(convert(varchar(6), third_party_id)) + ') ' + thirdpartyname else '' end, "
    txtSQL = txtSQL & "market_code_desc, currency_code, bankbsb, bankacctnum, bankaccttitle, agency_subtype_code_desc, web_login, agency_manager, "
    txtSQL = txtSQL & "modified_id, last_login_date, partner_class_desc, "
    txtSQL = txtSQL & "convert(varchar(20), DecryptByPassPhrase('" & gEncryptionPhrase1 & "', web_passwd)) as web_passwd, "
    txtSQL = txtSQL & "account_phone, account_fax, account_email, paymethod, gst_vat_applicable, broadcast, special_fare, "
    txtSQL = txtSQL & "creation_date, modified_date, hide_res_comm, exclude_from_CRM "
    txtSQL = txtSQL & "from dbo.customer_view (nolock) where customer_id = " & grdLdr.RowData(grdLdr.row)
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then    'get value, then reset new value
        For i = 0 To FLDS
            If vb6IsNull(RECSET(0).fields(i).Value) Then
                txtItem(i).Text = ""
            Else
                If RECSET(0).fields(i).Type = adDBTimeStamp Then
                    txtItem(i).Text = Format(RECSET(0).fields(i).Value, "dd mmm yyyy hh:mm:ss")
                Else
                    txtItem(i).Text = RECSET(0).fields(i).Value
                End If
            End If
        Next i
        
        If (RECSET(0)("paymethod")) = "C" Then
            optPay(0).Value = True
            optPay(1).Value = False
        Else
            optPay(0).Value = False
            optPay(1).Value = True
        End If
        
        If vb6IsNull(RECSET(0)("gst_vat_applicable")) = True Then
            chk(1).Value = 0
        Else
            chk(1).Value = RECSET(0)("gst_vat_applicable")
        End If

        If vb6IsNull(RECSET(0)("broadcast")) = True Then
            chk(0).Value = 0
        Else
            chk(0).Value = RECSET(0)("broadcast")
        End If
        If vb6IsNull(RECSET(0)("special_fare")) = True Then
            chkFare.Value = 0
        Else
            chkFare.Value = RECSET(0)("special_fare")
        End If
        If Len(RECSET(0)("e_mail")) > 1 Then
            msgmnu(0).enabled = True
        Else
            msgmnu(0).enabled = False
        End If
        If Len(RECSET(0)("fax")) > 1 Then
            msgmnu(1).enabled = True
        Else
            msgmnu(1).enabled = False
        End If
        'ph mod1637 25.05.2005 Add creation_date, modified_id and modified_date to customer table
        If RECSET(0)("creation_date") <> "1/01/1900" Then
            txtItem(20).Text = RECSET(0)("creator_id") & " " & RECSET(0)("creation_date")
        End If
        If RECSET(0)("modified_date") <> "1/01/1900" Then
            txtItem(38).Text = RECSET(0)("modified_id") & " " & RECSET(0)("modified_date")
        End If
                
        If vb6IsNull(RECSET(0)("hide_res_comm")) = True Then
            chk(2).Value = 0
        Else
            chk(2).Value = RECSET(0)("hide_res_comm")
        End If

        lblWebLogin.Visible = False
        lblWebLogin.Caption = ""
'        If CInt(RECSET(0)("customer_code")) <> 1 And CInt(RECSET(0)("customer_code")) <> 8 Then
        If Trim(RECSET(0)("web_login")) <> "" And Trim(RECSET(0)("web_passwd")) <> "" Then
            lblWebLogin.Visible = True
            lblWebLogin.Caption = "Customer Login has NOT been setup."
            txtSQL$ = "select * from dbo.cust_extranet (nolock) where customer_id = " & grdLdr.RowData(grdLdr.row) & " and active = 1"
            rcds& = ATTEMPT(1, QUERY, txtSQL, True)
            If rcds& > 0 Then
                txtSQL$ = "select * from dbo.cust_tour_currency (nolock) where customer_id = " & grdLdr.RowData(grdLdr.row)
                rcds& = ATTEMPT(1, QUERY, txtSQL, True)
                If rcds& > 0 Then
                    lblWebLogin.Caption = "Customer Login has been setup."
                End If
            End If
        End If
'        End If
        
        '*** Set checkbox value for the ExcludeFromCRM flag.
        If vb6IsNull(RECSET(0)("exclude_from_CRM")) = True Then
            chkExcludeFromCRM.Value = 0
        Else
            chkExcludeFromCRM.Value = RECSET(0)("exclude_from_CRM")
        End If
        
    End If
    
    Call TabStrip1_Click

End Sub
Private Sub grdLdr_DblClick()
        
    grdLdr.row = grdLdr.rowsel
    grdLdr.col = 1
    
    If Len(Trim(grdLdr.Text)) <= 0 Then
        flemnu_Click (0)        'execute find function
    Else
        If prvModify Then Call ldrmnu_click(2)    'modify
    End If
    
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim clip As String
Dim i As Integer
Dim txtSQL As String
    
    gCHANGE = False

    Select Case Index
    Case 0:   'add
        gMODIFY = False
        LoadVBForm frmAddCustomer
        frmAddCustomer.Caption = "Add " & frmAddCustomer.Caption

        frmAddCustomer.Show vbModal
        If gCHANGE Then
            Call AddToGrid
        End If
        Unload frmAddCustomer
        Set frmAddCustomer = Nothing

    Case 1:   'delete
        grdLdr.row = grdLdr.rowsel
        grdLdr.col = 1
        If Len(Trim(grdLdr.Text)) = 0 Then Exit Sub
        txtSQL = "SELECT TOP 1 trip_id FROM dbo.trip_header_archive_view (nolock) WHERE customer_id = " & grdLdr.RowData(grdLdr.row)
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            Call MsgBox("Reservations have been assigned to this customer.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        txtSQL = "SELECT TOP 1 transaction_number FROM dbo.transaction_file (nolock) WHERE customer = " & grdLdr.RowData(grdLdr.row)
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            Call MsgBox("Accounting Transactions have been assigned to this customer.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        If MsgBox("DO NOT DELETE THIS CUSTOMER unless you are absolutely sure. Confirm deletion?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'Delete record
        'NOTE: The file "Customer" contains a trigger which will also delete records from the file "Customer_Areas" & "Customer_Brands"
        txtSQL = "DELETE FROM dbo.customer WHERE customer_id = " & grdLdr.RowData(grdLdr.row)
        If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
            If grdLdr.Rows > 2 Then
                grdLdr.RemoveItem grdLdr.rowsel
                grdLdr.row = 1
            Else
                grdLdr.row = grdLdr.rowsel
                grdLdr.col = 1
                grdLdr.ColSel = grdLdr.Cols - 1
                
                clip = "" & vbTab & "" & vbTab & "" & vbTab & ""
                grdLdr.clip = clip
                grdLdr.RowData(grdLdr.row) = 0
            End If

            If grdLdr.RowData(grdLdr.row) > 0 Then
                Call grdLdr_click
            Else
                For i = 0 To FLDS
                    txtItem(i).Text = ""
                Next i
            End If
        End If

    Case 2:   'modify
        grdLdr.row = grdLdr.rowsel
        grdLdr.col = 1
        If Len(Trim(grdLdr.Text)) = 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddCustomer
        frmAddCustomer.Tag = grdLdr.TextMatrix(grdLdr.row, 1)
        frmAddCustomer.Caption = "Modify Customer " & frmAddCustomer.Tag
        frmAddCustomer.Show vbModal
        If gSAVEAS Then
            Call AddToGrid
        ElseIf gCHANGE Then
            grdLdr.row = grdLdr.rowsel
            grdLdr.col = grdLdr.Cols - 1
            grdLdr.ColSel = 1
            clip = frmAddCustomer.Tag & vbTab & frmAddCustomer.txtItem(0).Text & vbTab & frmAddCustomer.txtItem(1).Text & vbTab & frmAddCustomer.cmbType.List(frmAddCustomer.cmbType.ListIndex)
            grdLdr.clip = clip

            If grdLdr.RowData(grdLdr.row) > 0 Then
                For i = 1 To grdLdr.Rows - 1
                    If grdLdr.RowData(i) = Val(frmAddCustomer.Tag) Then
                        grdLdr.rowsel = i
                        Call grdLdr_click
                        Exit For
                    End If
                Next i
            End If
        End If
        Unload frmAddCustomer
        Set frmAddCustomer = Nothing
    
    Case 6:     'Brochure Requests
        
    Case 7:     'Pax Profile
        'frmPaxSearch.Show vbModal
    
    Case 8:     'Sales Rep Areas
        'Load Sales Rep Area
        If txtItem(50).Visible = False Then
            lbl(14).Visible = True
            txtItem(50).Visible = True
            txtItem(50).Text = ""
            txtSQL = "SELECT area_name FROM dbo.customer_areas_view (nolock) WHERE customer_id = " & grdLdr.RowData(grdLdr.row) & " AND company_code = " & gCoID & " AND office_id = " & gOffID
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                Do Until RECSET(0).EOF
                    txtItem(50).Text = txtItem(50).Text & RECSET(0)("area_name") & vbCrLf
                    RECSET(0).MoveNext
                Loop
            End If
        End If
    End Select

End Sub
Private Sub LoadLDR(ByVal findTxt As String)
Dim rval As Long
Dim searchStr As String
Dim txtSQL As String
    
    txtSQL = findTxt
    If srtmnu(0).checked Then
        txtSQL = txtSQL & " order by name"
    ElseIf srtmnu(1).checked Then
        txtSQL = txtSQL & " order by iata_number"
    ElseIf srtmnu(2).checked Then
        txtSQL = txtSQL & " order by customer_code_desc"
    End If

    grdLdr.Rows = 2
    rval = LoadGrid(grdLdr, txtSQL, clp)
    grdLdr.row = 1
    msgmnu(1).enabled = True
    
End Sub
Private Sub msgmnu_Click(Index As Integer)
    On Error GoTo msgerr
    grdLdr.row = grdLdr.rowsel
    grdLdr.col = 1
    If Len(Trim(grdLdr.Text)) < 1 Then Exit Sub
    
    
    Select Case Index
    Case 0:     'Email
        If Len(Trim(txtItem(14).Text)) < 1 Then
            MsgBox ("The selected customer does not have an email address specified.")
            Exit Sub
        End If
        MAPISession1.DownLoadMail = False
        MAPISession1.SignOn
        MAPIMessages1.SessionID = MAPISession1.SessionID
        MAPIMessages1.Compose
        MAPIMessages1.RecipIndex = 0
        MAPIMessages1.RecipDisplayName = txtItem(14).Text
        MAPIMessages1.RecipAddress = "SMTP:" & txtItem(14).Text
        MAPIMessages1.MsgSubject = txtItem(1).Text
        MAPIMessages1.Send True
        MAPISession1.SignOff
        
    Case 1:     'Fax
        If Len(Trim(txtItem(12).Text)) < 1 Then
            MsgBox ("The selected customer does not have a fax number specified.")
            Exit Sub
        End If
        MAPISession1.DownLoadMail = False
        MAPISession1.SignOn
        MAPIMessages1.SessionID = MAPISession1.SessionID
        MAPIMessages1.Compose
        MAPIMessages1.RecipIndex = 0
        MAPIMessages1.RecipDisplayName = "Fax:@" & txtItem(12).Text
        MAPIMessages1.RecipAddress = "Fax:@" & txtItem(12).Text
        MAPIMessages1.MsgSubject = txtItem(1).Text
        MAPIMessages1.Send True
        MAPISession1.SignOff
       
    End Select
msgerr:
    If Err Then
        MAPISession1.SignOff
        Ehandler Err.Number, Err.Description, "The message was not sent."
        Exit Sub
    End If
    
End Sub
Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim smp As VB6MousePointer

    frmTxt = ""
    frmGrpTxt = ""
    smp = GetMousePointer
    
    ReDim sort(0)
    ReDim subfrmTxt(0)
    ReDim param(0)

    Select Case Index
    Case 0:     'Customer List
        LoadVBForm frmRptCust
        frmRptCust.frarpt.Tag = "C"
        frmRptCust.lbl(2).Tag = 0
        frmRptCust.Show vbModal
        
    Case 1:     'Customer Activity
        frmRptCustAct.Show vbModal
    Case 3:     'New Customer
        rptTitle = "New Customer Report"
        rptName = gRPTDIR & "customer_new.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 7:     'Customers assigned to sales rep areas
        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptTitle = "Customers and their Sales Area Report"
        rptName = gRPTDIR & "cust_assigned_area.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 8:     'Customers NOT assigned to sales rep areas

        ReDim param(2)
        param(1) = CStr(gCoID)
        param(2) = CStr(gOffID)
        rptTitle = "Customers NOT ASSIGNED to a Sales Area"
        rptName = gRPTDIR & "cust_unassigned_area.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
    Case 10:    'Reload summary grouping tables
        SetMousePointer vb6Hourglass
        gDB.Execute "exec dbo.usp_WH_LoadCustomerGroupings"
        SetMousePointer smp
        MsgBox "Summary table loaded successfully.", vbInformation, GetAppTitle
    End Select
    
    SetMousePointer smp
    
End Sub
Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
   
    For i = 0 To 2
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load travel leaders
    Call LoadLDR(saveFindTxt)
    Call grdLdr_click

End Sub
Private Sub TabStrip1_Click()
Dim x As Integer
Dim txtSQL As String
    fme(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To TabStrip1.tabs.count
        If x = TabStrip1.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub

