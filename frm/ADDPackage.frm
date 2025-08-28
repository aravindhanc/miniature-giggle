VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAddPackage 
   Caption         =   "Package"
   ClientHeight    =   10530
   ClientLeft      =   1155
   ClientTop       =   900
   ClientWidth     =   11355
   ForeColor       =   &H80000008&
   Icon            =   "ADDPackage.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10530
   ScaleWidth      =   11355
   Begin VB.Frame Frame5 
      Caption         =   "Combined Tour"
      Height          =   735
      Left            =   9360
      TabIndex        =   82
      Top             =   840
      Width           =   1575
      Begin VB.CheckBox chkCombinedFlag 
         Caption         =   "Combined"
         Height          =   255
         Left            =   240
         TabIndex        =   83
         Top             =   350
         Width           =   1035
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Website Details"
      Height          =   2655
      Left            =   120
      TabIndex        =   63
      Top             =   1680
      Width           =   10815
      Begin VB.ComboBox cmbPackageUpgradeGroup 
         Height          =   315
         Left            =   2280
         TabIndex        =   70
         Text            =   "cmbPackageUpgradeGroup"
         Top             =   2160
         Width           =   2295
      End
      Begin VB.TextBox txtWebPackageDescription 
         Height          =   1005
         Left            =   2280
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   960
         Width           =   8295
      End
      Begin VB.TextBox txtWebDifferentiator 
         Height          =   285
         Left            =   2280
         MaxLength       =   75
         TabIndex        =   5
         Top             =   585
         Width           =   8295
      End
      Begin VB.ComboBox cmbWebSeason 
         Height          =   315
         Left            =   4560
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   210
         Width           =   1935
      End
      Begin VB.TextBox txtWebOrder 
         Height          =   285
         Left            =   2280
         MaxLength       =   2
         TabIndex        =   3
         Text            =   "1"
         Top             =   225
         Width           =   495
      End
      Begin VB.Label lblPackageUpgradeGroup 
         Caption         =   "Package Upgrade Group:"
         Height          =   372
         Left            =   300
         TabIndex        =   71
         Top             =   2160
         Width           =   1992
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Web Package Description:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   20
         Left            =   120
         TabIndex        =   67
         Tag             =   "0"
         Top             =   960
         Width           =   2055
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Package Differentiator:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   19
         Left            =   360
         TabIndex        =   66
         Tag             =   "0"
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Package Season:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   18
         Left            =   3120
         TabIndex        =   65
         Tag             =   "0"
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Order:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   17
         Left            =   1560
         TabIndex        =   64
         Tag             =   "0"
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   6
      Left            =   8280
      MaxLength       =   100
      TabIndex        =   7
      Tag             =   "intrepid_tour_code"
      Top             =   2040
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Frame Frame2 
      Caption         =   "Consumer Brand Site Bookings"
      Height          =   735
      Left            =   6480
      TabIndex        =   15
      Top             =   840
      Width           =   2655
      Begin VB.CheckBox chkEmailForm 
         Caption         =   "Email Booking Form"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   350
         Value           =   1  'Checked
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sale Source Options (Within Odyssey Reservation Booking Engine)"
      Height          =   735
      Left            =   120
      TabIndex        =   14
      Top             =   840
      Width           =   6135
      Begin VB.CheckBox ChkSale 
         Caption         =   "Web API"
         Height          =   255
         Index           =   3
         Left            =   3240
         TabIndex        =   77
         Top             =   345
         Width           =   1095
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Internal Sale"
         Height          =   255
         Index           =   0
         Left            =   285
         TabIndex        =   18
         Top             =   345
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Travel Trade"
         Height          =   255
         Index           =   1
         Left            =   1725
         TabIndex        =   17
         Top             =   345
         Width           =   1335
      End
      Begin VB.CheckBox ChkSale 
         Caption         =   "Consumer Web"
         Height          =   255
         Index           =   2
         Left            =   4485
         TabIndex        =   16
         Top             =   345
         Width           =   1455
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   2040
      MaxLength       =   10
      TabIndex        =   1
      Tag             =   "package_id"
      Top             =   480
      Width           =   1905
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   735
      Left            =   0
      ScaleHeight     =   735
      ScaleWidth      =   11355
      TabIndex        =   12
      Top             =   9795
      Width           =   11355
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   8640
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Default         =   -1  'True
         Height          =   375
         Index           =   3
         Left            =   9960
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   4080
      MaxLength       =   87
      TabIndex        =   2
      Tag             =   "pckg_description"
      Top             =   480
      Width           =   6840
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   2040
      MaxLength       =   30
      TabIndex        =   0
      Tag             =   "package_id"
      Top             =   120
      Width           =   1305
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   1
      Left            =   240
      TabIndex        =   21
      Top             =   4860
      Width           =   10812
      Begin VB.TextBox txtPaxDays 
         Height          =   285
         Left            =   9840
         MaxLength       =   2
         TabIndex        =   81
         Text            =   "1"
         Top             =   240
         Width           =   495
      End
      Begin VB.ComboBox cmbCruiseType 
         Height          =   315
         Left            =   1800
         TabIndex        =   79
         Top             =   2040
         Width           =   4815
      End
      Begin VB.Frame Frame4 
         Caption         =   "Sage/Odyssey Product Classification"
         Height          =   1332
         Left            =   6720
         TabIndex        =   72
         Top             =   1080
         Width           =   3972
         Begin VB.TextBox txtGLDescription 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            TabIndex        =   74
            Top             =   720
            Width           =   2415
         End
         Begin VB.TextBox txtGLCode 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1440
            TabIndex        =   73
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label3 
            Caption         =   "Ody Product Cat:"
            Height          =   252
            Left            =   120
            TabIndex        =   76
            Top             =   720
            Width           =   1332
         End
         Begin VB.Label Label1 
            Caption         =   "Sage Code:"
            Height          =   252
            Left            =   120
            TabIndex        =   75
            Top             =   360
            Width           =   972
         End
      End
      Begin VB.ComboBox cmbProductLine 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   1680
         Width           =   4815
      End
      Begin VB.CheckBox chkHeldFare 
         Caption         =   "New Season Fare Held"
         Height          =   255
         Left            =   6960
         TabIndex        =   68
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox txtSecs 
         Height          =   285
         Left            =   2760
         MaxLength       =   2
         TabIndex        =   35
         Top             =   3120
         Width           =   375
      End
      Begin VB.TextBox txtMins 
         Height          =   285
         Left            =   2280
         MaxLength       =   2
         TabIndex        =   34
         Top             =   3120
         Width           =   375
      End
      Begin VB.TextBox txtHrs 
         Height          =   285
         Left            =   1800
         MaxLength       =   2
         TabIndex        =   33
         Top             =   3120
         Width           =   375
      End
      Begin VB.ComboBox cmbClassification 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   1320
         Width           =   4815
      End
      Begin VB.ComboBox cmbMarket 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   960
         Width           =   4815
      End
      Begin VB.ComboBox cmbBrand 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Top             =   240
         Width           =   4815
      End
      Begin VB.ComboBox cmbPckg 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   600
         Width           =   4815
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   2
         Left            =   8850
         TabIndex        =   27
         Tag             =   "creation_date"
         Top             =   3120
         Width           =   1455
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "Web Notes"
         Height          =   375
         Left            =   5400
         TabIndex        =   26
         Top             =   2760
         Width           =   1335
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   4
         Left            =   7800
         MaxLength       =   10
         TabIndex        =   25
         Tag             =   "no_days"
         Text            =   "1"
         Top             =   240
         Width           =   495
      End
      Begin VB.ComboBox cmbStatus 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   2760
         Width           =   3495
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Index           =   3
         Left            =   1800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   23
         Tag             =   "comments"
         Top             =   3480
         Width           =   8505
      End
      Begin VB.ComboBox cmbUsr 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   2400
         Width           =   4815
      End
      Begin VB.Label lblPaxDays 
         Caption         =   "# of Pax Days:"
         Height          =   255
         Left            =   8640
         TabIndex        =   80
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Cruise Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   78
         Tag             =   "2"
         Top             =   2076
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Product Line:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   69
         Tag             =   "2"
         Top             =   1710
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   ":"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   2640
         TabIndex        =   48
         Tag             =   "3"
         Top             =   3120
         Width           =   135
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "(hh:mm:ss) 24 Hrs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   14
         Left            =   3240
         TabIndex        =   47
         Tag             =   "3"
         Top             =   3135
         Width           =   1455
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   ":"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   2160
         TabIndex        =   46
         Tag             =   "3"
         Top             =   3120
         Width           =   135
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "&Dept Time:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   360
         TabIndex        =   45
         Tag             =   "3"
         Top             =   3135
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Tour Classification:"
         ForeColor       =   &H80000008&
         Height          =   252
         Index           =   10
         Left            =   120
         TabIndex        =   44
         Tag             =   "2"
         Top             =   1320
         Width           =   1452
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Tour Market:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   480
         TabIndex        =   43
         Tag             =   "2"
         Top             =   990
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Brand Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   480
         TabIndex        =   42
         Tag             =   "2"
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Package Type:"
         ForeColor       =   &H80000008&
         Height          =   252
         Index           =   6
         Left            =   120
         TabIndex        =   41
         Tag             =   "2"
         Top             =   636
         Width           =   1452
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "# of &Days:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   6840
         TabIndex        =   40
         Tag             =   "2"
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "D&ate Entered:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   7560
         TabIndex        =   39
         Tag             =   "2"
         Top             =   3135
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "&Creator Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   480
         TabIndex        =   38
         Tag             =   "5"
         Top             =   2430
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "&Status:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   37
         Tag             =   "3"
         Top             =   2790
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Commen&ts:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   36
         Tag             =   "1"
         Top             =   3480
         Width           =   1215
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   4
      Left            =   240
      TabIndex        =   50
      Top             =   4860
      Width           =   10812
      Begin VB.ListBox lstCustomerType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   59
         Top             =   240
         Width           =   9885
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   3
      Left            =   240
      TabIndex        =   51
      Top             =   4860
      Width           =   10812
      Begin VB.ListBox lstCustomerMarket 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   58
         Top             =   240
         Width           =   9885
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   5
      Left            =   240
      TabIndex        =   52
      Top             =   4860
      Width           =   10812
      Begin VB.ListBox lstAgencyChain 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   57
         Top             =   240
         Width           =   9885
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   6
      Left            =   240
      TabIndex        =   53
      Top             =   4860
      Width           =   10812
      Begin VB.ListBox lstAgentType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   56
         Top             =   240
         Width           =   9885
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   7
      Left            =   240
      TabIndex        =   54
      Top             =   4860
      Width           =   10812
      Begin VB.ListBox lstAgentSubType 
         Columns         =   2
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   55
         Top             =   240
         Width           =   9885
      End
   End
   Begin VB.Frame fraDetails 
      Height          =   4800
      Index           =   2
      Left            =   240
      TabIndex        =   49
      Top             =   4860
      Width           =   10812
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Add"
         Height          =   315
         Index           =   0
         Left            =   6960
         TabIndex        =   62
         Top             =   240
         Width           =   885
      End
      Begin VB.CommandButton cmdCustomer 
         Caption         =   "Delete"
         Height          =   315
         Index           =   1
         Left            =   8085
         TabIndex        =   61
         Top             =   240
         Width           =   885
      End
      Begin MSFlexGridLib.MSFlexGrid grdCustomer 
         Height          =   3780
         Left            =   120
         TabIndex        =   60
         Top             =   600
         Width           =   9900
         _ExtentX        =   17463
         _ExtentY        =   6668
         _Version        =   393216
         Cols            =   3
         SelectionMode   =   1
      End
   End
   Begin MSComctlLib.TabStrip tabPackage 
      Height          =   5295
      Left            =   120
      TabIndex        =   20
      Top             =   4500
      Width           =   11100
      _ExtentX        =   19579
      _ExtentY        =   9340
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   7
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer(s)"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Market"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Customer Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agency Chain"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agent Type"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Agent Sub-Type"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Matching Intrepid Tour Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   16
      Left            =   8280
      TabIndex        =   19
      Tag             =   "1"
      Top             =   1800
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Pac&kage Code/Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   13
      Tag             =   "1"
      Top             =   480
      Width           =   1695
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   11040
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Package #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   9
      Tag             =   "0"
      Top             =   120
      Width           =   1335
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   11040
      Y1              =   0
      Y2              =   0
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
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Web Notes ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddPackage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1369      2013-05-30   Change button caption "Web Remarks" to "Web Notes".
' dc-mod #1369      2013-05-31   Add prompt whether to copy "Tour Notes" to new package.
' dc-mod APP-524    2014-07-04   Add feature to enable/disable package & promotion for Web API.
' kt-mod APP-164    2014-09-17   Package Header - Display SAGE Product Code Information
' KT-mod APP-2695   2015-06-01   Fix up Category on Crew Package
' KT-mod APP-3011   2015-08-19   Package View, add new column for Web API and Sage Code
' KT-mod BI-242     2017-08-23   Add Pax Days field in OdysseyAdmin
Option Explicit ' Force variable declaration.

Dim Loading As Integer
Dim Callfrm As Form
Dim bFlag As Boolean
Dim cmbBrandLoad As Boolean
Dim cmbPckgLoad As Boolean
Dim cmbMarketLoad As Boolean
Dim cmbClassificationLoad As Boolean
Dim cmbProductLineLoad As Boolean
Dim cmbWebSeasonLoad As Boolean
Dim cmbUsrLoad As Boolean
Dim cmbCruiseTypeLoad As Boolean
Dim save_flag As Boolean
Dim pre As Boolean
Dim post As Boolean
Dim txtSQL$
Dim bCombined As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnopt_Click()
    Call edtmnu_Click(2)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub chkEmailForm_Click()
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub

Private Sub chkHeldFare_Click()
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub

Private Sub ChkSale_Click(Index As Integer)
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub

Private Sub cmbBrand_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
    Call CheckGLClassification
    
End Sub

Private Sub cmbBrand_DropDown()
Dim prevBrand As Integer
    If cmbBrandLoad = False Then
        'Save value of previous entry
        prevBrand = 0
        If cmbBrand.ListIndex > -1 Then
            If cmbBrand.ItemData(cmbBrand.ListIndex) > 0 Then
                prevBrand = cmbBrand.ItemData(cmbBrand.ListIndex)
            End If
        End If
        cmbBrandLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbBrand, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbBrand, prevBrand)
    End If
End Sub
Private Sub cmbBrand_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevBrand As Integer
    If cmbBrandLoad = False Then
        'Save value of previous entry
        prevBrand = 0
        If cmbBrand.ListIndex > -1 Then
            If cmbBrand.ItemData(cmbBrand.ListIndex) > 0 Then
                prevBrand = cmbBrand.ItemData(cmbBrand.ListIndex)
            End If
        End If
        cmbBrandLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbBrand, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbBrand, prevBrand)
    End If
End Sub

' APP-4071 Start
Private Sub cmbCruiseType_DropDown()
Dim prevCruiseType As Integer
    If cmbCruiseTypeLoad = False Then
        'Save value of previous entry
        prevCruiseType = 0
        If cmbCruiseType.ListIndex > -1 Then
            If cmbCruiseType.ItemData(cmbCruiseType.ListIndex) > 0 Then
                prevCruiseType = cmbCruiseType.ItemData(cmbCruiseType.ListIndex)
            End If
        End If
        cmbCruiseTypeLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CRUISE TYPE' AND id > 0 ORDER BY description"
        Call LoadBox_wText(cmbCruiseType, txtSQL$, 0, "[None]")
        'Reset to previous selection
        Call ChooseItem(cmbCruiseType, prevCruiseType)
    End If
End Sub
Private Sub cmbCruiseType_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevCruiseType As Integer
    If cmbCruiseTypeLoad = False Then
        'Save value of previous entry
        prevCruiseType = 0
        If cmbCruiseType.ListIndex > -1 Then
            If cmbCruiseType.ItemData(cmbCruiseType.ListIndex) > 0 Then
                prevCruiseType = cmbCruiseType.ItemData(cmbCruiseType.ListIndex)
            End If
        End If
        cmbCruiseTypeLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CRUISE TYPE' AND id > 0 ORDER BY description"
        Call LoadBox_wText(cmbCruiseType, txtSQL$, 0, "[None]")
        'Reset to previous selection
        Call ChooseItem(cmbCruiseType, prevCruiseType)
    End If
End Sub
' APP-4071 End

' ktktkt

Private Sub cmbClassification_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
    Call CheckGLClassification
    
End Sub
Private Sub cmbClassification_DropDown()
Dim prevClassification As Integer
    If cmbClassificationLoad = False Then
        'Save value of previous entry
        prevClassification = 0
        If cmbClassification.ListIndex > -1 Then
            If cmbClassification.ItemData(cmbClassification.ListIndex) > 0 Then
                prevClassification = cmbClassification.ItemData(cmbClassification.ListIndex)
            End If
        End If
        cmbClassificationLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbClassification, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbClassification, prevClassification)
    End If
End Sub
Private Sub cmbClassification_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevClassification As Integer
    If cmbClassificationLoad = False Then
        'Save value of previous entry
        prevClassification = 0
        If cmbClassification.ListIndex > -1 Then
            If cmbClassification.ItemData(cmbClassification.ListIndex) > 0 Then
                prevClassification = cmbClassification.ItemData(cmbClassification.ListIndex)
            End If
        End If
        cmbClassificationLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbClassification, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbClassification, prevClassification)
    End If
End Sub
Private Sub cmbMarket_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
    Call CheckGLClassification
    
End Sub
Private Sub cmbMarket_DropDown()
Dim prevMarket As Integer
    If cmbMarketLoad = False Then
        'Save value of previous entry
        prevMarket = 0
        If cmbMarket.ListIndex > -1 Then
            If cmbMarket.ItemData(cmbMarket.ListIndex) > 0 Then
               prevMarket = cmbMarket.ItemData(cmbMarket.ListIndex)
            End If
        End If
        cmbMarketLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0  ORDER BY description"
        Call LoadBox(cmbMarket, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbMarket, prevMarket)
    End If
End Sub
Private Sub cmbMarket_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevMarket As Integer
    If cmbMarketLoad = False Then
        'Save value of previous entry
        prevMarket = 0
        If cmbMarket.ListIndex > -1 Then
            If cmbMarket.ItemData(cmbMarket.ListIndex) > 0 Then
                prevMarket = cmbMarket.ItemData(cmbMarket.ListIndex)
            End If
        End If
        cmbMarketLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbMarket, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbMarket, prevMarket)
    End If
End Sub

Private Sub cmbPackageUpgradeGroup_Click()
    
    If cmbPackageUpgradeGroup.ListIndex > 0 Then
        iNewPackageUpgradeGroup = Val(mId$(cmbPackageUpgradeGroup.Text, 2))
    End If

End Sub

Private Sub cmbPckg_Change()

    Frame4.enabled = True
    Label1.enabled = True
    Label3.enabled = True
    If cmbPckg.ListIndex > -1 Then
        If cmbPckg.ItemData(cmbPckg.ListIndex) = 1 Then
            Frame4.enabled = False
            Label1.enabled = False
            Label3.enabled = False
        End If
    End If
    
End Sub

Private Sub cmbPckg_Click()

Dim i As Integer

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
        
    Call CheckGLClassification

    'Disable other listboxes if the package is a sub-package type
    If cmbPckg.ListIndex > -1 Then
        If cmbPckg.ItemData(cmbPckg.ListIndex) = 1 Then
            cmbBrand.enabled = False
            cmbMarket.enabled = False
            cmbClassification.enabled = False
            cmbProductLine.enabled = False
            cmbCruiseType.enabled = False ' APP-4071
            
            txtWebOrder.enabled = False
            cmbWebSeason.enabled = False
            txtWebDifferentiator.enabled = False
            txtWebPackageDescription.enabled = False
            txtPaxDays.Visible = False ' BI-242
            lblPaxDays.Visible = False ' BI-242
            
            For i = 0 To 3
                ChkSale(i).enabled = False
                ChkSale(i).Value = vbUnchecked
            Next i
            chkEmailForm.enabled = False
            chkEmailForm.Value = vbUnchecked
            txtHrs.enabled = False
            txtHrs.Text = "00"
            txtMins.enabled = False
            txtMins.Text = "00"
            txtSecs.enabled = False
            txtSecs.Text = "00"
            txtItem(6).enabled = False
        Else
            cmbBrand.enabled = True
            cmbMarket.enabled = True
            cmbClassification.enabled = True
            cmbProductLine.enabled = True
            cmbCruiseType.enabled = True ' APP-4071
            
            txtWebOrder.enabled = True
            cmbWebSeason.enabled = True
            txtWebDifferentiator.enabled = True
            txtWebPackageDescription.enabled = True
            txtPaxDays.Visible = True ' BI-242
            lblPaxDays.Visible = True ' BI-242
                        
            For i = 0 To 3
                ChkSale(i).enabled = True
            Next i
            chkEmailForm.enabled = True
            txtHrs.enabled = True
            txtMins.enabled = True
            txtSecs.enabled = True
            txtItem(6).enabled = True
        End If
    End If
End Sub



Private Sub cmbPckg_DropDown()
Dim prevPckg As Integer
    If cmbPckgLoad = False Then
        'Save value of previous entry
        prevPckg = 0
        If cmbPckg.ListIndex > -1 Then
            If cmbPckg.ItemData(cmbPckg.ListIndex) > 0 Then
                prevPckg = cmbPckg.ItemData(cmbPckg.ListIndex)
            End If
        End If
        cmbPckgLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbPckg, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbPckg, prevPckg)
    End If
End Sub
Private Sub cmbPckg_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevPckg As Integer
    If cmbPckgLoad = False Then
        'Save value of previous entry
        prevPckg = 0
        If cmbPckg.ListIndex > -1 Then
            If cmbPckg.ItemData(cmbPckg.ListIndex) > 0 Then
                prevPckg = cmbPckg.ItemData(cmbPckg.ListIndex)
            End If
        End If
        cmbPckgLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbPckg, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbPckg, prevPckg)
    End If
End Sub


Private Sub cmbPckg_LostFocus()

    Frame4.enabled = True
    Label1.enabled = True
    Label3.enabled = True
    If cmbPckg.ListIndex > -1 Then
        If cmbPckg.ItemData(cmbPckg.ListIndex) = 1 Then
            Frame4.enabled = False
            Label1.enabled = False
            Label3.enabled = False
        End If
    End If
    
End Sub

Private Sub cmbProductLine_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbProductLine_DropDown()
Dim prevProductLine As Integer
    If cmbProductLineLoad = False Then
        'Save value of previous entry
        prevProductLine = 0
        If cmbProductLine.ListIndex > -1 Then
            If cmbProductLine.ItemData(cmbProductLine.ListIndex) > 0 Then
                prevProductLine = cmbProductLine.ItemData(cmbProductLine.ListIndex)
            End If
        End If
        cmbProductLineLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PRODUCT LINE' AND id > 0 ORDER BY description"
        Call LoadBox_wText(cmbProductLine, txtSQL$, 0, "[None]")
        'Reset to previous selection
        Call ChooseItem(cmbProductLine, prevProductLine)
    End If
End Sub

Private Sub cmbProductLine_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevProductLine As Integer
    If cmbProductLineLoad = False Then
        'Save value of previous entry
        prevProductLine = 0
        If cmbProductLine.ListIndex > -1 Then
            If cmbProductLine.ItemData(cmbProductLine.ListIndex) > 0 Then
                prevProductLine = cmbProductLine.ItemData(cmbProductLine.ListIndex)
            End If
        End If
        cmbProductLineLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PRODUCT LINE' AND id > 0 ORDER BY description"
        Call LoadBox_wText(cmbProductLine, txtSQL$, 0, "[None]")
        'Reset to previous selection
        Call ChooseItem(cmbProductLine, prevProductLine)
    End If
End Sub

Private Sub cmbStatus_Click()

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    Select Case cmbStatus.ListIndex
    Case 0:
        btnsel(0).Tag = "L"
    Case 1:
        btnsel(0).Tag = "P"
    Case 2:
        btnsel(0).Tag = "S"
    Case 3:

    'KC Mod 1569, 15/2/05
    'Remove inernal sale option from status1
'        btnSel(0).Tag = "I"
'    Case 4:
        btnsel(0).Tag = "C"
    Case Else:
        btnsel(0).Tag = "L"
    End Select
    
End Sub
Private Sub cmbUsr_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbWebSeason_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbWebSeason_DropDown()
Dim prevWebSeason As Integer
    If cmbWebSeasonLoad = False Then
        'Save value of previous entry
        prevWebSeason = 0
        If cmbWebSeason.ListIndex > -1 Then
            If cmbWebSeason.ItemData(cmbWebSeason.ListIndex) > 0 Then
               prevWebSeason = cmbWebSeason.ItemData(cmbWebSeason.ListIndex)
            End If
        End If
        cmbWebSeasonLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CMS SEASON' AND id > 0  ORDER BY description"
        Call LoadBox(cmbWebSeason, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbWebSeason, prevWebSeason)
    End If
End Sub

Private Sub cmbWebSeason_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevWebSeason As Integer
    If cmbWebSeasonLoad = False Then
        'Save value of previous entry
        prevWebSeason = 0
        If cmbWebSeason.ListIndex > -1 Then
            If cmbWebSeason.ItemData(cmbWebSeason.ListIndex) > 0 Then
                prevWebSeason = cmbWebSeason.ItemData(cmbWebSeason.ListIndex)
            End If
        End If
        cmbWebSeasonLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CMS SEASON' AND id > 0 ORDER BY description"
        Call LoadBox(cmbWebSeason, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbWebSeason, prevWebSeason)
    End If
End Sub

Private Sub cmdCustomer_Click(Index As Integer)
Dim i As Integer, j As Integer
Dim blnSkip As Boolean

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True

    Select Case Index
    Case 0:
        gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            For i = Min(frmFindRefSel.grdRef.row, frmFindRefSel.grdRef.rowsel) To Max(frmFindRefSel.grdRef.row, frmFindRefSel.grdRef.rowsel)
                blnSkip = False
                For j = 1 To grdCustomer.Rows - 1
                    If CLng(Val(grdCustomer.TextMatrix(j, 1))) = CLng(frmFindRefSel.grdRef.RowData(i)) Then
                        Call MsgBox("Customer '" & frmFindRefSel.grdRef.TextMatrix(i, 2) & "' is already selected in the list.", vbInformation, GetAppTitle)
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
        If grdCustomer.Rows > 2 Then
            grdCustomer.RemoveItem (grdCustomer.row)
        Else
            Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
            grdCustomer.Rows = 1
        End If
    End Select
End Sub

Private Sub edtmnu_Click(Index As Integer)
    
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If
        
    Case 2: ' dc-mod #1369
        LoadVBForm frmAddWeb
        frmAddWeb.Tag = Trim$(txtItem(0).Text)
        frmAddWeb.Show vbModal
                    
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Const NOQUOTE = 0
Const QUOTE = 1
Const RECS = 16
Dim clp$, msg$, rcom$, rcom1$
Dim i   As Integer
Dim j   As Integer
Dim noPaxDays  As Integer ' BI-242
Dim noDays  As Integer
Dim sDay As Integer
Dim rval&
Dim vcomma As String
Dim rcds&
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim chkSelected As Boolean
Dim pricesloaded As Boolean
Dim creator_id As String
Dim brand_id As Integer
Dim pckg_type As Integer
Dim tour_market_id As Integer
Dim tour_classification_id As Integer
Dim product_line_id As Integer
Dim packageSeason As Integer
Dim customers As String
Dim customerMarkets As String
Dim customerTypes As String
Dim agencyChains As String
Dim agentTypes As String
Dim agentSubTypes As String
Dim cruise_type_id As Integer ' APP-4071


    Select Case Index
    Case 0:  'save
        'check data
        If Len(Trim$(txtItem(1).Text)) <= 0 Or Len(Trim$(txtItem(5).Text)) <= 0 Then
            Call MsgBox("A Package Code And Name must be assigned before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If InStr(txtItem(1).Text, "-") > 0 Or InStr(txtItem(5).Text, "-") > 0 Then
            Call MsgBox("A hyphen(-) cannot be used in the package code or description.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If Trim(btnsel(0).Tag) = "" Then
            btnsel(0).Tag = "L"
        End If
        
        If Trim(btnsel(0).Tag) = "S" Then
            chkSelected = False
            For i = 0 To 3
                If ChkSale(i).Value = 1 Then
                    chkSelected = True
                    Exit For
                End If
            Next i
            If chkSelected = False Then
                Call MsgBox("Please select a sale source(s) options.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If cmbPckg.ListIndex > -1 Then
            'If package is not a sub-package
            If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then
                If cmbBrand.ListIndex < 0 Then
                    Call MsgBox("Brand must be assigned.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If cmbPckg.ListIndex < 0 Then
                    Call MsgBox("Package Type must be assigned.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If cmbMarket.ListIndex < 0 Then
                    Call MsgBox("Tour Market must be assigned.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If cmbClassification.ListIndex < 0 Then
                    Call MsgBox("Tour Classification must be assigned.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                'Validate Departure Time
                If Len(txtHrs.Text) <> 2 Then
                    Call MsgBox("Dept Time - Hours is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If CInt(txtHrs.Text) > 23 Then
                    Call MsgBox("Dept Time - Hours is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If Len(txtMins.Text) <> 2 Then
                    Call MsgBox("Dept Time - Minutes is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If CInt(txtMins.Text) > 59 Then
                    Call MsgBox("Dept Time - Minutes is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If Len(txtSecs.Text) <> 2 Then
                    Call MsgBox("Dept Time - Seconds is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If CInt(txtSecs.Text) > 59 Then
                    Call MsgBox("Dept Time - Seconds is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If txtHrs.Text = "00" And txtMins.Text = "00" And txtSecs.Text = "00" Then
                    Call MsgBox("Dept Time is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                ' BI-242 Start
                If Val(txtPaxDays.Text) < 1 Or Val(txtPaxDays.Text) > 99 Then
                    Call MsgBox("# Of Pax Days is invalid.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If Val(txtPaxDays.Text) > Val(txtItem(4).Text) Then
                    Call MsgBox("Number of Pax Days must NOT be greater than Number of Days", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            Else
                txtPaxDays.Text = "0"
                ' BI-242 End
            End If
        Else
            If cmbBrand.ListIndex < 0 Then
                Call MsgBox("Brand must be assigned.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If cmbPckg.ListIndex < 0 Then
                Call MsgBox("Package Type must be assigned.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If cmbMarket.ListIndex < 0 Then
                Call MsgBox("Tour Market must be assigned.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If cmbClassification.ListIndex < 0 Then
                Call MsgBox("Tour Classification must be assigned.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtHrs.Text = "03"
            txtMins.Text = "00"
            txtSecs.Text = "00"
        End If
        
        If Not IsDate(txtItem(2).Text) Then
            Call MsgBox("Enter a valid date before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If cmbUsr.ListIndex < 0 And Len(cmbUsr.Tag) <= 0 Then
            Call MsgBox("You must assign a Creator before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If CInt(txtItem(4).Text) < 0 Or CInt(txtItem(4).Text) > 99 Then
            Call MsgBox("#Days is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
                    
        ' If we are not a Sub-Package validate we have a Product Classification
        If frmAddPackage.cmbPckg.ListCount > -1 Then
           If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then
                ' kt-mod APP-164
                If Trim(txtGLCode.Text) = "" Or Trim(txtGLDescription) = "" Then
                    Call MsgBox("Warning - Sage/Odyssey Product Classification has not been setup", vbExclamation, GetAppTitle)
                End If
            End If
        End If
        
        'check if the same pckg_description is already exists
        If gMODIFY Then
            txtSQL$ = "SELECT package_id FROM dbo.package_header (nolock) WHERE pckg_description LIKE '%" & FixQuote(Trim$(txtItem(1).Text)) & " - " & FixQuote(Trim$(txtItem(5).Text)) & "%' AND package_id <> " & Me.Tag
        Else
            txtSQL$ = "SELECT package_id FROM dbo.package_header (nolock) WHERE pckg_description LIKE '%" & FixQuote(Trim$(txtItem(1).Text)) & " - " & FixQuote(Trim$(txtItem(5).Text)) & "%'"
        End If
        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
            If MsgBox("Packages with a similar name already exist. Are you sure you want to save this Package?", vbYesNo, GetAppTitle) = vbNo Then
               txtItem(1).SetFocus
               Exit Sub
            End If
        End If
        
        If gMODIFY Then
            txtSQL$ = "select isnull(count(package_id), 0) as norecs from dbo.package_detail_supplier (nolock) where package_id = " & Me.Tag & " and start_day not in (0, 99)"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                If CInt(RECSET(0)("norecs")) > 0 Then
                    txtSQL$ = "select isnull(max(start_day), 1) as max_days from dbo.package_detail_supplier (nolock) where package_id = " & Me.Tag & " and start_day not in (0, 99)"
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If CInt(txtItem(4).Text) < CInt(RECSET(0)("max_days")) Then
                            Call MsgBox("#Days is invalid. There are more than " & txtItem(4).Text & " days setup in this package.", vbExclamation, GetAppTitle)
                            Exit Sub
                        End If
                    End If
                End If
            End If
        End If

        
        'Ensure that there are valid departure dates before allowing package to be on sale
        If gSAVEAS = False And Trim(btnsel(0).Tag) = "S" Then
            txtSQL = "SELECT COUNT(package_id) as reccount FROM dbo.package_price (nolock) WHERE package_id = " & Me.Tag & " AND price_config_id > 0 AND (end_date >= dateadd(m, -1, getdate()) or dateadd(m, -1, getdate()) between start_date and end_date)"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                If CInt(RECSET(1)("reccount")) <= 0 Then
                    Call MsgBox("Package cannot be put on sale as there are no valid departure dates/prices.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        
        customers = ""
        customerMarkets = ""
        customerTypes = ""
        agencyChains = ""
        agentTypes = ""
        agentSubTypes = ""
            
        For i = 1 To grdCustomer.Rows - 1
            If customers = "" Then
                customers = grdCustomer.TextMatrix(i, 1)
            Else
                customers = customers & "," & grdCustomer.TextMatrix(i, 1)
            End If
        Next i
        
        If customers = "" Then
            customerMarkets = ""
            If lstCustomerMarket.selCount > 0 And lstCustomerMarket.Selected(0) = False Then
                For i = 1 To lstCustomerMarket.ListCount - 1
                    If lstCustomerMarket.Selected(i) = True Then
                        If customerMarkets = "" Then
                            customerMarkets = lstCustomerMarket.ItemData(i)
                        Else
                            customerMarkets = customerMarkets & "," & lstCustomerMarket.ItemData(i)
                        End If
                    End If
                Next i
            End If
        
            customerTypes = ""
            If lstCustomerType.selCount > 0 And lstCustomerType.Selected(0) = False Then
                For i = 1 To lstCustomerType.ListCount - 1
                    If lstCustomerType.Selected(i) = True Then
                        If customerTypes = "" Then
                            customerTypes = lstCustomerType.ItemData(i)
                        Else
                            customerTypes = customerTypes & "," & lstCustomerType.ItemData(i)
                        End If
                    End If
                Next i
            End If
        
            agencyChains = ""
            If lstAgencyChain.selCount > 0 And lstAgencyChain.Selected(0) = False Then
                For i = 1 To lstAgencyChain.ListCount - 1
                    If lstAgencyChain.Selected(i) = True Then
                        If agencyChains = "" Then
                            agencyChains = lstAgencyChain.ItemData(i)
                        Else
                            agencyChains = agencyChains & "," & lstAgencyChain.ItemData(i)
                        End If
                    End If
                Next i
            End If
        
            agentTypes = ""
            If lstAgentType.selCount > 0 And lstAgentType.Selected(0) = False Then
                For i = 1 To lstAgentType.ListCount - 1
                    If lstAgentType.Selected(i) = True Then
                        If agentTypes = "" Then
                            agentTypes = lstAgentType.ItemData(i)
                        Else
                            agentTypes = agentTypes & "," & lstAgentType.ItemData(i)
                        End If
                    End If
                Next i
            End If
        
            agentSubTypes = ""
            If lstAgentSubType.selCount > 0 And lstAgentSubType.Selected(0) = False Then
                For i = 1 To lstAgentSubType.ListCount - 1
                    If lstAgentSubType.Selected(i) = True Then
                        If agentSubTypes = "" Then
                            agentSubTypes = lstAgentSubType.ItemData(i)
                        Else
                            agentSubTypes = agentSubTypes & "," & lstAgentSubType.ItemData(i)
                        End If
                    End If
                Next i
            End If
        
        End If
                
        If gMODIFY Then
            rval& = txtItem(0).Text
        Else
            rval& = GetId("PACKAGE")
            Me.Tag = rval&
            txtItem(0).Text = Format(rval&)
        End If
        
        If gSAVEAS Then
            creator_id = gUSRID
        Else
            If cmbUsr.ListIndex > -1 Then
                creator_id = Trim$(cmbUsr.Text)
            Else
                creator_id = cmbUsr.Tag
            End If
        End If

        If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then
            brand_id = cmbBrand.ItemData(cmbBrand.ListIndex)
            pckg_type = cmbPckg.ItemData(cmbPckg.ListIndex)
            tour_market_id = cmbMarket.ItemData(cmbMarket.ListIndex)
            tour_classification_id = cmbClassification.ItemData(cmbClassification.ListIndex)
            If cmbProductLine.ListIndex <= -1 Then
                product_line_id = 0
            Else
                product_line_id = cmbProductLine.ItemData(cmbProductLine.ListIndex)
            End If
            ' APP-4071 Start
            If cmbCruiseType.ListIndex <= -1 Then
                cruise_type_id = 0
            Else
                cruise_type_id = cmbCruiseType.ItemData(cmbCruiseType.ListIndex)
            End If
            ' APP-4071 End
        Else
            brand_id = 0
            pckg_type = cmbPckg.ItemData(cmbPckg.ListIndex)
            tour_market_id = 0
            tour_classification_id = 0
            product_line_id = 0
            customers = ""
            customerMarkets = ""
            customerTypes = ""
            agencyChains = ""
            agentTypes = ""
            agentSubTypes = ""
            cruise_type_id = 0 ' APP-4071
        End If
        
        'Consumer Web Flag is selected
        If ChkSale(2).Value = vbChecked Then
            If Not IsNumeric(txtWebOrder.Text) Then
                Call MsgBox("Order must be numeric.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If Trim(txtWebOrder.Text) = "" Then
            txtWebOrder.Text = "1"
        End If
        
        If CInt(txtWebOrder.Text) < 1 Then
            Call MsgBox("Website Order Number is invalid.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If cmbWebSeason.ListIndex < 0 Then
            packageSeason = 0
        Else
            packageSeason = cmbWebSeason.ItemData(cmbWebSeason.ListIndex)
        End If
        
        If gMODIFY Then
            txtSQL = "UPDATE dbo.package_header " & _
                    " SET pckg_description = '" & FixQuote(Trim(txtItem(5).Text)) & " - " & FixQuote(Trim(txtItem(1).Text)) & "'" & _
                    " , creator_id = '" & FixQuote(Trim(creator_id)) & "', creation_date = '" & Trim(txtItem(2).Text) & "'" & _
                    " , status1 = '" & btnsel(0).Tag & "', comments = '" & FixQuote(Trim(txtItem(3).Text)) & "'" & _
                    " , no_days = " & Trim(txtItem(4).Text) & ", brand_id = " & brand_id & _
                    " , pckg_type = " & pckg_type & ", tour_market_id = " & tour_market_id & _
                    " , tour_classification_id = " & tour_classification_id & ", product_line_id = " & product_line_id & ", internal_sale = " & CInt(ChkSale(0).Value) & _
                    " , travel_trade = " & CInt(ChkSale(1).Value) & ", consumer_web = " & CInt(ChkSale(2).Value) & ", consumer_web_api = " & CInt(ChkSale(3).Value) & _
                    " , email_booking_form = " & CInt(chkEmailForm.Value) & ", held_fare = " & CInt(chkHeldFare.Value) & _
                    " , dept_time = '" & txtHrs.Text + ":" + txtMins.Text + ":" + txtSecs.Text & "'" & _
                    " , intrepid_tour_code = '" & FixQuote(Trim(txtItem(6).Text)) & "'" & _
                    " , customer_id = '" & customers & "' , market_code = '" & customerMarkets & "'" & _
                    " , customer_code = '" & customerTypes & "', agency_chain_code = '" & agencyChains & "'" & _
                    " , agency_code = '" & agentTypes & "', agency_subtype_code = '" & agentSubTypes & "'" & _
                    " , cms_sort_number = " & CInt(txtWebOrder.Text) & ", cms_season_id = " & packageSeason & _
                    " , cms_differentiator = '" & FixQuote(txtWebDifferentiator.Text) & "', cms_web_description = '" & FixQuote(txtWebPackageDescription.Text) & "'"
                    If cmbPackageUpgradeGroup.ListIndex = 0 Or cmbPackageUpgradeGroup.ListIndex = -1 Then
                        txtSQL = txtSQL & ", Opt_group_id = 0 "
                    Else
                        txtSQL = txtSQL & ", Opt_group_id = " & mId$(cmbPackageUpgradeGroup.Text, 2)
                    End If
                    ' APP-4071 Start
                    txtSQL = txtSQL & ", cruise_type_id = " & cruise_type_id
                    ' APP-4071 End
                    txtSQL = txtSQL & ", pax_days = " & Val(txtPaxDays.Text) ' BI-242
                    txtSQL = txtSQL & " WHERE package_id = " & Me.Tag
                    'ASD-621 set as combined package
                    If CBool(chkCombinedFlag.Value) <> bCombined Then
                        txtSQL$ = txtSQL$ & "; EXEC dbo.usp_package_combined_set " & Me.Tag & ", " & CInt(chkCombinedFlag.Value) & ", '" & FixQuote(Trim(gUSRID)) & "'"
                    End If
        Else
            txtSQL = "INSERT INTO dbo.package_header (package_id, pckg_description, creator_id, status1, comments, no_days, brand_id, pckg_type, tour_market_id, tour_classification_id, internal_sale, travel_trade, consumer_web, consumer_web_api, email_booking_form, held_fare, dept_time, intrepid_tour_code, customer_id, market_code, customer_code, agency_chain_code, agency_code, agency_subtype_code, cms_sort_number, cms_season_id, cms_differentiator, cms_web_description, product_line_id, Opt_group_id, cruise_type_id, Pax_Days )" & _
                    " VALUES (" & CLng(rval&) & ", '" & FixQuote(Trim(txtItem(5).Text)) & " - " & FixQuote(Trim(txtItem(1).Text)) & "'" & _
                    " , '" & FixQuote(Trim(creator_id)) & "', '" & btnsel(0).Tag & "'" & _
                    " , '" & FixQuote(Trim(txtItem(3).Text)) & "', " & CInt(Trim(txtItem(4).Text)) & _
                    " , " & brand_id & " , " & pckg_type & " , " & tour_market_id & " , " & tour_classification_id & _
                    " , " & CInt(ChkSale(0).Value) & " , " & CInt(ChkSale(1).Value) & _
                    " , " & CInt(ChkSale(2).Value) & " , " & CInt(ChkSale(3).Value) & " , " & CInt(chkEmailForm.Value) & _
                    " , " & CInt(chkHeldFare.Value) & " , '" & txtHrs.Text + ":" + txtMins.Text + ":" + txtSecs.Text & "'" & _
                    " , '" & FixQuote(Trim(txtItem(6).Text)) & "'" & _
                    " , '" & customers & "', '" & customerMarkets & "'" & _
                    " , '" & customerTypes & "', '" & agencyChains & "'" & _
                    " , '" & agentTypes & "', '" & agentSubTypes & "'" & _
                    " , " & CInt(txtWebOrder.Text) & ", " & packageSeason & _
                    " , '" & FixQuote(txtWebDifferentiator.Text) & "', '" & FixQuote(txtWebPackageDescription.Text) & "', " & product_line_id & ", "
                    ' BI-242
                    txtSQL = txtSQL & " 0, " & cruise_type_id & ", " & Val(txtPaxDays.Text) & " )" ' Package Upgrade Group, set to zero because this option is disabled when adding a package
        End If
        txtSQL$ = txtSQL$ & "; UPDATE dbo.tour SET pckg_description = '" & FixQuote(Trim$(txtItem(5).Text)) & " - " & FixQuote(Trim$(txtItem(1).Text)) & "' WHERE package_id = " & Me.Tag
       
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
                
        If save_flag = False Then
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        Else
            save_flag = False
        End If
        gCHANGE = True
        
    Case 1:   'save as
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Package Code:"
            .BoxDataType = ibxText
            .TextLengthMax = 10
            .TextLengthMin = 1
            .UseTextLengthRange = True
            .ConvertUppercase = False
            .TextExcludeCharacters = "%_[]^-"
            .InputBoxValue txtItem(5).Text, rcom1$, m
        End With
        If m = vbCancel Then Exit Sub
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Package Name:"
            .BoxDataType = ibxText
            .TextLengthMax = 84
            .TextLengthMin = 1
            .UseTextLengthRange = True
            .ConvertUppercase = False
            .TextExcludeCharacters = "%_[]^-"
            .InputBoxValue txtItem(1).Text, rcom$, m
        End With
        If m = vbCancel Then Exit Sub
        With cib
            .Initialise
            .BoxCaption = "Number of Days"
            .BoxPromptText = "Enter the Number of Days in the New Package."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue Trim$(txtItem(4).Text), noDays, m
        End With
        If m = vbCancel Then Exit Sub
        
        ' BI-242 Start
        If cmbPckg.ListIndex > -1 Then
           If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then
                With cib
                    .Initialise
                    .BoxCaption = "Number of Pax Days"
                    .BoxPromptText = "Enter the Number of Pax Days in the New Package."
                    .BoxDataType = ibxInteger
                    .ShowDataTypeDescription = False
                    .InputBoxValue Trim$(txtPaxDays.Text), noPaxDays, m
                End With
                If m = vbCancel Then Exit Sub
            Else
                txtPaxDays.Text = "0" ' Sub Package does not have a value
            End If
        End If
        If cmbPckg.ListIndex > -1 Then
            If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then
                If (noPaxDays > noDays) Or (noPaxDays = 0) Then
                    Call MsgBox("Number of Pax Days must be greater than zero AND not greater than Number of Days.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If
        ' BI-242 End
      
        With cib
            .Initialise
            .BoxCaption = "Start Day"
            .BoxPromptText = "Enter the Start Day of the services for the New Package."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 1, sDay, m
        End With
        If m = vbCancel Then Exit Sub
        
        If sDay + Val(Trim$(txtItem(4).Text)) > noDays + 1 Then
            Call MsgBox("Start Day plus the Number of Days in Existing Package EXCEEDS the Number of Days in New Package.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        If rcom$ <> "" And rcom1$ <> "" And noDays > 0 Then
            'set field value
            txtItem(1).Text = rcom$     'Set New description
            txtItem(5).Text = rcom1$     'Set New description
            txtItem(4).Text = noDays     'Set New # Days
            txtPaxDays.Text = noPaxDays  'Set New # Pax Days    BI-242
            rval& = Me.Tag
            
            'set flags and save data
            gMODIFY = False
            gSAVEAS = True
            save_flag = True
            Call flemnu_Click(0)   'save new
            gDB.BeginTrans
            
            txtSQL$ = ""
            
            If pre = True Then
                If MsgBox("Would you like to copy the Pre-Accomodations into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                    txtSQL$ = "INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc) SELECT " & Me.Tag & ", contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id"
                    txtSQL$ = txtSQL$ & ", service_address, use_pckg_comm, layout_desc FROM dbo.package_detail_supplier WHERE package_id = " & rval& & " AND start_day = 0"
                End If
            End If
            
            If post = True Then
                If MsgBox("Would you like to copy the Post-Accomodations into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                    If txtSQL$ = "" Then
                        txtSQL$ = "INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc) SELECT " & Me.Tag & ", contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id"
                        txtSQL$ = txtSQL$ & ", service_address, use_pckg_comm, layout_desc FROM dbo.package_detail_supplier WHERE package_id = " & rval& & " AND start_day = 99"
                    Else
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc) SELECT " & Me.Tag & ", contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id"
                        txtSQL$ = txtSQL$ & ", service_address, use_pckg_comm, layout_desc FROM dbo.package_detail_supplier WHERE package_id = " & rval& & " AND start_day = 99"
                    End If
                End If
            End If
            
            If MsgBox("Would you like to copy the Change of Itinerary information into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                If txtSQL$ = "" Then
                    txtSQL$ = "INSERT INTO dbo.package_detail_change (package_id, start_date, end_date, day, itin_change) SELECT " & Me.Tag & ", start_date, end_date, day, itin_change FROM package_detail_change WHERE package_id = " & rval&
                Else
                    txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_change (package_id, start_date, end_date, day, itin_change) SELECT " & Me.Tag & ", start_date, end_date, day, itin_change FROM package_detail_change WHERE package_id = " & rval&
                End If
            End If
           
            If MsgBox("Would you like to copy the itineraries into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                If txtSQL$ = "" Then
                    txtSQL$ = "INSERT INTO dbo.package_detail (package_id, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time) SELECT " & Me.Tag & ", detail_day + " & (sDay - 1) & ", itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time FROM package_detail WHERE package_id = " & rval& & " AND detail_day BETWEEN 1 AND " & noDays
                Else
                    txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail (package_id, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time) SELECT " & Me.Tag & ", detail_day + " & (sDay - 1) & ", itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time FROM package_detail WHERE package_id = " & rval& & " AND detail_day BETWEEN 1 AND " & noDays
                End If
            End If
            
            pricesloaded = True
            If MsgBox("Would you like to copy the departure dates into the new package?", vbYesNo + vbQuestion, "Departure Dates") = vbYes Then
                If txtSQL$ = "" Then
                    txtSQL$ = "INSERT INTO dbo.package_price (package_id , start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season) SELECT " & Me.Tag & ", start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season FROM package_price WHERE package_id = " & rval& & " AND price_config_id = 0"  'kc MOD 169 add season
                Else
                    txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_price (package_id , start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season) SELECT " & Me.Tag & ", start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season FROM package_price WHERE package_id = " & rval& & " AND price_config_id = 0"  'kc MOD 169 add season
                End If
                
                If MsgBox("Would you like to copy the pricing components into the new package?", vbYesNo + vbQuestion, "Price Components") = vbYes Then
                    If txtSQL$ = "" Then
                        txtSQL$ = "INSERT INTO dbo.package_price (package_id , start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season) SELECT " & Me.Tag & ", start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season FROM package_price WHERE package_id = " & rval& & " AND price_config_id > 0"
                    Else
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_price (package_id , start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season) SELECT " & Me.Tag & ", start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, share_type, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, non_commission, gst, days_of_week, price_rule, air_cost, air_price, air_min, air_max, air_non, air_gst, Category, group_status, sale_status, season FROM package_price WHERE package_id = " & rval& & " AND price_config_id > 0"
                    End If
                Else
                    pricesloaded = False
                End If
            Else
                pricesloaded = False
            End If
            
            'Reset the package to loading status if no prices are loaded
            If pricesloaded = False Then
                If txtSQL$ = "" Then
                    txtSQL$ = "UPDATE dbo.package_header SET status1 = 'L' WHERE package_id = " & Me.Tag & " AND status1 = 'S'"
                Else
                    txtSQL$ = txtSQL$ & "; UPDATE dbo.package_header SET status1 = 'L' WHERE package_id = " & Me.Tag & " AND status1 = 'S'"
                End If
            End If
            
            'ph mod1779 16.06.2005 Add option to copy web remarks to new package
            If MsgBox("Would you like to copy the web remarks into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                If txtSQL$ = "" Then
                    txtSQL$ = "UPDATE a SET a.web_remarks = b.web_remarks FROM dbo.package_header as a, dbo.package_header as b WHERE a.package_id = " & rval& & " And b.package_id = " & Me.Tag
                Else
                    txtSQL$ = txtSQL$ & "; UPDATE a SET a.web_remarks = b.web_remarks FROM dbo.package_header as a, dbo.package_header as b WHERE a.package_id = " & Me.Tag & " And b.package_id = " & rval&
                End If
            End If
            
            ' dc-mod #1369
            If MsgBox("Would you like to copy the tour notes into the new package?", vbYesNo + vbQuestion, GetAppTitle) = vbYes Then
                If txtSQL$ = "" Then
                    txtSQL$ = "UPDATE a SET a.tour_notes = b.tour_notes FROM dbo.package_header as a, dbo.package_header as b WHERE a.package_id = " & rval& & " And b.package_id = " & Me.Tag
                Else
                    txtSQL$ = txtSQL$ & "; UPDATE a SET a.tour_notes = b.tour_notes FROM dbo.package_header as a, dbo.package_header as b WHERE a.package_id = " & Me.Tag & " And b.package_id = " & rval&
                End If
            End If
            ' end
            
            If txtSQL$ = "" Then
                txtSQL$ = "INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id"
                txtSQL$ = txtSQL$ & ", service_address, use_pckg_comm, layout_desc) SELECT " & Me.Tag & ", contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day + " & sDay - 1 & ", start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc FROM dbo.package_detail_supplier WHERE package_id = " & rval& & " AND start_day BETWEEN " & sDay & " AND " & (sDay + noDays)
            Else
                txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_supplier (package_id, contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day, start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id"
                txtSQL$ = txtSQL$ & ", service_address, use_pckg_comm, layout_desc) SELECT " & Me.Tag & ", contract_id, supplier_id, room_type_id, code1, class, flight_no, start_day + " & sDay - 1 & ", start_date, end_date, start_time, no_days, supplier_type, est_cost, item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, div_pax, extend_stay, air_detail, link_id, comments2, link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc "
                txtSQL$ = txtSQL$ & "FROM dbo.package_detail_supplier WHERE package_id = " & rval& & " AND start_day BETWEEN " & sDay & " AND " & (sDay + noDays)
            End If

            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
                        
            gDB.CommitTrans
        End If
        
    Case 3:   'cancel
        'do nothing; exiting anyway
        Unload Me
        Exit Sub
    End Select
    
    Me.Hide
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim x As Integer
Dim array_split() As String
Dim txtSQL$
Dim iRecordCount    As Integer
Dim balreadythere   As Boolean
Dim iStartDay       As Integer
Dim iStartDaySub    As Integer
Dim lContract   As Long
Dim bValid  As Boolean


    bFlag = False
    If Loading Then
        If gMODIFY Then
            save_flag = False
            pre = False
            post = False
            flemnu(1).enabled = True
            cmbStatus.enabled = True
            btnOpt.enabled = True
            edtmnu(2).enabled = True
            cmbUsr.enabled = False
            ' BI-242
            txtSQL$ = "SELECT package_id, pckg_description, creation_date, comments, no_days, intrepid_tour_code, status1, internal_sale, travel_trade, consumer_web, consumer_web_api, email_booking_form, creator_id, brand_id, brand_description, pckg_type, type_description, tour_market_id, market_description, tour_classification_id, classification_description, held_fare, dept_time, customer_id, market_code, customer_code, agency_chain_code, agency_code, agency_subtype_code, cms_sort_number, cms_season_id, cms_season_description, cms_differentiator, cms_web_description, product_line_id, product_line_desc, Option_group, cruise_type_id, cruise_type_desc, Pax_Days FROM dbo.package_header_view (nolock) WHERE package_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(0).Text = RECSET(0)("package_id")
                txtItem(1).Text = Trim$(Split(RECSET(0)("pckg_description"), "-")(1))
                txtItem(2).Text = Format(RECSET(0)("creation_date"), gDateFmt)
                txtItem(3).Text = RECSET(0)("comments")
                txtItem(4).Text = RECSET(0)("no_days")
                txtItem(5).Text = Trim$(Split(RECSET(0)("pckg_description"), "-")(0))
                txtItem(6).Text = RECSET(0)("intrepid_tour_code")
                txtPaxDays.Text = RECSET(0)("Pax_Days") ' BI-242
                txtWebOrder.Text = RECSET(0)("cms_sort_number")
                txtWebDifferentiator.Text = RECSET(0)("cms_differentiator")
                txtWebPackageDescription.Text = RECSET(0)("cms_web_description")
                If Not vb6IsNull(RECSET(0)("creator_id")) And RECSET(0)("creator_id") <> "" Then
                    cmbUsr.AddItem RECSET(0)("creator_id")
                    cmbUsr.ListIndex = 0
                    cmbUsr.Tag = Format(RECSET(0)("creator_id"))
                End If
                If Not vb6IsNull(RECSET(0)("brand_id")) And RECSET(0)("brand_id") <> 0 Then
                    cmbBrand.AddItem RECSET(0)("brand_description")
                    cmbBrand.ItemData(cmbBrand.NewIndex) = RECSET(0)("brand_id")
                    cmbBrand.ListIndex = 0
                End If
                If Not vb6IsNull(RECSET(0)("pckg_type")) And RECSET(0)("pckg_type") <> 0 Then
                    cmbPckg.AddItem RECSET(0)("type_description")
                    cmbPckg.ItemData(cmbPckg.NewIndex) = RECSET(0)("pckg_type")
                    cmbPckg.ListIndex = 0
                End If
                If Not vb6IsNull(RECSET(0)("tour_market_id")) And RECSET(0)("tour_market_id") <> 0 Then
                    cmbMarket.AddItem RECSET(0)("market_description")
                    cmbMarket.ItemData(cmbMarket.NewIndex) = RECSET(0)("tour_market_id")
                    cmbMarket.ListIndex = 0
                End If
                If Not vb6IsNull(RECSET(0)("tour_classification_id")) And RECSET(0)("tour_classification_id") <> 0 Then
                    cmbClassification.AddItem RECSET(0)("classification_description")
                    cmbClassification.ItemData(cmbClassification.NewIndex) = RECSET(0)("tour_classification_id")
                    cmbClassification.ListIndex = 0
                End If
                If Not vb6IsNull(RECSET(0)("product_line_id")) And RECSET(0)("product_line_id") <> 0 Then
                    cmbProductLine.AddItem RECSET(0)("product_line_desc")
                    cmbProductLine.ItemData(cmbProductLine.NewIndex) = RECSET(0)("product_line_id")
                    cmbProductLine.ListIndex = 0
                End If
                If Not vb6IsNull(RECSET(0)("cms_season_id")) And RECSET(0)("cms_season_id") <> 0 Then
                    cmbWebSeason.AddItem RECSET(0)("cms_season_description")
                    cmbWebSeason.ItemData(cmbWebSeason.NewIndex) = RECSET(0)("cms_season_id")
                    cmbWebSeason.ListIndex = 0
                End If
                ' APP-4071 KT 20/7/2016 - Add new field to the Package Header that relates to Cruise Type
                If Not vb6IsNull(RECSET(0)("cruise_type_id")) And RECSET(0)("cruise_type_id") <> 0 Then
                    cmbCruiseType.AddItem RECSET(0)("cruise_type_desc")
                    cmbCruiseType.ItemData(cmbCruiseType.NewIndex) = RECSET(0)("cruise_type_id")
                    cmbCruiseType.ListIndex = 0
                End If
                ' APP-4071 End
                
                txtSQL$ = "SELECT DISTINCT start_day FROM dbo.package_detail_supplier (nolock) WHERE package_id = " & Me.Tag & " AND start_day in (0, 99)"
                If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                    RECSET(1).MoveFirst
                    Do Until RECSET(1).EOF = True
                        If RECSET(1)("start_day") = 0 Then
                            pre = 1
                        End If
                        If RECSET(1)("start_day") = 99 Then
                            post = 1
                        End If
                        RECSET(1).MoveNext
                    Loop
                End If
                Select Case RECSET(0)("status1")
                Case "L":
                    cmbStatus.ListIndex = 0
                    btnsel(0).Tag = "L"
                Case "P":
                    cmbStatus.ListIndex = 1
                    btnsel(0).Tag = "P"
                Case "S":
                    cmbStatus.ListIndex = 2
                    btnsel(0).Tag = "S"
                Case "C":
                    cmbStatus.ListIndex = 3
                    btnsel(0).Tag = "C"
                Case Else:
                    cmbStatus.ListIndex = 0
                    btnsel(0).Tag = "L"
                End Select

                'web status
                If RECSET(0)("internal_sale") = 1 Then
                    ChkSale(0) = vbChecked
                Else
                    ChkSale(0) = vbUnchecked
                End If
                If RECSET(0)("travel_trade") = 1 Then
                    ChkSale(1) = vbChecked
                Else
                    ChkSale(1) = vbUnchecked
                End If
                If RECSET(0)("consumer_web") = 1 Then
                    ChkSale(2) = vbChecked
                Else
                    ChkSale(2) = vbUnchecked
                End If
                If RECSET(0)("consumer_web_api") = 1 Then
                    ChkSale(3) = vbChecked
                Else
                    ChkSale(3) = vbUnchecked
                End If
                If RECSET(0)("email_booking_form") = 1 Then
                    chkEmailForm = vbChecked
                Else
                    chkEmailForm = vbUnchecked
                End If
                If RECSET(0)("held_fare") = 1 Then
                    chkHeldFare = vbChecked
                Else
                    chkHeldFare = vbUnchecked
                End If
                txtHrs.Text = Left(RECSET(0)("dept_time"), 2)
                txtMins.Text = mId(RECSET(0)("dept_time"), 4, 2)
                txtSecs.Text = mId(RECSET(0)("dept_time"), 7, 2)
                
                If RECSET(0)("customer_id") <> "" Then
                    txtSQL$ = "SELECT 0, customer_id, name FROM dbo.customer (nolock) WHERE customer_id in (" & RECSET(0)("customer_id") & ") ORDER BY name"
                    Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
                    Call LoadGrid(grdCustomer, txtSQL$, "ID" & vbTab & "Customer Name")
                Else
                    If RECSET(0)("market_code") <> "" Then
                        array_split = Split(RECSET(0)("market_code"), ",")
                        For x = 0 To UBound(array_split)
                            For i = 1 To lstCustomerMarket.ListCount - 1
                                If lstCustomerMarket.ItemData(i) = CInt(array_split(x)) Then
                                    lstCustomerMarket.Selected(i) = True
                                    Exit For
                                End If
                            Next i
                        Next x
                    End If
                    
                    If RECSET(0)("customer_code") <> "" Then
                        array_split = Split(RECSET(0)("customer_code"), ",")
                        For x = 0 To UBound(array_split)
                            For i = 1 To lstCustomerType.ListCount - 1
                                If lstCustomerType.ItemData(i) = CInt(array_split(x)) Then
                                    lstCustomerType.Selected(i) = True
                                    Exit For
                                End If
                            Next i
                        Next x
                    End If
                    
                    If RECSET(0)("agency_chain_code") <> "" Then
                        array_split = Split(RECSET(0)("agency_chain_code"), ",")
                        For x = 0 To UBound(array_split)
                            For i = 1 To lstAgencyChain.ListCount - 1
                                If lstAgencyChain.ItemData(i) = CInt(array_split(x)) Then
                                    lstAgencyChain.Selected(i) = True
                                    Exit For
                                End If
                            Next i
                        Next x
                    End If
                    
                    If RECSET(0)("agency_code") <> "" Then
                        array_split = Split(RECSET(0)("agency_code"), ",")
                        For x = 0 To UBound(array_split)
                            For i = 1 To lstAgentType.ListCount - 1
                                If lstAgentType.ItemData(i) = CInt(array_split(x)) Then
                                    lstAgentType.Selected(i) = True
                                    Exit For
                                End If
                            Next i
                        Next x
                    End If
                    
                    If RECSET(0)("agency_subtype_code") <> "" Then
                        array_split = Split(RECSET(0)("agency_subtype_code"), ",")
                        For x = 0 To UBound(array_split)
                            For i = 1 To lstAgentSubType.ListCount - 1
                                If lstAgentSubType.ItemData(i) = CInt(array_split(x)) Then
                                    lstAgentSubType.Selected(i) = True
                                    Exit For
                                End If
                            Next i
                        Next x
                    End If
                    
                End If
            End If
            ' kt-mod APP-164
            Call CheckGLClassification
            
        Else
            cmbUsr.AddItem gUSRID
            cmbUsr.ListIndex = 0
            cmbStatus.ListIndex = 0
            cmbStatus.enabled = False
            txtItem(2).Text = Format(Now, gDateFmt)
        End If
            
        If cmbPckg.ListIndex > -1 Then
            If cmbPckg.ItemData(cmbPckg.ListIndex) = 1 Then
                cmbBrand.enabled = False
                cmbMarket.enabled = False
                cmbClassification.enabled = False
                cmbProductLine.enabled = False
                cmbCruiseType.enabled = False ' APP-4071
                For i = 0 To 3
                    ChkSale(i).enabled = False
                    ChkSale(i).Value = vbUnchecked
                Next i
                chkEmailForm.enabled = False
                chkEmailForm.Value = vbUnchecked
                txtHrs.Text = "00"
                txtMins.Text = "00"
                txtSecs.Text = "00"
                txtHrs.enabled = False
                txtMins.enabled = False
                txtSecs.enabled = False
                txtItem(6).enabled = False
                
                txtWebOrder.enabled = False
                cmbWebSeason.enabled = False
                txtWebDifferentiator.enabled = False
                txtWebPackageDescription.enabled = False
                txtPaxDays.Visible = False ' BI-242
                lblPaxDays.Visible = False ' BI-242
            End If
        End If
        Loading = False
    End If
    
    ' Load the Package Upgrade Groups if there are any for this package, disable the option if we are adding a package
    ' Only groups that are all Cruise or all Rail are valid
    iStartDay = 0
    iStartDaySub = 0
    lContract = 0
    bValid = True
    
    cmbPackageUpgradeGroup.clear
    cmbPackageUpgradeGroup.AddItem ("<None>")
    If Trim(Me.Tag) <> "" Then
        cmbPackageUpgradeGroup.enabled = True
        txtSQL$ = "SELECT package_id, pckg_description, creation_date, comments, no_days, intrepid_tour_code, status1, internal_sale, travel_trade, consumer_web, email_booking_form, creator_id, brand_id, brand_description, pckg_type, type_description, tour_market_id, market_description, tour_classification_id, classification_description, held_fare, dept_time, customer_id, market_code, customer_code, agency_chain_code, agency_code, agency_subtype_code, cms_sort_number, cms_season_id, cms_season_description, cms_differentiator, cms_web_description, product_line_id, product_line_desc, Option_group FROM dbo.package_header_view (nolock) WHERE package_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            ' Get all the sub packages within this package
            txtSQL$ = "select distinct contract_id, link_group, Item_type, start_day from package_detail_supplier_view2 where package_ID = " & Me.Tag & " and item_type in ('S', 'D', 'O') and contract_id > 0 and supplier_id = 0  order by link_group asc"
            If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                RECSET(2).MoveFirst
                Do Until RECSET(2).EOF = True
                    ' Get all the layout items within this sub package
                    balreadythere = False
                    lContract = 0
                    txtSQL$ = "select distinct package_id, supplier_type, contract_id, start_day from package_detail_supplier_view2 where package_ID = " & RECSET(2)("Contract_ID") & "  and supplier_type in (10, 12)"
                    If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                        RECSET(3).MoveFirst
                        iStartDaySub = 0
                        If iStartDay = 0 Then iStartDay = RECSET(2)("start_day") ' save first start day
                        If lContract = 0 Then lContract = RECSET(3)("contract_id") ' save first start day
                        If iStartDaySub = 0 Then iStartDaySub = RECSET(3)("start_day")
                        Do Until RECSET(3).EOF = True
                            ' Do we start on the same day? if not then the Package Upgrade Group is invalid
                            If iStartDay <> RECSET(2)("start_day") Then
                                ' Starts on a different day, not valid
                                bValid = False
                                Exit Do
                            End If
                            ' Has the contract changed
                            If lContract <> RECSET(3)("contract_id") Then
                                ' If it is on the same day its fine
                                If iStartDaySub <> RECSET(3)("start_day") Then
                                    bValid = False
                                    Exit Do
                                End If
                            End If

                            If InStr("SOD", RECSET(2)("item_type")) = 0 Then
                                bValid = False
                                Exit Do
                            End If
                            RECSET(3).MoveNext
                        Loop
                        If bValid Then
                            ' This sub package only contains Cruise items, add it to the combo box if it is not already there
                            For i = 0 To cmbPackageUpgradeGroup.ListCount - 1
                                cmbPackageUpgradeGroup.ListIndex = i
                                If cmbPackageUpgradeGroup.Text = "G" & RECSET(2)("Link_Group") Then
                                    ' Link_Group already added to the combo box, skip it
                                    balreadythere = True
                                    Exit For
                                End If
                            Next
                            If Not balreadythere Then cmbPackageUpgradeGroup.AddItem ("G" & RECSET(2)("Link_Group"))
                        Else
                            ' Start days different, the package is not allowed to have an Upgrade Group
                            ' Add two dummy records to the combo box so that the following code will set the combo box to "<None>"
                            cmbPackageUpgradeGroup.AddItem ("Start Date Invalid")
                            cmbPackageUpgradeGroup.AddItem ("Start Date Invalid")
                            Exit Do
                        End If
                    End If
                    RECSET(2).MoveNext
                Loop
            End If
            
            ' If more than 1 option group, remove them, either one or none is valid
            Select Case cmbPackageUpgradeGroup.ListCount
                Case Is < 1
                    cmbPackageUpgradeGroup.enabled = False
                Case 1
                    cmbPackageUpgradeGroup.ListIndex = 0
                Case 2
                    cmbPackageUpgradeGroup.ListIndex = 1
                Case Else
                    cmbPackageUpgradeGroup.clear
                    cmbPackageUpgradeGroup.AddItem ("<None>")
            End Select
        
            If Trim$(RECSET(0)("option_group")) = "" Then
                cmbPackageUpgradeGroup.ListIndex = 0
            End If
        End If
    Else
        ' Disable the Package Upgrade Group for ADD packages
        cmbPackageUpgradeGroup.ListIndex = 0
        cmbPackageUpgradeGroup.enabled = False
    End If
    ' ASD-621 Load Combined flag checkbox
    
    If Trim(Me.Tag) <> "" Then
        If cmbPckg.ItemData(cmbPckg.ListIndex) <> 1 Then ' not a subpackage
            chkCombinedFlag.enabled = True
            txtSQL$ = "select isActive from package_combined_header where package_id = " & Trim(Me.Tag)
            If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                RECSET(4).MoveFirst
                bCombined = RECSET(4)("isActive")
            Else
                bCombined = False
            End If
            chkCombinedFlag.Value = IIf(bCombined, vbChecked, vbUnchecked)
        Else
            chkCombinedFlag.enabled = False
        End If
    End If
   
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    'ctrl-c key for copying
    If Shift = 2 Then  'ctrl key
        If KeyCode = 67 Then   'C character
            Call edtmnu_Click(0)
        End If
    End If
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    gSAVEAS = False
    
    Set Callfrm = Screen.ActiveForm
    Loading = True
    
    fraDetails(1).ZOrder 0
    
    cmbBrandLoad = False
    cmbPckgLoad = False
    cmbMarketLoad = False
    cmbClassificationLoad = False
    cmbProductLineLoad = False
    cmbWebSeasonLoad = False
    cmbUsrLoad = False
    cmbCruiseTypeLoad = False ' APP-4071

    cmbStatus.AddItem "Loading"
    cmbStatus.AddItem "Pending"
    cmbStatus.AddItem "On Sale"
    'cmbStatus.AddItem "Internal Sale Only"
    cmbStatus.AddItem "Closed"
    
    'web status
    For i = 0 To 2
        ChkSale(i) = vbChecked
    Next i
    
    chkEmailForm = vbChecked
    
    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
    btnsel(0).enabled = False
    btnsel(0).Tag = "L"
    btnOpt.enabled = False
    edtmnu(2).enabled = False
    txtHrs.Text = "03"
    txtMins.Text = "00"
    txtSecs.Text = "00"
    
    grdCustomer.Cols = 3
    grdCustomer.ColWidth(0) = 100       'Nothing
    grdCustomer.ColWidth(1) = 1000      'Customer ID
    grdCustomer.ColWidth(2) = 3500      'Customer Name
    Call CLEARGrid(grdCustomer, "ID" & vbTab & "Customer Name")
    grdCustomer.Rows = 1
    
    'Load Customer Markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER MARKET' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerMarket, txtSQL$, 0, vALL)

    'Load Customer Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerType, txtSQL$, 0, vALL)

    'Load Agency Chains
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENCY CHAIN' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgencyChain, txtSQL$, 0, vALL)

    'Load Agency Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgentType, txtSQL$, 0, vALL)

    'Load Agent Sub Types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'AGENT SUB TYPE' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstAgentSubType, txtSQL$, 0, vALL)
    
    lstCustomerMarket.Selected(0) = True
    lstCustomerType.Selected(0) = True
    lstAgencyChain.Selected(0) = True
    lstAgentType.Selected(0) = True
    lstAgentSubType.Selected(0) = True
    
    Call InitForm(Me)
    
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstAgencyChain_Click()
Dim i As Integer
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If lstAgencyChain.ListIndex = 0 Then
        For i = 1 To lstAgencyChain.ListCount - 1
            lstAgencyChain.Selected(i) = False
        Next i
    Else
        lstAgencyChain.Selected(0) = False
    End If
End Sub

Private Sub lstAgentSubType_Click()
Dim i As Integer
        
    'only enable save if changes made
    'If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If lstAgentSubType.ListIndex = 0 Then
        For i = 1 To lstAgentSubType.ListCount - 1
            lstAgentSubType.Selected(i) = False
        Next i
    Else
        lstAgentSubType.Selected(0) = False
    End If
End Sub

Private Sub lstAgentType_Click()
Dim i As Integer
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If lstAgentType.ListIndex = 0 Then
        For i = 1 To lstAgentType.ListCount - 1
            lstAgentType.Selected(i) = False
        Next i
    Else
        lstAgentType.Selected(0) = False
    End If
End Sub

Private Sub lstCustomerMarket_Click()
Dim i As Integer
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If lstCustomerMarket.ListIndex = 0 Then
        For i = 1 To lstCustomerMarket.ListCount - 1
            lstCustomerMarket.Selected(i) = False
        Next i
    Else
        lstCustomerMarket.Selected(0) = False
    End If
End Sub

Private Sub lstCustomerType_Click()
Dim i As Integer
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    If lstCustomerType.ListIndex = 0 Then
        For i = 1 To lstCustomerType.ListCount - 1
            lstCustomerType.Selected(i) = False
        Next i
    Else
        lstCustomerType.Selected(0) = False
    End If
End Sub

Private Sub tabPackage_Click()
    Dim i As Integer
    
    If cmbPckg.ListIndex > -1 Then
        If cmbPckg.ItemData(cmbPckg.ListIndex) = 1 And tabPackage.SelectedItem.Index > 1 Then
            Call MsgBox("Customer filtering is not applicable for sub-packages.", vbOKOnly, GetAppTitle)
            tabPackage.SelectedItem = tabPackage.tabs(1)
            fraDetails(1).ZOrder 0
            Exit Sub
        End If
    End If
    
    If tabPackage.SelectedItem.Index > 2 And grdCustomer.Rows > 1 Then
        Call MsgBox("Customer filtering is not applicable when a specific customer has been selected.", vbOKOnly, GetAppTitle)
        tabPackage.SelectedItem = tabPackage.tabs(2)
        fraDetails(2).ZOrder 0
    ElseIf tabPackage.SelectedItem.Index = 2 And _
                    (lstCustomerMarket.Selected(0) = False Or _
                    lstCustomerType.Selected(0) = False Or _
                    lstAgencyChain.Selected(0) = False Or _
                    lstAgentType.Selected(0) = False Or _
                    lstAgentSubType.Selected(0) = False) Then
        Call MsgBox("A specific customer is not applicable when customer attributes have been selected.", vbOKOnly, GetAppTitle)
        tabPackage.SelectedItem = tabPackage.tabs(1)
        fraDetails(1).ZOrder 0
    Else
        fraDetails(tabPackage.SelectedItem.Index).ZOrder 0
    End If

End Sub

Private Sub txtHrs_Change()
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
        bFlag = True
    End If

End Sub

Private Sub txtHrs_GotFocus()
    'select text on focus
    txtHrs.SelStart = 0
    txtHrs.SelLength = Len(txtHrs)
    edtmnu(0).enabled = True
End Sub

Private Sub txtHrs_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtitem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
        bFlag = True
    End If

End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    edtmnu(0).enabled = True
End Sub
Private Sub txtitem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Select Case Index
    Case 0, 2
        KeyCode = 0
    End Select
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
    Case 0, 2
        KeyAscii = 0
    Case 4
        If Not cv.VerifyIntChar(KeyAscii) Then KeyAscii = 0
    End Select
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
    If Index = 2 Then    'date entered
        txtItem(Index).Text = Format(txtItem(Index).Text, gDateFmt)
    End If
End Sub

Private Sub txtMins_Change()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
        bFlag = True
    End If
End Sub

Private Sub txtMins_GotFocus()
    'select text on focus
    txtMins.SelStart = 0
    txtMins.SelLength = Len(txtMins)
    edtmnu(0).enabled = True

End Sub

Private Sub txtMins_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtSecs_Change()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
        bFlag = True
    End If
End Sub

Private Sub txtSecs_GotFocus()
 'select text on focus
    txtSecs.SelStart = 0
    txtSecs.SelLength = Len(txtSecs)
    edtmnu(0).enabled = True

End Sub

Private Sub txtSecs_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
    End If
End Sub

Private Sub txtWebOrder_KeyPress(KeyAscii As Integer)
    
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

Private Sub CheckGLClassification()

'    If cmbBrand.ListIndex > -1 And cmbPckg.ListIndex > -1 And cmbMarket.ListIndex > -1 And cmbClassification.ListIndex > -1 Then
'        ' Does the combination exist
'        txtSQL$ = "SELECT Products, description FROM dbo.GLCodeClassification (nolock) WHERE brand = " & cmbBrand.ItemData(cmbBrand.ListIndex)
'        txtSQL$ = txtSQL$ & " and Packagetype = " & cmbPckg.ItemData(cmbPckg.ListIndex)
'        txtSQL$ = txtSQL$ & " and TourMarket = " & cmbMarket.ItemData(cmbMarket.ListIndex)
'        txtSQL$ = txtSQL$ & " and TourClass = " & cmbClassification.ItemData(cmbClassification.ListIndex)
'        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'            txtGLCode.Text = RECSET(0)("Products")
'            txtGLDescription = RECSET(0)("Description")
'        Else
'            txtGLCode.Text = ""
'            txtGLDescription = ""
'        End If
'    End If
    
    ' App-1773 Package Header displaying SAGE Description in the Odyssey Prod Cat box
    ' If new code added during the day it will not appear in dbo.GLCodeClassification until the overnight job has run, it now calls
    ' Ian's table directly via the function below to get the description from the Odyddey warehouse
    ' Get the code from Odyssey
    If cmbBrand.ListIndex > -1 And cmbPckg.ListIndex > -1 And cmbMarket.ListIndex > -1 And cmbClassification.ListIndex > -1 Then
        ' Does the combination exist
        txtSQL$ = "SELECT Products FROM dbo.GLCodeClassification (nolock) WHERE brand = " & cmbBrand.ItemData(cmbBrand.ListIndex)
        txtSQL$ = txtSQL$ & " and Packagetype = " & cmbPckg.ItemData(cmbPckg.ListIndex)
        txtSQL$ = txtSQL$ & " and TourMarket = " & cmbMarket.ItemData(cmbMarket.ListIndex)
        txtSQL$ = txtSQL$ & " and TourClass = " & cmbClassification.ItemData(cmbClassification.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtGLCode.Text = RECSET(0)("Products")
        Else
            txtGLCode.Text = ""
        End If
    ' Now get the description regardless of weather it has been added to Odyssey yet.
        ' Does the combination exist
        ' KT 1/6/15 APP-2695 - Fix up Category on Crew Package
        txtSQL$ = "SELECT ProdName FROM dbo.productGroupingsUserDefined where brand_id = " & cmbBrand.ItemData(cmbBrand.ListIndex) & "and pckg_type = " & cmbPckg.ItemData(cmbPckg.ListIndex)
        txtSQL$ = txtSQL$ & " and tour_market_id = " & cmbMarket.ItemData(cmbMarket.ListIndex) & " and tour_classification_id = " & cmbClassification.ItemData(cmbClassification.ListIndex)
        
        'txtSQL$ = "SELECT ProdName FROM dbo.udf_getProdGroups (1, " & cmbBrand.ItemData(cmbBrand.ListIndex) & ", " & cmbPckg.ItemData(cmbPckg.ListIndex)
        'txtSQL$ = txtSQL$ & ", " & cmbMarket.ItemData(cmbMarket.ListIndex) & ", " & cmbClassification.ItemData(cmbClassification.ListIndex) & ")"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtGLDescription = RECSET(0)("prodname")
        Else
            txtGLDescription = ""
        End If
    End If

End Sub
