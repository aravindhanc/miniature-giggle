VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAddLay1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Package Item"
   ClientHeight    =   6720
   ClientLeft      =   4680
   ClientTop       =   1905
   ClientWidth     =   6075
   ForeColor       =   &H80000008&
   Icon            =   "ADDLAY1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6720
   ScaleWidth      =   6075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "1"
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   6075
      TabIndex        =   69
      Top             =   6105
      Width           =   6075
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   67
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   5295
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   5415
      Begin VB.Frame Frame6 
         BorderStyle     =   0  'None
         Caption         =   "Frame6"
         Height          =   1095
         Left            =   360
         TabIndex        =   73
         Top             =   120
         Width           =   2415
         Begin VB.OptionButton optDay 
            Caption         =   "Post-Accommodation"
            Height          =   195
            Index           =   2
            Left            =   0
            TabIndex        =   4
            Top             =   700
            Width           =   1815
         End
         Begin VB.OptionButton optDay 
            Caption         =   "Pre-Accommodation"
            Height          =   195
            Index           =   1
            Left            =   0
            TabIndex        =   3
            Top             =   440
            Width           =   1815
         End
         Begin VB.OptionButton optDay 
            Caption         =   "Day of Service"
            Height          =   195
            Index           =   0
            Left            =   0
            TabIndex        =   1
            Top             =   120
            Value           =   -1  'True
            Width           =   1455
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   0
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   2
            Tag             =   "start_date"
            Text            =   "1"
            Top             =   120
            Width           =   465
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "# Da&ys/Nights:"
         Height          =   855
         Left            =   3000
         TabIndex        =   5
         Top             =   120
         Width           =   2175
         Begin VB.OptionButton optNoDays 
            Caption         =   "Variable"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   7
            Top             =   480
            Width           =   975
         End
         Begin VB.OptionButton optNoDays 
            Caption         =   "Fixed"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   6
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Index           =   2
            Left            =   1440
            MaxLength       =   10
            TabIndex        =   8
            Text            =   "1"
            Top             =   240
            Width           =   465
         End
      End
      Begin VB.ComboBox cmbType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   101
         Top             =   1920
         Width           =   2835
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   1560
         MaxLength       =   2
         TabIndex        =   97
         Tag             =   "start_time"
         Text            =   "12"
         Top             =   1560
         Width           =   345
      End
      Begin VB.CheckBox chkEx 
         Alignment       =   1  'Right Justify
         Caption         =   "Exte&nd Service Date"
         Height          =   255
         Left            =   3000
         TabIndex        =   100
         Top             =   1560
         Width           =   1815
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   15
         Left            =   2040
         MaxLength       =   2
         TabIndex        =   98
         Tag             =   "start_time"
         Text            =   "00"
         Top             =   1560
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   16
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   99
         Tag             =   "start_time"
         Text            =   "00"
         Top             =   1560
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Height          =   285
         Index           =   17
         Left            =   1560
         TabIndex        =   96
         Text            =   "0"
         Top             =   1200
         Width           =   465
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "&Modify"
         Height          =   255
         Index           =   2
         Left            =   3360
         TabIndex        =   14
         Top             =   4920
         Width           =   735
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "&Delete"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   13
         Top             =   4920
         Width           =   735
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "Add"
         Height          =   255
         Index           =   0
         Left            =   1440
         TabIndex        =   12
         Top             =   4920
         Width           =   735
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Entire Range"
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   9
         Top             =   2880
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optDate 
         Caption         =   "Date Range"
         Height          =   255
         Index           =   1
         Left            =   3240
         TabIndex        =   10
         Top             =   2880
         Width           =   1335
      End
      Begin MSFlexGridLib.MSFlexGrid grdDate 
         Height          =   1755
         Left            =   120
         TabIndex        =   11
         Top             =   3120
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   3096
         _Version        =   393216
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Item &Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   600
         TabIndex        =   107
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "T&ime of Service:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   106
         Tag             =   "1"
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label lblType 
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   120
         TabIndex        =   105
         Top             =   2280
         Width           =   5295
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   1920
         TabIndex        =   104
         Tag             =   "1"
         Top             =   1560
         Width           =   135
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   ":"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2400
         TabIndex        =   103
         Tag             =   "1"
         Top             =   1560
         Width           =   135
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "UTC Offset:"
         Height          =   255
         Left            =   0
         TabIndex        =   102
         Top             =   1200
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   5295
      Index           =   1
      Left            =   240
      TabIndex        =   15
      Top             =   480
      Width           =   5415
      Begin VB.Frame Frame9 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   3
         Left            =   480
         TabIndex        =   120
         Top             =   3240
         Width           =   4455
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   1335
            Index           =   20
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   121
            Tag             =   "comments"
            Top             =   240
            Width           =   4215
         End
      End
      Begin VB.Frame Frame9 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   2
         Left            =   480
         TabIndex        =   118
         Top             =   3240
         Width           =   4455
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   1335
            Index           =   19
            Left            =   120
            MaxLength       =   60
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   119
            Tag             =   "comments"
            Top             =   240
            Width           =   4215
         End
      End
      Begin VB.Frame Frame9 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   0
         Left            =   480
         TabIndex        =   114
         Top             =   3240
         Width           =   4455
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   1335
            Index           =   1
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   115
            Tag             =   "comments"
            Top             =   240
            Width           =   4215
         End
      End
      Begin VB.ComboBox cmbCity 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         TabIndex        =   111
         Text            =   "cmbCity"
         Top             =   2280
         Width           =   3195
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   1080
         Width           =   255
      End
      Begin VB.TextBox txtSup 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1080
         TabIndex        =   22
         Top             =   1080
         Width           =   3135
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   720
         Width           =   255
      End
      Begin VB.TextBox txtContract 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1080
         TabIndex        =   19
         Top             =   720
         Width           =   3135
      End
      Begin VB.ComboBox cmb2 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Tag             =   "city_id"
         Top             =   1850
         Width           =   3180
      End
      Begin VB.ComboBox cmb1 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Tag             =   "city_id"
         Top             =   1440
         Width           =   3195
      End
      Begin VB.ComboBox cmb 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Tag             =   "city_id"
         Top             =   225
         Width           =   3195
      End
      Begin VB.Frame Frame9 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   1
         Left            =   480
         TabIndex        =   116
         Top             =   3240
         Width           =   4455
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   1335
            Index           =   9
            Left            =   120
            MaxLength       =   110
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   117
            Tag             =   "comments"
            Top             =   240
            Width           =   4215
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   2415
         Left            =   240
         TabIndex        =   113
         Top             =   2730
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   4260
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Invoice"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Voucher"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Address"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Resource Desc."
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Contract:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   18
         Top             =   720
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   50
         Left            =   480
         TabIndex        =   112
         Top             =   2310
         Width           =   495
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   24
         Left            =   4680
         TabIndex        =   71
         Top             =   720
         Width           =   615
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   25
         Left            =   4680
         TabIndex        =   70
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Service:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   16
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Category 1:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   24
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Category 2:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   26
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Supplier:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   21
         Top             =   1080
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   5175
      Index           =   2
      Left            =   240
      TabIndex        =   28
      Top             =   480
      Width           =   5535
      Begin VB.Frame Frame10 
         Caption         =   "Itinerary"
         Height          =   1095
         Left            =   240
         TabIndex        =   122
         Top             =   2880
         Width           =   5055
         Begin VB.OptionButton optItin 
            Caption         =   "Code"
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   49
            Top             =   790
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton optItin 
            Caption         =   "PU-"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   48
            Top             =   500
            Width           =   735
         End
         Begin VB.OptionButton optItin 
            Caption         =   "PICKUP"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   47
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox txtItin 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1080
            MaxLength       =   25
            TabIndex        =   50
            Top             =   435
            Width           =   3495
         End
         Begin VB.CommandButton cmdItinerary 
            Caption         =   "Add/Chg"
            Height          =   255
            Index           =   0
            Left            =   1080
            TabIndex        =   51
            Top             =   760
            Width           =   855
         End
         Begin VB.CommandButton cmdItinerary 
            Caption         =   "Clear"
            Height          =   255
            Index           =   1
            Left            =   2760
            TabIndex        =   52
            Top             =   760
            Width           =   735
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "P&rint Voucher"
         Height          =   615
         Left            =   240
         TabIndex        =   57
         Top             =   4440
         Width           =   5055
         Begin VB.OptionButton optvch 
            Caption         =   "Tour"
            Height          =   255
            Index           =   2
            Left            =   3720
            TabIndex        =   60
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optvch 
            Caption         =   "Customer"
            Height          =   255
            Index           =   1
            Left            =   2040
            TabIndex        =   59
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optvch 
            Caption         =   "None"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   58
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Allotment"
         Height          =   1695
         Left            =   240
         TabIndex        =   29
         Top             =   0
         Width           =   5055
         Begin VB.ComboBox cmbDept 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   1320
            Width           =   3135
         End
         Begin VB.ComboBox cmbOffice 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   960
            Width           =   3135
         End
         Begin VB.OptionButton optAllot 
            Caption         =   "Allot."
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   32
            Top             =   720
            Width           =   735
         End
         Begin VB.OptionButton optAllot 
            Caption         =   "On Request"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   31
            Top             =   480
            Width           =   1215
         End
         Begin VB.OptionButton optAllot 
            Caption         =   "Freesale"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   30
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   6
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   33
            Text            =   "FREESALE"
            Top             =   450
            Width           =   3255
         End
         Begin VB.Label lbl 
            Caption         =   "Department:"
            Height          =   255
            Index           =   18
            Left            =   120
            TabIndex        =   75
            Top             =   1380
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Operating Office:"
            Height          =   255
            Index           =   28
            Left            =   120
            TabIndex        =   74
            Top             =   1020
            Width           =   1215
         End
      End
      Begin VB.Frame Frame5 
         Height          =   1215
         Left            =   240
         TabIndex        =   36
         Top             =   1680
         Width           =   5055
         Begin VB.CheckBox chkPckgComm 
            Caption         =   "Use Package Commission"
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   840
            Width           =   2175
         End
         Begin VB.CheckBox chkPrice 
            Caption         =   "Include in Package Price"
            Height          =   255
            Left            =   2640
            TabIndex        =   46
            Top             =   840
            Value           =   1  'Checked
            Width           =   2175
         End
         Begin VB.ComboBox cmbCurr 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   120
            Width           =   3135
         End
         Begin VB.TextBox txtItem 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   5
            Left            =   3060
            TabIndex        =   42
            Text            =   "0.00"
            Top             =   480
            Width           =   735
         End
         Begin VB.TextBox txtItem 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   3
            Left            =   920
            TabIndex        =   40
            Text            =   "0.00"
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtItem 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   14
            Left            =   4360
            TabIndex        =   44
            Text            =   "0.00"
            Top             =   480
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "&Non-Comm:"
            ForeColor       =   &H80000008&
            Height          =   195
            Index           =   10
            Left            =   2140
            TabIndex        =   41
            Tag             =   "1"
            Top             =   525
            Width           =   825
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Est. Cost:"
            ForeColor       =   &H80000008&
            Height          =   195
            Index           =   7
            Left            =   150
            TabIndex        =   39
            Tag             =   "1"
            Top             =   525
            Width           =   675
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "GST:"
            ForeColor       =   &H80000008&
            Height          =   195
            Index           =   22
            Left            =   3880
            TabIndex        =   43
            Tag             =   "1"
            Top             =   525
            Width           =   375
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Currency Code:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   23
            Left            =   240
            TabIndex        =   37
            Tag             =   "1"
            Top             =   180
            Width           =   1095
         End
      End
      Begin VB.CheckBox chkInv 
         Caption         =   "&Print on Invoice"
         Height          =   255
         Left            =   1560
         TabIndex        =   55
         Top             =   4095
         Width           =   1455
      End
      Begin VB.CheckBox chkConsolidate 
         Caption         =   "Consolidate &Multiple Values"
         Height          =   255
         Left            =   3120
         TabIndex        =   56
         Top             =   4095
         Width           =   2295
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   7
         Left            =   960
         MaxLength       =   10
         TabIndex        =   54
         Text            =   "0"
         Top             =   4080
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Div. Pax:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   20
         Left            =   120
         TabIndex        =   53
         Tag             =   "1"
         Top             =   4095
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   5295
      Index           =   3
      Left            =   240
      TabIndex        =   61
      Top             =   480
      Width           =   5535
      Begin VB.Frame Frame4 
         Caption         =   "Optional:"
         Height          =   1575
         Left            =   240
         TabIndex        =   63
         Top             =   3360
         Width           =   5055
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   18
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   109
            Tag             =   "start_date"
            Text            =   "0"
            Top             =   1080
            Width           =   585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   8
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   88
            Tag             =   "start_date"
            Text            =   "0"
            Top             =   720
            Width           =   585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   11
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   86
            Tag             =   "start_date"
            Text            =   "0"
            Top             =   360
            Width           =   585
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   735
            Index           =   12
            Left            =   1920
            MaxLength       =   100
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   90
            Tag             =   "comments"
            Top             =   600
            Width           =   2895
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Depend #:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   31
            Left            =   120
            TabIndex        =   108
            Tag             =   "1"
            Top             =   1080
            Width           =   855
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Optional Text:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   6
            Left            =   1920
            TabIndex        =   66
            Tag             =   "1"
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Link #:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   16
            Left            =   360
            TabIndex        =   64
            Tag             =   "1"
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Caption         =   "Group #:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   19
            Left            =   240
            TabIndex        =   65
            Tag             =   "1"
            Top             =   375
            Width           =   735
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Air:"
         Height          =   3015
         Left            =   240
         TabIndex        =   62
         Top             =   120
         Width           =   5055
         Begin VB.ComboBox cmbAirDept 
            Height          =   315
            Left            =   2040
            TabIndex        =   84
            Text            =   "cmbAirDept"
            Top             =   2400
            Width           =   2775
         End
         Begin VB.ComboBox cmbAirOffice 
            Height          =   315
            Left            =   2040
            TabIndex        =   83
            Text            =   "cmbAirOffice"
            Top             =   1800
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   10
            Left            =   360
            MaxLength       =   10
            TabIndex        =   81
            Tag             =   "start_date"
            Text            =   "0"
            Top             =   2400
            Width           =   615
         End
         Begin VB.ComboBox cmbAir 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   80
            Tag             =   "city_id"
            Top             =   1800
            Width           =   1335
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   13
            Left            =   360
            MaxLength       =   10
            TabIndex        =   78
            Tag             =   "start_date"
            Top             =   600
            Width           =   1305
         End
         Begin VB.ComboBox cmbAirport 
            Height          =   315
            Index           =   0
            Left            =   2040
            TabIndex        =   76
            Text            =   "cmbAirport"
            Top             =   600
            Width           =   2775
         End
         Begin VB.ComboBox cmbAirport 
            Height          =   315
            Index           =   1
            Left            =   2040
            TabIndex        =   77
            Text            =   "cmbAirport"
            Top             =   1200
            Width           =   2775
         End
         Begin VB.TextBox txtFlight 
            Height          =   285
            Left            =   360
            TabIndex        =   79
            Text            =   "0"
            Top             =   1200
            Width           =   615
         End
         Begin VB.TextBox txtClass 
            Height          =   285
            Left            =   1200
            TabIndex        =   82
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Link #:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   32
            Left            =   360
            TabIndex        =   110
            Tag             =   "1"
            Top             =   2160
            Width           =   1095
         End
         Begin VB.Label lbl 
            Caption         =   "Department:"
            Height          =   255
            Index           =   30
            Left            =   2040
            TabIndex        =   95
            Top             =   2160
            Width           =   1095
         End
         Begin VB.Label lbl 
            Caption         =   "Office:"
            Height          =   255
            Index           =   29
            Left            =   2040
            TabIndex        =   94
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Type:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   15
            Left            =   360
            TabIndex        =   93
            Tag             =   "1"
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Flight #:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   14
            Left            =   360
            TabIndex        =   92
            Tag             =   "1"
            Top             =   960
            Width           =   615
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Class:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   13
            Left            =   1200
            TabIndex        =   91
            Tag             =   "1"
            Top             =   960
            Width           =   495
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Contract:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   21
            Left            =   360
            TabIndex        =   89
            Tag             =   "1"
            Top             =   360
            Width           =   735
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Departure:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   26
            Left            =   2040
            TabIndex        =   87
            Tag             =   "1"
            Top             =   360
            Width           =   735
         End
         Begin VB.Label lbl 
            Appearance      =   0  'Flat
            Caption         =   "Destination:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   27
            Left            =   2040
            TabIndex        =   85
            Tag             =   "1"
            Top             =   960
            Width           =   975
         End
      End
   End
   Begin MSComctlLib.TabStrip TabStrip 
      Height          =   5775
      Left            =   120
      TabIndex        =   72
      Top             =   120
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   10186
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   4
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Layout"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Ser&vice"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "&Allotment"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Air/&Optional"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmAddLay1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
' KT-mod BI-265   2017-09-04   Add Pax Days column to Package View area
Dim Loading As Integer
Const vOwn As String = "[On Own]"
Dim Com_Flag As Integer
Dim Callfrm As Form
Dim cmb2Selected As Boolean

Private Sub loadAir(ByVal Index As Integer)
Dim txtSQL$
Dim txtAirPort As String

    If cmbAirport(Index).ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbAirport(Index).Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT airport_id, rtrim(name) + ' - ' + rtrim(air_code) as orig_air FROM airport WHERE air_code like '%" & Trim$(FixQuote(cmbAirport(Index).Text)) & "%' OR name like '%" & Trim$(FixQuote(cmbAirport(Index).Text)) & "%' ORDER BY rtrim(name) + ' - ' + rtrim(air_code)"
    Call LoadBox(cmbAirport(Index), txtSQL$, 0)

End Sub

Private Sub LoadComments()
Dim txtSQL$
Dim txtSQL2$
Dim selectCols
Dim updateComments As Boolean
Dim updateAllotmentCode As Boolean
Dim updateItineraryCode As Boolean
Dim itin_code As String

    If Loading Then Exit Sub
    If Com_Flag = False Then Exit Sub
    If cmb.Tag = 9 Then Exit Sub
    If btnOpt(0).Tag <= 0 Then Exit Sub
    
    updateComments = True
    updateAllotmentCode = True
    updateItineraryCode = True
    
    selectCols = ""
    
    'Update Invoice/Voucher comments
    If gMODIFY = True Then
        If MsgBox("Would you like the invoice & voucher comments updated?", vbYesNo, "Updating Comments") = vbNo Then updateComments = False
        If updateComments Then
            selectCols = "cd.comments, cd.comments2, "
        End If
    Else
        selectCols = "cd.comments, cd.comments2, "
    End If
    
    'Update Allotment Code
    If gMODIFY = True Then
        If MsgBox("Would you like the allotment code updated?", vbYesNo, "Updating Allotment Code") = vbNo Then updateAllotmentCode = False
        If updateAllotmentCode Then
            selectCols = selectCols & "cdp.pool_code, "
        End If
    Else
        selectCols = selectCols & "cdp.pool_code, "
    End If
    
    'Update Itinerary Code
    If MsgBox("Would you like the itinerary code updated?", vbYesNo, "Updating Itinerary Code") = vbNo Then updateItineraryCode = False
    If updateItineraryCode Then
        selectCols = selectCols & "cdi.itinerary_id, "
    End If
    
    If Not optvch(2).Value Then
        selectCols = selectCols & "cd.voucher, "
    End If

    If Not Len(selectCols) > 0 Then Exit Sub

    selectCols = Left(selectCols, Len(selectCols) - 2)
    
    'ph 29.04.2005 Select record with start date closest to Package start date if possible,
    'else select latest start date.
    txtSQL$ = "SELECT DISTINCT max(cd.start_date), min(abs(datediff(dd, cd.start_date, pp.start_date))), " & selectCols
    txtSQL$ = txtSQL$ & " FROM contract_detail As cd "
    txtSQL$ = txtSQL$ & " LEFT JOIN package_price As pp on pp.package_id = " & frmAddLay1.Tag & " AND pp.price_config_id = 0"
    txtSQL$ = txtSQL$ & " LEFT JOIN (select top 1 contract_id, itinerary_id from contract_detail_itinerary where contract_id = " & btnOpt(0).Tag & " order by detail_day desc, start_date desc) as cdi on cd.contract_id = cdi.contract_id"
    
    'Retrieve the latest allotment code setup in the contract
    txtSQL2$ = " LEFT JOIN (select top 1 contract_id, pool_code from contract_detail where contract_id = " & btnOpt(0).Tag & " AND supplier_id = " & txtSup.Tag
    If cmb1.ListIndex >= 0 Then
        If cmb1.ItemData(cmb1.ListIndex) > 0 Then
            txtSQL2$ = txtSQL2$ & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        End If
    End If
    If cmb2.ListIndex >= 0 Then
        If cmb2.ItemData(cmb2.ListIndex) > 0 Then
            txtSQL2$ = txtSQL2$ & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex)
        End If
    End If
    txtSQL2$ = txtSQL2$ & " order by start_date desc) as cdp on cd.contract_id = cdp.contract_id"
    
    txtSQL$ = txtSQL$ & txtSQL2$
    
    txtSQL$ = txtSQL$ & " WHERE cd.contract_id = " & btnOpt(0).Tag & " AND cd.supplier_id = " & txtSup.Tag
    If cmb1.ListIndex >= 0 Then
        If cmb1.ItemData(cmb1.ListIndex) > 0 Then
            txtSQL$ = txtSQL$ & " AND cd.room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        End If
    End If
    If cmb2.ListIndex >= 0 Then
        If cmb2.ItemData(cmb2.ListIndex) > 0 Then
            txtSQL$ = txtSQL$ & " AND cd.code1 = " & cmb2.ItemData(cmb2.ListIndex)
        End If
    End If
    txtSQL$ = txtSQL$ & " GROUP BY " & selectCols
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If updateComments Then
            If Len(Trim$(Format(RECSET(0)("comments")))) > 0 Then
                txtItem(1).Text = RECSET(0)("comments")
            Else
                txtItem(1).Text = ""
            End If
            If Len(Trim$(Format(RECSET(0)("comments2")))) > 0 Then
                txtItem(9).Text = Trim$(RECSET(0)("comments2"))
            Else
                txtItem(9).Text = ""
            End If
        End If
        If updateAllotmentCode Then
            If RECSET(0)("pool_code") = "FREESALE" Then
                optAllot(0).Value = True
            ElseIf RECSET(0)("pool_code") = "ONREQUEST" Then
                optAllot(1).Value = True
            Else
                optAllot(2).Value = True
            End If
            If Len(Trim$(RECSET(0)("pool_code"))) > 0 Then
                txtItem(6).Text = RECSET(0)("pool_code")
            Else
                txtItem(6).Text = ""
            End If
        End If
        If Not optvch(2).Value Then
            If RECSET(0)("voucher") = "1" Then
                optvch(1).Value = True
            Else
                optvch(0).Value = True
            End If
        End If
        If updateItineraryCode Then
            If IsNull(RECSET(0)("itinerary_id")) Then
                txtItin.Text = ""
            Else
                txtItin.Text = Trim(RECSET(0)("itinerary_id"))
            End If
        End If
    End If

End Sub

Private Sub btnAdm_Click(Index As Integer)
Dim txtSQL$
Dim j&
Dim sBusinessRulesInvalid   As String

    Select Case Index
    Case 0:     'Save
    
        ' Validate if they changes the layout item that is set to the Package Upgrade Group
        bClearPackageUpgradeGroup = False
        If iCurrentUpgradeOptionGroup <> 0 Then
            If iInitialOptionGroup = iCurrentUpgradeOptionGroup Then ' The option group was set to the Package Upgrade group initial, has it changed?
                If iInitialOptionGroup <> CInt(txtItem(11).Text) Then ' The original option group was set to the Package Upgrade Group
                    If CInt(txtItem(11).Text) = 0 Then
                        If MsgBox("This item is the Package Upgrade Group, zero is not a valid value" & vbCrLf & "Do you want to remove the Package Upgrade Group?", vbYesNo, "Change Layout Item") = vbNo Then
                            iNewPackageUpgradeGroup = iInitialOptionGroup ' Keep the original Package Upgrade Group
                        Else
                            iNewPackageUpgradeGroup = 0
                            bClearPackageUpgradeGroup = True
                        End If
                    Else
                        If MsgBox("Do you wish to change the Package Upgrade Group from G" & iCurrentUpgradeOptionGroup & " To G" & CInt(txtItem(11).Text) & "?", vbYesNo, "Change Layout Item") = vbNo Then
                            bClearPackageUpgradeGroup = True
                            iNewPackageUpgradeGroup = 0
                        Else
                            iNewPackageUpgradeGroup = CInt(txtItem(11).Text)
                            bClearPackageUpgradeGroup = True
                        End If
                    End If
                Else
                    iNewPackageUpgradeGroup = CInt(txtItem(11).Text)
                    bClearPackageUpgradeGroup = True
                End If
            Else
                'iNewPackageUpgradeGroup = iCurrentUpgradeOptionGroup
            End If
        End If
        
          
        If Val(btnOpt(0).Tag) <= 0 And Val(txtSup.Tag) <= 0 Then
            If cmb.Tag = 0 Then
                Call MsgBox("A Package must be assigned before you can save.", vbExclamation, GetAppTitle)
            Else
                Call MsgBox("A Contract or Supplier must be assigned before you can save.", vbExclamation, GetAppTitle)
            End If
            Exit Sub
        End If
        
        If IsNumeric(txtItem(15).Text) And IsNumeric(txtItem(16).Text) And IsNumeric(txtItem(4).Text) Then
            If Val(txtItem(15).Text) >= 60 Or Val(txtItem(16).Text) >= 60 Or Val(txtItem(4).Text) > 23 Then
                Call MsgBox("Enter a Valid Time Before Saving.", vbExclamation, GetAppTitle)
                Frame1(0).ZOrder 0
                Exit Sub
            End If
        Else
            Call MsgBox("Enter a Valid Time Before Saving.", vbExclamation, GetAppTitle)
            Frame1(0).ZOrder 0
            Exit Sub
        End If
        
        If Len(Trim$(txtItem(6).Text)) <= 0 Then
            Call MsgBox("An Allotment Code Must Be Entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If btnOpt(0).Tag = 0 Then
            If Not IsNumeric(txtItem(3).Text) Then
                Call MsgBox("Enter a Valid Cost before Saving ?", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Not IsNumeric(txtItem(5).Text) Then
                Call MsgBox("Enter a Valid Non-Commission Cost before Saving ?", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If cmb.Tag = 9 Then
            If cmbAirport(0).ItemData(cmbAirport(0).ListIndex) = cmbAirport(1).ItemData(cmbAirport(1).ListIndex) Then
                Call MsgBox("The same airports can not be both the departure and destination.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Len(Trim$(txtClass.Text)) <= 0 Then
                Call MsgBox("A Class must be assigned.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If cmb.Tag = 0 Then
            If cmbType.Tag <> "R" And cmbType.Tag = "D" And cmbType.Tag = "O" Then
                Call MsgBox("Package Types must be either Required, Default Optional, or Optional.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If (cmbType.Tag = "D" Or cmbType.Tag = "O") And Val(txtItem(11).Text) <= 0 Then
            'If MsgBox("Optional Items must have a Link Group #.  Would you like to assign a Group #?", vbYesNo, GetAppTitle) = vbYes Then
            MsgBox "Optional Items must have a Group #.", vbOK, GetAppTitle
            Frame1(3).ZOrder 0
            Exit Sub
            'End If
        End If
        'If Val(txtItem(3).Text) > 0 Then   'Tag as invoice if est_cost > 0
            'chkInv.Value = 1
        'End If
        
        If Len(Trim$(txtItem(18).Text)) <= 0 Then
            txtItem(18).Text = 0
        Else
            If Not IsNumeric(txtItem(18).Text) Then
                Call MsgBox("Depend # must be numeric.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If cmbCity.enabled = True And cmbCity.ListIndex < 0 Then
            Call MsgBox("Please select a city.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If cmb.ItemData(cmb.ListIndex) <> 0 Then
            If cmbOffice.ListIndex < 0 Then
                Call MsgBox("An Office must be selected.", vbExclamation, GetAppTitle)
                Exit Sub
            ElseIf cmbOffice.ItemData(cmbOffice.ListIndex) < 1 Then
                Call MsgBox("An Office must be selected.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            If cmbDept.ListIndex < 0 Then
                Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
                Exit Sub
            ElseIf cmbDept.ItemData(cmbDept.ListIndex) < 1 Then
                Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        'ph mod1281 24.05.2005 Only allow layout items for days which exist in package.
        If optDay(0).Value = True Then
            If Len(Trim$(txtItem(0).Text)) <= 0 Then
                Call MsgBox("Please enter a valid day for the layout item", vbExclamation, GetAppTitle)
                Exit Sub
            ElseIf Trim$(txtItem(0).Text) < 0 Then
                Call MsgBox("Please enter a valid day for the layout item", vbExclamation, GetAppTitle)
                Exit Sub
            ElseIf CInt(Trim$(txtItem(0).Text)) > Trim$(Callfrm.grdPckg.TextMatrix(Callfrm.grdPckg.row, 5)) Then
                Call MsgBox("Please enter a valid day for the layout item", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If optItin(1).Value = True And Trim(txtItin.Text) = "" Then
            Call MsgBox("Please enter an itinerary code for the pickup.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
              
        gCHANGEPACKAGE = True
        
        Me.Hide
        
    Case 2:     'Cancel
        Unload Me
        
    End Select

End Sub

Private Sub btnopt_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim pckg_name As String

    Select Case Index
    Case 0:     'Find Supplier Contract
        If cmb.ListIndex = 0 Then   'if subpackage
            LoadVBForm frmAddSubPckg
            gCHANGEITEM = False
            frmAddSubPckg.Show vbModal
            If gCHANGEITEM Then
                btnOpt(0).Tag = frmAddSubPckg.lstPckg.ItemData(frmAddSubPckg.lstPckg.ListIndex)
                txtContract.Text = Trim$(frmAddSubPckg.lstPckg.Text)
                txtSup.Text = "{None}"
                txtSup.Tag = 0
                frmAddLay1.lbl(24).Caption = frmAddSubPckg.lstPckg.ItemData(frmAddSubPckg.lstPckg.ListIndex)
                Unload frmAddSubPckg
                Set frmAddSubPckg = Nothing
                txtSQL$ = "SELECT no_days FROM package_header WHERE package_id = " & btnOpt(0).Tag
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtItem(2).Text = RECSET(0)("no_days")
                    txtItem(2).enabled = False
                End If
                ' Set the current supplier type
                txtSQL$ = "SELECT Supplier_type from Package_Detail_supplier where Package_Id = " & btnOpt(0).Tag
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    iSupplierType = RECSET(0)("Supplier_Type")
                End If
                Frame5.enabled = False
                cmbCurr.enabled = False
                btnAdm(0).enabled = True
            End If
        Else    'if not subpackage
            LoadVBForm frmAddLay2
            gCHANGEITEM = False
            Call ChooseItem(frmAddLay2.cmbType, cmb.ItemData(cmb.ListIndex))
            frmAddLay2.Tag = "1"
            frmAddLay2.Show vbModal
            If gCHANGEITEM Then
                If CLng(frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)) > 0 Then
                    btnOpt(0).Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
                    lbl(24).Caption = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
                    txtContract.Text = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.row, 2)
                    
                    txtSup.Text = Trim$(frmAddLay2.lstSup.List(frmAddLay2.lstSup.ListIndex))
                    txtSup.Tag = frmAddLay2.lstSup.ItemData(frmAddLay2.lstSup.ListIndex)
                    lbl(25).Caption = Trim$(frmAddLay2.lstSup.ItemData(frmAddLay2.lstSup.ListIndex))
                Else
                    btnOpt(0).Tag = "0"
                    lbl(24).Caption = ""
                    txtContract.Text = ""
                    
                    txtSup.Text = ""
                    txtSup.Tag = "0"
                    lbl(25).Caption = ""
                End If
                txtSQL$ = "SELECT DISTINCT contract.city_id, city_name FROM contract, city WHERE contract.city_id = city.city_id AND contract_id = " & frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
                Call LoadBox(cmbCity, txtSQL, 0)
                If cmbCity.ListCount <= 0 Then
                    txtSQL$ = "SELECT DISTINCT supplier.city_id, city_name FROM supplier, city WHERE supplier.city_id = city.city_id AND supplier_id = " & txtSup.Tag
                    Call LoadBox(cmbCity, txtSQL, 0)
                End If

                txtSQL$ = "SELECT DISTINCT supplier_code, currency_code,office_id, department_id FROM contract WHERE contract_id = " & frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.row)
                If ATTEMPT(5, QUERY, txtSQL$, True) > 0 Then
                    cmb.Tag = RECSET(5)("supplier_code")
                    Call ChooseItem(cmb, Val(cmb.Tag))
                    Call ChooseText_wDash(cmbCurr, RECSET(5)("currency_code"))
                    If RECSET(5)("supplier_code") = 9 Then  'kc if air contract
                        Call ChooseItem(cmbAirOffice, RECSET(5)("office_id"))
                        cmbDept.clear
                        txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbAirOffice.ItemData(cmbAirOffice.ListIndex) & " ORDER BY department"    'kc mod 142
                        Call LoadBox_wText(frmAddLay1.cmbAirDept, txtSQL$, 0, "[None]")    'kc mod 142
                        Call ChooseItem(cmbAirDept, RECSET(5)("dept_id"))
                    Else
                        Call ChooseItem(cmbOffice, RECSET(5)("office_id"))
                        txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"    'kc mod 142
                        Call LoadBox_wText(frmAddLay1.cmbDept, txtSQL$, 0, "[None]")    'kc mod 142
                        Call ChooseItem(cmbDept, RECSET(5)("department_id"))
                    End If
                End If
                RECSET(5).Close 'KC MODIFY TO RECSET(5) I LINE WITH ABOVE CHANGES
                Com_Flag = False
                Loading = True
                Call cmb_Click
                Loading = False
                Com_Flag = True
                cmb2Selected = False
                Call LoadComments
                Com_Flag = True
            
                cmb.enabled = False
                btnOpt(1).enabled = False
                txtItem(3).Text = "From Contract"
                txtItem(3).enabled = False
                cmbCurr.enabled = False
                
                btnAdm(0).enabled = True
                
                Unload frmAddLay2
                Set frmAddLay2 = Nothing
            End If
        End If
        
    Case 1:     'Supplier
        LoadVBForm frmFindRefSel
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        gCHANGEITEM = False
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            btnOpt(0).Tag = 0
            txtContract.Text = "{None}"
            lbl(24).Caption = ""
            txtSup.Text = frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.row * frmFindRefSel.grdRef.Cols + 1)
            txtSup.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            lbl(25).Caption = Trim$(frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row))
            txtItem(3).enabled = True
            cmbCurr.enabled = True
            btnAdm(0).enabled = True
            txtSQL$ = "SELECT DISTINCT supplier.city_id, city_name FROM supplier, city WHERE supplier.city_id = city.city_id AND supplier_id = " & txtSup.Tag
            Call LoadBox(cmbCity, txtSQL, 0)
            
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
        
    End Select
    
End Sub

Private Sub chkConsolidate_Click()

    btnAdm(0).enabled = True
    
End Sub

Private Sub chkEx_Click()

    btnAdm(0).enabled = True

End Sub

Private Sub chkInv_Click()

    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub chkPckgComm_Click()
    If Not Loading Then
        btnAdm(0).enabled = True
    End If
End Sub

Private Sub chkPrice_Click()
'kc Pricing 15/10/01

    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub chkVoucher_Click()

    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub cmb_Click()
Dim txtSQL$
Dim i As Integer

    cmb.Tag = cmb.ItemData(cmb.ListIndex)
    If btnOpt(0).Tag > 0 Then
        cmb.enabled = False
        Select Case cmb.Tag
        Case 0:     'Sub Package
            If gMODIFY Then
                txtItem(2).enabled = False
            End If
            lbl(11).Caption = "Package:"
            Frame2.enabled = False
            Frame3.enabled = False
            Frame5.enabled = False
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            txtSup.enabled = False
            btnOpt(0).enabled = True    'kc fix error 405
            btnOpt(1).enabled = True
            cmbCity.enabled = False
        
        Case 1:     'Hotel
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description AS room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = room_type_id AND type = 'HOTEL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = True
            If cmb1.ListIndex > -1 Then
                txtSQL$ = "SELECT DISTINCT code1, lookup.description as code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND id = code1 AND type = 'BOARD ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            
        Case 2:     'Transfer
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description AS room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = room_type_id AND type = 'TRANSFER CATEGORY' ORDER BY description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 3:     'Guide
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description AS room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = room_type_id AND type = 'GUIDE CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
        
        Case 4:     'Bus
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description as room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = room_type_id AND type = 'BUS CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 6:     'Rail Seat
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND lookup.id = room_type_id AND lookup.type = 'RAIL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 8:     'Foreign Operator/Land
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 9:     'Air
            lbl(11).Caption = "Contract:"
            Frame2.enabled = False
            Frame3.enabled = True
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            cmbAir.AddItem "Round Trip", 0
            cmbAir.AddItem "One Way", 1
            cmbAir.AddItem "Open Jaw", 2
            If Not Loading Then
                cmbAir.ListIndex = 0
            End If
            btnOpt(0).enabled = False
            txtContract.enabled = False
            txtItem(1).enabled = False
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = False
            
        Case 10:     'Cruise
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description AS room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND lookup.id = room_type_id AND lookup.type = 'CRUISE CATEGORY' ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = True
            If cmb1.ListIndex > -1 Then
                txtSQL$ = "SELECT DISTINCT code1, lookup.description AS code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND id = code1 AND type = 'BOARD ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 12:     'Rail
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description AS room FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND lookup.id = room_type_id AND lookup.type = 'RAIL CATEGORY' ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = True
            If cmb1.ListIndex > -1 Then
                txtSQL$ = "SELECT DISTINCT code1, lookup.description AS code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND id = code1 AND type = 'MEAL ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case Else:     'Misc
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT DISTINCT room_type_id, lookup.description FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND lookup.id = room_type_id AND lookup.type = 'MISC CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
        
        End Select
    Else
        cmb.enabled = True
        Select Case cmb.Tag
        Case 0:     'Sub Package
            lbl(11).Caption = "Package:"
            Frame2.enabled = False
            Frame3.enabled = False
            Frame5.enabled = False
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            txtSup.enabled = False
            btnOpt(0).enabled = True    'kc fix error 405
            btnOpt(1).enabled = False
            txtItem(0).enabled = True
            cmbCity.enabled = False
            
        Case 1:     'Hotel
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'HOTEL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb2, txtSQL$, 0)
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 2:     'Transfer
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'TRANSFER CATEGORY' AND id > 0 ORDER BY description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 3:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'GUIDE CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
                
        Case 4:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BUS CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 6:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb.Tag = 5
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 8:     'Foreign Operator/Land
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        Case 9:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = False
            Frame3.enabled = True
            Frame5.enabled = True
            cmb1.clear
            cmb1.enabled = False
            cmb2.clear
            cmb2.enabled = False
            cmbAir.clear
            cmbAir.AddItem "Round Trip", 0
            cmbAir.AddItem "One Way", 1
            cmbAir.AddItem "Open Jaw", 2
            cmbAir.ListIndex = 0
            btnOpt(0).enabled = False
            txtContract.enabled = False
            txtItem(1).Text = ""
            txtItem(1).enabled = False
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = False
            
        Case 10:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CRUISE CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox_wText(cmb1, txtSQL$, 0, "{None}")
            cmb2.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'BOARD ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb2, txtSQL$, 0)
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            
        Case 12:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'RAIL CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox_wText(cmb1, txtSQL$, 0, "{None}")
            cmb2.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MEAL ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb2, txtSQL$, 0)
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
        
        Case Else:
            lbl(11).Caption = "Contract:"
            Frame2.enabled = True
            Frame3.enabled = False
            Frame5.enabled = True
            cmb.Tag = 5
            cmb1.enabled = True
            txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'MISC CATEGORY' AND id > 0 ORDER BY lookup.description"
            Call LoadBox(cmb1, txtSQL$, 0)
            cmb2.clear
            cmb2.enabled = False
            btnOpt(0).enabled = True
            txtContract.enabled = True
            txtItem(1).enabled = True
            txtSup.enabled = True
            btnOpt(1).enabled = True
            txtItem(0).enabled = True
            cmbCity.enabled = True
            
        End Select
    End If
   
End Sub

Private Sub cmb1_Click()
Dim txtSQL$

    If cmb1.ListIndex > -1 Then
        Select Case cmb.Tag
        Case 1:     'Hotel
            If btnOpt(0).Tag > 0 Then
                Com_Flag = False
                txtSQL$ = "SELECT DISTINCT code1, lookup.description AS code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = code1 AND type = 'BOARD ARRANGEMENT' AND supplier_id = " & txtSup.Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
        Case 10:     'Cruise
            If btnOpt(0).Tag > 0 Then
                Com_Flag = False
                txtSQL$ = "SELECT DISTINCT code1, lookup.description AS code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND id = code1 AND type = 'BOARD ARRANGEMENT' AND id > 0 ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
        Case 12:     'Rail
            If btnOpt(0).Tag > 0 Then
                Com_Flag = False
                txtSQL$ = "SELECT DISTINCT code1, lookup.description AS code FROM contract_detail, lookup WHERE contract_id = " & btnOpt(0).Tag & " AND id = code1 AND type = 'MEAL ARRANGEMENT' AND supplier_id = " & txtSup.Tag & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " ORDER BY lookup.description"
                Call LoadBox(cmb2, txtSQL$, 0)
            End If
        End Select
    End If
    If Not Loading Then
        Com_Flag = True
        cmb2Selected = False
        Call LoadComments
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub cmb2_Click()

    If Not Loading Then
        btnAdm(0).enabled = True
        cmb2Selected = True
        Call LoadComments
    End If
    
End Sub

Private Sub cmbAir_Click()
Dim txtSQL$

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    Select Case cmbAir.ListIndex
    Case 0: 'Round Trip Departure
        cmbAir.Tag = "R"
        txtItem(8).enabled = True
        
    Case 1:
        cmbAir.Tag = "O"
        txtItem(8).enabled = False
        
    Case 2:
        cmbAir.Tag = "J"
        txtItem(8).enabled = False
        
    End Select
    
End Sub

Private Sub cmbAirDept_Change()
'kc mod 142

    If Loading Then Exit Sub
    btnAdm(0).enabled = True


End Sub

Private Sub cmbAirOffice_Change()
'kc mod 142
Dim txtSQL$
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
        
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department, office WHERE department.office_id = office.office_id AND office.office_id = " & cmbAirOffice.ItemData(cmbAirOffice.ListIndex) & " ORDER BY department"
    Call LoadBox_wText(cmbAirDept, txtSQL$, 0, "[None]")
    

End Sub

Private Sub cmbAirport_KeyPress(Index As Integer, KeyAscii As Integer)

    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        Call loadAir(Index)
    End If
    
End Sub

Private Sub cmbAirport_Lostfocus(Index As Integer)

    If Loading Then Exit Sub
    Call loadAir(Index)
    
End Sub
Private Sub cmbcity_Change()

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    
End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)
Dim txtSQL$

    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT city_id, rtrim(city_name) FROM city WHERE city_name like '%" & Trim$(FixQuote(cmbCity.Text)) & "%' ORDER BY rtrim(city_name)"
        cmbCity.clear
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
    
End Sub

Private Sub cmbCity_LostFocus()
Dim txtSQL$

    If Loading Then Exit Sub
    If cmbCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT city_id, rtrim(city_name) FROM city WHERE city_name like '%" & Trim$(FixQuote(cmbCity.Text)) & "%' ORDER BY rtrim(city_name)"
    cmbCity.clear
    Call LoadBox(cmbCity, txtSQL$, 0)
    
End Sub

Private Sub cmbDept_Change()
'kc mod 142

    If Loading Then Exit Sub
    btnAdm(0).enabled = True

End Sub

Private Sub cmbOffice_Click()
'kc mod 142
Dim txtSQL$
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
        
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department, office WHERE department.office_id = office.office_id AND office.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    
End Sub

Private Sub cmbType_Click()

    Select Case cmbType.ListIndex
    Case 0:
        lblType.Caption = "Mandatory Item.  Included in Package Price."
        cmbType.Tag = "R"
        'Frame4.Enabled = False
        
    Case 1:
        lblType.Caption = "Optional Item.  Included in Package Price."
        cmbType.Tag = "D"
        'Frame4.Enabled = True
        
    Case 2:
        lblType.Caption = "Optional Item.  Not Included in Package Price."
        cmbType.Tag = "O"
        'Frame4.Enabled = True
        
    Case 3:
        lblType.Caption = "Mandatory Item.  Not Included in Package Price.  For Land && Air."
        cmbType.Tag = "S"
        'Frame4.Enabled = False
        
    Case 4:
        lblType.Caption = "Mandatory Item.  Not Included in Package Price.  For Air Only"
        cmbType.Tag = "F"
        'Frame4.Enabled = False
        
    Case 5:
        lblType.Caption = "Mandatory Item.  Not Included in Package Price.  For Land Only."
        cmbType.Tag = "L"
        'Frame4.Enabled = False
        
    Case 6:
        lblType.Caption = "Additional Item.  Included in Package Price.  Not Included in Reservations."
        cmbType.Tag = "A"
        
    End Select
    
    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub

Private Sub cmdDate_Click(Index As Integer)
Dim stDate  As String
Dim EDate As String
Dim dow As String
Dim i As Integer

    Select Case Index
    Case 0:         'Add
        stDate = ""
        EDate = ""
        LoadVBForm frmAddDep
        frmAddDep.Caption = "Add " & frmAddDep.Caption
        frmAddDep.Tag = Me.Tag
        gCHANGE = False
        
        If Len(Trim$(grdDate.TextMatrix(1, 1))) <= 0 Then
            stDate = Format(Now, gDateFmt)
        Else
            stDate = DateAdd("d", 1, Format(Trim$(grdDate.TextMatrix(grdDate.Rows - 1, 2)), gDateFmt))
        End If
        frmAddDep.DTPick(0).Value = stDate
        frmAddDep.DTPick(1).Value = stDate
        frmAddDep.lbl(1).Tag = 1
        frmAddDep.cmbSeason.Visible = False
        frmAddDep.lbl(4).Visible = False
        frmAddDep.Show vbModal
        
        If gCHANGE = True Then
            stDate = Format(frmAddDep.DTPick(0).Value, gDateFmt)
            EDate = Format(frmAddDep.DTPick(1).Value, gDateFmt)
            dow = Trim$(frmAddDep.lbl(0).Tag)
        
            Unload frmAddDep
            Set frmAddDep = Nothing
            btnAdm(0).enabled = True
            If Len(Trim$(grdDate.TextMatrix(1, 1))) <= 0 Then
                grdDate.TextMatrix(1, 1) = Format(stDate, gDateFmt)
                grdDate.TextMatrix(1, 2) = Format(EDate, gDateFmt)
                grdDate.TextMatrix(1, 3) = dow
            Else
                grdDate.AddItem (vbTab & stDate & vbTab & EDate & vbTab & dow)
            End If
        End If
        
    Case 1:     'Delete
        If Len(grdDate.TextMatrix(grdDate.row, 1)) < 1 Or grdDate.row = 0 Then Exit Sub
                
        If grdDate.Rows = 2 Then
            grdDate.TextMatrix(1, 1) = ""
            grdDate.TextMatrix(1, 2) = ""
            grdDate.TextMatrix(1, 3) = ""
        Else
            grdDate.RemoveItem (grdDate.row)
        End If
        btnAdm(0).enabled = True
    
    Case 2:     'Modify
        If Len(grdDate.TextMatrix(grdDate.row, 1)) < 1 Or grdDate.row = 0 Then Exit Sub
        
        LoadVBForm frmAddDep
        frmAddDep.Caption = "Modify " & frmAddDep.Caption
        frmAddDep.Tag = Me.Tag
        gCHANGE = False
        frmAddDep.DTPick(0).Value = Format(grdDate.TextMatrix(grdDate.row, 1), gDateFmt)
        frmAddDep.DTPick(0).Tag = Format(grdDate.TextMatrix(grdDate.row, 1), gDateFmt)
        frmAddDep.DTPick(1).Value = Format(grdDate.TextMatrix(grdDate.row, 2), gDateFmt)
        frmAddDep.DTPick(1).Tag = Format(grdDate.TextMatrix(grdDate.row, 2), gDateFmt)
        frmAddDep.lbl(0).Tag = grdDate.TextMatrix(grdDate.row, 3)
        For i = 1 To 7
            If mId(grdDate.TextMatrix(grdDate.row, 3), i, 1) <> "-" Then
                frmAddDep.chkselldate(i - 1).Value = vbChecked
            Else
                frmAddDep.chkselldate(i - 1).Value = vbUnchecked
            End If
        Next i
        frmAddDep.lbl(1).Tag = 1
        frmAddDep.lbl(3).Tag = 99
        frmAddDep.cmbSeason.Visible = False
        frmAddDep.Show vbModal
        
        If gCHANGE = True Then
            
            btnAdm(0).enabled = True
            grdDate.TextMatrix(grdDate.row, 1) = Format(frmAddDep.DTPick(0).Value, gDateFmt)
            grdDate.TextMatrix(grdDate.row, 2) = Format(frmAddDep.DTPick(1).Value, gDateFmt)
            grdDate.TextMatrix(grdDate.row, 3) = Trim$(frmAddDep.lbl(0).Tag)
            Unload frmAddDep
            Set frmAddDep = Nothing
        End If
        
    End Select
    
End Sub

Private Sub cmdItinerary_Click(Index As Integer)

    If Index = 0 Then   'Add/Change Itinerary Code
        load frmItin
        frmItin.txtMode.Text = "1"
        frmItin.Tag = "YYY"
        frmItin.Show vbModal
        If Len(Trim(frmItin.txtLayoutItinerary.Text)) > 1 Then
            txtItin.Text = UCase(frmItin.txtLayoutItinerary.Text)
            Unload frmItin
        End If
        Set frmItin = Nothing
    Else    'Clear Itinerary Code
        txtItin.Text = ""
    End If
End Sub



Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer
    
    If Loading Then
        If btnOpt(0).Tag > 0 Then
            If lbl(11).Tag = "C" Then
                txtSQL$ = "SELECT DISTINCT description FROM contract WHERE contract_id = " & btnOpt(0).Tag
            ElseIf lbl(11).Tag = "P" Then
                txtSQL$ = "SELECT pckg_description AS description FROM package_header WHERE package_id = " & btnOpt(0).Tag
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtContract.Text = RECSET(0)("description")
            End If
            ' Get the Supplier Type for the Sub Package
            txtSQL$ = "SELECT Supplier_type from Package_Detail_supplier where Package_Id = " & btnOpt(0).Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                iSupplierType = RECSET(0)("Supplier_Type")
            End If
            
        End If
        If txtSup.Tag > 0 Then
            txtSQL$ = "SELECT name FROM supplier WHERE supplier_id = " & txtSup.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtSup.Text = RECSET(0)("name")
            End If
        End If
        
        If gMODIFY Then
            Call ChooseItem(cmb, cmb.Tag)
            Call cmb_Click
            If Trim$(txtItem(0).Text) = 0 Then
                optDay(1).Value = True
                Call optDay_Click(1)
            ElseIf Trim$(txtItem(0).Text) = 99 Then
                optDay(2).Value = True
                Call optDay_Click(2)
            Else
                optDay(0).Value = True
                Call optDay_Click(0)
                'kc UTC 11/10/2001
                If Trim$(txtItem(0).Text) = 1 Then   'if 1st day of services
                    txtItem(17).enabled = False 'don't allow update to UTC offset
                Else
                    txtItem(17).enabled = True  'do allow update to UTC offset
                End If
            End If
            If txtItem(2).Text = 0 Then
                optNoDays(1).Value = True
            End If
            If cmb.Tag = 9 Then
                txtSQL$ = "SELECT DISTINCT airport_id, rtrim(name) + ' - ' + rtrim(air_code) as orig_air FROM airport WHERE airport_id = " & lbl(5).Tag
                Call LoadBox(cmbAirport(0), txtSQL$, 0)
                txtSQL$ = "SELECT DISTINCT airport_id, rtrim(name) + ' - ' + rtrim(air_code) as orig_air FROM airport WHERE airport_id = " & lbl(4).Tag
                Call LoadBox(cmbAirport(1), txtSQL$, 0)
                Select Case cmbAir.Tag
                Case "R":
                    cmbAir.Text = "Round Trip"
                Case "O":
                    cmbAir.Text = "One Way"
                Case "J":
                    cmbAir.Text = "Open Jaw"
                End Select
                txtClass.Text = txtClass.Tag
                txtFlight.Text = txtFlight.Tag
            Else
                Call ChooseItem(cmb1, lbl(5).Tag)
                Call ChooseItem(cmb2, lbl(4).Tag)
                txtClass.Text = ""
                txtFlight.Text = ""
            End If
            If cmb.Tag <> 0 And cmb.Tag <> 9 Then
                cmbCity.enabled = True
                txtSQL$ = "SELECT DISTINCT city_id, city_name FROM city WHERE city_id = " & lbl(18).Tag
                Call LoadBox(cmbCity, txtSQL$, 0)
            Else
                cmbCity.enabled = False
            End If
            Select Case cmbType.Tag
            Case "R":
                cmbType.ListIndex = 0
            Case "D":
                cmbType.ListIndex = 1
            Case "O":
                cmbType.ListIndex = 2
            Case "S":
                cmbType.ListIndex = 3
            Case "F":
                cmbType.ListIndex = 4
            Case "L":
                cmbType.ListIndex = 5
            Case "A":
                cmbType.ListIndex = 6
            End Select
        End If
        Loading = False     'form is loaded and now ready to display
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    Loading = True
    Set Callfrm = Screen.ActiveForm
    
    gCHANGEPACKAGE = False
    Com_Flag = False

    btnAdm(0).enabled = False
    
    btnOpt(0).Tag = 0
    txtContract.Text = "{None}"
    txtSup.Tag = 0
    cmb.Tag = 0
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER by description"
    Call LoadBox_wText(cmb, txtSQL$, 0, "Package")
    cmb.ListIndex = 1
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr"
    Call LoadBox(cmbCurr, txtSQL$, 0)
    Call ChooseText_wDash(cmbCurr, gCurr)
    cmb.ListIndex = 0
    
'    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr"
'    Call LoadBox(cmbDepend(0), txtSQL$, 0)
    
    cmbCity.clear

'kc mod 142
'Load office and department boxes
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOffice, 0)
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"    'kc mod 142
    Call LoadBox_wText(frmAddLay1.cmbDept, txtSQL$, 0, "[None]")    'kc mod 142
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
        'cmbDept.ListIndex = (RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
'        cmbDept.ListIndex = 0
    End If
    
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbAirOffice, txtSQL$, 0, "[None]")
    
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbAirOffice.ItemData(cmbAirOffice.ListIndex) & " ORDER BY department"  'kc mod 142
    Call LoadBox_wText(cmbAirDept, txtSQL$, 0, "[None]")     'kc mod 142
    
    grdDate.Cols = 4       'sets grdDate
    grdDate.ColWidth(0) = 200
    grdDate.ColWidth(1) = 1400
    grdDate.TextArray(1) = "Start Date"
    grdDate.ColWidth(2) = 1400
    grdDate.TextArray(2) = "End Date"
    grdDate.ColWidth(3) = 1200
    grdDate.TextArray(3) = "Days Of Week"
    
    cmbType.AddItem "Required"
    cmbType.AddItem "Default Optional"
    cmbType.AddItem "Optional"
    If Trim$(Callfrm.grdPckg.TextMatrix(Callfrm.grdPckg.row, 9)) <> 1 Then
        cmbType.AddItem "Required Supplement"
        cmbType.AddItem "Air Supplement"
        cmbType.AddItem "Land Supplement"
        cmbType.AddItem "Additional Supplement"
    Else
        optDay(0).Value = True
        optDay(1).enabled = False
        optDay(2).enabled = False
    End If
    cmbAirport(0).clear
    cmbAirport(1).clear
    cmbType.ListIndex = 0
    txtItem(6).enabled = False
    txtItem(17).enabled = False 'kc UTC Day offset
    grdDate.enabled = False
    For i = 0 To 2
        cmdDate(i).enabled = False
    Next i
    Frame3.enabled = False
    Frame1(0).ZOrder 0
    Frame9(0).ZOrder 0
         
    
End Sub

Private Sub grdDate_DblClick()

    If Len(grdDate.TextMatrix(grdDate.row, 1)) > 0 Then
        Call cmdDate_Click(2)
    Else
        Call cmdDate_Click(0)
    End If
    
End Sub

Private Sub optAllot_Click(Index As Integer)
    
    Select Case Index
    Case 0:
        txtItem(6).Text = "FREESALE"
        txtItem(6).enabled = False
    Case 1:
        txtItem(6).Text = "ONREQUEST"
        txtItem(6).enabled = False
    Case 2:
        txtItem(6).Text = ""
        txtItem(6).enabled = True
    End Select
    
End Sub

Private Sub optDate_Click(Index As Integer)
Dim i As Integer

    If Index = 0 Then
        grdDate.enabled = False
        For i = 0 To 2
            cmdDate(i).enabled = False
        Next i
        btnAdm(0).enabled = True
        grdDate.clear
    ElseIf Index = 1 Then
        grdDate.enabled = True
        For i = 0 To 2
            cmdDate(i).enabled = True
        Next i
    End If
    
End Sub

Private Sub optDay_Click(Index As Integer)

    Select Case Index
    Case 0:
        If Not Loading Then
            txtItem(0).Text = 1
        End If
        txtItem(0).enabled = True
        If Trim$(Callfrm.grdPckg.TextMatrix(Callfrm.grdPckg.row, 9)) <> 1 Then
            optNoDays(0).Value = True
            Call optNoDays_Click(0)
            optNoDays(1).enabled = False
        End If
    
    Case 1:
        If Trim$(Callfrm.grdPckg.TextMatrix(Callfrm.grdPckg.row, 9)) <> 1 Then
            optNoDays(1).enabled = True
        End If
        txtItem(0).Text = 0
        txtItem(0).enabled = False
        
    Case 2:
        If Trim$(Callfrm.grdPckg.TextMatrix(Callfrm.grdPckg.row, 9)) <> 1 Then
            optNoDays(1).enabled = True
        End If
        txtItem(0).Text = 99
        txtItem(0).enabled = False
    
    End Select
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    
End Sub

Private Sub optItin_Click(Index As Integer)
    Select Case Index
    Case 0:
        txtItin.enabled = False
        txtItin.Text = "PICKUP"
        txtItin.MaxLength = 25
        cmdItinerary(0).enabled = False
        cmdItinerary(1).enabled = False
    Case 1:
        txtItin.enabled = True
        txtItin.MaxLength = 22
        txtItin.Text = ""
        cmdItinerary(0).enabled = False
        cmdItinerary(1).enabled = False
    Case 2:
        txtItin.enabled = False
        txtItin.MaxLength = 25
        txtItin.Text = ""
        cmdItinerary(0).enabled = True
        cmdItinerary(1).enabled = True
    End Select
    If Loading Then Exit Sub
    btnAdm(0).enabled = True

End Sub

Private Sub optNoDays_Click(Index As Integer)

    Select Case Index
    Case 0:
        If Not Loading Then
            txtItem(2).Text = 1
        End If
        txtItem(2).enabled = True
        
    Case 1:
        txtItem(2).Text = 0
        txtItem(2).enabled = False
        
    End Select
    If Loading Then Exit Sub
    btnAdm(0).enabled = True

End Sub

Private Sub optVch_Click(Index As Integer)
    If Not Loading Then
            btnAdm(0).enabled = True
    End If
End Sub

Private Sub tabStrip_Click()
    
    Frame1(tabStrip.SelectedItem.Index - 1).ZOrder 0

End Sub

Private Sub TabStrip1_Click()

    Frame9(TabStrip1.SelectedItem.Index - 1).ZOrder 0

End Sub

Private Sub txtClass_Change()

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    
End Sub

Private Sub txtContract_KeyPress(KeyAscii As Integer)

    KeyAscii = 0
    
End Sub

Private Sub txtFlight_Change()

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    If Loading Then Exit Sub
    
    btnAdm(0).enabled = True
    'KC UTC 11/10/2001
    Select Case Index:
    Case 0: 'day of service
        If Val(txtItem(0).Text) = 1 Then 'if day 1
            txtItem(17).enabled = False 'no update allowed to UTC offset
        Else
            txtItem(17).enabled = True 'allow update to UTC offset
        End If
    End Select
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 2, 7, 8, 10, 11, 18
            KeyAscii = cv.IntChar(KeyAscii)
        Case 3, 5, 14
            KeyAscii = cv.DecimalChar(KeyAscii)
        Case 6
            KeyAscii = cv.UCaseAscii(KeyAscii)
    End Select
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
Dim txtSQL$
Dim sBusinessRulesInvalid   As String


    Select Case Index
    
        Case 3, 5
            txtItem(Index).Text = Format(txtItem(Index).Text, "0.00")
        Case 4, 15, 16
            txtItem(Index).Text = Format(txtItem(Index).Text, "00")
        Case 8
            If cmbAir.ListIndex = 0 Then
                If Val(txtItem(Index).Text) > 0 Then
                    txtSQL$ = "SELECT DISTINCT pool_code FROM package_detail_supplier WHERE package_id = " & Me.Tag & " AND supplier_type = 9 AND link_id = " & Val(txtItem(8).Text)
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        txtItem(6).Text = RECSET(0)("pool_code")
                        cmbType.ListIndex = 3
                    End If
                End If
            End If
        Case 11
    End Select

    
End Sub
Private Sub txtItin_Change()
    If Not Loading Then
        btnAdm(0).enabled = True
    End If
End Sub

Private Sub txtSup_KeyDown(KeyCode As Integer, Shift As Integer)
    KeyCode = 0
End Sub
Private Sub txtSup_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

