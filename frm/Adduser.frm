VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{5C8CED40-8909-11D0-9483-00A0C91110ED}#1.0#0"; "MSDATREP.OCX"
Begin VB.Form frmAddUsr 
   Caption         =   "System User"
   ClientHeight    =   8370
   ClientLeft      =   555
   ClientTop       =   675
   ClientWidth     =   9825
   ForeColor       =   &H80000008&
   Icon            =   "Adduser.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   ScaleHeight     =   8370
   ScaleWidth      =   9825
   Begin VB.TextBox txtItem 
      BackColor       =   &H0000FFFF&
      Height          =   315
      Index           =   20
      Left            =   8880
      MaxLength       =   50
      TabIndex        =   73
      Text            =   "Text1"
      Top             =   580
      Width           =   840
   End
   Begin VB.Frame fme 
      Caption         =   "row groups"
      Height          =   2775
      Index           =   6
      Left            =   240
      TabIndex        =   60
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstRowGroups 
         Columns         =   2
         ForeColor       =   &H00800000&
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   61
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Brands"
      Height          =   2415
      Index           =   1
      Left            =   240
      TabIndex        =   34
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstBrands 
         Height          =   2085
         ItemData        =   "Adduser.frx":030A
         Left            =   120
         List            =   "Adduser.frx":030C
         Style           =   1  'Checkbox
         TabIndex        =   35
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fraBits 
      Height          =   1335
      Left            =   6360
      TabIndex        =   69
      Top             =   0
      Width           =   2055
      Begin VB.CheckBox chkAllowStaging 
         Alignment       =   1  'Right Justify
         Caption         =   "Allow Staging"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   75
         Top             =   920
         Width           =   1815
      End
      Begin VB.CheckBox chkPwdNeverExpires 
         Alignment       =   1  'Right Justify
         Caption         =   "Password never expires?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   71
         Top             =   510
         Width           =   1815
      End
      Begin VB.CheckBox chkDisabled 
         Alignment       =   1  'Right Justify
         Caption         =   "Disabled?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   70
         Top             =   165
         Width           =   1815
      End
   End
   Begin VB.Frame fmeHdr 
      Height          =   1335
      Left            =   120
      TabIndex        =   64
      Top             =   0
      Width           =   6135
      Begin VB.ComboBox cmbDept 
         Height          =   315
         Left            =   3020
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   960
         Width           =   2895
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   960
         Width           =   2895
      End
      Begin VB.ComboBox cmbComp 
         Height          =   315
         Left            =   3020
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   2895
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   120
         MaxLength       =   50
         TabIndex        =   0
         Tag             =   "usr_id"
         Top             =   360
         Width           =   2865
      End
      Begin VB.Label lbl 
         Caption         =   "Primary Office"
         Height          =   255
         Index           =   26
         Left            =   120
         TabIndex        =   68
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Primary Department"
         Height          =   255
         Index           =   27
         Left            =   3000
         TabIndex        =   67
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         Caption         =   "Company"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   18
         Left            =   3000
         TabIndex        =   66
         Top             =   150
         Width           =   855
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         Caption         =   "&User Id"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   65
         Top             =   150
         Width           =   735
      End
   End
   Begin VB.Frame usrFme 
      Height          =   3015
      Left            =   120
      TabIndex        =   38
      Top             =   1400
      Width           =   9495
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   19
         Left            =   7320
         MaxLength       =   50
         TabIndex        =   22
         Tag             =   "termination_date"
         Top             =   2160
         Width           =   1905
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   4
         Tag             =   "last_name"
         Top             =   240
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         IMEMode         =   3  'DISABLE
         Index           =   3
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   5
         Tag             =   "first_name"
         Top             =   480
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   12
         Left            =   6120
         MaxLength       =   50
         TabIndex        =   18
         Tag             =   "usr_e_mail"
         Top             =   1200
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   11
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   17
         Tag             =   "fax"
         Top             =   960
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   10
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   16
         Tag             =   "phone_home"
         Top             =   720
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   9
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   15
         Tag             =   "phone_ext"
         Top             =   480
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   8
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   10
         Tag             =   "zip"
         Top             =   1440
         Width           =   1545
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   6
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   8
         Tag             =   "city"
         Top             =   1200
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   7
         Tag             =   "address_2"
         Top             =   960
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   6
         Tag             =   "address_1"
         Top             =   720
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   17
         Left            =   4440
         MaxLength       =   50
         TabIndex        =   21
         Tag             =   "termination_date"
         Top             =   2160
         Width           =   1665
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   16
         Left            =   6120
         MaxLength       =   100
         TabIndex        =   19
         Tag             =   "salesforce_login"
         Top             =   1500
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   15
         Left            =   1200
         MaxLength       =   20
         TabIndex        =   13
         Tag             =   "birth_date"
         Top             =   2160
         Width           =   1785
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   6120
         MaxLength       =   30
         TabIndex        =   14
         Tag             =   "position"
         Top             =   240
         Width           =   3105
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   14
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   12
         Tag             =   "passport_no"
         Top             =   1920
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   13
         Left            =   1200
         MaxLength       =   20
         TabIndex        =   11
         Tag             =   "ss_no"
         Top             =   1680
         Width           =   3465
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   7
         Left            =   1200
         MaxLength       =   5
         TabIndex        =   9
         Tag             =   "state"
         Top             =   1440
         Width           =   1305
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   465
         Index           =   18
         Left            =   1200
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   23
         Tag             =   "comments"
         Top             =   2450
         Width           =   8025
      End
      Begin VB.ComboBox cmbSecCode 
         Height          =   315
         Left            =   6120
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   1800
         Width           =   2055
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Last Login Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   23
         Left            =   6100
         TabIndex        =   72
         Tag             =   "10"
         Top             =   2170
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "First &Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   56
         Tag             =   "first_name"
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Last Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   55
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Ho&me Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   21
         Left            =   5040
         TabIndex        =   54
         Tag             =   "8"
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Zip:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   2640
         TabIndex        =   53
         Tag             =   "4"
         Top             =   1440
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   52
         Tag             =   "2"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Address:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   51
         Tag             =   "1"
         Top             =   720
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "E-Mai&l:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   5280
         TabIndex        =   50
         Tag             =   "10"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "FA&X:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   5520
         TabIndex        =   49
         Tag             =   "9"
         Top             =   960
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Phone &Ext:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   5040
         TabIndex        =   48
         Tag             =   "8"
         Top             =   480
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Birth Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   47
         Tag             =   "8"
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Termination &Date:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   3000
         TabIndex        =   46
         Tag             =   "10"
         Top             =   2175
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Salesforce Login :"
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   13
         Left            =   4680
         TabIndex        =   45
         Tag             =   "9"
         Top             =   1515
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&Position:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   14
         Left            =   5160
         TabIndex        =   44
         Tag             =   "4"
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Passpo&rt #:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   43
         Tag             =   "3"
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "S&oc Sec #:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   42
         Tag             =   "2"
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "&State:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   480
         TabIndex        =   41
         Tag             =   "4"
         Top             =   1440
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Commen&ts:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   40
         Tag             =   "10"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Security Code:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   19
         Left            =   4800
         TabIndex        =   39
         Tag             =   "9"
         Top             =   1830
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   4
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame fme 
      Caption         =   "Product Types"
      Height          =   2415
      Index           =   2
      Left            =   240
      TabIndex        =   32
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstProductTypes 
         Height          =   2085
         ItemData        =   "Adduser.frx":030E
         Left            =   120
         List            =   "Adduser.frx":0310
         Style           =   1  'Checkbox
         TabIndex        =   33
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Tour Markets"
      Height          =   2415
      Index           =   3
      Left            =   240
      TabIndex        =   30
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstTourMarkets 
         Height          =   2085
         ItemData        =   "Adduser.frx":0312
         Left            =   120
         List            =   "Adduser.frx":0314
         Style           =   1  'Checkbox
         TabIndex        =   31
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Tour Classifications"
      Height          =   2415
      Index           =   4
      Left            =   240
      TabIndex        =   28
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstTourClassifications 
         Height          =   2085
         ItemData        =   "Adduser.frx":0316
         Left            =   120
         List            =   "Adduser.frx":0318
         Style           =   1  'Checkbox
         TabIndex        =   29
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fme 
      Caption         =   "sec groups"
      Height          =   2895
      Index           =   5
      Left            =   240
      TabIndex        =   58
      Top             =   5280
      Width           =   8300
      Begin MSDataRepeaterLib.DataRepeater DataRepeater1 
         Height          =   2265
         Left            =   120
         TabIndex        =   59
         Top             =   480
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   3995
         _StreamID       =   -1412567295
         _Version        =   393216
         RowIndicator    =   0   'False
         Appearance      =   0
         RowDividerStyle =   0
         Caption         =   "Use?  Security Group                                                                 Access Modes"
         BeginProperty RepeatedControlName {21FC0FC0-1E5C-11D1-A327-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            Name            =   "SecUserPrivs.ctlSecUserPrivs"
         EndProperty
         RepeaterBindings=   6
         BeginProperty RepeaterBinding(0) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "DeleteFlag"
            DataField       =   "delete_access"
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
         BeginProperty RepeaterBinding(1) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "GroupID"
            DataField       =   "group_id"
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
         BeginProperty RepeaterBinding(2) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "GroupName"
            DataField       =   "group_name"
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
         BeginProperty RepeaterBinding(3) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "ModifyFlag"
            DataField       =   "modify_access"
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
         BeginProperty RepeaterBinding(4) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "ReadFlag"
            DataField       =   "read_access"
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
         BeginProperty RepeaterBinding(5) {7D21A594-FC9B-11D0-A320-00AA00688B10} 
            _StreamID       =   -1412567295
            _Version        =   65536
            PropertyName    =   "UseGroup"
            DataField       =   "useit"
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
      End
   End
   Begin VB.Frame fme 
      Height          =   2415
      Index           =   7
      Left            =   240
      TabIndex        =   62
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstODep 
         Columns         =   3
         ForeColor       =   &H00008000&
         Height          =   2085
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   63
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Territories"
      Height          =   2415
      Index           =   0
      Left            =   240
      TabIndex        =   36
      Top             =   5280
      Width           =   8300
      Begin VB.ListBox lstTerritories 
         Height          =   2085
         ItemData        =   "Adduser.frx":031A
         Left            =   120
         List            =   "Adduser.frx":031C
         Style           =   1  'Checkbox
         TabIndex        =   37
         Top             =   240
         Width           =   7935
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   3855
      Left            =   120
      TabIndex        =   26
      Top             =   4440
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   6800
      MultiRow        =   -1  'True
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   8
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Security Groups"
            Key             =   "SEC"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Row Groups"
            Key             =   "ROW"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Sale Territories"
            Key             =   "TERR"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Brands"
            Key             =   "BRAND"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Package Types"
            Key             =   "PCKG"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Markets"
            Key             =   "MKT"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Tour Classifications"
            Key             =   "CLASS"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Offices/Departments"
            Key             =   "DEPT"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "ID"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8520
      TabIndex        =   74
      Top             =   660
      Width           =   255
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Row-Level Groups"
      ForeColor       =   &H80000008&
      Height          =   735
      Index           =   22
      Left            =   120
      TabIndex        =   57
      Top             =   5520
      Width           =   1095
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Sales Representative Options :"
      ForeColor       =   &H80000008&
      Height          =   735
      Index           =   20
      Left            =   120
      TabIndex        =   27
      Top             =   4680
      Width           =   1095
      WordWrap        =   -1  'True
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save As..."
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmAddUsr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim grpRS                   As New ADODB.Recordset
Dim ugrpRS                  As New ADODB.Recordset
Dim grpRowRS                As New ADODB.Recordset

Dim txtSQL$
Dim cmbCompLoad             As Boolean
Dim cmbOfficeLoad           As Boolean
Dim cmbDeptLoad             As Boolean
Dim cmbSecCodeLoad          As Boolean
Dim lstTerritoriesLoad      As Boolean
Dim lstBrandsLoad           As Boolean
Dim lstProductTypesLoad     As Boolean
Dim lstTourClassLoad        As Boolean
Dim lstTourMarketsLoad      As Boolean
Dim Loading                 As Boolean
Dim i                       As Integer
Dim prevOffice              As Integer
Dim prevDept                As Integer

Dim WithEvents objRepCtl    As clsSecUserPrivs
Attribute objRepCtl.VB_VarHelpID = -1

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
' APP-927 KT 20/11/14 - Odyssey User Setup - Blank out the Salesforce Login field, made disabled
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub Form_Activate()

    Dim i As Integer
    Dim txtSQL$

    If Loading Then
     
         If gMODIFY Then
            txtSQL$ = "SELECT usr_id, position, last_name, first_name, " & _
                "address_1, address_2, city, state, zip, phone_ext, " & _
                "phone_home, fax, usr_e_mail, ss_no, passport_no, " & _
                "birth_date, salesforce_login, termination_date, comments, last_login_date, " & _
                "usr_group, ugroup, company_code, company_name, " & _
                "secure_code, office_id, office_name, department_id, " & _
                "department,disabled, pwdNeverExpires, usr_uid, usr_hours_used " & _
                "FROM dbo.users_view_new (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'get value, then reset new value
                For i = 0 To RECSET(0).fields.count - 13
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        If RECSET(0).fields(i).Type = adDBTimeStamp Then
                            If RECSET(0).fields(i).Name = "last_login_date" Then
                                txtItem(i).Text = Format(RECSET(0).fields(i).Value, "dd mmm yyyy hh:mm:ss")
                            Else
                                txtItem(i).Text = Format(RECSET(0).fields(i).Value, "dd mmm yyyy")
                            End If
                        Else
                            txtItem(i).Text = RECSET(0).fields(i).Value
                        End If
                    Else
                        txtItem(i).Text = ""
                    End If
                Next i
                If Not vb6IsNull(RECSET(0)("company_code")) And RECSET(0)("company_code") <> 0 Then
                    cmbComp.AddItem RECSET(0)("company_name")
                    cmbComp.ItemData(cmbComp.NewIndex) = RECSET(0)("company_code")
                    cmbComp.ListIndex = cmbComp.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("office_id")) And RECSET(0)("office_id") <> 0 Then
                    cmbOffice.AddItem RECSET(0)("office_name")
                    cmbOffice.ItemData(cmbOffice.NewIndex) = RECSET(0)("office_id")
                    cmbOffice.ListIndex = cmbOffice.NewIndex
                    prevOffice = RECSET(0)("office_id")
                End If
                If Not vb6IsNull(RECSET(0)("department_id")) And RECSET(0)("department_id") <> 0 Then
                    cmbDept.AddItem RECSET(0)("department")
                    cmbDept.ItemData(cmbDept.NewIndex) = RECSET(0)("department_id")
                    cmbDept.ListIndex = cmbDept.NewIndex
                    prevDept = RECSET(0)("department_id")
                End If
                If Not vb6IsNull(RECSET(0)("secure_code")) And RECSET(0)("secure_code") <> "" Then
                    cmbSecCode.AddItem RECSET(0)("secure_code")
                    cmbSecCode.ListIndex = cmbSecCode.NewIndex
                    cmbSecCode.Tag = RECSET(0)("secure_code")
                End If
                If Not vb6IsNull(RECSET(0)("disabled")) Then
                    If RECSET(0)("disabled") Then
                        Me.chkDisabled = 1
                    Else
                        Me.chkDisabled = 0
                    End If
                Else
                    Me.chkDisabled = 0
                End If
                If Not vb6IsNull(RECSET(0)("usr_hours_used")) Then
                    If RECSET(0)("usr_hours_used") Then
                        Me.chkAllowStaging = 1
                    Else
                        Me.chkAllowStaging = 0
                    End If
                Else
                    Me.chkAllowStaging = 0
                End If
                If Not vb6IsNull(RECSET(0)("pwdNeverExpires")) Then
                    If RECSET(0)("pwdNeverExpires") Then
                        Me.chkPwdNeverExpires = 1
                    Else
                        Me.chkPwdNeverExpires = 0
                    End If
                Else
                    Me.chkPwdNeverExpires = 0
                End If
                Me.txtItem(20) = RECSET(0)("usr_uid")
                LoadUserGroups RECSET(0)("usr_uid")
                LoadUserRowGroups RECSET(0)("usr_uid")
                LoadUserDepartments RECSET(0)("usr_uid")
                LoadUserSalesTerr
                LoadUserBrands
                LoadUserPckgTypes
                LoadUserTourMarkets
                LoadUserTourClass
            End If
            If txtItem(1).enabled = True Then
                txtItem(1).SetFocus
            End If
            txtItem(0).enabled = False
            txtItem(2).SetFocus
        Else
            prevOffice = 0
            prevDept = 0
            LoadUserGroups 0
            LoadUserRowGroups 0
            txtItem(0).SetFocus
            
        End If
        Loading = False
    End If
    SetVisFrame "SEC"
    
    'If UCase$(gDBODBC(gDBIdx)) = "ODYSSEY_STAGING" Then
        chkAllowStaging.Visible = True
    'Else
    '    chkAllowStaging.Visible = False
    'End If
End Sub
Private Sub LoadSalesTerr()
    'Load territories
    txtSQL$ = "SELECT territory_id, territory_name FROM dbo.territory (nolock) WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY territory_name"
    Call LoadBox(lstTerritories, txtSQL$, 0)
End Sub
Private Sub LoadBrands()
    'Load brands
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(lstBrands, txtSQL$, 0)
End Sub
Private Sub LoadPckgTypes()
    'Load product types
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(lstProductTypes, txtSQL$, 0)
End Sub
Private Sub LoadTourMarkets()
    'Load tour markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(lstTourMarkets, txtSQL$, 0)
End Sub
Private Sub LoadTourClass()
    'Load tour classifications
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(lstTourClassifications, txtSQL$, 0)
End Sub
Private Sub LoadUserSalesTerr()
    'Load any preselected items
    txtSQL$ = "SELECT territory_id FROM dbo.user_territories (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(1).EOF
            For i = 0 To lstTerritories.ListCount - 1
                If lstTerritories.ItemData(i) = RECSET(1)("territory_id") Then
                    lstTerritories.Selected(i) = True
                    Exit For
                End If
            Next i
            RECSET(1).MoveNext
        Loop
    End If
End Sub
Private Sub LoadUserBrands()
    'Load any preselected items
    txtSQL$ = "SELECT brand_id FROM dbo.user_brands (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(1).EOF
            For i = 0 To lstBrands.ListCount - 1
                If lstBrands.ItemData(i) = RECSET(1)("brand_id") Then
                    lstBrands.Selected(i) = True
                    Exit For
                End If
            Next i
            RECSET(1).MoveNext
        Loop
    End If
End Sub
Private Sub LoadUserPckgTypes()
    'Load any preselected items
    txtSQL$ = "SELECT pckg_type FROM dbo.user_product_types (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(1).EOF
            For i = 0 To lstProductTypes.ListCount - 1
                If lstProductTypes.ItemData(i) = RECSET(1)("pckg_type") Then
                    lstProductTypes.Selected(i) = True
                    Exit For
                End If
            Next i
            RECSET(1).MoveNext
        Loop
    End If
End Sub
Private Sub LoadUserTourMarkets()
    'Load any preselected items
    txtSQL$ = "SELECT tour_market_id FROM dbo.user_tour_markets (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(1).EOF
            For i = 0 To lstTourMarkets.ListCount - 1
                If lstTourMarkets.ItemData(i) = RECSET(1)("tour_market_id") Then
                    lstTourMarkets.Selected(i) = True
                    Exit For
                End If
            Next i
            RECSET(1).MoveNext
        Loop
    End If
End Sub
Private Sub LoadUserTourClass()
    'Load any preselected items
    txtSQL$ = "SELECT tour_classification_id FROM dbo.user_tour_classifications (nolock) WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(1).EOF
            For i = 0 To lstTourClassifications.ListCount - 1
                If lstTourClassifications.ItemData(i) = RECSET(1)("tour_classification_id") Then
                    lstTourClassifications.Selected(i) = True
                    Exit For
                End If
            Next i
            RECSET(1).MoveNext
        Loop
    End If
End Sub

Private Sub Form_Load()
    
    Dim txtSQL$
    Dim i       As Integer
    
    gSAVEAS = False
    
    Loading = True
    cmbCompLoad = False
    cmbOfficeLoad = False
    cmbDeptLoad = False
    cmbSecCodeLoad = False
    lstTerritoriesLoad = False
    lstBrandsLoad = False
    lstProductTypesLoad = False
    lstTourClassLoad = False
    lstTourMarketsLoad = False
   
    'setup menu/buttons
    btnsel(0).enabled = False
    flemnu(0).enabled = False

    With Me.TabStrip1
        For i = Me.fme.LBound To Me.fme.UBound
            Me.fme(i).BorderStyle = vb6BorderStyleNone
            Me.fme(i).Caption = ""
        Next i
        If Not secUsrAdmin Then
            Me.fme(5).enabled = False
            Me.fme(6).enabled = False
            Me.usrFme.enabled = False
        Else
        End If
    End With
    
    txtSQL$ = "SELECT company_code, company_name FROM dbo.company (nolock) ORDER BY company_code"
    Call LoadBox(cmbComp, txtSQL$, 0)
    Call ChooseItem(cmbComp, gCoID)
    
    LoadGroups
    LoadRowGroups
    LoadOfficesDepartments
    LoadSalesTerr
    LoadBrands
    LoadPckgTypes
    LoadTourMarkets
    LoadTourClass
    
    'Me.Refresh
   
    
    'Call InitForm(Me)
    
End Sub
Private Sub Form_Resize()

    'Call ResizeMe(Me)
    
    Dim i As Integer
    Dim w As Single
    On Error Resume Next
    If Me.height < 8295 Then Me.height = 8295
    If Me.width < 9915 Then Me.width = 9915
    With Me.TabStrip1
        .height = Me.height - (Me.TabStrip1.Top + 750)
        .width = Me.width - 300
        For i = Me.fme.LBound To Me.fme.UBound
            Me.fme(i).Top = .ClientTop
            Me.fme(i).Left = .ClientLeft
            Me.fme(i).width = .ClientWidth
            Me.fme(i).height = .ClientHeight
        Next i
    End With
    With Me.fme(0)
        Me.lstBrands.width = .width - 150
        Me.lstBrands.height = .height - 250
    End With
    With Me.lstBrands
        Me.lstProductTypes.height = .height
        Me.lstProductTypes.width = .width
        Me.lstRowGroups.height = .height
        Me.lstRowGroups.width = .width
        Me.lstTerritories.height = .height
        Me.lstTerritories.width = .width
        Me.lstTourClassifications.height = .height
        Me.lstTourClassifications.width = .width
        Me.lstTourMarkets.height = .height
        Me.lstTourMarkets.width = .width
        Me.DataRepeater1.height = .height - 150
        Me.DataRepeater1.width = .width
        Me.DataRepeater1.Top = .Top
        Me.DataRepeater1.Left = .Left
        Me.lstODep.height = .height
    End With
    Me.lstODep.width = Me.fme(0).width - (Me.lstODep.Left + 150)
End Sub
Private Sub lstBrands_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub lstGroups_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub lstRowGroups_Click()
    If Not Loading Then btnsel(0).enabled = True
    lstRowGroups.Refresh
End Sub
Private Sub lstProductTypes_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub lstTerritories_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub lstTourClassifications_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub lstTourMarkets_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub

Private Sub TabStrip1_Click()
    If Not Loading Then
        SetVisFrame Me.TabStrip1.SelectedItem.Key
    End If
End Sub
Private Sub cmbDept_Click()
    With Me.cmbDept
        If .ListIndex > -1 Then
            SetDeptChecked .ItemData(.ListIndex), True
        End If
    End With
End Sub
Private Sub DataRepeater1_ActiveRowChanged()
    Dim i As Integer
    i = 1
End Sub
Private Sub DataRepeater1_RepeatedControlLoaded()
    Set objRepCtl = DataRepeater1.RepeatedControl.Events
End Sub
Private Sub lstODep_Click()
    btnsel(0).enabled = True
End Sub
Private Sub objRepCtl_DeleteFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_GroupIDChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_GroupNameChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_ModifyFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_ReadFlagChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub objRepCtl_UseGroupChange()
    Dim i   As Integer
    i = 1
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub chkDisabled_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub chkPwdNeverExpires_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmbComp_Click()
    If Not Loading Then
        btnsel(0).enabled = True
        lstTerritories.clear
    End If
End Sub
Private Sub cmbComp_DropDown()
Dim prevCompany As Integer
    cmbOfficeLoad = False
    cmbOffice.clear
    cmbDeptLoad = False
    cmbDept.clear
    If cmbCompLoad = False Then
        'Save value of previous entry
        If cmbComp.ListIndex > -1 Then
            If cmbComp.ItemData(cmbComp.ListIndex) > 0 Then
                prevCompany = cmbComp.ItemData(cmbComp.ListIndex)
            End If
        End If
        cmbCompLoad = True
        txtSQL$ = "SELECT company_code, company_name FROM dbo.company (nolock) ORDER BY company_code"
        Call LoadBox(cmbComp, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbComp, prevCompany)
    End If
End Sub
Private Sub cmbComp_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevCompany As Integer
    cmbOfficeLoad = False
    cmbOffice.clear
    cmbDeptLoad = False
    cmbDept.clear
    If cmbCompLoad = False Then
        'Save value of previous entry
        If cmbComp.ListIndex > -1 Then
            If cmbComp.ItemData(cmbComp.ListIndex) > 0 Then
                prevCompany = cmbComp.ItemData(cmbComp.ListIndex)
            End If
        End If
        cmbCompLoad = True
        txtSQL$ = "SELECT company_code, company_name FROM dbo.company (nolock) ORDER BY company_code"
        Call LoadBox(cmbComp, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbComp, prevCompany)
    End If
End Sub
Private Sub cmbDept_DropDown()
Dim prevDept As Integer
    If cmbDeptLoad = False Then
        If Trim$(cmbOffice.Text) <> "" Then
            'Save value of previous entry
            prevDept = 0
            If cmbDept.ListIndex > -1 Then
                If cmbDept.ItemData(cmbDept.ListIndex) > 0 Then
                    prevDept = cmbDept.ItemData(cmbDept.ListIndex)
                End If
            End If
            cmbDeptLoad = True
            txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
            Call LoadBox(cmbDept, txtSQL$, 0)
            'Reset to previous selection
            Call ChooseItem(cmbDept, prevDept)
        End If
    End If
End Sub
Private Sub cmbDept_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevDept As Integer
    If cmbDeptLoad = False Then
        If Trim$(cmbOffice.Text) <> "" Then
            'Save value of previous entry
            prevDept = 0
            If cmbDept.ListIndex > -1 Then
                If cmbDept.ItemData(cmbDept.ListIndex) > 0 Then
                    prevDept = cmbDept.ItemData(cmbDept.ListIndex)
                End If
            End If
            cmbDeptLoad = True
            txtSQL$ = "SELECT department_id, department FROM dbo.department (nolock) where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
            Call LoadBox(cmbDept, txtSQL$, 0)
            'Reset to previous selection
            Call ChooseItem(cmbDept, prevDept)
        End If
    End If
End Sub
Private Sub cmbOffice_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmbOffice_DropDown()
    Dim prevOffice As Integer
    cmbDeptLoad = False
    cmbDept.clear
    If cmbOfficeLoad = False Then
        If Trim$(cmbComp.Text) <> "" Then
            'Save value of previous entry
            prevOffice = 0
            If cmbOffice.ListIndex > -1 Then
                If cmbOffice.ItemData(cmbOffice.ListIndex) > 0 Then
                    prevOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
                End If
            End If
            cmbOfficeLoad = True
            txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) where company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY office_name"
            Call LoadBox(cmbOffice, txtSQL$, 0)
            'Reset to previous selection
            Call ChooseItem(cmbOffice, prevOffice)
        End If
    End If
End Sub
Private Sub cmbOffice_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim prevOffice As Integer
    cmbDeptLoad = False
    cmbDept.clear
    If cmbOfficeLoad = False Then
        If Trim$(cmbComp.Text) <> "" Then
            'Save value of previous entry
            prevOffice = 0
            If cmbOffice.ListIndex > -1 Then
                If cmbOffice.ItemData(cmbOffice.ListIndex) > 0 Then
                    prevOffice = cmbOffice.ItemData(cmbOffice.ListIndex)
                End If
            End If
            cmbOfficeLoad = True
            txtSQL$ = "SELECT office_id, office_name FROM dbo.office (nolock) where company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY office_name"
            Call LoadBox(cmbOffice, txtSQL$, 0)
            'Reset to previous selection
            Call ChooseItem(cmbOffice, prevOffice)
        End If
    End If
End Sub
Private Sub cmbSecCode_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmbSecCode_DropDown()
Dim prevSecCode As Integer
    If cmbSecCodeLoad = False Then
        'Save value of previous entry
        prevSecCode = 0
        If cmbSecCode.ListIndex > -1 Then
            If cmbSecCode.ItemData(cmbSecCode.ListIndex) > 0 Then
                prevSecCode = cmbSecCode.ItemData(cmbSecCode.ListIndex)
            End If
        End If
        cmbSecCodeLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'SECURITY CODE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbSecCode, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbSecCode, prevSecCode)
    End If
End Sub
Private Sub cmbSecCode_KeyDown(KeyCode As Integer, Shift As Integer)
Dim prevSecCode As Integer
    If cmbSecCodeLoad = False Then
        'Save value of previous entry
        prevSecCode = 0
        If cmbSecCode.ListIndex > -1 Then
            If cmbSecCode.ItemData(cmbSecCode.ListIndex) > 0 Then
                prevSecCode = cmbSecCode.ItemData(cmbSecCode.ListIndex)
            End If
        End If
        cmbSecCodeLoad = True
        txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'SECURITY CODE' AND id > 0 ORDER BY description"
        Call LoadBox(cmbSecCode, txtSQL$, 0)
        'Reset to previous selection
        Call ChooseItem(cmbSecCode, prevSecCode)
    End If
End Sub
Private Sub DataRepeater1_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 7 Then
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
    Select Case Index
        Case 15, 17:
            txtItem(Index).Text = Format(txtItem(Index).Text, "mmm d yyyy")
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)

    Dim sid_old     As String
    Dim sid_new     As String
    
    Dim i           As Integer
    Dim g           As Long
    Dim usrUID      As Long
    Dim j           As Long
    Dim clRS        As ADODB.Recordset
    
    Dim rcom$
    Dim rval&
    Dim txtSQL$
    Dim x           As String
    Dim vcomma      As String
    
    Dim cib     As New clsInputBox
    Dim m       As VbMsgBoxResult
    
    Const NOQUOTE   As Integer = 0
    Const QUOTE     As Integer = 1
    Const RECS      As Integer = 27

    On Error Resume Next
    ugrpRS.Move 0   'Reposition the data repeater
    
    On Error GoTo FLMENU_ERR
    
'Adding a new user :
    'gModify = False
    'gSaveAs = False

'Modifying a user :
    'gModify = True
    'gSaveAs = False

'Save as... :
    'gModify = False
    'gSaveAs = True

    Select Case Index
    Case 0:  'save

        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter a User Name before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim(txtItem(2).Text)) <= 0 Then
            Call MsgBox("Enter a Last Name before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbSecCode.ListIndex < 0 Then
            Call MsgBox("Select a Security Code before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim(txtItem(3).Text)) <= 0 And cmbSecCode.List(cmbSecCode.ListIndex) <> "DENY" Then
            Call MsgBox("Enter a First Name before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If CalcLen(Me.txtItem(12)) < 1 Then
            MsgBox "Enter a E-Mail address before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        If cmbOffice.ListIndex < 0 Then
            Call MsgBox("Select an Office before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        ElseIf cmbOffice.ItemData(cmbOffice.ListIndex) < 1 Then
            Call MsgBox("Select an Office before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If cmbDept.ListIndex < 0 Then
            Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        ElseIf cmbDept.ItemData(cmbDept.ListIndex) < 1 Then
            Call MsgBox("A Department must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If InStr(cmbDept.Text, "Sales Reps") > 0 Then
            If lstTerritories.selCount > 0 Then
                Call MsgBox("Please deselect user territories before saving.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If lstBrands.selCount > 0 Then
                Call MsgBox("Please deselect Brands before saving.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If lstProductTypes.selCount > 0 Then
                Call MsgBox("Please deselect Product Types before saving.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If lstTourClassifications.selCount > 0 Then
                Call MsgBox("Please deselect Tour Classifications before saving.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
               
        'setup data entry variables and move data into array
        ReDim svar(RECS) As String     'value of field
        ReDim nvar(RECS) As String   'name of field
        ReDim qvar(RECS) As Integer  'quotes or not
        
        For i = 0 To 19
            nvar(i) = txtItem(i).Tag
            svar(i) = FixQuote(txtItem(i).Text)
            If Len(svar(i)) <= 0 Then
                svar(i) = "NULL"
                qvar(i) = NOQUOTE
            Else
                qvar(i) = QUOTE
            End If
        Next i
        
        'Group(not used in system - can be removed)
        nvar(19) = "usr_group"
        qvar(19) = QUOTE
        svar(19) = 0
        
        nvar(20) = "usr_name"
        qvar(20) = QUOTE
        svar(20) = FixQuote(txtItem(3).Text & " " & txtItem(2).Text)
        
        nvar(21) = "company_code"
        qvar(21) = NOQUOTE
        svar(21) = cmbComp.ItemData(cmbComp.ListIndex)
        
        nvar(22) = "secure_code"
        qvar(22) = QUOTE
        svar(22) = Trim$(cmbSecCode.Text)
        
        nvar(23) = "office_id"
        qvar(23) = QUOTE
        svar(23) = cmbOffice.ItemData(cmbOffice.ListIndex)
        
        nvar(24) = "department_id"
        qvar(24) = QUOTE
        svar(24) = cmbDept.ItemData(cmbDept.ListIndex)
        
        nvar(25) = "disabled"
        qvar(25) = NOQUOTE
        svar(25) = Me.chkDisabled
        
        nvar(26) = "pwdNeverExpires"
        qvar(26) = NOQUOTE
        svar(26) = Me.chkPwdNeverExpires
        
        nvar(27) = "usr_hours_used"
        qvar(27) = NOQUOTE
        svar(27) = Me.chkAllowStaging
        
        If gMODIFY Then
            'build transaction
            txtSQL$ = "UPDATE users set"
            For i = 0 To RECS
                If i > 0 Then
                    vcomma = ", "
                Else
                    vcomma = " "
                End If
    
                If qvar(i) = QUOTE Then
                    txtSQL$ = txtSQL$ & vcomma & nvar(i) & "= '" & svar(i) & "'"
                Else
                    txtSQL$ = txtSQL$ & vcomma & nvar(i) & "= " & svar(i)
                End If
            Next i
            txtSQL$ = txtSQL$ & " WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        Else
            Me.Tag = Trim$(txtItem(0).Text)
          
            'build transaction
            txtSQL$ = "INSERT INTO users ("
            For i = 0 To RECS
                If i > 0 Then
                    txtSQL$ = txtSQL$ & ", " & nvar(i)
                Else
                    txtSQL$ = txtSQL$ & nvar(i)
                End If
            Next i
            txtSQL$ = txtSQL$ & ") VALUES ("
            For i = 0 To RECS
                If i > 0 Then
                    vcomma = ", "
                Else
                    vcomma = " "
                End If
    
                If qvar(i) = QUOTE Then
                    txtSQL$ = txtSQL$ & vcomma & "'" & svar(i) & "'"
                Else
                    txtSQL$ = txtSQL$ & vcomma & svar(i)
                End If
            Next i
            txtSQL$ = txtSQL$ & ")"
        End If
        sid_old = Me.Tag
        sid_new = Trim$(txtItem(0).Text)
        
        If gMODIFY Then
            If (Len(sid_old) > 0 And Len(sid_new) > 0 And sid_old <> sid_new) Then
                txtSQL$ = txtSQL$ & "; update dbo.users set odyssey_password = EncryptByPassPhrase('" & gPasswordEncryptionPhrase & "', '" & gDefaultPassword & "') WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
            End If
            
            If sid_old = sid_new Then
                'Update the office/department in trip_header for this user
                If prevOffice <> cmbOffice.ItemData(cmbOffice.ListIndex) Or prevDept <> cmbDept.ItemData(cmbDept.ListIndex) Then
                    txtSQL$ = txtSQL$ & "; Update dbo.trip_header " & _
                                    " Set dbo.trip_header.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & _
                                    ", dbo.trip_header.department_id = " & cmbDept.ItemData(cmbDept.ListIndex) & _
                                    " Where dbo.trip_header.creator_id = '" & FixQuote(Me.Tag) & "'"
                End If
            End If
        Else
            txtSQL$ = txtSQL$ & "; update dbo.users set odyssey_password = EncryptByPassPhrase('" & gPasswordEncryptionPhrase & "', '" & gDefaultPassword & "') WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        End If
                
        If Len(sid_old) > 0 And Len(sid_new) > 0 And sid_old <> sid_new Then
            'exec usp_usr_id_update sid_old,sid_new
            txtSQL$ = txtSQL$ & "; exec dbo.usp_usr_id_update '" & FixQuote(sid_old) & "', '" & FixQuote(sid_new) & "'"
        End If
        
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_territories WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_brands WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_product_types WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_tour_markets WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_tour_classifications WHERE usr_id = '" & FixQuote(Me.Tag) & "'"
        
        'On a "Save As..." do not copy the sales territories and branding attributes of the original user
        If gSAVEAS = False Then
            If lstTerritories.selCount > 0 Then
                For i = 0 To lstTerritories.ListCount - 1
                    If lstTerritories.Selected(i) = True Then
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_territories (usr_id, territory_id) "
                        txtSQL$ = txtSQL$ & "VALUES ('" & svar(0) & "', " & lstTerritories.ItemData(i) & ")"
                    End If
                Next i
            End If
            
            If lstBrands.selCount > 0 Then
                For i = 0 To lstBrands.ListCount - 1
                    If lstBrands.Selected(i) = True Then
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_brands (usr_id, brand_id) "
                        txtSQL$ = txtSQL$ & "VALUES ('" & svar(0) & "', " & lstBrands.ItemData(i) & ")"
                    End If
                Next i
            End If
            
            If lstProductTypes.selCount > 0 Then
                For i = 0 To lstProductTypes.ListCount - 1
                    If lstProductTypes.Selected(i) = True Then
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_product_types (usr_id, pckg_type) "
                        txtSQL$ = txtSQL$ & "VALUES ('" & svar(0) & "', " & lstProductTypes.ItemData(i) & ")"
                    End If
                Next i
            End If
            
            If lstTourMarkets.selCount > 0 Then
                For i = 0 To lstTourMarkets.ListCount - 1
                    If lstTourMarkets.Selected(i) = True Then
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_tour_markets (usr_id, tour_market_id) "
                        txtSQL$ = txtSQL$ & "VALUES ('" & svar(0) & "', " & lstTourMarkets.ItemData(i) & ")"
                    End If
                Next i
            End If
            
            If lstTourClassifications.selCount > 0 Then
                For i = 0 To lstTourClassifications.ListCount - 1
                    If lstTourClassifications.Selected(i) = True Then
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_tour_classifications (usr_id, tour_classification_id) "
                        txtSQL$ = txtSQL$ & "VALUES ('" & svar(0) & "', " & lstTourClassifications.ItemData(i) & ")"
                    End If
                Next i
            End If
        End If
        
        'Save As.....
        If gSAVEAS = True And gMODIFY = False Then
            usrUID = 0
        Else
            usrUID = intNullToZero(Me.txtItem(20))
        End If
        
        'execute transaction
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            'only update security settings on LIVE database
            If gDBIdx <> 0 Then GoTo FLMENU_SAVE_OK
            If usrUID = 0 Then
                x = "select usr_uid from dbo.users (nolock) where usr_id='" & FixQuote(Me.Tag) & "'"
                If ATTEMPT(0, QUERY, x, True) > 0 Then
                    usrUID = RECSET(0)("usr_uid")
                Else
                    MsgBox "Error saving user. Contact Helpdesk." & Me.Tag, vbInformation, GetAppTitle
                End If
            End If
            If usrUID > 0 Then
                txtSQL$ = "DELETE FROM dbo.secGroupUsers where usr_uid=" & usrUID
                Set clRS = ugrpRS.Clone
                With clRS
                    .MoveFirst
                    Do Until .EOF
                        If ![useit] Then
                            txtSQL$ = txtSQL$ & "; INSERT INTO dbo.secGroupUsers " & _
                                "( usr_uid,group_id,read_access,modify_access,delete_access,disabled) " & _
                                "VALUES (" & usrUID & " , " & ![group_id] & "," & _
                                BoolToInt(![read_access]) & "," & _
                                BoolToInt(![modify_access]) & "," & _
                                BoolToInt(![delete_access]) & ",0)"
                        End If
                        .MoveNext
                    Loop
                End With
                txtSQL$ = txtSQL$ & "; DELETE FROM dbo.secRowGroupUsers where usr_uid=" & usrUID
                If Me.lstRowGroups.selCount > 0 Then
                    For i = 0 To Me.lstRowGroups.ListCount - 1
                        If Me.lstRowGroups.Selected(i) Then
                            g = GetIdxPart(Me.lstRowGroups.List(i))
                            txtSQL$ = txtSQL$ & "; INSERT INTO dbo.secRowGroupUsers " & _
                                "( usr_uid,sec_rowgroup_id) " & _
                                "VALUES (" & usrUID & ", " & g & ")"
                        End If
                    Next i
                End If
                txtSQL$ = txtSQL$ & "; DELETE FROM dbo.user_departments where usr_uid=" & usrUID
                txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_departments " & _
                    "(usr_uid,department_id,display_order) " & _
                    "VALUES (" & usrUID & "," & _
                    cmbDept.ItemData(cmbDept.ListIndex) & _
                    ",0)"
                j = 1
                'With Me.lstODep
                '    For i = 0 To .ListCount - 1
                '        If .Selected(i) And .ItemData(i) <> cmbDept.ItemData(cmbDept.ListIndex) Then
                '            txtSQL$ = txtSQL$ & "; INSERT INTO dbo.user_departments " & _
                '                "(usr_uid,department_id,display_order) " & _
                '                "VALUES (" & usrUID & "," & _
                '                .ItemData(i) & "," & j & ")"
                '            j = j + 1
                '            End If
                '    Next i
                'End With
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then GoTo FLMENU_SAVE_OK
            End If
        End If
    Case 2:
            With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New User ID:"
            .BoxDataType = ibxText
            .TextLengthMax = 50
            .TextLengthMin = 1
            .UseTextLengthRange = True
            .ConvertUppercase = False
            .TextExcludeCharacters = "%&$[]^"
            .InputBoxValue txtItem(0).Text, rcom$, m
        End With
        If m = vbCancel Then Exit Sub
        
        If rcom$ <> "" Then
            'set field value
            txtItem(0).Text = rcom$     'Set New user id
            
            'set flags and save data
            gMODIFY = False
            gSAVEAS = True
            Call flemnu_Click(0)   'save new
        End If

    End Select
    GoTo FLMENU_END
    
FLMENU_SAVE_OK:
    Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
    flemnu(0).enabled = False
    btnsel(0).enabled = False
FLMENU_END:
    On Error Resume Next
    Me.Hide
    Set clRS = Nothing
    Exit Sub
FLMENU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo FLMENU_END
    
End Sub
Private Function GetIdxPart(strOptString As String) As Long
    Dim l   As Long
    Dim b   As Long
    Dim i   As Long
    Dim x   As String
    
    On Error Resume Next
    
    GetIdxPart = 0
    x = Trim$(strOptString)
    l = Len(x)
    If l > 0 Then
        i = l - 2
        b = 0
        Do Until b > 0 Or i < 1
            If mId$(x, i, 1) = "(" Then
                b = i
            Else
                i = i - 1
            End If
        Loop
        If b > 0 Then
            GetIdxPart = CLng(mId$(x, b + 1, l - (b + 1)))
        End If
    End If
End Function
Private Sub LoadUserGroups(txtUsr As Long)

    Dim i       As Integer
    Dim g       As Long
    Dim b       As Boolean
    Dim rsSQL   As String
    Dim rs      As ADODB.Recordset
    Dim f       As ADODB.Field
    Dim m       As Boolean
    
    Set rs = New ADODB.Recordset
    Set ugrpRS = Nothing
    Set ugrpRS = New ADODB.Recordset
    
    With grpRS
        ugrpRS.fields.Append "group_id", adInteger, 4, adFldMayBeNull
        ugrpRS.fields.Append "group_name", adVarChar, 100, adFldMayBeNull
        ugrpRS.fields.Append "useit", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "read_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "modify_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.fields.Append "delete_access", adBoolean, 4, adFldMayBeNull
        ugrpRS.Open
        .MoveFirst
        Do Until .EOF
            ugrpRS.AddNew
            ugrpRS("useit") = False
            ugrpRS("read_access") = False
            ugrpRS("modify_access") = False
            ugrpRS("delete_access") = False
            ugrpRS("group_id") = ![group_id]
            ugrpRS("group_name") = ![group_name]
            ugrpRS.Update
            .MoveNext
        Loop
    End With
    
    rsSQL = "select * from dbo.secGroupUsers (nolock) where usr_uid=" & txtUsr
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        Do Until .EOF
            ugrpRS.MoveFirst
            m = False
            Do Until ugrpRS.EOF Or m
                If ugrpRS("group_id") = ![group_id] Then
                    m = True
                    ugrpRS("useit") = True
                    ugrpRS("read_access") = ![read_access]
                    ugrpRS("modify_access") = ![modify_access]
                    ugrpRS("delete_access") = ![delete_access]
                    ugrpRS.Update
                Else
                    ugrpRS.MoveNext
                End If
            Loop
            .MoveNext
        Loop
        ugrpRS.MoveFirst
    End With
    rs.Close
    Set rs = Nothing
    Set Me.DataRepeater1.DataSource = ugrpRS
    Me.DataRepeater1.Refresh
    
End Sub
Private Sub LoadUserRowGroups(txtUsr As Long)

    Dim i       As Integer
    Dim g       As Long
    Dim b       As Boolean
    Dim rsSQL   As String
    Dim rs      As ADODB.Recordset
    
    For i = 0 To Me.lstRowGroups.ListCount - 1
        Me.lstRowGroups.Selected(i) = False
    Next i
    
    Set rs = New ADODB.Recordset
    rsSQL = "select * from dbo.secRowGroupUsers (nolock) where usr_uid=" & txtUsr
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        Do Until .EOF
            i = 0
            Do Until (i > Me.lstRowGroups.ListCount - 1)
                g = GetIdxPart(Me.lstRowGroups.List(i))
                If g = rs![sec_rowgroup_id] Then
                    Me.lstRowGroups.Selected(i) = True
                    i = Me.lstRowGroups.ListCount + 1
                Else
                    i = i + 1
                End If
            Loop
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
End Sub
Private Sub LoadUserDepartments(txtUsr As Long)
    Dim rs          As ADODB.Recordset
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    On Error GoTo LUD_ERR
    
    x = "select * from dbo.user_departments (nolock) where usr_uid=" & txtUsr
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    With rs
        If .EOF Then
            SetDeptChecked RECSET(0)("department_id").Value, True
        Else
            Do Until .EOF
                SetDeptChecked .fields("department_id").Value, True
                .MoveNext
            Loop
        End If
    End With
LUD_END:
    On Error Resume Next
    SetMousePointer osp
    Set rs = Nothing
    Exit Sub
LUD_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LUD_END
End Sub
Private Sub SetDeptChecked(deptID As Long, onOrOff As Boolean)
    Dim i   As Integer
    Dim f   As Boolean
    i = 0
    f = False
    
    'Unselect all previously selected departments
    For i = 0 To Me.lstODep.ListCount - 1
        Me.lstODep.Selected(i) = False
    Next i
    
    i = 0
    
    'Select the matching department
    With Me.lstODep
        Do Until f Or i > .ListCount - 1
            If .ItemData(i) = deptID Then
                .Selected(i) = onOrOff
                f = True
            Else
                i = i + 1
            End If
        Loop
    End With
End Sub
Private Sub LoadGroups()

    Dim rsSQL       As String
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim f           As ADODB.Field
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    rsOpen = False
    On Error GoTo LMC_ERR
    SetMousePointer vb6Hourglass
    
    rsSQL = "select * from dbo.secGroups (nolock) " & _
        "order by group_name"
    Set rs = New ADODB.Recordset
    Set grpRS = New ADODB.Recordset
    rs.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        For Each f In .fields
            grpRS.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
        Next
        grpRS.Open
        Do Until .EOF
            grpRS.AddNew
            For Each f In .fields
                grpRS(f.Name).Value = f.Value
            Next
            grpRS.Update
            .MoveNext
        Loop
    End With
    
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LMC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LMC_END
End Sub
Private Sub LoadRowGroups()

    Dim rsSQL       As String
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo LMC_ERR
    
    rsSQL = "select * from dbo.secRowGroups (nolock) " & _
        "order by secrowgroup_name"
    Set grpRowRS = New ADODB.Recordset
    grpRowRS.Open rsSQL, gDB, adOpenForwardOnly, adLockReadOnly
    Me.lstRowGroups.clear
    
    With grpRowRS
        Do Until .EOF
            x = ![secrowgroup_name]
            x = x & " (" & ![secrowgroup_id] & ")"
            Me.lstRowGroups.AddItem x
            .MoveNext
        Loop
    End With
    
LMC_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
LMC_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LMC_END
End Sub
Private Sub LoadOfficesDepartments()

    Dim x       As String
    Dim i       As Integer
    Dim rs      As ADODB.Recordset
    Dim osp     As VB6MousePointer
    
    osp = GetMousePointer
    On Error GoTo LOD_ERR
    
    SetMousePointer vb6Hourglass
    x = "select " & _
        "office_name + '/' + department as OfficeDepartment, " & _
        "d.office_id , d.department_id " & _
        "from dbo.department (nolock) as d " & _
        "inner join dbo.office (nolock) as o on d.office_id=o.office_id " & _
        "order by office_name,d.department"
    Me.lstODep.clear
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    i = 0
    With rs
        Do Until .EOF
            x = Trim$(![OfficeDepartment])
            Me.lstODep.AddItem x
            Me.lstODep.ItemData(i) = ![department_id]
            i = i + 1
            .MoveNext
        Loop
    End With
    
LOD_END:
    On Error Resume Next
    SetMousePointer osp
    Set rs = Nothing
    Exit Sub
LOD_ERR:
    Ehandler Err.Number, Err.Description, "Error loading offices/departments."
    GoTo LOD_END
End Sub
Private Sub SetVisFrame(tKey As String)
    
    Dim i       As Integer
    
    For i = Me.fme.LBound To Me.fme.UBound
        Me.fme(i).Visible = False
    Next i
    
    Select Case tKey
        Case "SEC"
            Me.fme(5).Visible = True
        Case "ROW"
            Me.fme(6).Visible = True
        Case "DEPT"
            Me.fme(7).Visible = True
        Case "TERR"        'Sales Rep Territories Tab
            Me.fme(0).Visible = True
        Case "BRAND"       'Brands Tab
            Me.fme(1).Visible = True
        Case "PCKG"  'Package Types Tab
            Me.fme(2).Visible = True
        Case "MKT" 'Tour Markets Tab
            Me.fme(3).Visible = True
        Case "CLASS"  'Tour Classifications Tab
            Me.fme(4).Visible = True
    End Select
    btnsel(0).enabled = True

End Sub

