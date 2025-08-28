VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSupplier 
   Caption         =   "Suppliers"
   ClientHeight    =   10710
   ClientLeft      =   1365
   ClientTop       =   915
   ClientWidth     =   9000
   ForeColor       =   &H80000008&
   Icon            =   "frmsupplier.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10710
   ScaleWidth      =   9000
   Begin VB.TextBox txtInstructions 
      BackColor       =   &H0080FFFF&
      Height          =   1935
      Left            =   600
      MultiLine       =   -1  'True
      TabIndex        =   172
      Top             =   360
      Width           =   6855
   End
   Begin VB.TextBox TxtModifiedDate 
      Enabled         =   0   'False
      Height          =   375
      Left            =   4080
      TabIndex        =   155
      Top             =   10200
      Width           =   2295
   End
   Begin VB.TextBox TxtModifier 
      Enabled         =   0   'False
      Height          =   375
      Left            =   1080
      TabIndex        =   154
      Top             =   10200
      Width           =   1575
   End
   Begin VB.TextBox TxtCreatedDate 
      Enabled         =   0   'False
      Height          =   405
      Left            =   4080
      TabIndex        =   152
      Top             =   9720
      Width           =   2295
   End
   Begin VB.TextBox TxtCreator 
      Enabled         =   0   'False
      Height          =   375
      Left            =   1080
      TabIndex        =   151
      Top             =   9720
      Width           =   1575
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   3
      Left            =   7320
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2640
      Width           =   1335
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2640
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdSup 
      Height          =   2415
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   4260
      _Version        =   393216
      FocusRect       =   2
      HighLight       =   2
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   8640
      Top             =   840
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
      Left            =   8640
      Top             =   1680
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin VB.Frame Frame1 
      Caption         =   "Supplier Details"
      Height          =   6495
      Left            =   120
      TabIndex        =   4
      Top             =   3120
      Width           =   8655
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   9
         Left            =   240
         TabIndex        =   157
         Top             =   960
         Width           =   8175
         Begin VB.CommandButton cmdInstructions 
            Caption         =   "Show Instructions"
            Height          =   315
            Left            =   6120
            TabIndex        =   171
            Top             =   2565
            Width           =   1695
         End
         Begin VB.CommandButton cmdSaveRollup 
            Caption         =   "Save RollUp"
            Enabled         =   0   'False
            Height          =   315
            Left            =   3000
            TabIndex        =   170
            Top             =   2565
            Width           =   1215
         End
         Begin VB.CommandButton cmdEditRollup 
            Caption         =   "Edit RollUp"
            Enabled         =   0   'False
            Height          =   315
            Left            =   360
            TabIndex        =   169
            Top             =   2565
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteRollup 
            Caption         =   "Delete RollUp"
            Enabled         =   0   'False
            Height          =   315
            Left            =   4320
            TabIndex        =   168
            Top             =   2565
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddRollup 
            Caption         =   "Add RollUp"
            Enabled         =   0   'False
            Height          =   315
            Left            =   1680
            TabIndex        =   167
            Top             =   2565
            Width           =   1215
         End
         Begin MSFlexGridLib.MSFlexGrid grdRollup 
            Height          =   1095
            Left            =   360
            TabIndex        =   166
            Top             =   1440
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   1931
            _Version        =   393216
            Cols            =   6
            FixedCols       =   0
            Enabled         =   0   'False
            ScrollBars      =   2
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   315
            Left            =   4440
            TabIndex        =   165
            Top             =   1080
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CustomFormat    =   "MMYYYY"
            Format          =   77856771
            CurrentDate     =   42108
         End
         Begin VB.ComboBox cboRollupOption 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1560
            TabIndex        =   163
            Top             =   1080
            Width           =   1335
         End
         Begin VB.CheckBox chkPPO 
            Caption         =   "Indicates if the supplier is a Pre_purchase supplier"
            Enabled         =   0   'False
            Height          =   255
            Left            =   3960
            TabIndex        =   159
            Top             =   360
            Width           =   3975
         End
         Begin VB.CheckBox chkExcludeFromTM 
            Caption         =   "Exclude supplier from Tour Margin Journal"
            Enabled         =   0   'False
            Height          =   255
            Left            =   360
            TabIndex        =   158
            Top             =   360
            Width           =   3375
         End
         Begin VB.Label Label12 
            Caption         =   "Effective Date"
            Height          =   255
            Left            =   3240
            TabIndex        =   164
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label Label11 
            Caption         =   "Rollup Option"
            Height          =   255
            Left            =   360
            TabIndex        =   162
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label Label10 
            Caption         =   "Supplier Purchase Order Rollup"
            Height          =   255
            Left            =   120
            TabIndex        =   161
            Top             =   800
            Width           =   2655
         End
         Begin VB.Line Line2 
            X1              =   0
            X2              =   8160
            Y1              =   720
            Y2              =   720
         End
         Begin VB.Label Label9 
            Caption         =   "Odyssey to Sage extract parameters"
            Height          =   255
            Left            =   120
            TabIndex        =   160
            Top             =   120
            Width           =   2655
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   1
         Left            =   240
         TabIndex        =   17
         Top             =   4440
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   33
            Left            =   2400
            TabIndex        =   94
            Tag             =   "general_title"
            Top             =   420
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   35
            Left            =   2400
            TabIndex        =   93
            Tag             =   "general_fax"
            Top             =   1300
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   36
            Left            =   2400
            TabIndex        =   71
            Tag             =   "general_phone"
            Top             =   1020
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   34
            Left            =   2400
            TabIndex        =   67
            Tag             =   "general_email"
            Top             =   720
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   32
            Left            =   2400
            TabIndex        =   66
            Tag             =   "general_manager"
            Top             =   120
            Width           =   4300
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   20
            Left            =   1800
            TabIndex        =   96
            Top             =   1330
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   2
            Left            =   1800
            TabIndex        =   95
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Email "
            Height          =   255
            Index           =   35
            Left            =   1680
            TabIndex        =   70
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   37
            Left            =   1560
            TabIndex        =   69
            Top             =   1050
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Name"
            Height          =   255
            Index           =   39
            Left            =   1680
            TabIndex        =   68
            Top             =   120
            Width           =   615
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   5
         Left            =   240
         TabIndex        =   138
         Top             =   4440
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   55
            Left            =   2400
            TabIndex        =   143
            Tag             =   "general_manager"
            Top             =   120
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   57
            Left            =   2400
            TabIndex        =   142
            Tag             =   "general_email"
            Top             =   720
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   58
            Left            =   2400
            TabIndex        =   141
            Tag             =   "general_phone"
            Top             =   1020
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   59
            Left            =   2400
            TabIndex        =   140
            Tag             =   "general_fax"
            Top             =   1305
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   56
            Left            =   2400
            TabIndex        =   139
            Tag             =   "general_title"
            Top             =   420
            Width           =   4300
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Name"
            Height          =   255
            Index           =   56
            Left            =   1680
            TabIndex        =   148
            Top             =   120
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   52
            Left            =   1560
            TabIndex        =   147
            Top             =   1050
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Email "
            Height          =   255
            Index           =   51
            Left            =   1680
            TabIndex        =   146
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   44
            Left            =   1800
            TabIndex        =   145
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   30
            Left            =   1800
            TabIndex        =   144
            Top             =   1335
            Width           =   495
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   1
         Left            =   240
         TabIndex        =   13
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   9
            Left            =   1440
            TabIndex        =   117
            Tag             =   "web_page"
            Top             =   1850
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   8
            Left            =   6360
            TabIndex        =   31
            Tag             =   "loc_state"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   7
            Left            =   6360
            TabIndex        =   30
            Tag             =   "zip"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   6
            Left            =   1440
            TabIndex        =   29
            Tag             =   "country"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   5
            Left            =   1440
            TabIndex        =   22
            Tag             =   "city"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   4
            Left            =   1440
            TabIndex        =   21
            Tag             =   "address_3"
            Top             =   984
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   3
            Left            =   1440
            TabIndex        =   20
            Tag             =   "address_2"
            Top             =   696
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   2
            Left            =   1440
            TabIndex        =   19
            Tag             =   "address_1"
            Top             =   408
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   1
            Left            =   1440
            TabIndex        =   18
            Tag             =   "loc_contact"
            Top             =   120
            Width           =   1575
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Web page"
            Height          =   255
            Left            =   120
            TabIndex        =   118
            Top             =   1850
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   4
            Left            =   4920
            TabIndex        =   33
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip"
            Height          =   255
            Index           =   3
            Left            =   4920
            TabIndex        =   32
            Top             =   1272
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Country"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   28
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "City"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   27
            Top             =   1275
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 3"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   26
            Top             =   990
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 2"
            Height          =   255
            Index           =   8
            Left            =   120
            TabIndex        =   25
            Top             =   690
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 1"
            Height          =   255
            Index           =   9
            Left            =   120
            TabIndex        =   24
            Top             =   405
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contact"
            Height          =   255
            Index           =   10
            Left            =   720
            TabIndex        =   23
            Top             =   120
            Width           =   615
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   8
         Left            =   240
         TabIndex        =   125
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   54
            Left            =   1920
            TabIndex        =   127
            Tag             =   "address_1"
            Top             =   1560
            Width           =   4455
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   19
            Left            =   1920
            TabIndex        =   135
            Tag             =   "check_type"
            Top             =   600
            Width           =   2655
         End
         Begin VB.OptionButton optPay 
            Caption         =   "EFT"
            Enabled         =   0   'False
            Height          =   255
            Index           =   1
            Left            =   3120
            TabIndex        =   134
            Top             =   170
            Width           =   975
         End
         Begin VB.OptionButton optPay 
            Caption         =   "Cheque"
            Enabled         =   0   'False
            Height          =   255
            Index           =   0
            Left            =   1920
            TabIndex        =   133
            Top             =   170
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   53
            Left            =   1920
            TabIndex        =   128
            Tag             =   "loc_contact"
            Top             =   1260
            Width           =   2655
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   52
            Left            =   1920
            TabIndex        =   126
            Tag             =   "address_2"
            Top             =   960
            Width           =   2655
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Cheque Type"
            Height          =   255
            Index           =   50
            Left            =   600
            TabIndex        =   136
            Tag             =   "Cheque Type"
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Payment Method"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   132
            Top             =   170
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank BSB"
            Height          =   255
            Index           =   55
            Left            =   840
            TabIndex        =   131
            Top             =   960
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank Account No"
            Height          =   255
            Index           =   54
            Left            =   240
            TabIndex        =   130
            Top             =   1245
            Width           =   1455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank Account Title"
            Height          =   255
            Index           =   53
            Left            =   120
            TabIndex        =   129
            Top             =   1530
            Width           =   1575
         End
      End
      Begin VB.CheckBox chkInactive 
         Caption         =   "Inactive"
         Enabled         =   0   'False
         Height          =   255
         Left            =   4920
         TabIndex        =   137
         Top             =   240
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   3
         Left            =   240
         TabIndex        =   12
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   20
            Left            =   1440
            TabIndex        =   119
            Top             =   1850
            Width           =   1880
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   18
            Left            =   6360
            TabIndex        =   34
            Tag             =   "bil_state"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   17
            Left            =   6360
            TabIndex        =   35
            Tag             =   "bil_zip"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   16
            Left            =   1440
            TabIndex        =   36
            Tag             =   "bil_country"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   15
            Left            =   1440
            TabIndex        =   37
            Tag             =   "bil_city"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   14
            Left            =   1440
            TabIndex        =   38
            Tag             =   "bil_address_3"
            Top             =   984
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   13
            Left            =   1440
            TabIndex        =   39
            Tag             =   "bil_address_2"
            Top             =   696
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   12
            Left            =   1440
            TabIndex        =   40
            Tag             =   "bil_address_1"
            Top             =   408
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   11
            Left            =   1440
            TabIndex        =   41
            Tag             =   "bil_contact"
            Top             =   120
            Width           =   1575
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "ABN/VAT"
            Height          =   255
            Left            =   360
            TabIndex        =   120
            Top             =   1845
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   13
            Left            =   4920
            TabIndex        =   42
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip"
            Height          =   255
            Index           =   12
            Left            =   4920
            TabIndex        =   43
            Top             =   1272
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Country"
            Height          =   255
            Index           =   14
            Left            =   120
            TabIndex        =   44
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "City"
            Height          =   255
            Index           =   15
            Left            =   120
            TabIndex        =   45
            Top             =   1272
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 3"
            Height          =   255
            Index           =   16
            Left            =   120
            TabIndex        =   46
            Top             =   990
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 2"
            Height          =   255
            Index           =   17
            Left            =   120
            TabIndex        =   47
            Top             =   690
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 1"
            Height          =   255
            Index           =   18
            Left            =   120
            TabIndex        =   48
            Top             =   405
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contact"
            Height          =   255
            Index           =   19
            Left            =   720
            TabIndex        =   49
            Top             =   120
            Width           =   615
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   7
         Left            =   240
         TabIndex        =   123
         Top             =   960
         Width           =   8175
         Begin VB.ListBox lstSupAmen 
            BackColor       =   &H00C0C0C0&
            Height          =   1620
            Left            =   120
            TabIndex        =   124
            Top             =   240
            Width           =   5415
         End
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   0
         Left            =   1560
         TabIndex        =   7
         Top             =   240
         Width           =   3135
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   2
         Left            =   240
         TabIndex        =   11
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   10
            Left            =   1920
            TabIndex        =   90
            Tag             =   "third_party_id"
            Top             =   720
            Width           =   3615
         End
         Begin VB.Label lblThirdBill 
            Caption         =   "All Billing information to Third Party Supplier"
            Height          =   285
            Left            =   1920
            TabIndex        =   122
            Top             =   1380
            Width           =   4095
         End
         Begin VB.Label lblThirdCorr 
            Caption         =   "All Correspondence delivered to Third Party"
            Height          =   285
            Left            =   1920
            TabIndex        =   121
            Top             =   1080
            Width           =   4095
         End
         Begin VB.Label lblThirdVouch 
            Caption         =   "All Vouchers printed with Third Party Supplier details"
            Height          =   285
            Left            =   1920
            TabIndex        =   92
            Top             =   1680
            Width           =   4095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Third Party Supplier"
            Height          =   255
            Index           =   43
            Left            =   240
            TabIndex        =   91
            Top             =   720
            Width           =   1575
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   4
         Left            =   240
         TabIndex        =   10
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   28
            Left            =   6360
            TabIndex        =   50
            Tag             =   "corr_state"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   27
            Left            =   6360
            TabIndex        =   51
            Tag             =   "corr_zip"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   26
            Left            =   1440
            TabIndex        =   52
            Tag             =   "corr_country"
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   25
            Left            =   1440
            TabIndex        =   53
            Tag             =   "corr_city"
            Top             =   1272
            Width           =   1575
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   24
            Left            =   1440
            TabIndex        =   54
            Tag             =   "corr_address_3"
            Top             =   984
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   23
            Left            =   1440
            TabIndex        =   55
            Tag             =   "corr_address_2"
            Top             =   696
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   22
            Left            =   1440
            TabIndex        =   56
            Tag             =   "corr_address_1"
            Top             =   408
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   21
            Left            =   1440
            TabIndex        =   57
            Tag             =   "corr_contact"
            Top             =   120
            Width           =   1575
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   22
            Left            =   4920
            TabIndex        =   58
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip"
            Height          =   255
            Index           =   21
            Left            =   4920
            TabIndex        =   59
            Top             =   1272
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Country"
            Height          =   255
            Index           =   23
            Left            =   120
            TabIndex        =   60
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "City"
            Height          =   255
            Index           =   24
            Left            =   120
            TabIndex        =   61
            Top             =   1275
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 3"
            Height          =   255
            Index           =   25
            Left            =   120
            TabIndex        =   62
            Top             =   990
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 2"
            Height          =   255
            Index           =   26
            Left            =   120
            TabIndex        =   63
            Top             =   690
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 1"
            Height          =   255
            Index           =   27
            Left            =   120
            TabIndex        =   64
            Top             =   405
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contact"
            Height          =   255
            Index           =   28
            Left            =   720
            TabIndex        =   65
            Top             =   120
            Width           =   615
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   5
         Left            =   240
         TabIndex        =   109
         Top             =   960
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   1455
            Index           =   29
            Left            =   1920
            TabIndex        =   110
            Tag             =   "comments"
            Top             =   360
            Width           =   5055
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Comment"
            Height          =   255
            Index           =   31
            Left            =   600
            TabIndex        =   111
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3015
         Index           =   6
         Left            =   240
         TabIndex        =   112
         Top             =   960
         Width           =   8175
         Begin VB.Frame Frame5 
            Caption         =   "Pricing"
            Height          =   2175
            Left            =   4680
            TabIndex        =   175
            Top             =   720
            Width           =   3255
            Begin MSFlexGridLib.MSFlexGrid grdPricing 
               Height          =   1815
               Left            =   240
               TabIndex        =   176
               Top             =   240
               Width           =   2895
               _ExtentX        =   5106
               _ExtentY        =   3201
               _Version        =   393216
               FixedCols       =   0
               ScrollBars      =   2
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Airline Class"
            Height          =   2175
            Left            =   480
            TabIndex        =   173
            Top             =   720
            Width           =   3255
            Begin MSFlexGridLib.MSFlexGrid grdAirClass 
               Height          =   1815
               Left            =   120
               TabIndex        =   174
               Top             =   240
               Width           =   2895
               _ExtentX        =   5106
               _ExtentY        =   3201
               _Version        =   393216
               FixedCols       =   0
               ScrollBars      =   2
            End
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   31
            Left            =   3720
            TabIndex        =   114
            Tag             =   "airline_no"
            Top             =   360
            Width           =   855
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   30
            Left            =   1440
            TabIndex        =   113
            Tag             =   "airline_code"
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Airline Number"
            Height          =   255
            Left            =   2400
            TabIndex        =   116
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Airline Code"
            Height          =   255
            Left            =   240
            TabIndex        =   115
            Top             =   360
            Width           =   1095
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   3495
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   6165
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   9
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Location"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Third Party"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Billing"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Correspondence"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Comments"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Airline Details"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Supplier Amenities"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Bank Details"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Sage"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   2
         Left            =   240
         TabIndex        =   16
         Top             =   4440
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   38
            Left            =   2400
            TabIndex        =   99
            Tag             =   "sales_title"
            Top             =   420
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   40
            Left            =   2400
            TabIndex        =   98
            Tag             =   "sales_fax"
            Top             =   1300
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   41
            Left            =   2400
            TabIndex        =   80
            Tag             =   "sales_phone"
            Top             =   1020
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   39
            Left            =   2400
            TabIndex        =   81
            Tag             =   "sales_email"
            Top             =   720
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   37
            Left            =   2400
            TabIndex        =   82
            Tag             =   "sales_manager"
            Top             =   120
            Width           =   4300
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   45
            Left            =   1800
            TabIndex        =   100
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   11
            Left            =   1680
            TabIndex        =   97
            Top             =   1330
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Email "
            Height          =   255
            Index           =   42
            Left            =   1680
            TabIndex        =   73
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   38
            Left            =   1560
            TabIndex        =   72
            Top             =   1050
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Name"
            Height          =   255
            Index           =   33
            Left            =   1560
            TabIndex        =   83
            Top             =   120
            Width           =   735
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   3
         Left            =   240
         TabIndex        =   15
         Top             =   4440
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   43
            Left            =   2400
            TabIndex        =   103
            Tag             =   "reservation_title"
            Top             =   420
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   45
            Left            =   2400
            TabIndex        =   101
            Tag             =   "reservation_fax"
            Top             =   1300
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   46
            Left            =   2400
            TabIndex        =   84
            Tag             =   "reservation_phone"
            Top             =   1020
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   44
            Left            =   2400
            TabIndex        =   85
            Tag             =   "reservation_email"
            Top             =   720
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   42
            Left            =   2400
            TabIndex        =   86
            Tag             =   "reservation_manager"
            Top             =   120
            Width           =   4300
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   48
            Left            =   1800
            TabIndex        =   104
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   49
            Left            =   1800
            TabIndex        =   102
            Top             =   1330
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Email "
            Height          =   255
            Index           =   29
            Left            =   1680
            TabIndex        =   76
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   34
            Left            =   1680
            TabIndex        =   75
            Top             =   1050
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Name"
            Height          =   255
            Index           =   41
            Left            =   1200
            TabIndex        =   74
            Top             =   120
            Width           =   1095
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   4
         Left            =   240
         TabIndex        =   14
         Top             =   4440
         Width           =   8175
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   48
            Left            =   2400
            TabIndex        =   107
            Tag             =   "accounts_title"
            Top             =   420
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   50
            Left            =   2400
            TabIndex        =   106
            Tag             =   "accounts_fax"
            Top             =   1300
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   51
            Left            =   2400
            TabIndex        =   87
            Tag             =   "accounts_phone"
            Top             =   1020
            Width           =   2415
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   49
            Left            =   2400
            TabIndex        =   88
            Tag             =   "accounts_email"
            Top             =   720
            Width           =   4300
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   47
            Left            =   2400
            TabIndex        =   89
            Tag             =   "accounts_manager"
            Top             =   120
            Width           =   4300
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   46
            Left            =   1800
            TabIndex        =   108
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   47
            Left            =   1800
            TabIndex        =   105
            Top             =   1330
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Email "
            Height          =   255
            Index           =   36
            Left            =   1680
            TabIndex        =   79
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   32
            Left            =   1560
            TabIndex        =   78
            Top             =   1050
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Name"
            Height          =   255
            Index           =   40
            Left            =   1440
            TabIndex        =   77
            Top             =   120
            Width           =   855
         End
      End
      Begin MSComctlLib.TabStrip TabStrip2 
         Height          =   2175
         Left            =   120
         TabIndex        =   9
         Top             =   4200
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   3836
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   5
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Location"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "FIT"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Reservations"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Accounts"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Other"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   5
         Tag             =   "1"
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Label Label8 
      Caption         =   "Modified on:"
      Height          =   375
      Left            =   3120
      TabIndex        =   156
      Top             =   10320
      Width           =   975
   End
   Begin VB.Label Label7 
      Caption         =   "Modified by:"
      Height          =   375
      Left            =   120
      TabIndex        =   153
      Top             =   10320
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Created on:"
      Height          =   255
      Left            =   3120
      TabIndex        =   150
      Top             =   9840
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Created by:"
      Height          =   255
      Left            =   120
      TabIndex        =   149
      Top             =   9840
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   9000
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9000
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open ..."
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
      Caption         =   "&Edit"
      Enabled         =   0   'False
      Index           =   1
      Visible         =   0   'False
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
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
         Caption         =   "Send &Message to Supplier"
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
         Caption         =   "&View Web Page"
         Enabled         =   0   'False
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   3
      Begin VB.Menu srtmnu 
         Caption         =   "By &ID #"
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Name"
         Checked         =   -1  'True
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &City"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   4
      Begin VB.Menu rptmnu 
         Caption         =   "&Supplier List Report ..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Supplier &Activity Report ..."
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Hotel Supplier &Passenger List Report"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmSupplier"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
' APP-324 KT 9/9/14 - Suppliers - Set up a table for airline classes used on the invoice
' APP-1160 KT 14/11/2014 - Supplier Activity Report interface
' APP-3384 - Subtask of APP-1866 - Rollup instructions needs to be updated KT 11/12/15
' APP-3642 KT 16/3/16 - Supplier Screen in Pre-Release is too large for users. Needs to be amended.
Dim saveFindTxt         As String
Dim mynode              As Node
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call ldrmnu_click(Index)
End Sub

Private Sub cmdInstructions_Click()

    If txtInstructions.Visible = False Then
        cmdInstructions.Caption = "Hide Instructions"
        'txtInstructions.Top = frmSupplier.Top + 100
        'txtInstructions.Left = frmSupplier.Left + 50
        txtInstructions.height = 1600
        txtInstructions.width = 7700
        txtInstructions.Text = "SAGE Rollup Instructions: " & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "Click on <Add Rollup>, select a rollup option, add the month/year the rollup option is effective from," & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "then click the <Save Rollup> button, and then <Save> button. More than one rollup option can be added" & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "although this is not encouraged. The effective date of the rollup will always apply from the 1st of the" & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "month/year entered, up to the effective date of any subsequent rollup. Refer to your supervisor for" & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "any changes or deletions to previously added rollup options.Canadian GST PO's for Hotels with Canadian" & vbCrLf
        txtInstructions.Text = txtInstructions.Text & "GST will ignore both rollup options. Full detail will be provided for legislative purposes."
        txtInstructions.Visible = True
    Else
        cmdInstructions.Caption = "Show Instructions"
        txtInstructions.Visible = False
    End If
    

End Sub


Private Sub edtmnu_Click(Index As Integer)
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If
    End Select
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox
Dim rcom$

    Select Case Index
    Case 0:   'open
        gCHANGE = False
        With cib
            .BoxCaption = "Open Supplier Info"
            .BoxPromptText = "Enter Supplier ID #:"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
        End With
            If m <> vbCancel Then
            If Val(rcom$) > 0 Then
                saveFindTxt$ = "SELECT supplier_id, supplier_id AS id, name, city_name FROM dbo.supplier_view WHERE supplier_id = " & rcom$
                Call LoadSup(saveFindTxt$)
                mnu(3).enabled = False
                'loop through and clear all textboxes
                For i = 0 To 55
                    txtItem(i).Text = ""
                Next i
                Call grdSup_Click
                Unload frmSearch
                Set frmSearch = Nothing
            End If
        End If
    Case 1:   'find
        gCHANGE = False
        LoadVBForm frmSearch
        frmSearch.optRef(0).enabled = False
        frmSearch.optRef(1).Value = True
        frmSearch.Show vbModal
        
        If gCHANGE Then
            saveFindTxt$ = frmSearch.btnsel(0).Tag
            Call LoadSup(saveFindTxt$)
            mnu(3).enabled = True
            'loop through all text boxes and clear
            For i = 0 To 55
                txtItem(i).Text = ""
            Next i
            Call grdSup_Click
            Unload frmSearch
            Set frmSearch = Nothing
        End If
    Case 2:     'Dash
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
    Me.btnsel(0).enabled = False
    Me.btnsel(1).enabled = False
    Me.btnsel(2).enabled = False
    Me.ldrmnu(0).enabled = False
    Me.ldrmnu(1).enabled = False
    Me.ldrmnu(2).enabled = False
    Me.edtmnu(0).enabled = False
    
    If prvModify Then
        Me.btnsel(0).enabled = True
        Me.btnsel(2).enabled = True
        Me.ldrmnu(0).enabled = True
        Me.ldrmnu(2).enabled = True
        Me.edtmnu(0).enabled = True
    End If
    If prvDelete Then
        Me.btnsel(1).enabled = True
        Me.ldrmnu(1).enabled = True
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
Private Sub Form_KeyPress(KeyAscii As Integer)
    If TypeOf Screen.ActiveControl Is TextBox Then
        KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()

    msgmnu(1).enabled = False
    
    'initialize grid
    grdSup.Cols = 4
    grdSup.row = 0
    
    grdSup.ColWidth(0) = 200
    grdSup.ColWidth(2) = 4000
    grdSup.ColWidth(3) = 4000
    
    mnu(3).enabled = False
    
    Call InitForm(Me)
    
    DTPicker1.Format = 3
    DTPicker1.CustomFormat = "MMM yyy"
    DTPicker1.Value = Now
    
    Frame2(TabStrip1.SelectedItem.Index).ZOrder 0
    txtInstructions.Visible = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdSup_Click()
Const FLDS As Integer = 59 'Number of txtItems minus 1 (as index starts at 0)
Dim i As Integer
Dim txtSQL$

    If Len(Trim$(grdSup.Text)) = 0 Then Exit Sub
    txtSQL$ = "SELECT name, loc_contact, address_1, address_2, address_3, city, loc_country, zip, loc_state, web_page, third_party_name = case when third_party_id > 0 then '(' + rtrim(convert(varchar(6), third_party_id)) + ') ' + third_party_name else '' end, bil_contact, bil_address_1, bil_address_2, bil_address_3, bil_city, bil_country, bil_zip, bil_state, check_type, tax_id, corr_contact, corr_address_1, corr_address_2, corr_address_3, corr_city, corr_country, corr_zip, corr_state, comments, al_code, al_no, general_type + ' ' + general_first + ' ' + general_manager, general_title, general_email, general_fax, general_phone, sales_type + ' ' + sales_first + ' ' + sales_manager, sales_title, sales_email, sales_fax, sales_phone, "
    txtSQL$ = txtSQL$ & "reservation_type + ' ' + reservation_first + ' ' + reservation_manager, reservation_title, reservation_email, reservation_fax, reservation_phone, accounts_type + ' ' + accounts_first + ' ' + accounts_manager, accounts_title, accounts_email, accounts_fax, accounts_phone, bankbsb, bankacctnum, bankaccttitle, other_type + ' ' + other_first + ' ' + other_manager, other_title, other_email, other_fax, other_phone, paymethod, third_voucher, third_billing, third_correspondence, inactive, ExcludeFromTM, Pre_Purchase_Order, "
    txtSQL$ = txtSQL$ & "isnull(create_date,'') as create_date, isnull(creator,'') as creator, "
    txtSQL$ = txtSQL$ & "isnull(modify_date,'') as modify_date, isnull(modifier,'') as modifier "
    txtSQL$ = txtSQL$ & "FROM dbo.supplier_view WHERE supplier_id = " & grdSup.RowData(grdSup.row)
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
        For i = 0 To FLDS
            If vb6IsNull(RECSET(0).fields(i).Value) Then
                txtItem(i).Text = ""
            Else
                txtItem(i).Text = RECSET(0).fields(i).Value
            End If
        Next i
        If (RECSET(0)("paymethod")) = "C" Then
            optPay(0).Value = True
            optPay(1).Value = False
        Else
            optPay(0).Value = False
            optPay(1).Value = True
        End If
        'Load cheque type textbox
        If (RECSET(0)("check_type")) = 1 Then
            txtItem(19).Text = "Ten Items Per Cheque"
        ElseIf (RECSET(0)("check_type")) = 2 Then
            txtItem(19).Text = "One Item Per Cheque"
        ElseIf (RECSET(0)("check_type")) = 3 Then
            txtItem(19).Text = "Summary"
        Else
            txtItem(19).Text = ""
        End If
        
        '=== ste: load created on and created by, modified on and modified by
        TxtCreator.Text = RECSET(0)("creator")
        TxtCreatedDate.Text = RECSET(0)("create_date")
        TxtModifier.Text = RECSET(0)("modifier")
        TxtModifiedDate.Text = RECSET(0)("modify_date")
        
        'Show third party criteria
        If RECSET(0)("third_correspondence") = 1 Then
            lblThirdCorr.Visible = True
        Else
            lblThirdCorr.Visible = False
        End If
        If RECSET(0)("third_billing") = 1 Then
            lblThirdBill.Visible = True
        Else
            lblThirdBill.Visible = False
        End If
        If RECSET(0)("third_voucher") = 1 Then
            lblThirdVouch.Visible = True
        Else
            lblThirdVouch.Visible = False
        End If
        
        If Len(RECSET(0)("general_email")) > 1 Then  'If email address present
            msgmnu(0).enabled = True                'Activate email menu option
        Else
            msgmnu(0).enabled = False
        End If
        If Len(RECSET(0)("general_fax")) > 1 Then  'If fax number present
            msgmnu(1).enabled = True                'Activate fax menu option
        Else
            msgmnu(1).enabled = False
        End If
        If Len(RECSET(0)("web_page")) > 1 Then 'If web page present
            ldrmnu(6).enabled = True                'Enable view web page option
        Else
            ldrmnu(6).enabled = False
        End If
        If RECSET(0)("inactive") Then
            Me.chkInactive = 1
        Else
            Me.chkInactive = 0
        End If
        If RECSET(0)("ExcludeFromTM") Then
            Me.chkExcludeFromTM = 1
        Else
            Me.chkExcludeFromTM = 0
        End If
        If RECSET(0)("Pre_Purchase_Order") Then
            Me.chkPPO = 1
        Else
            Me.chkPPO = 0
        End If
        lstSupAmen.clear
    End If

    ' APP-324 KT 9/9/14 - Suppliers - Set up a table for airline classes used on the invoice
    grdAirClass.clear
    grdAirClass.Rows = 2
    grdAirClass.TextMatrix(0, 0) = "Class"
    grdAirClass.TextMatrix(0, 1) = "Description"
    grdAirClass.ColWidth(1) = 1800
    
    
    txtSQL$ = "select sc.class_of_service as 'Class Code', vac.description as 'Class Desc' from supplier s inner join supplier_air sa on "
    txtSQL$ = txtSQL$ & "s.supplier_id = sa.supplier_id inner join airline_seat_class sc on sa.airline_code = sc.airline_code "
    txtSQL$ = txtSQL$ & "inner join vwLK_airline_class vac on sc.airline_class = vac.id where s.supplier_id = " & grdSup.RowData(grdSup.row)
    txtSQL$ = txtSQL$ & " order by sc.class_of_service"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdAirClass.TextMatrix(grdAirClass.Rows - 1, 0) = RECSET(0)("Class Code")
            grdAirClass.TextMatrix(grdAirClass.Rows - 1, 1) = RECSET(0)("Class Desc")
            grdAirClass.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
    
     ' APP-1866 KT 15/4/15 - Odyssey PO Rollup
    grdRollup.clear
    grdRollup.Rows = 2
    grdRollup.TextMatrix(0, 0) = "ID"
    grdRollup.ColWidth(0) = 0
    grdRollup.TextMatrix(0, 1) = "Rollup Option"
    grdRollup.ColWidth(1) = 1600
    grdRollup.TextMatrix(0, 2) = "Effective Date"
    grdRollup.ColWidth(2) = 1200
    grdRollup.TextMatrix(0, 3) = "Last Updated Date"
    grdRollup.ColWidth(3) = 1200
    grdRollup.TextMatrix(0, 4) = "Last Updated By"
    grdRollup.ColWidth(4) = 1600
    grdRollup.TextMatrix(0, 5) = "  " ' Hidden col for storing rollup number
    grdRollup.ColWidth(5) = 0

    ' Load up the Combo box with Rollup Options
    '0 No Rollup. Purchase orders will remain at the full granular level.
    '1 Partial Rollup: By Booking ID (this is the default option). This option will roll up all pax PO's for the same booking ID.
    '2 Full Rollup: Purchase orders will be rolled up by Service Date, Contract ID, Service Description, PC Start Date.
  
    cboRollupOption.clear
    cboRollupOption.AddItem ("No Rollup")
    cboRollupOption.AddItem ("Partial Rollup")
    cboRollupOption.AddItem ("Full Rollup")
    
    txtSQL$ = "select * from AccPORollup where SupplierID = " & "'ODYS-" & Trim(grdSup.RowData(grdSup.row)) & "' order by EffectiveDate asc"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        ' Set the combo box value with the first item
        cboRollupOption.ListIndex = RECSET(0)("RollupOption")
        DTPicker1.Value = RECSET(0)("EffectiveDate")
        Do Until RECSET(0).EOF
            grdRollup.TextMatrix(grdRollup.Rows - 1, 0) = RECSET(0)("ID") ' hidden
            Select Case RECSET(0)("RollupOption")
                Case 0: grdRollup.TextMatrix(grdRollup.Rows - 1, 1) = "No Rollup"
                Case 1: grdRollup.TextMatrix(grdRollup.Rows - 1, 1) = "Partial Rollup"
                Case 2: grdRollup.TextMatrix(grdRollup.Rows - 1, 1) = "Full Rollup"
            End Select
            grdRollup.TextMatrix(grdRollup.Rows - 1, 2) = RECSET(0)("EffectiveDate")
            grdRollup.TextMatrix(grdRollup.Rows - 1, 3) = RECSET(0)("LastUpdatedDate")
            grdRollup.TextMatrix(grdRollup.Rows - 1, 4) = RECSET(0)("UpdatedBy")
            grdRollup.TextMatrix(grdRollup.Rows - 1, 5) = RECSET(0)("RollupOption")
            grdRollup.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
        
    ' APP-5518 KT 6/9/17 - Create an Airline Supplier Price Entry in Odyssey Admin
    grdPricing.clear
    grdPricing.Rows = 2
    grdPricing.TextMatrix(0, 0) = "Price Entry Code"
    grdPricing.ColWidth(0) = 3000

    txtSQL$ = "select price_entry_code from airline_price_entry where airline_code = '" & Trim(txtItem(30).Text) & "' order by price_entry_code"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdPricing.TextMatrix(grdPricing.Rows - 1, 0) = RECSET(0)("price_entry_code")
            grdPricing.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
    ' APP-5518 End
End Sub
Private Sub grdSup_DblClick()
    If Len(Trim$(grdSup.Text)) <= 0 Then
        flemnu_Click (0)        'execute find function
    Else
        If prvModify Then
            Call ldrmnu_click(2)    'modify
        End If
    End If
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim clp$
Dim i As Integer
Dim txtSQL$, iLoc$
Dim rval$, x&
    
    gCHANGE = False

    Select Case Index
    Case 0:   'add
        gMODIFY = False
        LoadVBForm frmAddSup
        frmAddSup.Caption = "Add " & frmAddSup.Caption

        gCHANGE = False
        frmAddSup.Show vbModal  'modal
        If gCHANGE Then
            If grdSup.Rows = 2 Then
                If grdSup.RowData(1) > 0 Then
                    grdSup.AddItem vbTab & frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex) 'kc
                    grdSup.RowData(grdSup.Rows - 1) = frmAddSup.Tag
                    grdSup.row = grdSup.Rows - 1
                Else
                    grdSup.row = 1
                    grdSup.rowsel = 1
                    grdSup.col = grdSup.Cols - 1
                    grdSup.ColSel = 1
                    grdSup.clip = frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex)
                    grdSup.RowData(1) = frmAddSup.Tag
                End If
            Else
                grdSup.AddItem vbTab & frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex)  'kc
                grdSup.RowData(grdSup.Rows - 1) = frmAddSup.Tag
                grdSup.row = grdSup.Rows - 1
            End If
            Call grdSup_Click
        End If
        Unload frmAddSup
        Set frmAddSup = Nothing
        
    Case 1:   'delete
        If grdSup.RowData(grdSup.row) <= 0 Then Exit Sub
        
        txtSQL$ = "SELECT TOP 1 contract_id FROM dbo.contract_detail WHERE supplier_id = " & Format(grdSup.RowData(grdSup.row))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This supplier is used in contracts.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "SELECT TOP 1 package_id FROM dbo.package_detail_supplier WHERE supplier_id = " & Format(grdSup.RowData(grdSup.row))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This supplier is used in packages.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "SELECT TOP 1 trip_id FROM dbo.fit_trip_detail_supplier WHERE supplier_id = " & Format(grdSup.RowData(grdSup.row))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This supplier is used in reservations.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        txtSQL$ = "SELECT TOP 1 transaction_number FROM dbo.transaction_file WHERE supplier = " & Format(grdSup.RowData(grdSup.row))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This supplier is used in accounting transactionss.  It can not be deleted at this time.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If MsgBox("DO NOT DELETE THIS SUPPLIER IF IT IS USED IN CONTRACTS/PACKAGES/RESERVATIONS. Are you absolutely sure you want to delete this supplier?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        txtSQL$ = "DELETE FROM dbo.supplier where supplier_id = " & Format(grdSup.RowData(grdSup.row))
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            If grdSup.Rows > 2 Then
                grdSup.RemoveItem grdSup.rowsel
                grdSup.rowsel = 1
            Else
                Call CLEARGrid(grdSup, "ID" & vbTab & "Name" & vbTab & "City")
            End If

            For i = 0 To 55
                txtItem(i).Text = ""
            Next i
            lstSupAmen.clear
            Call grdSup_Click
        End If

    Case 2:   'modify
        If grdSup.RowData(grdSup.row) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddSup
        frmAddSup.Caption = "Modify " & frmAddSup.Caption
        
        'id
        frmAddSup.Tag = grdSup.RowData(grdSup.row)

        frmAddSup.Show vbModal
        If gSAVEAS Then
            If grdSup.Rows = 2 Then
                If grdSup.RowData(1) > 0 Then
                    grdSup.AddItem vbTab & frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex)
                    grdSup.RowData(grdSup.Rows - 1) = frmAddSup.Tag
                Else
                    grdSup.row = 1
                    grdSup.rowsel = 1
                    grdSup.col = grdSup.Cols - 1
                    grdSup.ColSel = 1
                    grdSup.clip = frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex)
                    grdSup.RowData(1) = frmAddSup.Tag
                End If
            Else
                grdSup.AddItem vbTab & frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex)
                grdSup.RowData(grdSup.Rows - 1) = frmAddSup.Tag
            End If
        ElseIf gCHANGE Then
            grdSup.col = grdSup.Cols - 1
            grdSup.ColSel = 1
            For i = 1 To grdSup.Rows - 1
                If grdSup.RowData(i) = Val(frmAddSup.Tag) Then
                    grdSup.rowsel = i
                    grdSup.clip = frmAddSup.Tag & vbTab & frmAddSup!txtItem(1).Text & vbTab & frmAddSup!cmbCity.List(frmAddSup!cmbCity.ListIndex) 'kc
                    grdSup.RowData(i) = frmAddSup.Tag
                    grdSup.row = grdSup.rowsel
                    Call grdSup_Click
                    Exit For
                End If
            Next i
        End If
        Unload frmAddSup
        Set frmAddSup = Nothing

    Case 6:
        If Left$(txtItem(10).Text, 3) = "www" Then
            iLoc$ = txtItem(10).Text
        Else
            iLoc$ = gWEBHOTELDIR & txtItem(10).Text
        End If
        'iLoc$ = "C:\temp\email.html"
        'get exe name; strip off null at end; add internet address; execute
        rval$ = Space$(128)
        x& = FindExecutable(GetAppName() & gWEBHOTELDIR & "index.htm", "", rval$)
        rval$ = Left$(rval$, InStr(1, rval$, Chr$(0), 1) - 1)
        
        'check win version
        'If Left$(GetWinVer(), 3) Like "3.1*" Then   '3.1 or 3.11
        '    X& = WinExec(rval$ & " " & iLoc$, 3)   'max w/focus
        'Else
            x& = WinExec("""" & rval$ & """ " & iLoc$, 3)   'max w/focus
        'End If
    
        If x& = 16 Then
            Call MsgBox("Your WEB Browser Software is already running.  Only one copy at a time may be executed.", vbExclamation, GetAppTitle)
        Else
            Call MsgBox("Unable to launch WEB Browser Software.  Be sure a Browser Program is installed and registered with Windows.", vbExclamation, GetAppTitle)
        End If
        
    End Select

End Sub

Private Sub LoadSup(ByVal findTxt$)
Dim rval&
Dim searchStr$
Dim txtSQL$, clp$

    txtSQL$ = findTxt$
    If srtmnu(0).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY supplier_id"
    ElseIf srtmnu(1).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY name"
    ElseIf srtmnu(2).checked Then
        txtSQL$ = txtSQL$ & " ORDER BY city_name"
    End If

    rval& = LoadGrid(grdSup, txtSQL$, "ID" & vbTab & "Name" & vbTab & "City")

    msgmnu(1).enabled = True
    
End Sub
Private Sub msgmnu_Click(Index As Integer)

Dim fax_no As String

    On Error GoTo msgerr
    grdSup.row = grdSup.rowsel
    grdSup.col = 1
    If Len(Trim$(grdSup.Text)) < 1 Then Exit Sub
        
    Select Case Index
    Case 0:     'Email
        If Len(Trim$(txtItem(34).Text)) < 1 Then 'kc increment for state
            MsgBox ("The selected Supplier does not have an email address specified.")
            Exit Sub
        End If
        
        MAPISession1.DownLoadMail = False
        MAPISession1.SignOn
        MAPIMessages1.SessionID = MAPISession1.SessionID
        MAPIMessages1.Compose
        MAPIMessages1.RecipIndex = 0
        MAPIMessages1.RecipDisplayName = txtItem(34).Text
        MAPIMessages1.RecipAddress = "SMTP:" & txtItem(34).Text
        MAPIMessages1.Send True
        MAPISession1.SignOff
        
    Case 1:     'Fax
        If Len(Trim$(txtItem(35).Text)) < 1 Then
            MsgBox ("The selected Supplier does not have a fax number specified.")
            Exit Sub
        End If
        
        MAPISession1.DownLoadMail = False
        MAPISession1.SignOn
        MAPIMessages1.SessionID = MAPISession1.SessionID
        MAPIMessages1.Compose
        MAPIMessages1.RecipIndex = 0
        MAPIMessages1.RecipDisplayName = "Fax:@" & txtItem(35).Text
        MAPIMessages1.RecipAddress = "Fax:@" & txtItem(35).Text
        MAPIMessages1.MsgSubject = txtItem(0).Text
        MAPIMessages1.Send True
        MAPISession1.SignOff
       
    End Select
msgerr:
    If Err Then
        MAPISession1.SignOff
        MsgBox ("The message was not sent.")
        Exit Sub
    End If
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim Suppliers$
Dim i As Integer
Dim seldate As String
Dim rptTitle As String, rptFileName As String, SelFormula As String
Dim param() As String
Dim sort() As String
Dim selGrpFrm As String
Dim subrpt() As String
Dim response As Boolean
Dim cib As New clsInputBox
Dim m   As VbMsgBoxResult

    Select Case Index
    Case 0:
        LoadVBForm frmRptCust
        frmRptCust.Caption = "Supplier " & frmRptCust.Caption
        frmRptCust.frarpt.Tag = "S"
        frmRptCust.Show vbModal
        
    Case 2:
        ' APP-1160 KT 14/11/2014 - Supplier Activity Report interface
        Suppliers$ = "(" & Trim$(grdSup.RowData(grdSup.row)) & ") "
        grdSup.col = 2
        frmRptSupp.lstSup.AddItem Suppliers$ & grdSup.Text
        frmRptSupp.lstSup.ItemData(frmRptSupp.lstSup.NewIndex) = Trim$(grdSup.RowData(grdSup.row))
        Suppliers$ = ""
        frmRptSupp.Show vbModal
        
    Case 4:
        If grdSup.row < 1 Then
            Call MsgBox("Please select a Supplier", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        With cib
            .BoxCaption = "Supplier Passenger List For: " & Suppliers$
            .BoxPromptText = "Please select date:"
            .BoxDataType = ibxDate
            .ShowDataTypeDescription = False
            .InputBoxValue Format(Now, gDateFmt), seldate, m
        End With
        If m <> vbCancel Then
            rptFileName = gRPTDIR & "sup_room_list.rpt"
            rptTitle = "Hotel Supplier Passenger List Report"
            ReDim sort(0)
            ReDim subrpt(0)
            SelFormula = ""
            selGrpFrm = ""
            ReDim param(2)
            param(1) = CLng(grdSup.RowData(grdSup.row))
            param(2) = CDate(seldate)
            Call ViewReport(rptTitle, rptFileName, SelFormula, param(), sort(), selGrpFrm, subrpt())
        End If
    End Select
    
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
    Call LoadSup(saveFindTxt$)
    Call grdSup_Click

End Sub
Private Sub TabStrip1_Click()
Dim x As Integer
Dim txtSQL$
    Frame2(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To 8
        If x = TabStrip1.SelectedItem.Index Then
            Frame2(x).enabled = True
            Frame2(x).Visible = True
        Else
            Frame2(x).enabled = False
            Frame2(x).Visible = False
        End If
        If x = 7 Then
            'Amenities
            lstSupAmen.clear
            txtSQL$ = "SELECT 0, type, id, description FROM dbo.supplier_detail where supplier_id = " & grdSup.RowData(grdSup.row) & " ORDER BY type, description"
            Call LoadBox(lstSupAmen, txtSQL$, 0)
        End If
    Next x
End Sub
Private Sub TabStrip2_Click()
Dim x As Integer

    Frame3(TabStrip2.SelectedItem.Index).ZOrder 0
    For x = 1 To 4
        If x = TabStrip2.SelectedItem.Index Then
            Frame3(x).enabled = True
            Frame3(x).Visible = True
        Else
            Frame3(x).enabled = False
            Frame3(x).Visible = False
        End If
    Next x
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    edtmnu(0).enabled = True
End Sub
Private Sub txtitem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    KeyCode = 0
End Sub
