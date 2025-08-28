VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddSup 
   Caption         =   "Supplier"
   ClientHeight    =   9240
   ClientLeft      =   1365
   ClientTop       =   1170
   ClientWidth     =   10185
   ForeColor       =   &H80000008&
   Icon            =   "Addsup.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9240
   ScaleWidth      =   10185
   Begin VB.CheckBox chkInactive 
      Caption         =   "Inactive"
      Height          =   255
      Left            =   7680
      TabIndex        =   150
      Top             =   120
      Width           =   975
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   10
      TabIndex        =   69
      Tag             =   "0"
      Top             =   120
      Width           =   1305
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   7440
      Style           =   1  'Graphical
      TabIndex        =   67
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   375
      Index           =   3
      Left            =   8760
      Style           =   1  'Graphical
      TabIndex        =   68
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   3360
      MaxLength       =   50
      TabIndex        =   1
      Tag             =   "name"
      Top             =   120
      Width           =   3945
   End
   Begin VB.ComboBox cmbCity 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      ItemData        =   "Addsup.frx":000C
      Left            =   960
      List            =   "Addsup.frx":000E
      TabIndex        =   2
      Tag             =   "city_id"
      Top             =   480
      Width           =   3735
   End
   Begin VB.Frame Frame1 
      Caption         =   "Supplier Details"
      Height          =   6855
      Left            =   120
      TabIndex        =   72
      Tag             =   "third_party_id"
      Top             =   840
      Width           =   9975
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   9
         Left            =   240
         TabIndex        =   164
         Top             =   2880
         Width           =   9435
         Begin VB.CommandButton cmdInstructions 
            Caption         =   "Show Instructions"
            Height          =   315
            Left            =   6480
            TabIndex        =   181
            Top             =   3240
            Width           =   1455
         End
         Begin VB.CommandButton cmdSaveRollup 
            Caption         =   "Save RollUp"
            Height          =   315
            Left            =   3120
            TabIndex        =   179
            Top             =   3240
            Width           =   1215
         End
         Begin VB.CommandButton cmdEditRollup 
            Caption         =   "Edit RollUp"
            Height          =   315
            Left            =   480
            TabIndex        =   178
            Top             =   3240
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteRollup 
            Caption         =   "Delete RollUp"
            Height          =   315
            Left            =   4440
            TabIndex        =   177
            Top             =   3240
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddRollup 
            Caption         =   "Add RollUp"
            Height          =   315
            Left            =   1800
            TabIndex        =   176
            Top             =   3240
            Width           =   1215
         End
         Begin VB.ComboBox cboRollupOption 
            Height          =   315
            Left            =   1680
            TabIndex        =   173
            Top             =   1320
            Width           =   1335
         End
         Begin VB.CheckBox chkPPO 
            Caption         =   "Indicates if the supplier is a Pre_purchase supplier"
            Height          =   255
            Left            =   4080
            TabIndex        =   168
            Top             =   480
            Width           =   3975
         End
         Begin VB.CheckBox chkExcludeFromTM 
            Caption         =   "Exclude supplier from Tour Margin Journal"
            Height          =   255
            Left            =   480
            TabIndex        =   167
            Top             =   480
            Width           =   3375
         End
         Begin MSComCtl2.DTPicker DTPEffectiveDate 
            Height          =   315
            Left            =   4440
            TabIndex        =   174
            Top             =   1320
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "MM YYYY"
            Format          =   97714179
            CurrentDate     =   42108
         End
         Begin MSFlexGridLib.MSFlexGrid grdRollup 
            Height          =   1335
            Left            =   480
            TabIndex        =   175
            Top             =   1800
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   2355
            _Version        =   393216
            Cols            =   6
            FixedCols       =   0
            ScrollBars      =   2
         End
         Begin VB.Label Label2 
            Caption         =   "Month and Year only"
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   5880
            TabIndex        =   180
            Top             =   1380
            Width           =   1815
         End
         Begin VB.Label Label12 
            Caption         =   "Effective Date"
            Height          =   255
            Left            =   3240
            TabIndex        =   172
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label Label11 
            Caption         =   "Rollup Option"
            Height          =   255
            Left            =   480
            TabIndex        =   171
            Top             =   1320
            Width           =   1215
         End
         Begin VB.Label Label10 
            Caption         =   "Supplier Purchase Order Rollup"
            Height          =   255
            Left            =   240
            TabIndex        =   170
            Top             =   960
            Width           =   2655
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   9480
            Y1              =   840
            Y2              =   840
         End
         Begin VB.Label Label1 
            Caption         =   "Odyssey to Sage extract parameters"
            Height          =   255
            Left            =   240
            TabIndex        =   169
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Height          =   255
            Index           =   71
            Left            =   495
            TabIndex        =   166
            Top             =   165
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Height          =   255
            Index           =   70
            Left            =   135
            TabIndex        =   165
            Top             =   450
            Width           =   1095
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   1
         Left            =   240
         TabIndex        =   92
         Top             =   600
         Width           =   9555
         Begin VB.TextBox txtInstructions 
            BackColor       =   &H0080FFFF&
            Height          =   1575
            Left            =   600
            MultiLine       =   -1  'True
            TabIndex        =   182
            Top             =   120
            Width           =   8175
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   49
            Left            =   2400
            TabIndex        =   4
            Top             =   120
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   45
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   5
            Top             =   120
            Width           =   2055
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   6
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   10
            Tag             =   "general_fax"
            Top             =   1250
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   3
            Left            =   2400
            MaxLength       =   40
            TabIndex        =   7
            Tag             =   "general_title"
            Top             =   420
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   5
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   9
            Tag             =   "general_phone"
            Top             =   960
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   4
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   8
            Tag             =   "general_email"
            Top             =   720
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   2
            Left            =   5400
            MaxLength       =   30
            TabIndex        =   6
            Tag             =   "general_manager"
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   48
            Left            =   1920
            TabIndex        =   119
            Top             =   1290
            Width           =   375
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "EMail"
            Height          =   255
            Index           =   32
            Left            =   1680
            TabIndex        =   106
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   33
            Left            =   1680
            TabIndex        =   105
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   " Title/First Name/Last Name"
            Height          =   255
            Index           =   31
            Left            =   120
            TabIndex        =   104
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   47
            Left            =   1800
            TabIndex        =   118
            Top             =   420
            Width           =   495
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   5
         Left            =   240
         TabIndex        =   151
         Top             =   600
         Width           =   9555
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   59
            Left            =   5400
            MaxLength       =   50
            TabIndex        =   154
            Tag             =   "general_manager"
            Top             =   120
            Width           =   2295
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   58
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   156
            Tag             =   "general_email"
            Top             =   720
            Width           =   4455
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   57
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   157
            Tag             =   "general_phone"
            Top             =   990
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   56
            Left            =   2400
            MaxLength       =   40
            TabIndex        =   155
            Tag             =   "general_title"
            Top             =   420
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   55
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   158
            Tag             =   "general_fax"
            Top             =   1260
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   54
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   153
            Top             =   120
            Width           =   2055
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   53
            Left            =   2400
            MaxLength       =   10
            TabIndex        =   152
            Top             =   120
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   58
            Left            =   1800
            TabIndex        =   163
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   " Title/First Name/Last Name"
            Height          =   255
            Index           =   57
            Left            =   120
            TabIndex        =   162
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   56
            Left            =   1680
            TabIndex        =   161
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "EMail"
            Height          =   255
            Index           =   55
            Left            =   1680
            TabIndex        =   160
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   10
            Left            =   1920
            TabIndex        =   159
            Top             =   1290
            Width           =   375
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   1
         Left            =   240
         TabIndex        =   107
         Top             =   2880
         Width           =   9435
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   27
            Left            =   1320
            MaxLength       =   200
            TabIndex        =   20
            Tag             =   "web_page"
            Top             =   2040
            Width           =   4815
         End
         Begin VB.ComboBox cmbLocContact 
            Height          =   315
            Left            =   1320
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Tag             =   "Loc_Contact"
            Top             =   120
            Width           =   3375
         End
         Begin VB.ComboBox cmbLocState 
            Height          =   315
            Left            =   5640
            TabIndex        =   19
            Tag             =   "state_id"
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox cmbLocCountry 
            Height          =   315
            Left            =   1320
            TabIndex        =   18
            Tag             =   "country_id"
            Text            =   "cmbLocCountry"
            Top             =   1680
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   26
            Left            =   6360
            MaxLength       =   10
            TabIndex        =   17
            Tag             =   "zip"
            Top             =   1320
            Width           =   1455
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   25
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   16
            Tag             =   "city"
            Top             =   1320
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   24
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   15
            Tag             =   "address_3"
            Top             =   1030
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   23
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   14
            Tag             =   "address_2"
            Top             =   720
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   22
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   13
            Tag             =   "address_1"
            Top             =   450
            Width           =   6495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Web page"
            Height          =   255
            Index           =   21
            Left            =   135
            TabIndex        =   128
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   30
            Left            =   4320
            TabIndex        =   114
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip/Postcode"
            Height          =   255
            Index           =   26
            Left            =   5040
            TabIndex        =   113
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Country"
            Height          =   255
            Index           =   25
            Left            =   135
            TabIndex        =   112
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "City"
            Height          =   255
            Index           =   24
            Left            =   615
            TabIndex        =   111
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 3"
            Height          =   255
            Index           =   23
            Left            =   135
            TabIndex        =   110
            Top             =   1035
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 2"
            Height          =   255
            Index           =   22
            Left            =   135
            TabIndex        =   109
            Top             =   735
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Address Line 1"
            Height          =   255
            Index           =   20
            Left            =   135
            TabIndex        =   108
            Top             =   450
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Contact"
            Height          =   255
            Index           =   34
            Left            =   495
            TabIndex        =   115
            Top             =   165
            Width           =   735
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   8
         Left            =   240
         TabIndex        =   138
         Top             =   2880
         Width           =   9435
         Begin VB.ComboBox cmbCheck 
            Height          =   315
            Left            =   2040
            Style           =   2  'Dropdown List
            TabIndex        =   141
            Tag             =   "check_type"
            Top             =   600
            Width           =   2775
         End
         Begin VB.OptionButton optPay 
            Caption         =   "EFT"
            Height          =   255
            Index           =   1
            Left            =   3360
            TabIndex        =   140
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optPay 
            Caption         =   "Cheque"
            Height          =   255
            Index           =   0
            Left            =   2040
            TabIndex        =   139
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   43
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   145
            Tag             =   "bankaccttitle"
            Top             =   1680
            Width           =   4455
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   42
            Left            =   2040
            MaxLength       =   9
            TabIndex        =   143
            Tag             =   "bankacctnum"
            Top             =   1320
            Width           =   4455
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   41
            Left            =   2040
            MaxLength       =   7
            TabIndex        =   142
            Tag             =   "bankbsb"
            Top             =   960
            Width           =   4455
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Cheque Type"
            Height          =   255
            Index           =   12
            Left            =   840
            TabIndex        =   149
            Top             =   630
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Payment Method"
            Height          =   255
            Index           =   62
            Left            =   480
            TabIndex        =   148
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank Account Title"
            Height          =   255
            Index           =   61
            Left            =   240
            TabIndex        =   147
            Top             =   1695
            Width           =   1560
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank BSB"
            Height          =   255
            Index           =   60
            Left            =   825
            TabIndex        =   146
            Top             =   975
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Bank Account No."
            Height          =   255
            Index           =   59
            Left            =   360
            TabIndex        =   144
            Top             =   1335
            Width           =   1440
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   3
         Left            =   240
         TabIndex        =   76
         Top             =   2880
         Width           =   9435
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   44
            Left            =   5640
            MaxLength       =   20
            TabIndex        =   55
            Tag             =   "tax_id"
            Top             =   2040
            Width           =   2175
         End
         Begin VB.ComboBox cmbBilContact 
            Height          =   315
            Left            =   1320
            Style           =   2  'Dropdown List
            TabIndex        =   47
            Tag             =   "Bil_Contact"
            Top             =   120
            Width           =   3375
         End
         Begin VB.ComboBox cmbBilState 
            Height          =   315
            Left            =   5640
            TabIndex        =   54
            Tag             =   "bil_state_id"
            Top             =   1680
            Width           =   2175
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   32
            Left            =   6360
            MaxLength       =   10
            TabIndex        =   52
            Tag             =   "bil_zip"
            Top             =   1320
            Width           =   1455
         End
         Begin VB.ComboBox cmbBilCountry 
            Height          =   315
            Left            =   1320
            TabIndex        =   53
            Tag             =   "bil_country_id"
            Text            =   "cmbBilCountry"
            Top             =   1680
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   28
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   48
            Tag             =   "bil_address_1"
            Top             =   450
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   31
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   51
            Tag             =   "bil_city"
            Top             =   1320
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   30
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   50
            Tag             =   "bil_address_3"
            Top             =   1030
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   29
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   49
            Tag             =   "bil_address_2"
            Top             =   740
            Width           =   6495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "ABN/VAT"
            Height          =   255
            Index           =   13
            Left            =   4680
            TabIndex        =   129
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   18
            Left            =   4320
            TabIndex        =   83
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip/Postcode"
            Height          =   255
            Index           =   42
            Left            =   5040
            TabIndex        =   82
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Country"
            Height          =   195
            Index           =   17
            Left            =   690
            TabIndex        =   81
            Top             =   1680
            Width           =   540
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "City"
            Height          =   195
            Index           =   41
            Left            =   975
            TabIndex        =   80
            Top             =   1320
            Width           =   255
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 3"
            Height          =   195
            Index           =   40
            Left            =   180
            TabIndex        =   79
            Top             =   1035
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 2"
            Height          =   195
            Index           =   39
            Left            =   180
            TabIndex        =   78
            Top             =   735
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 1"
            Height          =   195
            Index           =   38
            Left            =   180
            TabIndex        =   77
            Top             =   450
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Contact"
            Height          =   195
            Index           =   35
            Left            =   675
            TabIndex        =   116
            Top             =   165
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   4
         Left            =   240
         TabIndex        =   73
         Top             =   2880
         Width           =   9435
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   37
            Left            =   6360
            MaxLength       =   10
            TabIndex        =   61
            Tag             =   "Corr_Zip"
            Top             =   1320
            Width           =   1455
         End
         Begin VB.ComboBox cmbCorrContact 
            Height          =   315
            Left            =   1320
            Style           =   2  'Dropdown List
            TabIndex        =   56
            Tag             =   "Corr_Contact"
            Top             =   120
            Width           =   3375
         End
         Begin VB.ComboBox cmbCorrState 
            Height          =   315
            Left            =   5640
            TabIndex        =   63
            Tag             =   "corr_state_id"
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox cmbCorrCountry 
            Height          =   315
            Left            =   1320
            TabIndex        =   62
            Tag             =   "corr_country_id"
            Top             =   1680
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   36
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   60
            Tag             =   "Corr_City"
            Top             =   1320
            Width           =   2775
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   35
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   59
            Tag             =   "Corr_Address_3"
            Top             =   1030
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   34
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   58
            Tag             =   "Corr_Address_2"
            Top             =   740
            Width           =   6495
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   33
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   57
            Tag             =   "Corr_Address_1"
            Top             =   480
            Width           =   6495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "State"
            Height          =   255
            Index           =   28
            Left            =   4320
            TabIndex        =   90
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Zip/Postcode"
            Height          =   255
            Index           =   27
            Left            =   5040
            TabIndex        =   89
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Country"
            Height          =   195
            Index           =   29
            Left            =   690
            TabIndex        =   88
            Top             =   1680
            Width           =   540
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "City"
            Height          =   195
            Index           =   4
            Left            =   975
            TabIndex        =   87
            Top             =   1320
            Width           =   255
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 2"
            Height          =   195
            Index           =   2
            Left            =   180
            TabIndex        =   86
            Top             =   735
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 3"
            Height          =   195
            Index           =   3
            Left            =   180
            TabIndex        =   85
            Top             =   1035
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Address Line 1"
            Height          =   195
            Index           =   1
            Left            =   180
            TabIndex        =   84
            Top             =   450
            Width           =   1050
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Contact"
            Height          =   195
            Index           =   36
            Left            =   675
            TabIndex        =   117
            Top             =   165
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   6
         Left            =   240
         TabIndex        =   130
         Top             =   2880
         Width           =   9435
         Begin VB.Frame Frame5 
            Caption         =   "Pricing"
            Height          =   2775
            Left            =   5160
            TabIndex        =   185
            Top             =   720
            Width           =   3495
            Begin VB.CommandButton cmdUpdatePricing 
               Caption         =   "Update Pricing"
               Height          =   375
               Left            =   1800
               TabIndex        =   188
               Top             =   2280
               Width           =   1215
            End
            Begin MSFlexGridLib.MSFlexGrid grdPricing 
               Height          =   2055
               Left            =   240
               TabIndex        =   186
               Top             =   240
               Width           =   2895
               _ExtentX        =   5106
               _ExtentY        =   3625
               _Version        =   393216
               FixedCols       =   0
               ScrollBars      =   2
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Air Class"
            Height          =   2775
            Left            =   720
            TabIndex        =   183
            Top             =   720
            Width           =   3495
            Begin VB.CommandButton cmdUpdateClass 
               Caption         =   "Update Class"
               Height          =   375
               Left            =   1800
               TabIndex        =   187
               Top             =   2280
               Width           =   1215
            End
            Begin MSFlexGridLib.MSFlexGrid grdAirClass 
               Height          =   2055
               Left            =   240
               TabIndex        =   184
               Top             =   240
               Width           =   2895
               _ExtentX        =   5106
               _ExtentY        =   3625
               _Version        =   393216
               FixedCols       =   0
               ScrollBars      =   2
            End
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   40
            Left            =   4440
            MaxLength       =   4
            TabIndex        =   66
            Tag             =   "airline_no"
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   39
            Left            =   1800
            MaxLength       =   3
            TabIndex        =   65
            Tag             =   "airline_code"
            Top             =   360
            Width           =   975
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Airline Number"
            Height          =   255
            Index           =   54
            Left            =   3000
            TabIndex        =   132
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Airline Code"
            Height          =   255
            Index           =   53
            Left            =   600
            TabIndex        =   131
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   5
         Left            =   240
         TabIndex        =   126
         Top             =   2880
         Width           =   9435
         Begin VB.TextBox txtItem 
            Height          =   1815
            Index           =   38
            Left            =   1800
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   64
            Tag             =   "comments"
            Top             =   360
            Width           =   5415
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Comments"
            Height          =   495
            Index           =   16
            Left            =   120
            TabIndex        =   127
            Top             =   360
            Width           =   1575
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   7
         Left            =   240
         TabIndex        =   133
         Top             =   2880
         Width           =   9435
         Begin VB.CommandButton btnAmen 
            Caption         =   "Add Amenity..."
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   137
            Top             =   1920
            Width           =   1455
         End
         Begin VB.CommandButton btnAmen 
            Caption         =   "Remove Amenity"
            Height          =   375
            Index           =   1
            Left            =   1800
            TabIndex        =   136
            Top             =   1920
            Width           =   1455
         End
         Begin MSComctlLib.ListView lstAmen 
            Height          =   1335
            Left            =   120
            TabIndex        =   134
            Top             =   480
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   2355
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.Label Label23 
            Caption         =   "List of Amenities"
            Height          =   255
            Left            =   120
            TabIndex        =   135
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3735
         Index           =   2
         Left            =   240
         TabIndex        =   74
         Top             =   2880
         Width           =   9435
         Begin VB.CheckBox chkCorrespondence 
            Caption         =   "Correspondence to Third Party"
            Height          =   255
            Left            =   1920
            TabIndex        =   44
            Tag             =   "third_correspondence"
            Top             =   720
            Width           =   3255
         End
         Begin VB.CheckBox chkVouch 
            Caption         =   "Print Voucher for Third Party"
            Height          =   255
            Left            =   1920
            TabIndex        =   46
            Tag             =   "third_voucher"
            Top             =   1320
            Width           =   3255
         End
         Begin VB.CommandButton btnThird 
            Caption         =   "..."
            Height          =   255
            Left            =   6195
            TabIndex        =   43
            Top             =   375
            Width           =   495
         End
         Begin VB.ComboBox cmbThird 
            Height          =   315
            Left            =   1920
            TabIndex        =   42
            Tag             =   "third_party_id"
            Text            =   "cmbThird"
            Top             =   360
            Width           =   4215
         End
         Begin VB.CheckBox chkBilling 
            Caption         =   "Billing to Third Party"
            Height          =   255
            Left            =   1920
            TabIndex        =   45
            Tag             =   "third_billing"
            Top             =   1020
            Width           =   3255
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Third Party Supplier:"
            Height          =   375
            Index           =   15
            Left            =   120
            TabIndex        =   75
            Top             =   360
            Width           =   1695
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   4215
         Left            =   120
         TabIndex        =   11
         Top             =   2520
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   7435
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
               Caption         =   "Payment Details"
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
         Index           =   4
         Left            =   240
         TabIndex        =   91
         Top             =   600
         Width           =   9555
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   50
            Left            =   2400
            TabIndex        =   35
            Top             =   120
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   46
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   36
            Top             =   120
            Width           =   2055
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   21
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   41
            Tag             =   "accounts_fax"
            Top             =   1260
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   18
            Left            =   2400
            MaxLength       =   40
            TabIndex        =   38
            Tag             =   "accounts_title"
            Top             =   420
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   20
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   40
            Tag             =   "accounts_phone"
            Top             =   990
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   19
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   39
            Tag             =   "accounts_email"
            Top             =   720
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   17
            Left            =   5400
            MaxLength       =   30
            TabIndex        =   37
            Tag             =   "accounts_manager"
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   46
            Left            =   1800
            TabIndex        =   121
            Top             =   1290
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   45
            Left            =   1800
            TabIndex        =   120
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   8
            Left            =   1560
            TabIndex        =   97
            Top             =   1020
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "EMail"
            Height          =   255
            Index           =   7
            Left            =   1680
            TabIndex        =   96
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title/First Name/Last Name"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   95
            Top             =   120
            Width           =   2175
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   3
         Left            =   240
         TabIndex        =   94
         Top             =   600
         Width           =   9555
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   51
            Left            =   2400
            TabIndex        =   28
            Top             =   120
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   47
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   29
            Top             =   120
            Width           =   2055
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   16
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   34
            Tag             =   "reservation_fax"
            Top             =   1270
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   13
            Left            =   2400
            MaxLength       =   40
            TabIndex        =   31
            Tag             =   "reservation_title"
            Top             =   420
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   15
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   33
            Tag             =   "reservation_phone"
            Top             =   990
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   14
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   32
            Tag             =   "reservation_email"
            Top             =   720
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   12
            Left            =   5400
            MaxLength       =   30
            TabIndex        =   30
            Tag             =   "reservation_manager"
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   49
            Left            =   1800
            TabIndex        =   122
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   19
            Left            =   1680
            TabIndex        =   100
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "EMail"
            Height          =   255
            Index           =   11
            Left            =   1680
            TabIndex        =   99
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title/First Name/Last Name"
            Height          =   255
            Index           =   9
            Left            =   120
            TabIndex        =   98
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   50
            Left            =   1800
            TabIndex        =   123
            Top             =   1300
            Width           =   495
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1695
         Index           =   2
         Left            =   240
         TabIndex        =   93
         Top             =   600
         Width           =   9555
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   52
            Left            =   2400
            TabIndex        =   21
            Top             =   120
            Width           =   975
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   48
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   22
            Top             =   120
            Width           =   2055
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   11
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   27
            Tag             =   "sales_fax"
            Top             =   1260
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   8
            Left            =   2400
            MaxLength       =   40
            TabIndex        =   24
            Tag             =   "sales_title"
            Top             =   420
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   10
            Left            =   2400
            MaxLength       =   20
            TabIndex        =   26
            Tag             =   "sales_phone"
            Top             =   990
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   9
            Left            =   2400
            MaxLength       =   100
            TabIndex        =   25
            Tag             =   "sales_email"
            Top             =   720
            Width           =   4450
         End
         Begin VB.TextBox txtItem 
            Height          =   285
            Index           =   7
            Left            =   5400
            MaxLength       =   30
            TabIndex        =   23
            Tag             =   "sales_manager"
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Fax"
            Height          =   255
            Index           =   52
            Left            =   1800
            TabIndex        =   125
            Top             =   1290
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Phone"
            Height          =   255
            Index           =   44
            Left            =   1680
            TabIndex        =   103
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "EMail"
            Height          =   255
            Index           =   43
            Left            =   1680
            TabIndex        =   102
            Top             =   720
            Width           =   615
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title"
            Height          =   255
            Index           =   51
            Left            =   1800
            TabIndex        =   124
            Top             =   420
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "Title/First Name/Last Name"
            Height          =   255
            Index           =   37
            Left            =   120
            TabIndex        =   101
            Top             =   120
            Width           =   2175
         End
      End
      Begin MSComctlLib.TabStrip TabStrip2 
         Height          =   2160
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   3810
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   5
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Location "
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
               Caption         =   "Accounts "
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Other"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Supplier ID #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Tag             =   "0"
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&City:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   14
      Left            =   360
      TabIndex        =   71
      Top             =   480
      Width           =   495
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10080
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10080
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   2760
      TabIndex        =   70
      Tag             =   "0"
      Top             =   120
      Width           =   735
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
         Caption         =   "&Close"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmAddSup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
' APP-324 KT 9/9/14 - Suppliers - Set up a table for airline classes used on the invoice
' APP-965 MR 20150423 Suppliers - Do not allow same airline code on multiple suppliers
' APP-1866 KT 15/4/15 - Odyssey PO Rollup
' APP-3384 - Subtask of APP-1866 - Rollup instructions needs to be updated KT 11/12/15
' APP-3642 KT 16/3/16 - Supplier Screen in Pre-Release is too large for users. Needs to be amended.
' APP-3800 KT 05/05/16 - Rollup Option Automatically Added on Modification
' APP-3992 KT 23/06/16 - Change the Web Address field in Suppliers in Odyssey Admin to 200 characters
' APP-5518 KT 06/09/17 - Create an Airline Supplier Price Entry in Odyssey Admin
Dim Loading As Integer
Dim WarnLocUpdate As Boolean
Dim UpdateAir As Boolean
Dim cmbCityLoad As Boolean
Dim cmbBilCountryLoad As Boolean
Dim cmbCorrCountryLoad As Boolean
Dim cmbLocCountryLoad As Boolean
Dim cmbBilStateLoad As Boolean
Dim cmbCorrStateLoad As Boolean
Dim cmbLocStateLoad As Boolean
Dim iEditAddRollup  As Integer ' 0 = Edit, 1 = Add  APP-1866 KT 15/4/15 - Odyssey PO Rollup
Dim iRollupID   As Integer
Dim txtSQL$
'APP-965 MOD START
    Dim txtSQL2$
'APP-965 MOD END
Const supp_index = 41     'index of supplier_id txtItem
Const no_txtItem = 38     'No of txtItems minus 3 (supplier_id, airline_code, airline_no)

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnAmen_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     'Add Amenity
        frmAddAmen.Show vbModal
        If Val(frmAddAmen.Tag) > 0 Then
            For i = 1 To lstAmen.ListItems.count
                If lstAmen.ListItems(i).Key = frmAddAmen.cmbType.Text & "&" & frmAddAmen.cmbAmn.ItemData(frmAddAmen.cmbAmn.ListIndex) & "&" & frmAddAmen.lbl(0).Tag Then
                    MsgBox "Amenity already exists.", vbExclamation, GetAppTitle
                    Exit Sub
                End If
            Next i
            
            lstAmen.ListItems.Add , frmAddAmen.cmbType.Text & "&" & frmAddAmen.cmbAmn.ItemData(frmAddAmen.cmbAmn.ListIndex) & "&" & frmAddAmen.lbl(0).Tag, frmAddAmen.cmbType.Text
            lstAmen.ListItems(lstAmen.ListItems.count).subItems(1) = frmAddAmen.cmbAmn.Text
            Unload frmAddAmen
        End If
    
    Case 1:     'Remove amenity
        If Not lstAmen.SelectedItem Is Nothing Then
            lstAmen.ListItems.Remove lstAmen.SelectedItem.Index
        End If
        
    End Select
    
    If Loading Then Exit Sub
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)

End Sub

Private Sub btnThird_Click()
Dim tmpChange As Integer

    tmpChange = gCHANGE
    gCHANGE = False
    LoadVBForm frmFindRefSel
    frmFindRefSel!optRef(0).enabled = False
    frmFindRefSel!optRef(1).Value = True
    frmFindRefSel.Show vbModal
    If gCHANGE Then
        chkVouch.enabled = True
        chkCorrespondence.enabled = True
        chkBilling.enabled = True
        If Val(Me.Tag) <= 0 Then
            chkVouch.Value = 1
        End If
        cmbThird.AddItem frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.row * frmFindRefSel.grdRef.Cols + 1)
        cmbThird.ItemData(cmbThird.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        cmbThird.ListIndex = cmbThird.NewIndex
        Unload frmFindRefSel
        Set frmFindRefSel = Nothing
    End If
    gCHANGE = tmpChange
        
End Sub

Private Sub chkCorrespondence_Click()
Dim clear As Boolean
Dim i As Integer
Dim rval&

    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

    If chkCorrespondence.Value = vbChecked Then    'if we are checking this box
        clear = False
        For i = 33 To 37    'loop through correspondence address details
            If txtItem(i).Text <> "" Then
                clear = True
                Exit For
            End If
        Next i
        If Not clear Then
            If cmbCorrContact.ListIndex > 0 Then
                clear = True
            End If
        End If
        
        If clear Then
            rval& = MsgBox("Correspondence details are already entered. This action will DELETE correspondence address details.  Do you wish to proceed?", vbYesNo, GetAppTitle)
            If rval& = vbYes Then
                For i = 33 To 37    'loop through correspondence address details
                    txtItem(i).Text = ""    'clear field
                Next i
                cmbCorrContact.ListIndex = -1
                cmbCorrCountry.ListIndex = -1
                cmbCorrState.ListIndex = -1
            Else
                chkCorrespondence.Value = vbUnchecked
            End If
        End If
    End If

End Sub
Private Sub chkBilling_Click()
Dim clear As Boolean
Dim i As Integer
Dim rval&

    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

    If chkBilling.Value = vbChecked Then    'if we are checking this box
        clear = False
        For i = 28 To 32    'loop through billing address details
            If txtItem(i).Text <> "" Then
                clear = True
                Exit For
            End If
        Next i
        If Not clear Then
            If cmbBilContact.ListIndex > 0 Then
                clear = True
            End If
        End If
        
        If clear Then
            rval& = MsgBox("Billing details are already entered. This action will DELETE billing address details.  Do you wish to proceed?", vbYesNo, GetAppTitle)
            If rval& = vbYes Then
                For i = 28 To 32    'loop through billing address details
                    txtItem(i).Text = ""    'clear field
                Next i
                txtItem(44).Text = ""
                cmbBilContact.ListIndex = -1
                cmbBilCountry.ListIndex = -1
                cmbBilState.ListIndex = -1
            Else
                chkBilling.Value = vbUnchecked
            End If
        End If
    End If

End Sub

Private Sub chkExcludeFromTM_Click()
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

End Sub

Private Sub chkInactive_Click()
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

End Sub

Private Sub chkPPO_Click()

    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
End Sub

Private Sub chkVouch_Click()

    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

End Sub

Private Sub cmbBilCountry_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbBilCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbBilCountry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & Trim$(FixQuote(cmbBilCountry.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cmbBilCountry, txtSQL$, 0)
    End If
    
End Sub

Private Sub cmbBilCountry_LostFocus()
    If Loading Then Exit Sub
    If cmbBilCountry.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbBilCountry.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & Trim$(FixQuote(cmbBilCountry.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cmbBilCountry, txtSQL$, 0)
End Sub

Private Sub cmbBilState_Click()
    'only enable save if changes made
    If Loading Then Exit Sub
   
    flemnu(0).enabled = True
    btnsel(0).enabled = True

End Sub

Private Sub cmbBilState_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If cmbBilCountry.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbBilState.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbBilState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbBilCountry.ItemData(cmbBilCountry.ListIndex) & " AND state_name LIKE '" & Trim$(FixQuote(cmbBilState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbBilState, txtSQL$, 0)
    End If

End Sub

Private Sub cmbBilState_LostFocus()
    If Loading Then Exit Sub
    If cmbBilCountry.ListIndex < 0 Then Exit Sub
    If cmbBilState.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbBilState.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbBilCountry.ItemData(cmbBilCountry.ListIndex) & " AND state_name LIKE '" & Trim$(FixQuote(cmbBilState.Text)) & "%' ORDER BY state_name"
    Call LoadBox(cmbBilState, txtSQL$, 0)
End Sub

Private Sub cmbCity_Click()
    
    'only enable save if changes made
    If Loading Then Exit Sub
   
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCity.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
        txtSQL$ = "select city_id, city_name from city_view WHERE city_name like '" & FixQuote(Trim$(cmbCity.Text)) & "%' order by city_name"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If

End Sub

Private Sub cmbCity_LostFocus()
    If Loading Then Exit Sub
    If cmbCity.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCity.Text)) <= 0 Then Exit Sub
    txtSQL$ = "select city_id, city_name from city_view WHERE city_name like '" & FixQuote(Trim$(cmbCity.Text)) & "%' order by city_name"
    Call LoadBox(cmbCity, txtSQL$, 0)
End Sub

Private Sub cmbCorrCountry_KeyPress(KeyAscii As Integer)

    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCorrCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCorrCountry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & FixQuote(Trim$(cmbCorrCountry.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cmbCorrCountry, txtSQL$, 0)
    End If

End Sub

Private Sub cmbCorrCountry_LostFocus()
    If Loading Then Exit Sub
    If cmbCorrCountry.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCorrCountry.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & FixQuote(Trim$(cmbCorrCountry.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cmbCorrCountry, txtSQL$, 0)
End Sub

Private Sub cmbCorrState_Click()
    'only enable save if changes made
    If Loading Then Exit Sub
   
    flemnu(0).enabled = True
    btnsel(0).enabled = True

End Sub

Private Sub cmbCorrState_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If cmbCorrCountry.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbCorrState.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbCorrState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCorrCountry.ItemData(cmbCorrCountry.ListIndex) & " AND state_name LIKE '" & FixQuote(Trim$(cmbCorrState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbCorrState, txtSQL$, 0)
    End If

End Sub

Private Sub cmbCorrState_LostFocus()
    If Loading Then Exit Sub
    If cmbCorrCountry.ListIndex < 0 Then Exit Sub
    If cmbCorrState.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbCorrState.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCorrCountry.ItemData(cmbCorrCountry.ListIndex) & " AND state_name LIKE '" & FixQuote(Trim$(cmbCorrState.Text)) & "%' ORDER BY state_name"
    Call LoadBox(cmbCorrState, txtSQL$, 0)
End Sub

Private Sub cmbLocContact_Click()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
    Select Case cmbLocContact.ListIndex
    'kc MOD 21/2/02 Only Local Contact can be selected.
    Case 0:
        If txtItem(2).Text = "" Then   'if no Location Contact Name exists
            Call MsgBox("No name entered for Location Contact Name.", vbOKOnly, GetAppTitle)
        End If
'    Case 1:
'        If txtItem(7).text = "" Then    'if no FIT manager exists
'            Call MsgBox("No name entered for FIT Manager.", vbOKOnly, getapptitle)
'        End If
'    Case 2:
'        If txtItem(12).text = "" Then    'if no reservation manager exists
'            Call MsgBox("No name entered for Reservation Manager.", vbOKOnly, getapptitle)
'        End If
'    Case 3:
'        If txtItem(17).text = "" Then   'if no accounts manager exists
'            Call MsgBox("No name entered for Accounts Manager.", vbOKOnly, getapptitle)
'        End If
'    Case 4:
'        If txtItem(59).Text = "" Then   'if no Other Contact Name exists
'            Call MsgBox("No name entered for Other Contact Name.", vbOKOnly, GetAppTitle)
'        End If
    End Select
End Sub
Private Sub cmbBilContact_Click()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

    Select Case cmbBilContact.ListIndex
    Case 0:
        If txtItem(2).Text = "" Then   'if no general Contact Name exists
            Call MsgBox("No name entered for Location Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 1:
        If txtItem(7).Text = "" Then    'if no FIT Contact Name exists
            Call MsgBox("No name entered for FIT Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 2:
        If txtItem(12).Text = "" Then    'if no reservation Contact Name exists
            Call MsgBox("No name entered for Reservations Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 3:
        If txtItem(17).Text = "" Then   'if no accounts Contact Name exists
            Call MsgBox("No name entered for Accounts Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 4:
        If txtItem(59).Text = "" Then   'if no Other Contact Name exists
            Call MsgBox("No name entered for Other Contact Name.", vbOKOnly, GetAppTitle)
        End If
    End Select

End Sub
Private Sub cmbCorrContact_Click()
    
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

    Select Case cmbCorrContact.ListIndex
    Case 0:
        If txtItem(2).Text = "" Then   'if no Location Contact Name exists
            Call MsgBox("No name entered for Location Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 1:
        If txtItem(7).Text = "" Then    'if no FIT Contact Name exists
            Call MsgBox("No name entered for FIT Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 2:
        If txtItem(12).Text = "" Then    'if no reservations Contact Name exists
            Call MsgBox("No name entered for Reservations Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 3:
        If txtItem(17).Text = "" Then   'if no accounts Contact Name exists
            Call MsgBox("No name entered for Accounts Contact Name.", vbOKOnly, GetAppTitle)
        End If
    Case 4:
        If txtItem(59).Text = "" Then   'if no Other Contact Name exists
            Call MsgBox("No name entered for Other Contact Name.", vbOKOnly, GetAppTitle)
        End If
    End Select

End Sub
Private Sub cmbCheck_Click()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If

End Sub

Private Sub cmbLocCountry_KeyPress(KeyAscii As Integer)
    
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbLocCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbLocCountry.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & FixQuote(Trim$(cmbLocCountry.Text)) & "%' ORDER by rtrim(country_name)"
        Call LoadBox(cmbLocCountry, txtSQL$, 0)
    End If

End Sub

Private Sub cmbLocCountry_LostFocus()
    
    If Loading Then Exit Sub
    If cmbLocCountry.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbLocCountry.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT DISTINCT country_id, rtrim(country_name) FROM country WHERE country_name like '" & FixQuote(Trim$(cmbLocCountry.Text)) & "%' ORDER by rtrim(country_name)"
    Call LoadBox(cmbLocCountry, txtSQL$, 0)

End Sub

Private Sub cmbLocState_Change()
Dim i As Integer
Dim warn As Boolean

    'if updating location fields and billing/correspondence details
    'already exist, issue warning message.
    If Not WarnLocUpdate Then
        For i = 28 To 32    'loop through billing address details
            If txtItem(i).Text <> "" Then
                warn = True
                Exit For
            End If
        Next i
        If Not warn Then
            For i = 33 To 37    'loop through correspondence address details
                If txtItem(i).Text <> "" Then
                    warn = True
                    Exit For
                End If
            Next i
            If cmbBilCountry.ListIndex > 0 Or cmbBilState.ListIndex > 0 Or cmbCorrCountry.ListIndex > 0 Or cmbCorrState.ListIndex > 0 Then
                warn = True
            End If
        End If
        If warn Then
        'if need to issue warning and a warning not previously issued
            Call MsgBox("Location details may differ from Billing and Correspondence Details.  Update Billing and Correspondence Details if required.", vbOKOnly, GetAppTitle)
            WarnLocUpdate = True 'flag warning issued
            Exit Sub
        End If
    End If

End Sub

Private Sub cmbLocState_Click()
    'only enable save if changes made
    If Loading Then Exit Sub
   
    flemnu(0).enabled = True
    btnsel(0).enabled = True

End Sub

Private Sub cmbLocState_KeyPress(KeyAscii As Integer)
    
    If Loading Then Exit Sub
    If cmbLocCountry.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbLocState.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbLocState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " AND state_name LIKE '" & FixQuote(Trim$(cmbLocState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbLocState, txtSQL$, 0)
    End If
    
End Sub

Private Sub cmbLocState_LostFocus()
    If Loading Then Exit Sub
    If cmbLocCountry.ListIndex < 0 Then Exit Sub
    If cmbLocState.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbLocState.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbLocCountry.ItemData(cmbLocCountry.ListIndex) & " AND state_name LIKE '" & FixQuote(Trim$(cmbLocState.Text)) & "%' ORDER BY state_name"
    Call LoadBox(cmbLocState, txtSQL$, 0)
End Sub

Private Sub cmbThird_Click()

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
    If cmbThird.ItemData(cmbThird.ListIndex) > 0 Then
        chkVouch.enabled = True
        chkCorrespondence.enabled = True
        chkBilling.enabled = True
    Else
        chkVouch.Value = 0
        chkVouch.enabled = False
        chkCorrespondence.Value = 0
        chkCorrespondence.enabled = False
        chkBilling.Value = 0
        chkBilling.enabled = False
    End If
    
End Sub

Private Sub cmdAddRollup_Click()

    cboRollupOption.Text = ""
    DTPEffectiveDate.Value = Now
    cboRollupOption.enabled = True
    DTPEffectiveDate.enabled = True
    cmdSaveRollup.enabled = True
    cmdEditRollup.enabled = False
    cmdAddRollup.enabled = False
    cmdDeleteRollup.enabled = False
    grdRollup.enabled = False
    iEditAddRollup = 1
    
End Sub

Private Sub cmdDeleteRollup_Click()

    txtSQL$ = "Delete AccPORollup where ID = " & iRollupID
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        Call MsgBox("Error Deleting Rollup record: " & Err.Description, vbExclamation, GetAppTitle)
        Exit Sub
    End If

    LoadRollupGrid
    grdRollup.enabled = True
    cmdSaveRollup.enabled = False
    cmdEditRollup.enabled = False
    cmdDeleteRollup.enabled = False
    cmdAddRollup.enabled = True
    
End Sub

Private Sub cmdEditRollup_Click()

    cboRollupOption.enabled = True
    DTPEffectiveDate.enabled = True
    cmdSaveRollup.enabled = True
    cmdEditRollup.enabled = False
    cmdAddRollup.enabled = False
    cmdDeleteRollup.enabled = False
    grdRollup.enabled = False
    iEditAddRollup = 0
    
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

Private Sub cmdSaveRollup_Click()

    If cboRollupOption.ListIndex = -1 Then
        MsgBox "You must select a Rollup Option", vbCritical
        cboRollupOption.SetFocus
        Exit Sub
    End If
    
    If iEditAddRollup = 0 Then
        ' Edit ie Update
        txtSQL$ = "Update AccPORollup set RollupOption = " & cboRollupOption.ListIndex & ", EffectiveDate = '" & Format(DTPEffectiveDate.Value, "1 mmm yyyy") & "', "
        txtSQL$ = txtSQL$ & "LastUpdatedDate = '" & Format(Now, "dd mmm yyyy") & "', "
        txtSQL$ = txtSQL$ & "UpdatedBy = '" & FixQuote(gUSRID) & "' where ID = " & iRollupID
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 1 Then
            Call MsgBox("Error Updating Rollup record: " & Err.Description, vbExclamation, GetAppTitle)
            Exit Sub
        End If
    Else
        ' Add ie Insert
        txtSQL$ = "INSERT INTO AccPORollup (RollupOption,EffectiveDate,LastUpdatedDate,UpdatedBy,SupplierID) values ("
        txtSQL$ = txtSQL$ & cboRollupOption.ListIndex & ", '" & Format(DTPEffectiveDate.Value, "1 mmm yyyy") & "', '" & Format(Now, "dd mmm yyyy") & "', '" & FixQuote(gUSRID) & "', " & "'ODYS-" & Trim(Me.Tag) & "')"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 1 Then
            Call MsgBox("Error Inserting Rollup record: " & Err.Description, vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
       
    LoadRollupGrid
    grdRollup.enabled = True
    cmdSaveRollup.enabled = False
    cmdEditRollup.enabled = False
    cmdDeleteRollup.enabled = False
    cmdAddRollup.enabled = True

    
End Sub

Private Sub cmdUpdatePricing_Click()

Dim txtSQL$





    ' APP-5518 KT 6/9/17 - Create an Airline Supplier Price Entry in Odyssey Admin

    
    
'    ' Check if the Airline code already exists, if not add it now so we can add the Air Classes
'    If txtItem(39).Text <> "" Then
'        txtSQL$ = "Select airline_code from supplier_air where airline_code = '" & Trim(txtItem(39).Text) & "'"
'        If ATTEMPT(1, QUERY, txtSQL$, True) < 1 Then
'            txtSQL$ = "INSERT INTO supplier_air (supplier_id, airline_code, airline_no) VALUES (" & Me.Tag & ", '" & txtItem(39).Text & "', '" & Format(txtItem(40).Text, "0000") & "')"
'            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 1 Then
'                Call MsgBox("Error inserting Supplier Air record for " & txtItem(39), vbExclamation, GetAppTitle)
'                Exit Sub
'            End If
'        End If
'    End If

    frmAirPricing.Tag = txtItem(39).Text
    frmAirPricing.Show vbModal
    ' Refresh the grid with updated data
    grdPricing.clear
    grdPricing.Rows = 2
    grdPricing.TextMatrix(0, 0) = "Price Entry Code"
    grdPricing.ColWidth(0) = 3000

    txtSQL$ = "select price_entry_code from airline_price_entry where airline_code = '" & Trim(txtItem(39).Text) & "' order by price_entry_code"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdPricing.TextMatrix(grdPricing.Rows - 1, 0) = RECSET(0)("price_entry_code")
            grdPricing.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If

End Sub

Private Sub cmdUpdateClass_Click()

Dim txtSQL$

        ' APP-324 KT 9/9/14 - Suppliers - Set up a table for airline classes used on the invoice
        ' Check if the Airline code already exists, if not add it now so we can add the Air Classes
        If txtItem(39).Text <> "" Then
            txtSQL$ = "Select airline_code from supplier_air where airline_code = '" & Trim(txtItem(39).Text) & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) < 1 Then
                txtSQL$ = "INSERT INTO supplier_air (supplier_id, airline_code, airline_no) VALUES (" & Me.Tag & ", '" & txtItem(39).Text & "', '" & Format(txtItem(40).Text, "0000") & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 1 Then
                    Call MsgBox("Error inserting Supplier Air record for " & txtItem(39), vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        End If


        frmAirClass.Tag = txtItem(39).Text
        frmAirClass.Show vbModal
        ' Refresh the grid with updated data
        grdAirClass.clear
        grdAirClass.Rows = 2
        grdAirClass.TextMatrix(0, 0) = "Class"
        grdAirClass.TextMatrix(0, 1) = "Description"
        grdAirClass.ColWidth(1) = 1800
        txtSQL$ = "select sc.class_of_service as 'Class Code', vac.description as 'Class Desc' from supplier s inner join supplier_air sa on "
        txtSQL$ = txtSQL$ & "s.supplier_id = sa.supplier_id inner join airline_seat_class sc on sa.airline_code = sc.airline_code "
        txtSQL$ = txtSQL$ & "inner join vwLK_airline_class vac on sc.airline_class = vac.id where s.supplier_id = " & Me.Tag
        txtSQL$ = txtSQL$ & " order by sc.class_of_service"
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            grdAirClass.Rows = 2
            grdAirClass.TextMatrix(0, 0) = "Class"
            grdAirClass.TextMatrix(0, 1) = "Description"
            grdAirClass.ColWidth(1) = 1800
            Do Until RECSET(1).EOF
                grdAirClass.TextMatrix(grdAirClass.Rows - 1, 0) = RECSET(1)("Class Code")
                grdAirClass.TextMatrix(grdAirClass.Rows - 1, 1) = RECSET(1)("Class Desc")
                grdAirClass.AddItem ""
                RECSET(1).MoveNext
            Loop
        End If

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom$
Dim rval&
Dim vcomma As String
Dim LocCountryVal As String
Dim BilCountryVal As String
Dim CorrCountryVal As String
Dim LocStateVal As String
Dim BilStateVal As String
Dim CorrStateVal As String
Dim LocVal As String
Dim SalesVal As String
Dim ResVal As String
Dim AccVal As String
Dim city As Integer
Dim paymentMethod As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:  'save
    
'        ' APP-3282 KT 13/11/15 Suppliers Emails & Payment Details -behind the scenes bug
'        ' cmbCorrContact.ListIndex not being set correctly sometimes, if -1 default it to zero
'        If cmbCorrContact.ListIndex = -1 Then
'            cmbCorrContact.ListIndex = 0
'        End If
    
        If cmbLocCountry.ListIndex > -1 Then
            LocCountryVal = Format(cmbLocCountry.ItemData(cmbLocCountry.ListIndex))
        Else
            LocCountryVal = Format(0)
        End If
        If cmbLocState.ListIndex > -1 Then
            LocStateVal = Format(cmbLocState.ItemData(cmbLocState.ListIndex))
        Else
            LocStateVal = Format(0)
        End If
        If cmbBilCountry.ListIndex > -1 Then
            BilCountryVal = Format(cmbBilCountry.ItemData(cmbBilCountry.ListIndex))
        Else
            BilCountryVal = Format(0)
        End If
        If cmbBilState.ListIndex > -1 Then
            BilStateVal = Format(cmbBilState.ItemData(cmbBilState.ListIndex))
        Else
            BilStateVal = Format(0)
        End If
        If cmbCorrCountry.ListIndex > -1 Then
            CorrCountryVal = Format(cmbCorrCountry.ItemData(cmbCorrCountry.ListIndex))
        Else
            CorrCountryVal = Format(0)
        End If
        If cmbCorrState.ListIndex > -1 Then
            CorrStateVal = Format(cmbCorrState.ItemData(cmbCorrState.ListIndex))
        Else
            CorrStateVal = Format(0)
        End If
        
        'check data
        If Len(Trim$(txtItem(1).Text)) <= 0 Then
            Call MsgBox("Enter a NAME before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        If cmbCity.ListIndex < 0 Then
            Call MsgBox("Select a CITY before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If txtItem(40).Text <> "" And Not IsNumeric(txtItem(40).Text) Then
            Call MsgBox("Airline number must be numeric", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If cmbLocContact.ListIndex < 0 Then
            Call MsgBox("Select a Location Contact before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(txtItem(6).Text) <= 0 Then 'kc MOD 21/2/02
            rval& = MsgBox("A Location fax number has not been entered.  Do you wish to enter a fax number?", vbYesNo, GetAppTitle)
            If rval& = vbYes Then
                Exit Sub
            End If
        End If
        If Len(txtItem(5).Text) <= 0 Then 'kc MOD 21/2/02
            rval& = MsgBox("A Location phone number has not been entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

        If txtItem(22).Text = "" Or txtItem(25).Text = "" Or LocCountryVal < 1 Then
        'if no 1st line address, city, or country entered
            Call MsgBox("Location address details must be entered before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Check bank details
        If optPay(1).Value = True Then
            If Trim$(txtItem(41).Text) = "" Or Not IsNumeric(txtItem(41).Text) Then
                Call MsgBox("Bank BSB must be numeric", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Trim$(txtItem(42).Text) = "" Then
                Call MsgBox("Bank Account No must be entered", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            If Trim$(txtItem(43).Text) = "" Then
                Call MsgBox("Bank Account Title must be entered", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
               
        If cmbBilContact.ListIndex < 0 And chkBilling.Value = vbUnchecked Then
            For i = 28 To 32
                If txtItem(i).Text <> "" Then
                    Call MsgBox("Select a Billing Contact before Saving.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            Next i
            rval& = MsgBox("No Billing Details entered.  Click YES to use Location Details for Billing.  Click NO to enter Billing Details manually.", vbYesNo, GetAppTitle)
            If rval& = vbYes Then
                cmbBilContact.ListIndex = cmbLocContact.ListIndex
                txtItem(28).Text = txtItem(22).Text
                txtItem(29).Text = txtItem(23).Text
                txtItem(30).Text = txtItem(24).Text
                txtItem(31).Text = txtItem(25).Text
                txtItem(32).Text = txtItem(26).Text
                BilCountryVal = LocCountryVal
                BilStateVal = LocStateVal
                cmbBilCountry.clear
                cmbBilCountry.AddItem Trim$(cmbLocCountry.Text)
                cmbBilCountry.ItemData(cmbBilCountry.NewIndex) = cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
                cmbBilCountry.ListIndex = cmbBilCountry.NewIndex
                If Trim$(cmbLocState.Text) <> "" Then
                    cmbBilState.clear
                    cmbBilState.AddItem Trim$(cmbLocState.Text)
                    cmbBilState.ItemData(cmbBilState.NewIndex) = cmbLocState.ItemData(cmbLocState.ListIndex)
                    cmbBilState.ListIndex = cmbBilState.NewIndex
                End If
            Else
                Exit Sub
            End If
        End If
        If cmbCorrContact.ListIndex < 0 And chkCorrespondence = vbUnchecked Then
            For i = 33 To 37
                If txtItem(i).Text <> "" Then
                    Call MsgBox("Select a Correspondence Contact before Saving.", vbExclamation, GetAppTitle)
                    Exit Sub    'do not proceed with save
                End If
            Next i
            rval& = MsgBox("No Correspondence Details entered.  Click YES to use Location Details for Correspondence.  Click NO to enter Correspondence Details manually.", vbYesNo, GetAppTitle)
            If rval& = vbYes Then
                cmbCorrContact.ListIndex = cmbLocContact.ListIndex
                txtItem(33).Text = txtItem(22).Text
                txtItem(34).Text = txtItem(23).Text
                txtItem(35).Text = txtItem(24).Text
                txtItem(36).Text = txtItem(25).Text
                txtItem(37).Text = txtItem(26).Text
                CorrCountryVal = LocCountryVal
                CorrStateVal = LocStateVal
                cmbCorrCountry.clear
                cmbCorrCountry.AddItem Trim$(cmbLocCountry.Text)
                cmbCorrCountry.ItemData(cmbCorrCountry.NewIndex) = cmbLocCountry.ItemData(cmbLocCountry.ListIndex)
                cmbCorrCountry.ListIndex = cmbCorrCountry.NewIndex
                If Trim$(cmbLocState.Text) <> "" Then
                    cmbCorrState.clear
                    cmbCorrState.AddItem Trim$(cmbLocState.Text)
                    cmbCorrState.ItemData(cmbCorrState.NewIndex) = cmbLocState.ItemData(cmbLocState.ListIndex)
                    cmbCorrState.ListIndex = cmbCorrState.NewIndex
                End If
            Else
                Exit Sub    'Do not proceed with save
            End If

        End If
        
        If optPay(0).Value = True And chkBilling = vbUnchecked Then
            If cmbCheck.ListIndex < 0 Then
                Call MsgBox("No Cheque Type has been selected. Please select a Cheque Type before Saving.", vbExclamation, GetAppTitle)
                Exit Sub    'do not proceed with save
            End If
        End If
      
        If cmbCity.ListIndex > -1 Then
            city = Format(cmbCity.ItemData(cmbCity.ListIndex))
        Else
            city = Format(0)
        End If
        If optPay(0).Value = True Then
            paymentMethod = "C"
        Else
            paymentMethod = "E"
        End If
        
        'ph mod1824 25.08.2005 Validate email addresses
        Dim addressText(), addressField() As Variant
        addressText() = Array(txtItem(4).Text, txtItem(9).Text, txtItem(14).Text, txtItem(19).Text, txtItem(58).Text)
        addressField() = Array("Location", "FIT", "Reservations", "Accounts", "Other")
        
        For i = 0 To UBound(addressText)
            If InStr(addressText(i), "@") < 2 And Len(addressText(i)) > 0 Then
                Call MsgBox("Email Address for " & addressField(i) & " is not valid", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next i

        If gMODIFY Then     'if modifying existing supplier
            txtSQL$ = "UPDATE dbo.supplier SET supplier_id = " & txtItem(0).Text & ", name = '" & FixQuote(Trim$(txtItem(1).Text)) & "', city_id = " & FixQuote(city) & ", general_manager = '" & FixQuote(Trim$(txtItem(2).Text)) & "', general_title = '" & FixQuote(Trim$(txtItem(3).Text)) & "', general_email = '" & FixQuote(Trim$(txtItem(4).Text)) & "', general_phone = '" & FixQuote(Trim$(txtItem(5).Text)) & "', general_fax = '" & FixQuote(Trim$(txtItem(6).Text)) & "', sales_manager = '" & FixQuote(Trim$(txtItem(7).Text)) & "', sales_title = '" & FixQuote(Trim$(txtItem(8).Text)) & "', sales_email = '" & FixQuote(Trim$(txtItem(9).Text)) & "', sales_phone = '" & FixQuote(Trim$(txtItem(10).Text)) & "', sales_fax = '" & FixQuote(Trim$(txtItem(11).Text)) & "', "
            txtSQL$ = txtSQL$ & " reservation_manager = '" & FixQuote(Trim$(txtItem(12).Text)) & "', reservation_title = '" & FixQuote(Trim$(txtItem(13).Text)) & "', reservation_email = '" & FixQuote(Trim$(txtItem(14).Text)) & "', reservation_phone = '" & FixQuote(Trim$(txtItem(15).Text)) & "', reservation_fax = '" & FixQuote(Trim$(txtItem(16).Text)) & "', "
            txtSQL$ = txtSQL$ & " accounts_manager = '" & FixQuote(Trim$(txtItem(17).Text)) & "', accounts_title = '" & FixQuote(Trim$(txtItem(18).Text)) & "', accounts_email = '" & FixQuote(Trim$(txtItem(19).Text)) & "', accounts_phone = '" & FixQuote(Trim$(txtItem(20).Text)) & "', accounts_fax = '" & FixQuote(Trim$(txtItem(21).Text)) & "', loc_contact = " & cmbLocContact.ListIndex & ", address_1 = '" & FixQuote(Trim$(txtItem(22).Text)) & "', address_2 = '" & FixQuote(Trim$(txtItem(23).Text)) & "', address_3 = '" & FixQuote(Trim$(txtItem(24).Text)) & "', city = '" & FixQuote(Trim$(txtItem(25).Text)) & "', zip = '" & FixQuote(Trim$(txtItem(26).Text)) & "', country_id = " & LocCountryVal & ", state_id = " & LocStateVal & ", web_page = '" & FixQuote(Trim$(txtItem(27).Text)) & "', third_party_id = " & cmbThird.ItemData(cmbThird.ListIndex) & ", third_voucher = " & chkVouch.Value & ", third_correspondence = " & chkCorrespondence.Value & ", third_billing = " & chkBilling.Value & ", "
            txtSQL$ = txtSQL$ & " bil_contact = " & cmbBilContact.ListIndex & ", bil_address_1 = '" & FixQuote(Trim$(txtItem(28).Text)) & "', bil_address_2 = '" & FixQuote(Trim$(txtItem(29).Text)) & "', bil_address_3 = '" & FixQuote(Trim$(txtItem(30).Text)) & "', bil_city = '" & FixQuote(Trim$(txtItem(31).Text)) & "', bil_zip = '" & FixQuote(Trim$(txtItem(32).Text)) & "', bil_country_id = " & BilCountryVal & ", bil_state_id = " & BilStateVal & ", check_type = " & cmbCheck.ListIndex + 1 & ", tax_id = '" & FixQuote(Trim$(txtItem(44).Text)) & "', corr_contact = " & cmbCorrContact.ListIndex & ", corr_address_1 = '" & FixQuote(Trim$(txtItem(33).Text)) & "', corr_address_2 = '" & FixQuote(Trim$(txtItem(34).Text)) & "', corr_address_3 = '" & FixQuote(Trim$(txtItem(35).Text)) & "', corr_city = '" & FixQuote(Trim$(txtItem(36).Text)) & "', corr_zip = '" & FixQuote(Trim$(txtItem(37).Text)) & "', corr_country_id = " & CorrCountryVal & ", corr_state_id = " & CorrStateVal & ", "
            txtSQL$ = txtSQL$ & " general_first = '" & FixQuote(Trim$(txtItem(45).Text)) & "', general_type = '" & FixQuote(Trim$(txtItem(49).Text)) & "', sales_first = '" & FixQuote(Trim$(txtItem(48).Text)) & "', sales_type = '" & FixQuote(Trim$(txtItem(52).Text)) & "', reservation_first = '" & FixQuote(Trim$(txtItem(47).Text)) & "', reservation_type = '" & FixQuote(Trim$(txtItem(51).Text)) & "', accounts_first = '" & FixQuote(Trim$(txtItem(46).Text)) & "', accounts_type = '" & FixQuote(Trim$(txtItem(50).Text)) & "',"
            txtSQL$ = txtSQL$ & " comments = '" & FixQuote(Trim$(txtItem(38).Text)) & "', paymethod = '" & paymentMethod & "', bankbsb = '" & Trim$(txtItem(41).Text) & "', bankacctnum = '" & Trim$(txtItem(42).Text) & "', bankaccttitle = '" & FixQuote(Trim$(txtItem(43).Text)) & "', inactive = " & Me.chkInactive & ", ExcludeFromTM = " & Me.chkExcludeFromTM & ", "
            txtSQL$ = txtSQL$ & " other_type = '" & FixQuote(Trim$(txtItem(53).Text)) & "', other_first = '" & FixQuote(Trim$(txtItem(54).Text)) & "', other_manager = '" & FixQuote(Trim$(txtItem(59).Text)) & "', other_title = '" & FixQuote(Trim$(txtItem(56).Text)) & "', other_email = '" & FixQuote(Trim$(txtItem(58).Text)) & "', other_phone = '" & FixQuote(Trim$(txtItem(57).Text)) & "', other_fax = '" & FixQuote(Trim$(txtItem(55).Text)) & "', "
            txtSQL$ = txtSQL$ & " Pre_Purchase_Order = " & Me.chkPPO
            txtSQL$ = txtSQL$ & ", Modifier_Id = '" & FixQuote(gUsrUid) & "'"
            txtSQL$ = txtSQL$ & ", Modify_date = GETDATE() "
            txtSQL$ = txtSQL$ & " WHERE supplier_id = " & txtItem(0).Tag
            
            'If supplier name has changed
            If FixQuote(Trim$(txtItem(1).Tag)) <> FixQuote(Trim$(txtItem(1).Text)) Then
                txtSQL$ = txtSQL$ & "; exec usp_supplier_name_update " & txtItem(0).Tag
            End If
            
        Else                'adding a new supplier
            'Check for Duplicate Supplier Name + city OR Supplier Name + Address Line1
            'txtSQL$ = "SELECT supplier_id, name FROM supplier WHERE (name LIKE '%" & Trim$(txtItem(0).text) & "%' AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ") OR (name LIKE '%" & Trim$(txtItem(0).text) & "%' AND address_1 LIKE '%" & Trim$(txtItem(22).text) & "%')"
            txtSQL$ = "SELECT supplier_id, name FROM dbo.supplier WHERE (name = '" & FixQuote(Trim$(txtItem(1).Text)) & "' AND city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ") OR (name = '" & FixQuote(Trim$(txtItem(1).Text)) & "' AND address_1 LIKE '%" & FixQuote(Trim$(txtItem(22).Text)) & "%')"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If MsgBox("There is at least one similar supplier already present in the database.  Are you absolutely sure you want to continue ?", vbYesNo, "Confirm ") = vbNo Then
                    Exit Sub
                End If
            End If
            rval& = GetId("SUPPLIER")
            If rval& Then   'if supplier_id retrieved
                Me.Tag = rval&
                txtItem(0).Text = Me.Tag
                txtItem(0).Tag = Me.Tag
                txtSQL$ = "INSERT INTO dbo.supplier (supplier_id, name, city_id, general_manager, general_title, general_email, general_phone, general_fax, sales_manager, sales_title, sales_email, sales_phone, sales_fax, reservation_manager, reservation_title, reservation_email, reservation_phone, reservation_fax, "
                txtSQL$ = txtSQL$ & "accounts_manager, accounts_title, accounts_email, accounts_phone, accounts_fax, loc_contact, address_1, address_2, address_3, city, zip, country_id, state_id, web_page, third_party_id, third_voucher, third_correspondence, third_billing, "
                txtSQL$ = txtSQL$ & "bil_contact, bil_address_1, bil_address_2, bil_address_3, bil_city, bil_zip, bil_country_id, bil_state_id, check_type, tax_id, corr_contact, corr_address_1, corr_address_2, corr_address_3, corr_city, corr_zip, corr_country_id, corr_state_id, comments, paymethod, bankbsb, bankacctnum, bankaccttitle, general_first, general_type, sales_first, sales_type, reservation_first, reservation_type, accounts_first, accounts_type, inactive, ExcludeFromTM, "
                txtSQL$ = txtSQL$ & "other_type, other_first, other_manager, other_title, other_email, other_phone, other_fax, Pre_Purchase_Order,Modifier_Id,Modify_date,CreatorId,Create_date)"
                txtSQL$ = txtSQL$ & " VALUES(" & Me.Tag & ", '" & FixQuote(Trim$(txtItem(1).Text)) & "', " & FixQuote(city) & ", '" & FixQuote(Trim$(txtItem(2).Text)) & "', '" & FixQuote(Trim$(txtItem(3).Text)) & "', '" & FixQuote(Trim$(txtItem(4).Text)) & "', '" & FixQuote(Trim$(txtItem(5).Text)) & "', '" & FixQuote(Trim$(txtItem(6).Text)) & "', '" & FixQuote(Trim$(txtItem(7).Text)) & "', '" & FixQuote(Trim$(txtItem(8).Text)) & "', '" & FixQuote(Trim$(txtItem(9).Text)) & "', '" & FixQuote(Trim$(txtItem(10).Text)) & "', '" & FixQuote(Trim$(txtItem(11).Text)) & "', '" & FixQuote(Trim$(txtItem(12).Text)) & "', '" & FixQuote(Trim$(txtItem(13).Text)) & "', '" & FixQuote(Trim$(txtItem(14).Text)) & "', '" & FixQuote(Trim$(txtItem(15).Text)) & "', '" & FixQuote(Trim$(txtItem(16).Text)) & "', "
                txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(txtItem(17).Text)) & "', '" & FixQuote(Trim$(txtItem(18).Text)) & "', '" & FixQuote(Trim$(txtItem(19).Text)) & "', '" & FixQuote(Trim$(txtItem(20).Text)) & "', '" & FixQuote(Trim$(txtItem(21).Text)) & "', " & cmbLocContact.ListIndex & ", '" & FixQuote(Trim$(txtItem(22).Text)) & "', '" & FixQuote(Trim$(txtItem(23).Text)) & "', '" & FixQuote(Trim$(txtItem(24).Text)) & "', '" & FixQuote(Trim$(txtItem(25).Text)) & "', '" & FixQuote(Trim$(txtItem(26).Text)) & "', " & LocCountryVal & ", " & LocStateVal & ", '" & FixQuote(Trim$(txtItem(27).Text)) & "', " & cmbThird.ItemData(cmbThird.ListIndex) & ", " & chkVouch.Value & ", " & chkCorrespondence.Value & ", " & chkBilling.Value & ", "
                txtSQL$ = txtSQL$ & cmbBilContact.ListIndex & ", '" & FixQuote(Trim$(txtItem(28).Text)) & "', '" & FixQuote(Trim$(txtItem(29).Text)) & "', '" & FixQuote(Trim$(txtItem(30).Text)) & "', '" & FixQuote(Trim$(txtItem(31).Text)) & "', '" & FixQuote(Trim$(txtItem(32).Text)) & "', " & BilCountryVal & ", " & BilStateVal & ", " & cmbCheck.ListIndex + 1 & ", '" & FixQuote(Trim$(txtItem(44).Text)) & "', " & cmbCorrContact.ListIndex & ", '" & FixQuote(Trim$(txtItem(33).Text)) & "', '" & FixQuote(Trim$(txtItem(34).Text)) & "', '" & FixQuote(Trim$(txtItem(35).Text)) & "', '" & FixQuote(Trim$(txtItem(36).Text)) & "', '" & FixQuote(Trim$(txtItem(37).Text)) & "', " & CorrCountryVal & ", " & CorrStateVal & ", "
                txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(txtItem(38).Text)) & "', '" & paymentMethod & "', '" & Trim$(txtItem(41).Text) & "', '" & Trim$(txtItem(42).Text) & "', '" & FixQuote(Trim$(txtItem(43).Text)) & "','" & FixQuote(Trim$(txtItem(45).Text)) & "', '" & FixQuote(Trim$(txtItem(49).Text)) & "', '" & FixQuote(Trim$(txtItem(48).Text)) & "', '" & FixQuote(Trim$(txtItem(52).Text)) & "', '" & FixQuote(Trim$(txtItem(47).Text)) & "', '" & FixQuote(Trim$(txtItem(51).Text)) & "', '" & FixQuote(Trim$(txtItem(46).Text)) & "', '" & FixQuote(Trim$(txtItem(50).Text)) & "', " & Me.chkInactive & ", " & Me.chkExcludeFromTM & ", "
                txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(txtItem(53).Text)) & "', '" & FixQuote(Trim$(txtItem(54).Text)) & "','" & FixQuote(Trim$(txtItem(59).Text)) & "', '" & FixQuote(Trim$(txtItem(56).Text)) & "', '" & FixQuote(Trim$(txtItem(58).Text)) & "', '" & FixQuote(Trim$(txtItem(57).Text)) & "', '" & FixQuote(Trim$(txtItem(55).Text)) & "', " & Me.chkPPO
                txtSQL$ = txtSQL$ & ", '" & FixQuote(gUsrUid) & "'"
                txtSQL$ = txtSQL$ & ", GETDATE()"
                txtSQL$ = txtSQL$ & ", '" & FixQuote(gUsrUid) & "'"
                txtSQL$ = txtSQL$ & ", GETDATE()"
                txtSQL$ = txtSQL$ & ")"
                ' APP-1866 KT 15/4/15 - Odyssey PO Rollup, add a default rollup record
                ' APP-1866 KT 16/11/15 - Fixed issue with txtSQL$ not being appended to
                ' APP-3800 KT 05/05/16 - Rollup Option Automatically Added on Modification
                ' Was adding a new record every time a supplier was modified
                txtSQL$ = txtSQL$ & " ; INSERT INTO AccPORollup (RollupOption,EffectiveDate,LastUpdatedDate,UpdatedBy,SupplierID) values ("
                txtSQL$ = txtSQL$ & "2, '" & Format(DTPEffectiveDate.Value, "1 mmm yyyy") & "', '" & Format(Now, "dd mmm yyyy") & "', '" & FixQuote(gUSRID) & "', " & "'ODYS-" & Trim(Me.Tag) & "')"

            Else    'if no supplier_id retrieved
                Call MsgBox("Unable to assign an ID.  Your data has NOT been Saved.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
                
        End If
        
        'Include airline details, if applicable
        'APP-965 MOD START
            If txtItem(39).Text <> "" Then
                txtSQL2$ = "SELECT TOP 1 b.supplier_id, b.name FROM supplier_air a INNER JOIN supplier b ON b.supplier_id = a.supplier_id WHERE LTRIM(RTRIM(a.airline_code)) = '" & Trim(txtItem(39).Text) & "' AND a.supplier_id NOT IN (" & Me.Tag & ") AND b.inactive = 0"
                If ATTEMPT(1, QUERY, txtSQL2$, True) > 0 Then
                    Call MsgBox("It is not possible to complete the operation." & Chr(10) & Chr(10) & "The airline code " & Trim(txtItem(39).Text) & " is being used by the Supplier " & Trim(RECSET(1)("name")) & ", Supplier id " & Trim(RECSET(1)("supplier_id")), vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        'APP-965 MOD END
        txtSQL$ = txtSQL$ & "; delete from dbo.supplier_air where supplier_id = " & Me.Tag  'delete supplier if supplier already exists
        If txtItem(39).Text <> "" Or txtItem(40).Text <> "" Then
            txtSQL$ = txtSQL$ & "; INSERT INTO supplier_air (supplier_id, airline_code, airline_no) VALUES (" & Me.Tag & ", '" & txtItem(39).Text & "', '" & Format(txtItem(40).Text, "0000") & "')"
        End If
        
        'Supplier Amenities
        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.supplier_detail where supplier_id = " & Me.Tag
        If lstAmen.ListItems.count > 0 Then
            For i = 1 To lstAmen.ListItems.count
                txtSQL$ = txtSQL$ & "; INSERT INTO dbo.supplier_detail (supplier_id, type, id, description, image_name) VALUES (" & Me.Tag & ", '" & Split(lstAmen.ListItems(i).Key, "&")(0) & "', " & Split(lstAmen.ListItems(i).Key, "&")(1) & ", '" & FixQuote(lstAmen.ListItems(i).subItems(1)) & "', '" & FixQuote(Split(lstAmen.ListItems(i).Key, "&")(2)) & "')"
            Next i
        End If

        'execute transaction
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then 'if update successful
            gCHANGE = True
            gMODIFY = True
            gDB.CommitTrans 'Commit transaction
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            flemnu(0).enabled = False
            flemnu(1).enabled = True
            btnsel(0).enabled = False
            Me.Hide
            Exit Sub
        Else
            'if supplier update unsuccessful rollback transaction
            gDB.RollbackTrans
            Call MsgBox("Data was NOT saved.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

    Case 1:   'save as
        With cib
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Supplier Name:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If rcom$ <> "" Then
                txtItem(1).Text = rcom$
                gMODIFY = False
                Call flemnu_Click(0)   'save option
            End If
        End If
    Case 3:   'cancel
        'do nothing; exiting anyway
        If btnsel(0).enabled Then
            rval& = MsgBox("Do you want to save the changes you've made?", vbYesNoCancel, GetAppTitle)
            If rval& = vbYes Then   'if saving
                Call flemnu_Click(0)
            ElseIf rval& = vbNo Then    'if don't save
                'do nothing; exiting anyway
                Me.Hide
                Exit Sub
            Else                    'if cancelling
                Exit Sub            'exit subroutine
            End If
        Else
            'do nothing; exiting anyway
            Me.Hide
        End If
    End Select
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
'Reindex all text boxes due to inclusion of state field = supplier.address_5
    If Loading Then
        gCHANGE = False
        
        If gMODIFY Then
            flemnu(1).enabled = True
            txtItem(0).Text = Me.Tag
            txtItem(0).Tag = Me.Tag
            
            txtSQL$ = "SELECT name, corr_address_1, corr_address_2, corr_address_3, corr_city, corr_zip, sales_manager, sales_email, sales_phone, reservation_manager, sales_title, reservation_email, reservation_phone, general_phone, web_page, comments, general_email, bil_address_1, bil_address_2, bil_address_3, bil_city, bil_zip, general_manager, address_1, address_2, address_3, tax_id, accounts_phone, city, zip, accounts_manager, accounts_email, general_title, general_fax, accounts_title, sales_fax, accounts_fax, reservation_title, reservation_fax, al_no, al_code, paymethod, bankaccttitle, bankbsb, bankacctnum, "
            txtSQL$ = txtSQL$ & "check_type, city_id, third_party_id, third_voucher, third_correspondence, third_billing, state_id, country_id, bil_state_id, bil_country_id, corr_state_id, corr_country_id, loc_contact, bil_contact, corr_contact, city_name, loc_contact_id, bil_contact_id, corr_contact_id, third_party_name, loc_country, loc_state, corr_country, corr_state, bil_country, bil_state, general_first, general_type,  sales_first, sales_type,  reservation_first, reservation_type,  accounts_first, accounts_type, inactive, ExcludeFromTM, res_msg_contact, "
            txtSQL$ = txtSQL$ & "other_type, other_first, other_manager, other_title, other_email, other_phone, other_fax, Pre_Purchase_Order "
            txtSQL$ = txtSQL$ & " FROM dbo.supplier_view Where supplier_id = " & Me.Tag
            txtSQL$ = txtSQL$ & "; SELECT * FROM dbo.supplier_detail WHERE supplier_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
                If Not vb6IsNull(RECSET(0)("name")) Then
                    txtItem(1).Text = RECSET(0)("name")
                    'Store original supplier name
                    txtItem(1).Tag = RECSET(0)("name")
                Else
                    txtItem(1).Text = ""
                    txtItem(1).Tag = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_manager")) Then
                    txtItem(2).Text = RECSET(0)("general_manager")
                Else
                    txtItem(2).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_first")) Then
                    txtItem(45).Text = RECSET(0)("general_first")
                Else
                    txtItem(45).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_type")) Then
                    txtItem(49).Text = RECSET(0)("general_type")
                Else
                    txtItem(49).Text = ""
                End If

                If Not vb6IsNull(RECSET(0)("general_title")) Then
                    txtItem(3).Text = RECSET(0)("general_title")
                Else
                    txtItem(3).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_email")) Then
                    txtItem(4).Text = RECSET(0)("general_email")
                Else
                    txtItem(4).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_phone")) Then
                    txtItem(5).Text = RECSET(0)("general_phone")
                Else
                    txtItem(5).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("general_fax")) Then
                    txtItem(6).Text = RECSET(0)("general_fax")
                Else
                    txtItem(6).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_manager")) Then
                    txtItem(7).Text = RECSET(0)("sales_manager")
                Else
                    txtItem(7).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_first")) Then
                    txtItem(48).Text = RECSET(0)("sales_first")
                Else
                    txtItem(48).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_type")) Then
                    txtItem(52).Text = RECSET(0)("sales_type")
                Else
                    txtItem(52).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_title")) Then
                    txtItem(8).Text = RECSET(0)("sales_title")
                Else
                    txtItem(8).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_email")) Then
                    txtItem(9).Text = RECSET(0)("sales_email")
                Else
                    txtItem(9).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_phone")) Then
                    txtItem(10).Text = RECSET(0)("sales_phone")
                Else
                    txtItem(10).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("sales_fax")) Then
                    txtItem(11).Text = RECSET(0)("sales_fax")
                Else
                    txtItem(11).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_manager")) Then
                    txtItem(12).Text = RECSET(0)("reservation_manager")
                Else
                    txtItem(12).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_first")) Then
                    txtItem(47).Text = RECSET(0)("reservation_first")
                Else
                    txtItem(47).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_type")) Then
                    txtItem(51).Text = RECSET(0)("reservation_type")
                Else
                    txtItem(51).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_title")) Then
                    txtItem(13).Text = RECSET(0)("reservation_title")
                Else
                    txtItem(13).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_email")) Then
                    txtItem(14).Text = RECSET(0)("reservation_email")
                Else
                    txtItem(14).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_phone")) Then
                    txtItem(15).Text = RECSET(0)("reservation_phone")
                Else
                    txtItem(15).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("reservation_fax")) Then
                    txtItem(16).Text = RECSET(0)("reservation_fax")
                Else
                    txtItem(16).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_manager")) Then
                    txtItem(17).Text = RECSET(0)("accounts_manager")
                Else
                    txtItem(17).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_first")) Then
                    txtItem(46).Text = RECSET(0)("accounts_first")
                Else
                    txtItem(46).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_type")) Then
                    txtItem(50).Text = RECSET(0)("accounts_type")
                Else
                    txtItem(50).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_title")) Then
                    txtItem(18).Text = RECSET(0)("accounts_title")
                Else
                    txtItem(18).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_email")) Then
                    txtItem(19).Text = RECSET(0)("accounts_email")
                Else
                    txtItem(19).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_phone")) Then
                    txtItem(20).Text = RECSET(0)("accounts_phone")
                Else
                    txtItem(20).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("accounts_fax")) Then
                    txtItem(21).Text = RECSET(0)("accounts_fax")
                Else
                    txtItem(21).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("address_1")) Then
                    txtItem(22).Text = RECSET(0)("address_1")
                Else
                    txtItem(22).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("address_2")) Then
                    txtItem(23).Text = RECSET(0)("address_2")
                Else
                    txtItem(23).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("address_3")) Then
                    txtItem(24).Text = RECSET(0)("address_3")
                Else
                    txtItem(24).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("city")) Then
                    txtItem(25).Text = RECSET(0)("city")
                Else
                    txtItem(25).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("zip")) Then
                    txtItem(26).Text = RECSET(0)("zip")
                Else
                    txtItem(26).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("web_page")) Then
                    txtItem(27).Text = RECSET(0)("web_page")
                Else
                    txtItem(27).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bil_address_1")) Then
                    txtItem(28).Text = RECSET(0)("bil_address_1")
                Else
                    txtItem(28).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bil_address_2")) Then
                    txtItem(29).Text = RECSET(0)("bil_address_2")
                Else
                    txtItem(29).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bil_address_3")) Then
                    txtItem(30).Text = RECSET(0)("bil_address_3")
                Else
                    txtItem(30).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bil_city")) Then
                    txtItem(31).Text = RECSET(0)("bil_city")
                Else
                    txtItem(31).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bil_zip")) Then
                    txtItem(32).Text = RECSET(0)("bil_zip")
                Else
                    txtItem(32).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("corr_address_1")) Then
                    txtItem(33).Text = RECSET(0)("corr_address_1")
                Else
                    txtItem(33).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("corr_address_2")) Then
                    txtItem(34).Text = RECSET(0)("corr_address_2")
                Else
                    txtItem(34).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("corr_address_3")) Then
                    txtItem(35).Text = RECSET(0)("corr_address_3")
                Else
                    txtItem(35).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("corr_city")) Then
                    txtItem(36).Text = RECSET(0)("corr_city")
                Else
                    txtItem(36).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("corr_zip")) Then
                    txtItem(37).Text = RECSET(0)("corr_zip")
                Else
                    txtItem(37).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("comments")) Then
                    txtItem(38).Text = RECSET(0)("comments")
                Else
                    txtItem(38).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("al_code")) Then
                    txtItem(39).Text = RECSET(0)("al_code")
                Else
                    txtItem(39).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("al_no")) Then
                    txtItem(40).Text = RECSET(0)("al_no")
                Else
                    txtItem(40).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bankbsb")) Then
                    txtItem(41).Text = RECSET(0)("bankbsb")
                Else
                    txtItem(41).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bankacctnum")) Then
                    txtItem(42).Text = RECSET(0)("bankacctnum")
                Else
                    txtItem(42).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("bankaccttitle")) Then
                    txtItem(43).Text = RECSET(0)("bankaccttitle")
                Else
                    txtItem(43).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("tax_id")) Then
                    txtItem(44).Text = RECSET(0)("tax_id")
                Else
                    txtItem(44).Text = ""
                End If
                If RECSET(0)("paymethod") = "C" Then
                    optPay(0).Value = True
                    optPay(1).Value = False
                    txtItem(41).enabled = False
                    txtItem(42).enabled = False
                    txtItem(43).enabled = False
                    cmbCheck.enabled = True
                Else
                    optPay(0).Value = False
                    optPay(1).Value = True
                    txtItem(41).enabled = True
                    txtItem(42).enabled = True
                    txtItem(43).enabled = True
                    cmbCheck.enabled = False
                End If
                If Not vb6IsNull(RECSET(0)("check_type")) Then
                    cmbCheck.ListIndex = RECSET(0)("check_type") - 1
                Else
                    cmbCheck.ListIndex = 0
                End If
                
                If Not vb6IsNull(RECSET(0)("city_id")) And RECSET(0)("city_id") <> 0 Then
                    cmbCity.AddItem NullToS(RECSET(0)("city_name"))
                    cmbCity.ItemData(cmbCity.NewIndex) = RECSET(0)("city_id")
                    cmbCity.ListIndex = cmbCity.NewIndex
                End If
                
                If Not vb6IsNull(RECSET(0)("country_id")) And RECSET(0)("country_id") <> 0 Then
                    cmbLocCountry.AddItem RECSET(0)("loc_country")
                    cmbLocCountry.ItemData(cmbLocCountry.NewIndex) = RECSET(0)("country_id")
                    cmbLocCountry.ListIndex = cmbLocCountry.NewIndex
                End If
                
                If Not vb6IsNull(RECSET(0)("state_id")) And RECSET(0)("state_id") <> 0 Then
                    cmbLocState.AddItem RECSET(0)("loc_state")
                    cmbLocState.ItemData(cmbLocState.NewIndex) = RECSET(0)("state_id")
                    cmbLocState.ListIndex = cmbLocState.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("corr_country_id")) And RECSET(0)("corr_country_id") <> 0 Then
                    cmbCorrCountry.AddItem RECSET(0)("corr_country")
                    cmbCorrCountry.ItemData(cmbCorrCountry.NewIndex) = RECSET(0)("corr_country_id")
                    cmbCorrCountry.ListIndex = cmbCorrCountry.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("corr_state_id")) And RECSET(0)("corr_state_id") <> 0 Then
                    cmbCorrState.AddItem RECSET(0)("corr_state")
                    cmbCorrState.ItemData(cmbCorrState.NewIndex) = RECSET(0)("corr_state_id")
                    cmbCorrState.ListIndex = cmbCorrState.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("bil_country_id")) And RECSET(0)("bil_country_id") <> 0 Then
                    cmbBilCountry.AddItem RECSET(0)("bil_country")
                    cmbBilCountry.ItemData(cmbBilCountry.NewIndex) = RECSET(0)("bil_country_id")
                    cmbBilCountry.ListIndex = cmbBilCountry.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("bil_state_id")) And RECSET(0)("bil_state_id") <> 0 Then
                    cmbBilState.AddItem RECSET(0)("bil_state")
                    cmbBilState.ItemData(cmbBilState.NewIndex) = RECSET(0)("bil_state_id")
                    cmbBilState.ListIndex = cmbBilState.NewIndex
                End If
                If Not vb6IsNull(RECSET(0)("third_voucher")) Then
                    chkVouch.Value = RECSET(0)("third_voucher")
                End If
                If Not vb6IsNull(RECSET(0)("third_correspondence")) Then
                    chkCorrespondence = RECSET(0)("third_correspondence")
                End If
                If Not vb6IsNull(RECSET(0)("third_billing")) Then
                    chkBilling.Value = RECSET(0)("third_billing")
                End If
                If Not vb6IsNull(RECSET(0)("loc_contact_id")) Then
                    cmbLocContact.ListIndex = RECSET(0)("loc_contact_id")
                End If
                If Not vb6IsNull(RECSET(0)("bil_contact_id")) Then
                    cmbBilContact.ListIndex = RECSET(0)("bil_contact_id")
                End If
                If Not vb6IsNull(RECSET(0)("corr_contact_id")) Then
                    cmbCorrContact.ListIndex = RECSET(0)("corr_contact_id")
                End If
                If Not vb6IsNull(RECSET(0)("third_party_id")) And RECSET(0)("third_party_id") > 0 Then
                    btnThird.Tag = RECSET(0)("third_party_id")
                    cmbThird.AddItem "(" & RECSET(0)("third_party_id") & ") " & RECSET(0)("third_party_name")
                    cmbThird.ItemData(cmbThird.NewIndex) = btnThird.Tag
                    cmbThird.ListIndex = cmbThird.NewIndex
                    'enable check boxes as third party supplier exists
                    chkVouch.enabled = True
                    chkCorrespondence.enabled = True
                    chkBilling.enabled = True
                Else
                    btnThird.Tag = 0
                    chkVouch.enabled = False
                    chkCorrespondence.enabled = False
                    chkBilling.enabled = False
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
                If Not vb6IsNull(RECSET(0)("other_type")) Then
                    txtItem(53).Text = RECSET(0)("other_type")
                Else
                    txtItem(53).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_first")) Then
                    txtItem(54).Text = RECSET(0)("other_first")
                Else
                    txtItem(54).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_manager")) Then
                    txtItem(59).Text = RECSET(0)("other_manager")
                Else
                    txtItem(59).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_title")) Then
                    txtItem(56).Text = RECSET(0)("other_title")
                Else
                    txtItem(56).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_email")) Then
                    txtItem(58).Text = RECSET(0)("other_email")
                Else
                    txtItem(58).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_phone")) Then
                    txtItem(57).Text = RECSET(0)("other_phone")
                Else
                    txtItem(57).Text = ""
                End If
                If Not vb6IsNull(RECSET(0)("other_fax")) Then
                    txtItem(55).Text = RECSET(0)("other_fax")
                Else
                    txtItem(55).Text = ""
                End If
            End If
                        
            'Supplier Amenities
            Set RECSET(0) = RECSET(0).NextRecordset
            Do While Not RECSET(0).EOF
                lstAmen.ListItems.Add , RECSET(0)("type") & "&" & RECSET(0)("id") & "&" & RECSET(0)("image_name"), RECSET(0)("type")
                lstAmen.ListItems(lstAmen.ListItems.count).subItems(1) = RECSET(0)("description")
                RECSET(0).MoveNext
            Loop
            
            ' APP-324 KT 9/9/14 - Suppliers - Set up a table for airline classes used on the invoice
            grdAirClass.clear
            grdAirClass.Rows = 2
            grdAirClass.TextMatrix(0, 0) = "Class"
            grdAirClass.TextMatrix(0, 1) = "Description"
            grdAirClass.ColWidth(1) = 1800
            

            txtSQL$ = "select sc.class_of_service as 'Class Code', vac.description as 'Class Desc' from supplier s inner join supplier_air sa on "
            txtSQL$ = txtSQL$ & "s.supplier_id = sa.supplier_id inner join airline_seat_class sc on sa.airline_code = sc.airline_code "
            txtSQL$ = txtSQL$ & "inner join vwLK_airline_class vac on sc.airline_class = vac.id where s.supplier_id = " & Me.Tag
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
            LoadRollupGrid
        Else
            txtItem(0).enabled = False 'kc reindex supplier_id as txtitem(supp_index)
            ' APP-1866 KT 15/4/15 - Odyssey PO Rollup
            LoadRollupGrid
            cmdAddRollup.enabled = False
        End If
        Loading = False     'form is loaded and now ready to display
    End If

    ' APP-5518 KT 6/9/17 - Create an Airline Supplier Price Entry in Odyssey Admin
    grdPricing.clear
    grdPricing.Rows = 2
    grdPricing.TextMatrix(0, 0) = "Price Entry Code"
    grdPricing.ColWidth(0) = 3000

    txtSQL$ = "select price_entry_code from airline_price_entry where airline_code = '" & Trim(txtItem(39).Text) & "' order by price_entry_code"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdPricing.TextMatrix(grdPricing.Rows - 1, 0) = RECSET(0)("price_entry_code")
            grdPricing.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
    ' APP-5518 End
End Sub


Private Sub Form_Load()
Dim i As Integer
    
    Loading = True
    
    cmbCityLoad = False
    cmbBilCountryLoad = False
    cmbCorrCountryLoad = False
    cmbLocCountryLoad = False
    cmbBilStateLoad = False
    cmbCorrStateLoad = False
    cmbLocStateLoad = False
       
    'initialise flags
    WarnLocUpdate = False   'ensure location address warning flag not set
    UpdateAir = False       'ensure update air flag not set
    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
    
    btnsel(0).enabled = False
    
    'clear city combobox
    cmbCity.clear

'load 3rd party combobox
    cmbThird.AddItem "[None]"
    cmbThird.ItemData(cmbThird.NewIndex) = 0
    cmbThird.ListIndex = 0
    
'Load cheque type combobox
    cmbCheck.clear
    cmbCheck.AddItem "Ten Items Per Cheque", 0
    cmbCheck.AddItem "One Item Per Cheque", 1
    cmbCheck.AddItem "Summary", 2
    cmbCheck.AddItem "No Cheques required", 3
    
'Load local contact combobox
    cmbLocContact.clear
    cmbLocContact.AddItem "Location", 0
    cmbLocContact.ListIndex = 0
    cmbLocContact.enabled = False
    
'Load billing contact combobox
    cmbBilContact.clear
    cmbBilContact.AddItem "Location", 0
    cmbBilContact.AddItem "FIT", 1
    cmbBilContact.AddItem "Reservations", 2
    cmbBilContact.AddItem "Accounts", 3
    cmbBilContact.AddItem "Other", 4
    
'Load correspondence contact combobox
    cmbCorrContact.clear
    cmbCorrContact.AddItem "Location", 0
    cmbCorrContact.AddItem "FIT", 1
    cmbCorrContact.AddItem "Reservations", 2
    cmbCorrContact.AddItem "Accounts", 3
    cmbCorrContact.AddItem "Other", 4
    
    'clear local, billing, and correspondence country combo boxes
    cmbLocCountry.clear
    cmbBilCountry.clear
    cmbCorrCountry.clear
        
    'disable all Third party Check boxes.
    chkVouch.enabled = False
    chkCorrespondence.enabled = False
    chkBilling.enabled = False
    
    'Supplier Amenities
    lstAmen.view = lvwReport
    lstAmen.ColumnHeaders.Add , , "Type", 1500
    lstAmen.ColumnHeaders.Add , , "Description", 3000
    
    optPay(0).Value = True
    txtItem(41).enabled = False
    txtItem(42).enabled = False
    txtItem(43).enabled = False

    Call InitForm(Me)
    
    DTPEffectiveDate.Format = 3
    DTPEffectiveDate.CustomFormat = "MMM yyy"
    DTPEffectiveDate.Value = Now
    
    Frame2(TabStrip1.SelectedItem.Index).ZOrder 0
    txtInstructions.Visible = False
    
End Sub
Private Sub cmbLocCountry_Click()
Dim i As Integer
Dim warn As Boolean

    If Loading Then Exit Sub
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
    
    'if updating location fields and billing/correspondence details
    'already exist, issue warning message.
    If Not WarnLocUpdate Then
        For i = 28 To 32    'loop through billing address details
            If txtItem(i).Text <> "" Then
                warn = True
                Exit For
            End If
        Next i
        If Not warn Then
            For i = 33 To 37   'loop through correspondence address details
                If txtItem(i).Text <> "" Then
                    warn = True
                    Exit For
                End If
            Next i
            If cmbBilCountry.ListIndex > 0 Or cmbBilState.ListIndex > 0 Or cmbCorrCountry.ListIndex > 0 Or cmbCorrState.ListIndex > 0 Then
                warn = True
            End If
        End If
        If warn Then
        'if need to issue warning and a warning not previously issued
            Call MsgBox("Location details may differ from Billing and Correspondence Details.  Update Billing and Correspondence Details if required.", vbOKOnly, GetAppTitle)
            WarnLocUpdate = True 'flag warning issued
            Exit Sub
        End If
    End If
            
End Sub
Private Sub cmbBilCountry_Click()
      
    If Loading Then Exit Sub
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub
Private Sub cmbCorrCountry_Click()
    
    If Loading Then Exit Sub
    
    flemnu(0).enabled = True
    btnsel(0).enabled = True
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    If gCHANGE And UnloadMode = 0 Then
        Me.Hide
        Cancel = True
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdRollup_Click()

    cmdEditRollup.enabled = False
    cmdDeleteRollup.enabled = False
    If grdRollup.row > 0 And (grdRollup.row) <= (grdRollup.Rows - 2) Then
        cboRollupOption.ListIndex = grdRollup.TextMatrix(grdRollup.row, 5)
        DTPEffectiveDate.Value = grdRollup.TextMatrix(grdRollup.row, 2)
        iRollupID = grdRollup.TextMatrix(grdRollup.row, 0)
        cmdEditRollup.enabled = True
        cmdDeleteRollup.enabled = True
    End If
End Sub



Private Sub lstAmen_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub optPay_Click(Index As Integer)
    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
    If Index = 0 Then
        txtItem(41).Text = ""
        txtItem(42).Text = ""
        txtItem(43).Text = ""
        txtItem(41).enabled = False
        txtItem(42).enabled = False
        txtItem(43).enabled = False
        cmbCheck.enabled = True
    Else
        txtItem(41).enabled = True
        txtItem(42).enabled = True
        txtItem(43).enabled = True
        cmbCheck.enabled = False
        cmbCheck.ListIndex = 3
    End If
End Sub

Private Sub TabStrip1_Click()
Dim x As Integer

    Frame2(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To 8
        If x = TabStrip1.SelectedItem.Index Then
            Frame2(x).enabled = True
            Frame2(x).Visible = True
        Else
            Frame2(x).enabled = False
            Frame2(x).Visible = False
        End If
    Next x

    ' APP-324, APP-5518
    If Len(Trim(txtItem(39).Text)) = 0 Or Trim(Me.Tag) = "" Then
        cmdUpdateClass.enabled = False
        cmdUpdatePricing.enabled = False
    Else
        cmdUpdateClass.enabled = True
        cmdUpdatePricing.enabled = True
    End If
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

Private Sub txtitem_Change(Index As Integer)
Dim i As Integer
Dim warn As Boolean

    'only enable save if changes made
    If Loading Then Exit Sub

    flemnu(0).enabled = True
    btnsel(0).enabled = True
    If gMODIFY Then
        flemnu(1).enabled = True
    End If
    
    'if updating location fields and if billing/correspondence details
    'already exist, issue warning message.
    If Not WarnLocUpdate Then
        Select Case Index:
        Case 22 - 26:
            For i = 28 To 32    'loop through billing address details
                If txtItem(i).Text <> "" Then
                    warn = True
                    Exit For
                End If
            Next i
            If Not warn Then
                For i = 33 To 37    'loop through correspondence address details
                    If txtItem(i).Text <> "" Then
                        warn = True
                        Exit For
                    End If
                Next i
                If cmbBilCountry.ListIndex > 0 Or cmbBilState.ListIndex > 0 Or cmbCorrCountry.ListIndex > 0 Or cmbCorrState.ListIndex > 0 Then
                    warn = True
                End If
            End If
            If warn Then
            'if need to issue warning and a warning not previously issued
                Call MsgBox("Location details may differ from Billing and Correspondence Details.  Update Billing and Correspondence Details if required.", vbOKOnly, GetAppTitle)
                WarnLocUpdate = True 'flag warning issued
                Exit Sub
            End If
        End Select
    End If
    
    If Not UpdateAir Then   'if update ir not previously flagged
        Select Case Index:
        Case 39, 40:        'if airline_code, airline_number being updated
            UpdateAir = True 'flag supplier_air table must be updated
        End Select
    
    End If

    ' APP-324, APP-5518
    If Len(Trim(txtItem(39).Text)) = 0 Or Trim(Me.Tag) = "" Then
        cmdUpdateClass.enabled = False
        cmdUpdatePricing.enabled = False
    Else
        cmdUpdateClass.enabled = True
        cmdUpdatePricing.enabled = True
    End If
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
Dim warn&

    If Loading Then Exit Sub
    
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
    'check if third party billing selected
   If chkBilling.Value = vbChecked Then
    'check if billing textboxes selected
        Select Case Index
        Case 28 To 32:
            warn& = MsgBox("Third Party Billing selected.  Entering Billing Details will deselect Third Party Billing. Do you wish to proceed?", vbYesNo, GetAppTitle)
            'if proceeding with update, uncheck 3rd party billing box
            If warn& = vbYes Then
                chkBilling.Value = vbUnchecked
            End If
        End Select
    End If
    
    'check if third party correspondence selected
   If chkCorrespondence.Value = vbChecked Then
    'check if billing textboxes selected
        Select Case Index
        Case 33 To 37:
            warn& = MsgBox("Third Party Correspondence selected.  Entering Correspondence Details will deselect Third Party Correspondence. Do you wish to proceed?", vbYesNo, GetAppTitle)
            'if proceeding with update, uncheck 3rd party billing box
            If warn& = vbYes Then
                chkCorrespondence.Value = vbUnchecked
            End If
        End Select
    End If

End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case Index
    Case 25, 26, 31, 32, 36, 37, 39, 40:
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End Select

End Sub


Public Sub LoadRollupGrid()

            
    ' APP-1866 KT 15/4/15 - Odyssey PO Rollup
      grdRollup.clear
      grdRollup.Rows = 2
      grdRollup.TextMatrix(0, 0) = "ID" ' Hidden
      grdRollup.ColWidth(0) = 0
      grdRollup.TextMatrix(0, 1) = "Rollup Option"
      grdRollup.ColWidth(1) = 1600
      grdRollup.TextMatrix(0, 2) = "Effective Date"
      grdRollup.ColWidth(2) = 1200
      grdRollup.TextMatrix(0, 3) = "Last Updated Date"
      grdRollup.ColWidth(3) = 1200
      grdRollup.TextMatrix(0, 4) = "Last Updated By"
      grdRollup.ColWidth(4) = 1600
      grdRollup.TextMatrix(0, 5) = "" ' Hidden col for storing rollup number
      grdRollup.ColWidth(5) = 0
      ' Load up the Combo box with Rollup Options
      '0 No Rollup. Purchase orders will remain at the full granular level.
      '1 Partial Rollup: By Booking ID (this is the default option). This option will roll up all pax PO's for the same booking ID.
      '2 Full Rollup: Purchase orders will be rolled up by Service Date, Contract ID, Service Description, PC Start Date.
    
      cboRollupOption.clear
      cboRollupOption.AddItem ("No Rollup")
      cboRollupOption.AddItem ("Partial Rollup")
      cboRollupOption.AddItem ("Full Rollup")
      
      txtSQL$ = "select * from AccPORollup where SupplierID = " & "'ODYS-" & Trim(Me.Tag) & "' order by EffectiveDate asc"
      If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
          ' Set the combo box value with the first item
          cboRollupOption.ListIndex = RECSET(0)("RollupOption")
          DTPEffectiveDate.Value = RECSET(0)("EffectiveDate")
          Do Until RECSET(0).EOF
              grdRollup.TextMatrix(grdRollup.Rows - 1, 0) = RECSET(0)("ID")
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

    cboRollupOption.enabled = False
    DTPEffectiveDate.enabled = False
    cmdEditRollup.enabled = False
    cmdSaveRollup.enabled = False
    cmdDeleteRollup.enabled = False
    cmdAddRollup.enabled = True
    
End Sub
