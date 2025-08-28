VERSION 5.00
Begin VB.Form frmCUSM 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Customers"
   ClientHeight    =   4800
   ClientLeft      =   1095
   ClientTop       =   330
   ClientWidth     =   8280
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmCUSM.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4800
   ScaleWidth      =   8280
   Begin VB.Frame Frame1 
      Caption         =   "Sales"
      Height          =   3615
      Left            =   6120
      TabIndex        =   82
      Top             =   960
      Width           =   2055
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale01"
         Height          =   285
         Index           =   17
         Left            =   720
         TabIndex        =   94
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale02"
         Height          =   285
         Index           =   18
         Left            =   720
         TabIndex        =   93
         Top             =   600
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale03"
         Height          =   285
         Index           =   19
         Left            =   720
         TabIndex        =   92
         Top             =   840
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale04"
         Height          =   285
         Index           =   20
         Left            =   720
         TabIndex        =   91
         Top             =   1080
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale05"
         Height          =   285
         Index           =   21
         Left            =   720
         TabIndex        =   90
         Top             =   1320
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale06"
         Height          =   285
         Index           =   22
         Left            =   720
         TabIndex        =   89
         Top             =   1560
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale07"
         Height          =   285
         Index           =   23
         Left            =   720
         TabIndex        =   88
         Top             =   1800
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale08"
         Height          =   285
         Index           =   24
         Left            =   720
         TabIndex        =   87
         Top             =   2040
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale09"
         Height          =   285
         Index           =   25
         Left            =   720
         TabIndex        =   86
         Top             =   2280
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale10"
         Height          =   285
         Index           =   26
         Left            =   720
         TabIndex        =   85
         Top             =   2520
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale11"
         Height          =   285
         Index           =   27
         Left            =   720
         TabIndex        =   84
         Top             =   2760
         Width           =   1200
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Sale12"
         Height          =   285
         Index           =   28
         Left            =   720
         TabIndex        =   83
         Top             =   3000
         Width           =   1200
      End
      Begin VB.Label lblLabels 
         Caption         =   "Jan"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   106
         Top             =   360
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Feb"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   105
         Top             =   600
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Mar"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   104
         Top             =   840
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Apr"
         Height          =   255
         Index           =   20
         Left            =   120
         TabIndex        =   103
         Top             =   1080
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "May"
         Height          =   255
         Index           =   21
         Left            =   120
         TabIndex        =   102
         Top             =   1320
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Jun"
         Height          =   255
         Index           =   22
         Left            =   120
         TabIndex        =   101
         Top             =   1560
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Jul"
         Height          =   255
         Index           =   23
         Left            =   120
         TabIndex        =   100
         Top             =   1800
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Aug"
         Height          =   255
         Index           =   24
         Left            =   120
         TabIndex        =   99
         Top             =   2040
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Sep"
         Height          =   255
         Index           =   25
         Left            =   120
         TabIndex        =   98
         Top             =   2280
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Oct"
         Height          =   255
         Index           =   26
         Left            =   120
         TabIndex        =   97
         Top             =   2520
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Nov"
         Height          =   255
         Index           =   27
         Left            =   120
         TabIndex        =   96
         Top             =   2760
         Width           =   600
      End
      Begin VB.Label lblLabels 
         Caption         =   "Dec"
         Height          =   255
         Index           =   28
         Left            =   120
         TabIndex        =   95
         Top             =   3000
         Width           =   600
      End
   End
   Begin VB.PictureBox pBox1 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   8220
      TabIndex        =   77
      Top             =   0
      Width           =   8280
      Begin VB.ComboBox cmbCust 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   315
         Left            =   3120
         TabIndex        =   81
         Top             =   120
         Width           =   4935
      End
      Begin VB.ComboBox cmbCoy 
         Height          =   315
         Left            =   1200
         TabIndex        =   79
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Customer"
         Height          =   255
         Index           =   0
         Left            =   2160
         TabIndex        =   80
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Company"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   78
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Phon"
      Height          =   285
      Index           =   60
      Left            =   4320
      TabIndex        =   76
      Top             =   720
      Width           =   1630
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Sortk"
      Height          =   285
      Index           =   59
      Left            =   3600
      TabIndex        =   74
      Top             =   4320
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Sapn"
      Height          =   285
      Index           =   58
      Left            =   3600
      TabIndex        =   72
      Top             =   4080
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Dcod"
      Height          =   285
      Index           =   57
      Left            =   5040
      TabIndex        =   70
      Top             =   4080
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Cntr"
      Height          =   285
      Index           =   56
      Left            =   5040
      TabIndex        =   68
      Top             =   3600
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Dept"
      Height          =   285
      Index           =   55
      Left            =   4920
      TabIndex        =   66
      Top             =   3015
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Late"
      Height          =   285
      Index           =   54
      Left            =   3600
      TabIndex        =   64
      Top             =   3600
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "PPrc"
      Height          =   285
      Index           =   53
      Left            =   2160
      TabIndex        =   62
      Top             =   3840
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Shop"
      Height          =   285
      Index           =   52
      Left            =   2160
      TabIndex        =   60
      Top             =   3600
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Sbuy"
      Height          =   285
      Index           =   51
      Left            =   2160
      TabIndex        =   58
      Top             =   3360
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Shis"
      Height          =   285
      Index           =   50
      Left            =   720
      TabIndex        =   56
      Top             =   4320
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Ccom"
      Height          =   285
      Index           =   49
      Left            =   720
      TabIndex        =   54
      Top             =   4080
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Mcod"
      Height          =   285
      Index           =   48
      Left            =   720
      TabIndex        =   52
      Top             =   3840
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Cdat"
      Height          =   285
      Index           =   47
      Left            =   4920
      TabIndex        =   50
      Top             =   1065
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Hwdt"
      Height          =   285
      Index           =   46
      Left            =   4920
      TabIndex        =   48
      Top             =   1575
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Hiwt"
      Height          =   285
      Index           =   45
      Left            =   3600
      TabIndex        =   46
      Top             =   3360
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Lpmt"
      Height          =   285
      Index           =   44
      Left            =   4920
      TabIndex        =   44
      Top             =   1305
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Resa"
      Height          =   285
      Index           =   43
      Left            =   5040
      TabIndex        =   42
      Top             =   4320
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Cstm"
      Height          =   285
      Index           =   41
      Left            =   4920
      TabIndex        =   40
      Top             =   2520
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Typ"
      Height          =   285
      Index           =   40
      Left            =   4920
      TabIndex        =   38
      Top             =   2295
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Bil2"
      Height          =   285
      Index           =   39
      Left            =   3600
      TabIndex        =   36
      Top             =   3840
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Term"
      Height          =   285
      Index           =   38
      Left            =   5040
      TabIndex        =   34
      Top             =   3840
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Rptd"
      Height          =   285
      Index           =   37
      Left            =   4920
      TabIndex        =   32
      Top             =   1800
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Laso"
      Height          =   285
      Index           =   36
      Left            =   4920
      TabIndex        =   30
      Top             =   2040
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Scod"
      Height          =   285
      Index           =   32
      Left            =   5040
      TabIndex        =   28
      Top             =   3360
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Locm"
      Height          =   285
      Index           =   31
      Left            =   4920
      TabIndex        =   26
      Top             =   2775
      Width           =   1020
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Slsm"
      Height          =   285
      Index           =   30
      Left            =   2160
      TabIndex        =   24
      Top             =   4320
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "CRel"
      Height          =   285
      Index           =   29
      Left            =   2160
      TabIndex        =   22
      Top             =   4080
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Taxr"
      Height          =   285
      Index           =   16
      Left            =   720
      TabIndex        =   20
      Top             =   3600
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Disc"
      Height          =   285
      Index           =   15
      Left            =   720
      TabIndex        =   18
      Top             =   3360
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "SAttn"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   14
      Left            =   1080
      TabIndex        =   16
      Top             =   3000
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "SCountry"
      Height          =   285
      Index           =   13
      Left            =   2760
      TabIndex        =   14
      Top             =   2760
      Width           =   1455
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "SCityState"
      Height          =   285
      Index           =   12
      Left            =   1080
      TabIndex        =   13
      Top             =   2760
      Width           =   1695
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "SAddr2"
      Height          =   285
      Index           =   11
      Left            =   1080
      TabIndex        =   12
      Top             =   2520
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "SAddr1"
      Height          =   285
      Index           =   10
      Left            =   1080
      TabIndex        =   11
      Top             =   2280
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Sname"
      Height          =   285
      Index           =   9
      Left            =   1080
      TabIndex        =   10
      Top             =   2040
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Attn"
      Height          =   285
      Index           =   8
      Left            =   1080
      TabIndex        =   8
      Top             =   1800
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Country"
      Height          =   285
      Index           =   7
      Left            =   2760
      TabIndex        =   6
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "CityState"
      Height          =   285
      Index           =   6
      Left            =   1080
      TabIndex        =   5
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Addr2"
      Height          =   285
      Index           =   5
      Left            =   1080
      TabIndex        =   4
      Top             =   1320
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Addr1"
      Height          =   285
      Index           =   4
      Left            =   1080
      TabIndex        =   3
      Top             =   1080
      Width           =   3135
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      DataField       =   "Cust"
      Height          =   285
      Index           =   2
      Left            =   1080
      TabIndex        =   1
      Top             =   720
      Width           =   2295
   End
   Begin VB.Label lblLabels 
      Caption         =   "Phone"
      Height          =   255
      Index           =   60
      Left            =   3600
      TabIndex        =   75
      Top             =   720
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Sortk:"
      Height          =   255
      Index           =   59
      Left            =   3000
      TabIndex        =   73
      Top             =   4320
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Sapn:"
      Height          =   255
      Index           =   58
      Left            =   3000
      TabIndex        =   71
      Top             =   4080
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Dcod:"
      Height          =   255
      Index           =   57
      Left            =   4440
      TabIndex        =   69
      Top             =   4080
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Cntr:"
      Height          =   255
      Index           =   56
      Left            =   4440
      TabIndex        =   67
      Top             =   3600
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Dept:"
      Height          =   255
      Index           =   55
      Left            =   4320
      TabIndex        =   65
      Top             =   3015
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Late:"
      Height          =   255
      Index           =   54
      Left            =   3000
      TabIndex        =   63
      Top             =   3600
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "PPrc:"
      Height          =   255
      Index           =   53
      Left            =   1560
      TabIndex        =   61
      Top             =   3840
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Shop:"
      Height          =   255
      Index           =   52
      Left            =   1560
      TabIndex        =   59
      Top             =   3600
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Sbuy:"
      Height          =   255
      Index           =   51
      Left            =   1560
      TabIndex        =   57
      Top             =   3360
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Shis:"
      Height          =   255
      Index           =   50
      Left            =   120
      TabIndex        =   55
      Top             =   4320
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Ccom:"
      Height          =   255
      Index           =   49
      Left            =   120
      TabIndex        =   53
      Top             =   4080
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Mcod:"
      Height          =   255
      Index           =   48
      Left            =   120
      TabIndex        =   51
      Top             =   3840
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Cdat:"
      Height          =   255
      Index           =   47
      Left            =   4320
      TabIndex        =   49
      Top             =   1065
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Hwdt:"
      Height          =   255
      Index           =   46
      Left            =   4320
      TabIndex        =   47
      Top             =   1575
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Hiwt:"
      Height          =   255
      Index           =   45
      Left            =   3000
      TabIndex        =   45
      Top             =   3360
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Lpmt:"
      Height          =   255
      Index           =   44
      Left            =   4320
      TabIndex        =   43
      Top             =   1305
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Resa:"
      Height          =   255
      Index           =   43
      Left            =   4440
      TabIndex        =   41
      Top             =   4320
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Cstm:"
      Height          =   255
      Index           =   41
      Left            =   4320
      TabIndex        =   39
      Top             =   2520
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Typ:"
      Height          =   255
      Index           =   40
      Left            =   4320
      TabIndex        =   37
      Top             =   2295
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Bil2:"
      Height          =   255
      Index           =   39
      Left            =   3000
      TabIndex        =   35
      Top             =   3840
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Term:"
      Height          =   255
      Index           =   38
      Left            =   4440
      TabIndex        =   33
      Top             =   3840
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Rptd:"
      Height          =   255
      Index           =   37
      Left            =   4320
      TabIndex        =   31
      Top             =   2040
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Laso:"
      Height          =   255
      Index           =   36
      Left            =   4320
      TabIndex        =   29
      Top             =   1800
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Scod:"
      Height          =   255
      Index           =   32
      Left            =   4440
      TabIndex        =   27
      Top             =   3360
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Locm:"
      Height          =   255
      Index           =   31
      Left            =   4320
      TabIndex        =   25
      Top             =   2775
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Slsm:"
      Height          =   255
      Index           =   30
      Left            =   1560
      TabIndex        =   23
      Top             =   4320
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "CRel:"
      Height          =   255
      Index           =   29
      Left            =   1560
      TabIndex        =   21
      Top             =   4080
      Width           =   600
   End
   Begin VB.Label lblLabels 
      Caption         =   "Taxr:"
      Height          =   255
      Index           =   16
      Left            =   120
      TabIndex        =   19
      Top             =   3600
      Width           =   615
   End
   Begin VB.Label lblLabels 
      Caption         =   "Disc:"
      Height          =   255
      Index           =   15
      Left            =   120
      TabIndex        =   17
      Top             =   3360
      Width           =   495
   End
   Begin VB.Label lblLabels 
      Caption         =   "Attn"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   120
      TabIndex        =   15
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblLabels 
      Caption         =   "2nd Address"
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   9
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label lblLabels 
      Caption         =   "Attn"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   7
      Top             =   1800
      Width           =   615
   End
   Begin VB.Label lblLabels 
      Caption         =   "Address"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   2
      Top             =   1095
      Width           =   855
   End
   Begin VB.Label lblLabels 
      Caption         =   "Key"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "frmCUSM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents cusmRS       As ADODB.Recordset
Attribute cusmRS.VB_VarHelpID = -1

Private Sub cmbCoy_Click()
    LoadCust
End Sub
Private Sub cmbCust_Click()
    ShowCust
End Sub
Private Sub Form_Load()
    LoadCoy
    Me.cmbCoy = "APT"
    LoadCust
    ShowCust
End Sub
Private Sub LoadCoy()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim i       As Integer
    Dim smp     As VB6MousePointer
    
    On Error GoTo GB_ERR
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    x = "select CoyCode from GLCoyCodes order by CoyCode"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCoy.clear
    i = 0
    With rs
        Do Until .EOF
            Me.cmbCoy.AddItem ![CoyCode]
            If ![CoyCode] = "APT" Then i = Me.cmbCoy.ListCount
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    If Me.cmbCoy.ListCount > 0 Then Me.cmbCoy.ListIndex = i
    SetMousePointer smp
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub LoadCust()
    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim i       As Integer
    Dim smp     As VB6MousePointer
    
    On Error GoTo GB_ERR
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    x = "select Coy,Cust,CustName " & _
        "from CUSM " & _
        "where Coy='" & Me.cmbCoy & "' " & _
        "order by CustName"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCust.clear
    i = 0
    With rs
        Do Until .EOF
            x = Trim$(NullToS(![custname])) & " (" & ![cust] & ")"
            Me.cmbCust.AddItem x
            .MoveNext
        Loop
        rs.Close
    End With
    Set rs = Nothing
    SetMousePointer smp
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub ShowCust()
    Dim x   As String
    Dim oText As TextBox
    
    On Error GoTo GB_ERR
    
    x = BuildSQLStmnt
    Set cusmRS = New ADODB.Recordset
    cusmRS.Open x, gSTDB, adOpenStatic, adLockReadOnly
    
    For Each oText In Me.txtFields
        Set oText.DataSource = cusmRS
    Next
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Function BuildSQLStmnt() As String

    Dim tmpS        As String
    Dim x           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    
    BuildSQLStmnt = ""
    
    On Error Resume Next
    
    l = CalcLen(Me.cmbCust)
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbCust, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        x = mId$(Me.cmbCust, p + 1, l - (p + 1))
    Else
        x = ""
    End If
    tmpS = "Select * FROM CUSM " & _
        "where Coy='" & Me.cmbCoy & "' " & _
        "AND Cust='" & x & "'"
    
    BuildSQLStmnt = tmpS
    
End Function
