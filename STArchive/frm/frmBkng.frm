VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBkng 
   Caption         =   "Spacetrack Bookings"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9135
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmBkng.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6810
   ScaleWidth      =   9135
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameDets 
      Caption         =   "bres"
      Height          =   1215
      Index           =   3
      Left            =   600
      TabIndex        =   63
      Top             =   3840
      Width           =   5535
      Begin MSDataGridLib.DataGrid dbGridBRES 
         Height          =   735
         Left            =   600
         TabIndex        =   108
         Top             =   360
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1296
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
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
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frameDets 
      Caption         =   "blog"
      Height          =   1935
      Index           =   5
      Left            =   840
      TabIndex        =   65
      Top             =   2760
      Width           =   6135
      Begin VB.TextBox txtBLOG 
         Height          =   1335
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   110
         Top             =   360
         Width           =   5415
      End
   End
   Begin VB.Frame frameDets 
      Caption         =   "hist"
      Height          =   1695
      Index           =   4
      Left            =   1080
      TabIndex        =   64
      Top             =   3240
      Width           =   5655
      Begin MSDataGridLib.DataGrid dbGridBHST 
         Height          =   735
         Left            =   600
         TabIndex        =   109
         Top             =   480
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   1296
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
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
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frameDets 
      Caption         =   "pax"
      Height          =   2535
      Index           =   2
      Left            =   240
      TabIndex        =   62
      Top             =   2760
      Width           =   7935
      Begin MSDataGridLib.DataGrid dbGridBPAX 
         Height          =   2055
         Left            =   360
         TabIndex        =   107
         Top             =   480
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   3625
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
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
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frameDets 
      Caption         =   "Pricing"
      Height          =   3615
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   2880
      Width           =   8655
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "paidamt"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   285
         Index           =   41
         Left            =   6480
         TabIndex        =   89
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "disct"
         Height          =   285
         Index           =   40
         Left            =   3720
         TabIndex        =   88
         Top             =   3240
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "discc"
         Height          =   285
         Index           =   39
         Left            =   2400
         TabIndex        =   87
         Top             =   3240
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "disca"
         Height          =   285
         Index           =   38
         Left            =   1080
         TabIndex        =   86
         Top             =   3240
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "otht"
         Height          =   285
         Index           =   37
         Left            =   3720
         TabIndex        =   85
         Top             =   2970
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "othc"
         Height          =   285
         Index           =   36
         Left            =   2400
         TabIndex        =   84
         Top             =   2970
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "otha"
         Height          =   285
         Index           =   35
         Left            =   1080
         TabIndex        =   83
         Top             =   2970
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "airt"
         Height          =   285
         Index           =   34
         Left            =   3720
         TabIndex        =   82
         Top             =   2700
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "airc"
         Height          =   285
         Index           =   33
         Left            =   2400
         TabIndex        =   81
         Top             =   2700
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "aira"
         Height          =   285
         Index           =   32
         Left            =   1080
         TabIndex        =   80
         Top             =   2700
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "seat"
         Height          =   285
         Index           =   31
         Left            =   3720
         TabIndex        =   79
         Top             =   2430
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "seac"
         Height          =   285
         Index           =   29
         Left            =   2400
         TabIndex        =   78
         Top             =   2430
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "seaa"
         Height          =   285
         Index           =   28
         Left            =   1080
         TabIndex        =   77
         Top             =   2430
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "landt"
         Height          =   285
         Index           =   27
         Left            =   3720
         TabIndex        =   71
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "landc"
         Height          =   285
         Index           =   26
         Left            =   2400
         TabIndex        =   70
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "landa"
         Height          =   285
         Index           =   10
         Left            =   1080
         TabIndex        =   69
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Ttax"
         Height          =   285
         Index           =   18
         Left            =   4920
         TabIndex        =   22
         Top             =   855
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tpen"
         Height          =   285
         Index           =   19
         Left            =   4920
         TabIndex        =   21
         Top             =   1125
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tspc"
         Height          =   285
         Index           =   20
         Left            =   4920
         TabIndex        =   20
         Top             =   1395
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tbda"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   285
         Index           =   21
         Left            =   6480
         TabIndex        =   19
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tlnd"
         Height          =   285
         Index           =   13
         Left            =   2160
         TabIndex        =   13
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tsea"
         Height          =   285
         Index           =   14
         Left            =   2160
         TabIndex        =   12
         Top             =   855
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tair"
         Height          =   285
         Index           =   15
         Left            =   2160
         TabIndex        =   11
         Top             =   1125
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Txtr"
         Height          =   285
         Index           =   16
         Left            =   2160
         TabIndex        =   10
         Top             =   1395
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Tdsc"
         Height          =   285
         Index           =   17
         Left            =   4920
         TabIndex        =   9
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Revenue"
         Height          =   285
         Index           =   6
         Left            =   2160
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "Commission"
         Height          =   285
         Index           =   7
         Left            =   4920
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblLabels 
         Caption         =   "Amount Recv'd"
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
         Index           =   31
         Left            =   6480
         TabIndex        =   90
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lblLabels 
         Caption         =   "Disc"
         Height          =   255
         Index           =   29
         Left            =   360
         TabIndex        =   76
         Top             =   3240
         Width           =   615
      End
      Begin VB.Label lblLabels 
         Caption         =   "Other"
         Height          =   255
         Index           =   28
         Left            =   360
         TabIndex        =   75
         Top             =   2970
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Air"
         Height          =   255
         Index           =   27
         Left            =   360
         TabIndex        =   74
         Top             =   2700
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Land"
         Height          =   255
         Index           =   26
         Left            =   360
         TabIndex        =   73
         Top             =   2160
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Sea"
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   72
         Top             =   2430
         Width           =   495
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Taxes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   4320
         TabIndex        =   68
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Commission"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   2400
         TabIndex        =   67
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Land"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1680
         TabIndex        =   66
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Sea"
         Height          =   255
         Index           =   14
         Left            =   960
         TabIndex        =   17
         Top             =   855
         Width           =   495
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   8520
         Y1              =   1800
         Y2              =   1800
      End
      Begin VB.Label Label2 
         Caption         =   "Costs"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   60
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Price"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   59
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblLabels 
         Caption         =   "Tax"
         Height          =   255
         Index           =   18
         Left            =   3720
         TabIndex        =   26
         Top             =   855
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Penalty"
         Height          =   255
         Index           =   19
         Left            =   3720
         TabIndex        =   25
         Top             =   1125
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Special"
         Height          =   255
         Index           =   20
         Left            =   3720
         TabIndex        =   24
         Top             =   1395
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Amount Due"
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
         Index           =   21
         Left            =   6480
         TabIndex        =   23
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Land"
         Height          =   255
         Index           =   13
         Left            =   960
         TabIndex        =   18
         Top             =   600
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Air"
         Height          =   255
         Index           =   15
         Left            =   960
         TabIndex        =   16
         Top             =   1125
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Extras"
         Height          =   255
         Index           =   16
         Left            =   960
         TabIndex        =   15
         Top             =   1395
         Width           =   615
      End
      Begin VB.Label lblLabels 
         Caption         =   "Discount"
         Height          =   255
         Index           =   17
         Left            =   3720
         TabIndex        =   14
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Revenue"
         Height          =   255
         Index           =   6
         Left            =   960
         TabIndex        =   8
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblLabels 
         Caption         =   "Commission"
         Height          =   255
         Index           =   7
         Left            =   3720
         TabIndex        =   7
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame frameDets 
      Caption         =   "agents"
      Height          =   2895
      Index           =   1
      Left            =   1680
      TabIndex        =   61
      Top             =   2280
      Width           =   6855
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "FaxNo"
         Height          =   315
         Index           =   52
         Left            =   3720
         TabIndex        =   106
         Top             =   1800
         Width           =   2175
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "AgentPhone"
         Height          =   315
         Index           =   51
         Left            =   960
         TabIndex        =   104
         Top             =   1800
         Width           =   2055
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "AgenID"
         Height          =   315
         Index           =   50
         Left            =   960
         TabIndex        =   102
         Top             =   2160
         Width           =   2055
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Country"
         Height          =   315
         Index           =   49
         Left            =   3480
         TabIndex        =   100
         Top             =   1440
         Width           =   2415
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "PCode"
         Height          =   315
         Index           =   48
         Left            =   960
         TabIndex        =   99
         Top             =   1440
         Width           =   2535
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "State"
         Height          =   315
         Index           =   47
         Left            =   3480
         TabIndex        =   98
         Top             =   1140
         Width           =   2415
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "City"
         Height          =   315
         Index           =   46
         Left            =   960
         TabIndex        =   97
         Top             =   1140
         Width           =   2535
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Addr2"
         Height          =   315
         Index           =   45
         Left            =   960
         TabIndex        =   96
         Top             =   840
         Width           =   4935
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Addr1"
         Height          =   315
         Index           =   44
         Left            =   960
         TabIndex        =   95
         Top             =   540
         Width           =   4935
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "AgencyActualName"
         Height          =   315
         Index           =   43
         Left            =   960
         TabIndex        =   93
         Top             =   240
         Width           =   4935
      End
      Begin VB.Label lblLabels 
         Caption         =   "Fax"
         Height          =   255
         Index           =   36
         Left            =   3120
         TabIndex        =   105
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Phone"
         Height          =   255
         Index           =   35
         Left            =   120
         TabIndex        =   103
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "AgencyID"
         Height          =   255
         Index           =   34
         Left            =   120
         TabIndex        =   101
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Agency"
         Height          =   255
         Index           =   33
         Left            =   120
         TabIndex        =   94
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.PictureBox pbox2 
      Align           =   1  'Align Top
      Height          =   2040
      Left            =   0
      ScaleHeight     =   1980
      ScaleWidth      =   9075
      TabIndex        =   28
      Top             =   615
      Width           =   9135
      Begin VB.TextBox txtFields 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         DataField       =   "OrigRev"
         Height          =   285
         Index           =   42
         Left            =   7680
         TabIndex        =   91
         Top             =   1200
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "AgencyActualName"
         Height          =   315
         Index           =   5
         Left            =   960
         TabIndex        =   57
         Top             =   120
         Width           =   4935
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "BDate"
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   42
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "DDate"
         Height          =   315
         Index           =   1
         Left            =   4680
         TabIndex        =   41
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Tour"
         Height          =   315
         Index           =   2
         Left            =   2880
         TabIndex        =   40
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "NumPax"
         Height          =   315
         Index           =   3
         Left            =   2880
         TabIndex        =   39
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "FOCPax"
         Height          =   315
         Index           =   4
         Left            =   4680
         TabIndex        =   38
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Refl"
         Height          =   315
         Index           =   8
         Left            =   8280
         TabIndex        =   37
         Top             =   120
         Width           =   735
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Dept"
         Height          =   315
         Index           =   9
         Left            =   8280
         TabIndex        =   36
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "BkngStat"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   11
         Left            =   960
         TabIndex        =   35
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "Curr"
         Height          =   315
         Index           =   12
         Left            =   8280
         TabIndex        =   34
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "BookContact"
         Height          =   315
         Index           =   22
         Left            =   960
         TabIndex        =   33
         Top             =   1200
         Width           =   4935
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "PayStatus"
         Height          =   315
         Index           =   23
         Left            =   6960
         TabIndex        =   32
         Top             =   480
         Width           =   615
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "ResAgent"
         Height          =   315
         Index           =   24
         Left            =   6960
         TabIndex        =   31
         Top             =   120
         Width           =   615
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "BookingComment"
         Height          =   315
         Index           =   25
         Left            =   960
         TabIndex        =   30
         Top             =   1560
         Width           =   4935
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         DataField       =   "BPhone2"
         Height          =   315
         Index           =   30
         Left            =   6960
         TabIndex        =   29
         Top             =   1560
         Width           =   2055
      End
      Begin VB.Label lblLabels 
         Caption         =   "Original Revenue"
         Height          =   255
         Index           =   32
         Left            =   6000
         TabIndex        =   92
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label lblLabels 
         Caption         =   "Agency"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   58
         Top             =   120
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Booked"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   56
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Depart"
         Height          =   255
         Index           =   1
         Left            =   3960
         TabIndex        =   55
         Top             =   480
         Width           =   615
      End
      Begin VB.Label lblLabels 
         Caption         =   "Tour"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   54
         Top             =   480
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Pax"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   53
         Top             =   840
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "FOC"
         Height          =   255
         Index           =   4
         Left            =   3960
         TabIndex        =   52
         Top             =   840
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Refl"
         Height          =   255
         Index           =   8
         Left            =   7680
         TabIndex        =   51
         Top             =   120
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Dept"
         Height          =   255
         Index           =   9
         Left            =   7680
         TabIndex        =   50
         Top             =   480
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Status"
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   49
         Top             =   840
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Curr"
         Height          =   255
         Index           =   12
         Left            =   7680
         TabIndex        =   48
         Top             =   840
         Width           =   495
      End
      Begin VB.Label lblLabels 
         Caption         =   "Contact"
         Height          =   255
         Index           =   22
         Left            =   120
         TabIndex        =   47
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "PayStatus"
         Height          =   255
         Index           =   23
         Left            =   6000
         TabIndex        =   46
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "ResAgent"
         Height          =   255
         Index           =   24
         Left            =   6000
         TabIndex        =   45
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Comment"
         Height          =   255
         Index           =   25
         Left            =   120
         TabIndex        =   44
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "2nd Phone"
         Height          =   255
         Index           =   30
         Left            =   6000
         TabIndex        =   43
         Top             =   1560
         Width           =   855
      End
   End
   Begin MSComctlLib.TabStrip tabs 
      Height          =   2415
      Left            =   120
      TabIndex        =   27
      Top             =   3120
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   4260
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   9075
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      Begin VB.CommandButton cmdFindBkng 
         Caption         =   "Find Booking"
         Height          =   375
         Left            =   3120
         TabIndex        =   3
         Top             =   120
         Width           =   1575
      End
      Begin VB.TextBox txtBkng 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   1560
         TabIndex        =   2
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Booking Number"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmBkng"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datBKNG      As ADODB.Recordset
Attribute datBKNG.VB_VarHelpID = -1
Dim WithEvents datBRES      As ADODB.Recordset
Attribute datBRES.VB_VarHelpID = -1
Dim WithEvents datBHST      As ADODB.Recordset
Attribute datBHST.VB_VarHelpID = -1
Dim WithEvents datBPAX      As ADODB.Recordset
Attribute datBPAX.VB_VarHelpID = -1


Private Sub cmdFindBkng_Click()
    G_SearchBKNG = ""
    G_SearchPAX = 0
    frmSearchPax.Show vbModal
    If CalcLen(G_SearchBKNG) > 0 Then
        Me.txtBkng = G_SearchBKNG
        txtBkng_LostFocus
    End If
End Sub
Private Sub Form_Load()
    With Me.tabs
        .tabs.clear
        .tabs.Add 1, "price", "Pricing"
        .tabs.Add 2, "agent", "Agency Details"
        .tabs.Add 3, "pax", "Passengers"
        .tabs.Add 4, "bres", "Itinerary"
        .tabs.Add 5, "hist", "History"
        .tabs.Add 6, "log", "Log"
    End With
    ShowFrame "price"
    
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set datBKNG = Nothing
    Set datBRES = Nothing
    Set datBHST = Nothing
    Set datBPAX = Nothing
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    On Error Resume Next
    
    With Me.tabs
        .Top = Me.pbox2.Top + Me.pbox2.height + 50
        .height = Me.height - (.Top + 300)
        .width = Me.ScaleWidth
        .Left = Me.ScaleLeft
        For i = Me.frameDets.LBound To Me.frameDets.UBound
            Me.frameDets(i).Left = .ClientLeft
            Me.frameDets(i).height = .ClientHeight
            Me.frameDets(i).Top = .ClientTop
            Me.frameDets(i).width = .ClientWidth
            Me.frameDets(i).Caption = ""
            Me.frameDets(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    With Me.frameDets(2)
        Me.dbGridBPAX.Top = 0
        Me.dbGridBPAX.Left = 0
        Me.dbGridBPAX.width = .width - 50
        Me.dbGridBPAX.height = .height - 50
    End With
    With Me.dbGridBRES
        .height = Me.dbGridBPAX.height
        .Left = Me.dbGridBPAX.Left
        .Top = Me.dbGridBPAX.Top
        .width = Me.dbGridBPAX.width
    End With
    With Me.dbGridBHST
        .height = Me.dbGridBPAX.height
        .Left = Me.dbGridBPAX.Left
        .Top = Me.dbGridBPAX.Top
        .width = Me.dbGridBPAX.width
    End With
    With Me.txtBLOG
        .height = Me.dbGridBPAX.height
        .Left = Me.dbGridBPAX.Left
        .Top = Me.dbGridBPAX.Top
        .width = Me.dbGridBPAX.width
    End With
End Sub
Private Sub tabs_Click()
    ShowFrame Me.tabs.SelectedItem.Key
End Sub
Private Sub ShowFrame(tKey As String)
    Dim i   As Integer
    For i = Me.frameDets.LBound To Me.frameDets.UBound
        Me.frameDets(i).Visible = False
    Next i
    Select Case tKey
        Case "price"
            Me.frameDets(0).Visible = True
        Case "agent"
            Me.frameDets(1).Visible = True
        Case "pax"
            Me.frameDets(2).Visible = True
        Case "bres"
            Me.frameDets(3).Visible = True
        Case "hist"
            Me.frameDets(4).Visible = True
        Case "log"
            Me.frameDets(5).Visible = True
    End Select
End Sub
Private Sub txtBkng_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        KeyAscii = cv.UCaseAscii(KeyAscii)
        If Not VerifyBkngDigit(KeyAscii) Then KeyAscii = 0
    End If
End Sub
Private Sub txtBkng_LostFocus()
    Dim osp As VB6MousePointer
    On Error Resume Next
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    GetBKNG
    GetBPAX
    GetBRES
    GetBHST
    GetBLOG
    SetMousePointer osp
End Sub
Private Sub GetBKNG()
    
    Dim x           As String
    Dim t           As TextBox
    
    On Error GoTo GB_ERR
    
    x = "select * from vw_BkngExplode1 " & _
        "where booknum='" & Me.txtBkng & "'"
    Set datBKNG = New ADODB.Recordset
    datBKNG.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    For Each t In Me.txtFields
        Set t.DataSource = datBKNG
    Next
    
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub GetBPAX()
    Dim x           As String
    
    On Error GoTo GB_ERR
    
    x = "select PaxID,LastName,FirstName,Titl," & _
        "Age,PaxCodes,PricingCodes,b.shortdesc as PaxStat " & _
        "from passengers " & _
        "left join [Booking Status Codes] as b on passengers.PaxStatus=b.code " & _
        "where booknum='" & Me.txtBkng & "' " & _
        "order by paxid"
    Set datBPAX = New ADODB.Recordset
    datBPAX.Open x, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.dbGridBPAX.DataSource = datBPAX
    SetPaxCols
    
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub GetBRES()
    Dim x           As String
    
    On Error GoTo GB_ERR
    
    x = "select PaxID,EventDate,ResfType as Resf," & _
        "BresIdx,Resc,FarePtr,Tour,Location,Duration,ExtraNights " & _
        "from bres " & _
        "where bkngnum='" & Me.txtBkng & _
        "' order by paxid,bresidx"
    Set datBRES = New ADODB.Recordset
    datBRES.Open x, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.dbGridBRES.DataSource = datBRES
    SetBresCols
    
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub GetBHST()
    Dim x           As String
    
    On Error GoTo GB_ERR
        
    x = "select TrxDate,TrxAmt,TrxType, " & _
        "ResAgent,Contact,Comment " & _
        "from bkhs " & _
        "where booknum='" & Me.txtBkng & _
        "' order by trxdate,trxtime"
    Set datBHST = New ADODB.Recordset
    datBHST.Open x, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.dbGridBHST.DataSource = datBHST
    SetHistCols
    
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub GetBLOG()
    Dim x           As String
    Dim rs          As ADODB.Recordset
    Dim t           As String
    Dim l           As Long
    
    On Error GoTo GB_ERR
        
    x = "select * from blog " & _
        "where bkng='" & Me.txtBkng & _
        "' order by logdate"
    t = ""
    l = 0
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    With rs
        Do Until .EOF
            x = "Log Date: " & Format(![logdate], "ddmmmyyyy") & "  By: " & ![ResAgent] & _
                vbCrLf & vbTab & Replace(Trim$(![logtext]), vbCrLf, vbCrLf & vbTab)
            If l > 0 Then
                t = t & vbCrLf & vbCrLf
            End If
            l = l + 1
            t = t & x
            .MoveNext
        Loop
        .Close
    End With
    Set rs = Nothing
    Me.txtBLOG = t
    
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub SetPaxCols()
    With Me.dbGridBPAX
        If .Columns.count = 8 Then
            .Columns(0).width = 525
            .Columns(1).width = 1920
            .Columns(2).width = 1530
            .Columns(3).width = 585
            .Columns(4).width = 450
            .Columns(5).width = 900
            .Columns(6).width = 990
            .Columns(7).width = 750
        End If
    End With
End Sub
Private Sub SetHistCols()
    With Me.dbGridBHST
        If .Columns.count = 6 Then
            .Columns(0).width = 990
            .Columns(1).width = 1140
            .Columns(2).width = 675
            .Columns(3).width = 795
            .Columns(4).width = 690
            .Columns(5).width = 4290
        End If
    End With
End Sub
Private Sub SetBresCols()
    With Me.dbGridBRES
        If .Columns.count = 10 Then
            .Columns(0).width = 570
            .Columns(1).width = 990
            .Columns(2).width = 450
            .Columns(3).width = 645
            .Columns(4).width = 1860
            .Columns(5).width = 975
            .Columns(6).width = 690
            .Columns(7).width = 750
            .Columns(8).width = 750
            .Columns(9).width = 960
        End If
    End With
End Sub
