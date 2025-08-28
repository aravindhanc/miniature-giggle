VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAPTrans 
   Caption         =   "Accounts Payable Transaction Entry"
   ClientHeight    =   8085
   ClientLeft      =   765
   ClientTop       =   900
   ClientWidth     =   10350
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
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8085
   ScaleWidth      =   10350
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Index           =   3
      Left            =   2760
      MaxLength       =   1000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   22
      Top             =   3720
      Width           =   6225
   End
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   360
      TabIndex        =   57
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   0
      Left            =   2760
      TabIndex        =   1
      Top             =   240
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "d MMM yyyy"
      Format          =   86048771
      CurrentDate     =   36942
   End
   Begin VB.Frame Frame1 
      Caption         =   "Transaction Splits"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3135
      Left            =   120
      TabIndex        =   27
      Top             =   4800
      Width           =   7215
      Begin VB.CommandButton cmdAdjust 
         Caption         =   "Adjust 1st Split Amount"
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
         Left            =   4920
         TabIndex        =   32
         Top             =   2760
         Width           =   2055
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Add ..."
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
         Index           =   0
         Left            =   240
         TabIndex        =   29
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Delete"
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
         Index           =   1
         Left            =   1560
         TabIndex        =   30
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Modify ..."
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
         Index           =   2
         Left            =   2760
         TabIndex        =   31
         Top             =   2760
         Width           =   975
      End
      Begin MSFlexGridLib.MSFlexGrid grdTrans 
         Height          =   2415
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   6975
         _ExtentX        =   12303
         _ExtentY        =   4260
         _Version        =   393216
         SelectionMode   =   1
         AllowUserResizing=   3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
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
      Index           =   2
      Left            =   7560
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   3240
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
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
      Index           =   7
      Left            =   7560
      TabIndex        =   24
      Top             =   2640
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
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
      Index           =   5
      Left            =   2760
      MaxLength       =   30
      TabIndex        =   21
      Top             =   3360
      Width           =   4665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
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
      Index           =   1
      Left            =   2760
      MaxLength       =   50
      TabIndex        =   19
      Top             =   3000
      Width           =   4665
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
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
      Index           =   4
      Left            =   6000
      TabIndex        =   17
      Top             =   2640
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   6
      Left            =   7200
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   2280
      Width           =   705
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   2760
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2280
      Width           =   3945
   End
   Begin VB.TextBox txtRef 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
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
      Left            =   2760
      MaxLength       =   50
      TabIndex        =   5
      Top             =   600
      Width           =   4545
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&New"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   35
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "F&ind ..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   240
      TabIndex        =   36
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Rec&ord"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   6
      Left            =   9000
      TabIndex        =   33
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   8
      Left            =   9000
      TabIndex        =   34
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "Nam&e:"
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
      Left            =   1800
      TabIndex        =   4
      Top             =   600
      Width           =   855
   End
   Begin VB.ComboBox cmbCurr 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2760
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   2640
      Width           =   3015
   End
   Begin VB.ComboBox cmbJType 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2760
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1920
      Width           =   4935
   End
   Begin VB.ComboBox cmbJour 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2760
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1440
      Width           =   4935
   End
   Begin VB.ComboBox cmbComp 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2760
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   960
      Width           =   3735
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   1
      Left            =   5880
      TabIndex        =   3
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "d MMM yyyy"
      Format          =   86048771
      CurrentDate     =   36942
   End
   Begin VB.Frame fraInfo 
      Caption         =   "Information"
      ForeColor       =   &H000000C0&
      Height          =   2175
      Left            =   7440
      TabIndex        =   44
      Top             =   4800
      Width           =   2775
      Begin VB.ListBox lstMsg 
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   450
         Left            =   120
         TabIndex        =   56
         Top             =   480
         Width           =   2535
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   4
         Left            =   1200
         TabIndex        =   53
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   3
         Left            =   1200
         TabIndex        =   52
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "Created On:"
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
         Index           =   18
         Left            =   120
         TabIndex        =   51
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Created By:"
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
         Index           =   17
         Left            =   120
         TabIndex        =   50
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Period Status:"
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
         Index           =   16
         Left            =   120
         TabIndex        =   49
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label lbl 
         Caption         =   "Trans Status:"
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
         Index           =   15
         Left            =   120
         TabIndex        =   48
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   2
         Left            =   1200
         TabIndex        =   47
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   46
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000B&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   45
         Top             =   480
         Width           =   2535
      End
   End
   Begin VB.Frame fraSum 
      Caption         =   "Summary"
      Height          =   2175
      Left            =   7560
      TabIndex        =   37
      Top             =   4800
      Width           =   2655
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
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
         Left            =   1560
         TabIndex        =   43
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Transaction:"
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
         Index           =   5
         Left            =   120
         TabIndex        =   42
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Line Line3 
         X1              =   120
         X2              =   2520
         Y1              =   1200
         Y2              =   1200
      End
      Begin VB.Label lblRemain 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1320
         TabIndex        =   41
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lblSum 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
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
         Left            =   1320
         TabIndex        =   40
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Unassigned:"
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
         Index           =   12
         Left            =   240
         TabIndex        =   39
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Splits:"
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
         TabIndex        =   38
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Note:"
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
      Index           =   8
      Left            =   1080
      TabIndex        =   58
      Top             =   3720
      Width           =   1575
   End
   Begin VB.Label lblCur 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   6720
      TabIndex        =   55
      Top             =   2280
      Width           =   615
   End
   Begin VB.Label lblCur 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   7560
      TabIndex        =   54
      Top             =   3000
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Pay By:"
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
      Index           =   13
      Left            =   5160
      TabIndex        =   2
      Top             =   240
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Cheque Stub D&escription:"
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
      Index           =   4
      Left            =   600
      TabIndex        =   18
      Top             =   3000
      Width           =   2055
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      Index           =   1
      X1              =   0
      X2              =   10320
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10320
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Caption         =   "Amount:"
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
      Index           =   3
      Left            =   8040
      TabIndex        =   25
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Amount:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   11
      Left            =   8040
      TabIndex        =   23
      Top             =   2280
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Account #/Trans:"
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
      Index           =   10
      Left            =   1080
      TabIndex        =   12
      Top             =   2280
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currenc&y/Rate:"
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
      Index           =   9
      Left            =   1440
      TabIndex        =   15
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Invoice/Reference#:"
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
      Index           =   7
      Left            =   1080
      TabIndex        =   20
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Date:"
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
      Index           =   6
      Left            =   2160
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal &Type:"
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
      Index           =   2
      Left            =   1680
      TabIndex        =   10
      Top             =   1920
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Journal:"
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
      Index           =   1
      Left            =   1680
      TabIndex        =   8
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compan&y:"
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
      Index           =   0
      Left            =   1680
      TabIndex        =   6
      Top             =   960
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&New Transaction"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Open Transaction"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find Transaction"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Delete Transaction"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Record Transaction"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Transaction S&pilts"
      Index           =   1
      Begin VB.Menu compmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu compmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu compmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
      Begin VB.Menu compmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu compmnu 
         Caption         =   "&Tour Series/Supplier Payments"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "Air Tic&kets"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Customer &Refund"
         Enabled         =   0   'False
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Select  && Process Refunds/Comm"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Transaction Journal"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Open Payables"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Aged Payables"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Detailed Supplier History"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Summarised Supplier History"
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Current Transaction"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Rooming List"
         Index           =   8
      End
   End
End
Attribute VB_Name = "frmAPTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const title As String = "Accounts Payable Transaction Entry"
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Dim Loading As Boolean
Dim MaxLeg As Long

Private Type refType
    address_1 As String
    address_2 As String
    address_3 As String
    address_4 As String
End Type
Private Ref As refType

Private Type detailType
    leg_number As Integer
    debit_credit As String
    account_number As String
    apply_to As String
    ref_number As String
    transaction_type As String
    Description As String
    app_local As Currency
    app_us As Currency
    created_by As Integer
    cost_detail As Integer
    ref_2 As Integer
    ref_2_group As Integer
    trip_id As Double
    detail_date As String
    supplier_type As Integer
    package_id As Long
    contract_id As Long
    supplier_id As Long
    guest_config_id As Integer
    room_type_id As Integer
    code1 As Integer
    brand_id As Integer
    pckg_type As Integer
    tour_market_id As Integer
    tour_classification_id As Integer
End Type
Private detail_id() As detailType       'Current array of transaction legs
Private orig_id() As detailType         'Original Array for Modify transaction
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub loadTrans()
Dim txtSQL$
Dim rcds&
Dim smsg_0 As String
Dim smsg_1 As String
Dim mnth As Integer
Dim f_year As String
Dim smsg_2 As String
Dim i   As Integer

    DTPick(0).enabled = True
    DTPick(1).enabled = True
    cmbComp.enabled = True
    cmbJour.enabled = True
    cmbJType.enabled = True
    cmbCurr.enabled = True
    txtItem(1).enabled = True
    txtItem(2).enabled = True
    txtItem(3).enabled = True
    txtItem(4).enabled = True
    txtItem(5).enabled = True
    txtItem(7).enabled = True

    If Val(Me.tagData) > 0 Then
        txtSQL$ = "SELECT transaction_number, transaction_date, company_code, "
        txtSQL$ = txtSQL$ & "journal_code, journal_type, "
        txtSQL$ = txtSQL$ & "supplier_customer, customer, supplier, name, "
        txtSQL$ = txtSQL$ & "currency_code, exchange, check_mco, gross, net, "
        txtSQL$ = txtSQL$ & "debit_credit, description, due_date, "
        txtSQL$ = txtSQL$ & "address_1, address_2, address_3, address_4, "
        txtSQL$ = txtSQL$ & "open_item, status1, creator_id, creation_date, paid_amt, note  "
        txtSQL$ = txtSQL$ & "FROM transaction_file WHERE transaction_number = " & Me.tagData
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtSQL$ = "SELECT type FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Format(RECSET(1)("type")) <> "P" Then
                    Call clear_screen
                    Exit Sub
                End If
            Else
                Call clear_screen
                Exit Sub
            End If
            
            Me.Caption = title & " [#" & Me.tagData & "]"
            smsg_0 = ""
            smsg_1 = ""

            If RECSET(0)("open_item") = 0 Then
                smsg_0 = "Closed"
            Else
                If RECSET(0)("paid_amt") <> 0 Then
                    smsg_0 = "Open (Partial)"
                Else
                    smsg_0 = "Open"
                End If
            End If
            lblMsg(0).Caption = smsg_0
            
            If RECSET(0)("paid_amt") <> 0 Then      'if any payments have been made, show partial payments
                lstMsg.clear
                lblMsg(1).Visible = False
                lstMsg.Visible = True
                txtSQL$ = "SELECT transaction_detail.transaction_number, transaction_detail.app_us, transaction_file.transaction_date FROM transaction_detail"
                txtSQL$ = txtSQL$ & " INNER JOIN transaction_file ON transaction_detail.transaction_number = transaction_file.transaction_number"
                txtSQL$ = txtSQL$ & " WHERE transaction_detail.apply_to = 'T' AND transaction_detail.ref_number = '" & Me.tagData & "' AND transaction_detail.leg_number > 0"
                txtSQL$ = txtSQL$ & " ORDER BY transaction_detail.transaction_number"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    Do Until RECSET(1).EOF
                        smsg_1 = "#" & RECSET(1)("transaction_number") & " - " & Format(RECSET(1)("transaction_date"), gDateFmt) & " [" & Format(RECSET(1)("app_us"), "###0.00;-###0.00") & "]"
                        lstMsg.AddItem smsg_1 'iv
                        RECSET(1).MoveNext
                    Loop
                End If
            End If
           
            mnth = Month(RECSET(0)("transaction_date"))
            f_year = CStr(Year(RECSET(0)("transaction_date")))
            txtSQL$ = "SELECT account_number FROM balance "
            txtSQL$ = txtSQL$ & " WHERE company_code = " & RECSET(0)("company_code") & " AND month= " & mnth
            txtSQL$ = txtSQL$ & " AND account_number = 'FISCAL' AND fiscal_year = '" & f_year & "'"
            If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                smsg_2 = "Closed"
            Else
                smsg_2 = "Open"
            End If
            lblMsg(2).Caption = smsg_2
            lblMsg(3).Caption = RECSET(0)("creator_id")
            lblMsg(4).Caption = Format(RECSET(0)("creation_date"), "dMMMYY  h:mm AMPM")
           
            DTPick(0).Value = Format(RECSET(0)("transaction_date"), gDateFmt)
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            If cmbJType.ListIndex > -1 Then
                Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            End If
            trans_ref.cust_sup = RECSET(0)("supplier_customer")
            If RECSET(0)("supplier_customer") = "C" Then
                trans_ref.cust_sup_id = RECSET(0)("customer")
            Else
                trans_ref.cust_sup_id = RECSET(0)("supplier")
            End If
            trans_ref.Name = Trim$(RECSET(0)("name"))
            txtRef.Text = trans_ref.Name
            trans_ref.address_1 = Format(RECSET(0)("address_1"))
            trans_ref.address_2 = Format(RECSET(0)("address_2"))
            trans_ref.address_3 = Format(RECSET(0)("address_3"))
            trans_ref.address_4 = Format(RECSET(0)("address_4"))

            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            txtItem(3).Text = RECSET(0)("note")
            txtItem(4).Text = Format(RECSET(0)("exchange"), "##.00000000")
            txtItem(5).Text = RECSET(0).fields(11).Value
            txtItem(2).Text = Format(RECSET(0).fields(13).Value, "###0.00;-###0.00")
            txtItem(1).Text = RECSET(0)("description")
            DTPick(1).Value = Format(RECSET(0)("due_date"), gDateFmt)
            If RECSET(0)("open_item") = 0 Then 'disable all transaction_file info for closed transactions
                DTPick(0).enabled = False
                DTPick(1).enabled = False
                cmbComp.enabled = False
                cmbJour.enabled = False
                cmbJType.enabled = False
                cmbCurr.enabled = False
                txtItem(1).enabled = False
                txtItem(2).enabled = False
                txtItem(3).enabled = False
                txtItem(4).enabled = False
                txtItem(5).enabled = False
                txtItem(7).enabled = False
            End If
            'Pull app_local from leg=0
            txtSQL = "SELECT app_local FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(7).Text = RECSET(0)("app_local")
            End If
        Else
            Call clear_screen
            Exit Sub
        End If
    Else
        txtSQL$ = "SELECT company_code, journal_code, journal_type, supplier_customer, customer, supplier, name, currency_code, exchange, check_mco, debit_credit, description, due_date, address_1, address_2, address_3, address_4, net, net_us FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'P' AND leg_number = -1"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            If RECSET(0)("supplier_customer") = "C" Then
                trans_ref.cust_sup = RECSET(0)("supplier_customer")
                trans_ref.cust_sup_id = RECSET(0).fields(4).Value
            ElseIf RECSET(0)("supplier_customer") = "S" Then
                trans_ref.cust_sup = RECSET(0)("supplier_customer")
                trans_ref.cust_sup_id = RECSET(0).fields(5).Value
            End If
            trans_ref.Name = Trim$(RECSET(0)("name"))
            txtRef.Text = trans_ref.Name
            trans_ref.address_1 = "" & RECSET(0)("address_1")
            trans_ref.address_2 = "" & RECSET(0)("address_2")
            trans_ref.address_3 = "" & RECSET(0)("address_3")
            trans_ref.address_4 = "" & RECSET(0)("address_4")
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            txtItem(3).Text = ""
            txtItem(4).Text = Format(RECSET(0)("exchange"), "##.00000000")
            txtItem(5).Text = RECSET(0)("check_mco")
            txtItem(7).Text = Format(RECSET(0)("net"), "###0.00;-###0.00")
            txtItem(2).Text = Format(RECSET(0)("net_us"), "###0.00;-###0.00")
            txtItem(1).Text = "" & RECSET(0)("description")
            DTPick(1).Value = Format(RECSET(0)("due_date"), gDateFmt)
        End If
    End If
  
    MaxLeg = 0
    If Val(Me.tagData) > 0 Then
        txtSQL = "SELECT leg_number, debit_credit, account_number, apply_to, transaction_type, ref_number, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id FROM "
        txtSQL$ = txtSQL$ & "transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number > 0 ORDER by leg_number"
    Else
        txtSQL = "SELECT leg_number, debit_credit, account_number, apply_to, transaction_type, ref_number, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, trip_id, detail_date, supplier_type, package_id, contract_id, supplier_id, guest_config_id, room_type_id, code1, brand_id, pckg_type, tour_market_id, tour_classification_id FROM "
        txtSQL$ = txtSQL$ & "temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'P' AND leg_number > 0 ORDER by leg_number"
    End If
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        If Val(Me.tagData) > 0 Then
            ReDim detail_id(rcds&)
            ReDim orig_id(rcds&)
            For i = 1 To rcds&
                MaxLeg = RECSET(0)("leg_number")
                detail_id(i).leg_number = RECSET(0)("leg_number")
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).transaction_type = RECSET(0)("transaction_type")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                If Not vb6IsNull(RECSET(0)("cost_detail")) Then
                    detail_id(i).cost_detail = RECSET(0)("cost_detail")
                Else
                    detail_id(i).cost_detail = 0
                End If
                detail_id(i).created_by = RECSET(0)("created_by")
                If Val(Me.tagData) > 0 Then
                    detail_id(i).ref_2 = RECSET(0)("ref_2")
                    If Not vb6IsNull(RECSET(0)("ref_2_group")) Then
                        detail_id(i).ref_2_group = RECSET(0)("ref_2_group")
                    End If
                Else
                    detail_id(i).ref_2 = 0
                    detail_id(i).ref_2_group = ""
                End If
                
                detail_id(i).trip_id = 0
                detail_id(i).detail_date = ""
                detail_id(i).supplier_type = 0
                detail_id(i).package_id = 0
                detail_id(i).contract_id = 0
                detail_id(i).supplier_id = 0
                detail_id(i).guest_config_id = 0
                detail_id(i).room_type_id = 0
                detail_id(i).code1 = 0
                
                detail_id(i).brand_id = RECSET(0)("brand_id")
                detail_id(i).pckg_type = RECSET(0)("pckg_type")
                detail_id(i).tour_market_id = RECSET(0)("tour_market_id")
                detail_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
  
                orig_id(i).debit_credit = RECSET(0)("debit_credit")
                orig_id(i).account_number = RECSET(0)("account_number")
                orig_id(i).apply_to = RECSET(0)("apply_to")
                orig_id(i).transaction_type = RECSET(0)("transaction_type")
                orig_id(i).ref_number = RECSET(0)("ref_number")
                orig_id(i).Description = RECSET(0)("description")
                orig_id(i).app_local = RECSET(0)("app_local")
                orig_id(i).app_us = RECSET(0)("app_us")
                orig_id(i).cost_detail = CInt(RECSET(0)("cost_detail"))
                orig_id(i).created_by = Format(RECSET(0)("created_by"))
                If Val(Me.tagData) > 0 Then
                    orig_id(i).ref_2 = RECSET(0)("ref_2")
                    If Not vb6IsNull(RECSET(0)("ref_2_group")) Then
                        orig_id(i).ref_2_group = RECSET(0)("ref_2_group")
                    End If
                Else
                    orig_id(i).ref_2 = 0
                    orig_id(i).ref_2_group = ""
                End If

                orig_id(i).trip_id = 0
                orig_id(i).detail_date = ""
                orig_id(i).supplier_type = 0
                orig_id(i).package_id = 0
                orig_id(i).contract_id = 0
                orig_id(i).supplier_id = 0
                orig_id(i).guest_config_id = 0
                orig_id(i).room_type_id = 0
                orig_id(i).code1 = 0

                orig_id(i).brand_id = RECSET(0)("brand_id")
                orig_id(i).pckg_type = RECSET(0)("pckg_type")
                orig_id(i).tour_market_id = RECSET(0)("tour_market_id")
                orig_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
                
                RECSET(0).MoveNext
            Next i
        Else
            ReDim detail_id(rcds&)
            For i = 1 To rcds&
                MaxLeg = RECSET(0)("leg_number")
                detail_id(i).leg_number = RECSET(0)("leg_number")
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).transaction_type = RECSET(0)("transaction_type")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                If Not vb6IsNull(RECSET(0)("cost_detail")) Then
                    detail_id(i).cost_detail = RECSET(0)("cost_detail")
                Else
                    detail_id(i).cost_detail = 0
                End If
                detail_id(i).created_by = RECSET(0)("created_by")
                
                detail_id(i).trip_id = RECSET(0)("trip_id")
                detail_id(i).detail_date = RECSET(0)("detail_date")
                detail_id(i).supplier_type = RECSET(0)("supplier_type")
                detail_id(i).package_id = RECSET(0)("package_id")
                detail_id(i).contract_id = RECSET(0)("contract_id")
                detail_id(i).supplier_id = RECSET(0)("supplier_id")
                detail_id(i).guest_config_id = RECSET(0)("guest_config_id")
                detail_id(i).room_type_id = RECSET(0)("room_type_id")
                detail_id(i).code1 = RECSET(0)("code1")

                detail_id(i).brand_id = RECSET(0)("brand_id")
                detail_id(i).pckg_type = RECSET(0)("pckg_type")
                detail_id(i).tour_market_id = RECSET(0)("tour_market_id")
                detail_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
                
                detail_id(i).ref_2 = 0
                detail_id(i).ref_2_group = 0
                RECSET(0).MoveNext
            Next i
        End If
        loadDetails
    End If
    
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$

    cmbJour.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'P' ORDER by journal_code"
        Call LoadBox(cmbJour, txtSQL, 0)
        If Len(Trim(gAPJour)) > 0 Then
            Call ChooseText_wDash(cmbJour, gAPJour)
        End If
    End If
    txtSQL$ = "SELECT currency_code FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        lblCur(0).Caption = RECSET(4)("currency_code")
    End If
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & lblCur(0).Caption & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    If gAPCurr = "" Then
        Call ChooseText_wDash(cmbCurr, lblCur(0).Caption)
        lblCur(1).Caption = Left(cmbCurr.List(cmbCurr.ListIndex), 3)
    Else
        Call ChooseText_wDash(cmbCurr, gAPCurr)
        lblCur(1).Caption = gAPCurr
    End If
    
    If Loading = True Then Exit Sub
    gCHANGE = True
    
End Sub
Private Sub cmbCurr_Click()
Dim txtSQL$

    If cmbCurr.ListIndex > -1 Then
         txtSQL$ = "SELECT exchange, curr_start_date FROM curr WHERE currency_type = 2 AND currency_code = '" & Left(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1) & "' AND base_currency = '" & lblCur(0).Caption & "' AND curr_start_date <= '" & Format(DTPick(0).Value, gDateFmt) & "' ORDER BY curr_start_date DESC"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            txtItem(4).Text = Format(RECSET(4).fields(0).Value, "#0.00000000")
        Else
            txtItem(4).Text = Format(0, "#0.00000000")
        End If
        calTotal
    End If
    lblCur(1).Caption = Left(cmbCurr.List(cmbCurr.ListIndex), 3)
    
End Sub
Private Sub cmbJour_Click()
Dim txtSQL$

    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left(Trim(cmbJour.Text), (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT journal.account_number + '-' + gl.description, journal.debit_credit, open_sw FROM journal, gl WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        txtItem(0).Text = RECSET(4).fields(0).Value
        If RECSET(4).fields(1).Value = "C" Then
            txtItem(6).Text = "Credit"
            txtItem(6).Tag = "C"
        ElseIf RECSET(4).fields(1).Value = "D" Then
            txtItem(6).Text = "Debit"
            txtItem(6).Tag = "D"
        End If
    End If
    
End Sub

Private Sub cmdAdjust_Click()
Dim totalAppLocalSplit As Double
Dim totalAppUsSplit As Double
Dim totalSplit As Double
Dim i As Integer

    If UCase(Trim(lblMsg(0).Caption)) <> "CLOSED" Then
        If UBound(detail_id) > 0 Then
            totalAppLocalSplit = 0
            totalAppUsSplit = 0
            For i = 1 To UBound(detail_id)
                totalAppLocalSplit = totalAppLocalSplit + detail_id(i).app_local
                totalAppUsSplit = totalAppUsSplit + detail_id(i).app_us
            Next i
            If Val(txtItem(7).Text) > totalSplit Then
                detail_id(1).app_local = detail_id(1).app_local + (Val(txtItem(7).Text) - totalAppLocalSplit)
                detail_id(1).app_us = detail_id(1).app_us + (Val(txtItem(2).Text) - totalAppUsSplit)
            ElseIf Val(txtItem(7).Text) < totalAppLocalSplit Then
                detail_id(1).app_local = detail_id(1).app_local - (totalAppLocalSplit - Val(txtItem(7).Text))
                detail_id(1).app_us = detail_id(1).app_us - (totalAppUsSplit - Val(txtItem(2).Text))
            End If
            Call loadDetails
        End If
    End If
End Sub

Private Sub cmdFind_Click()

    LoadVBForm frmFindRef
    frmFindRef.optRef(1).Value = True
    frmFindRef.txtItem(0).Text = trans_ref.Name
    frmFindRef.txtItem(1).Text = trans_ref.address_1
    frmFindRef.txtItem(2).Text = trans_ref.address_2
    frmFindRef.txtItem(3).Text = trans_ref.address_3
    frmFindRef.txtItem(4).Text = trans_ref.address_4
    frmFindRef.Show vbModal
    
    If gCHANGE Then
        If frmFindRef.optRef(0).Value = True Then
            trans_ref.cust_sup = "C"
        Else
            trans_ref.cust_sup = "S"
        End If
        trans_ref.cust_sup_id = Val(frmFindRef.Tag)
        trans_ref.Name = Trim(frmFindRef.txtItem(0).Text)
        txtRef.Text = trans_ref.Name
        trans_ref.address_1 = Trim(frmFindRef.txtItem(1).Text)
        trans_ref.address_2 = Trim(frmFindRef.txtItem(2).Text)
        trans_ref.address_3 = Trim(frmFindRef.txtItem(3).Text)
        trans_ref.address_4 = Trim(frmFindRef.txtItem(4).Text)
        Unload frmFindRef
        Set frmFindRef = Nothing
    End If
    
End Sub
Private Sub cmdOpt_Click(Index As Integer)
    compmnu_Click (Index)
End Sub
Private Sub compmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    If cmbComp.ListIndex <= -1 And cmbJour.ListIndex <= -1 Then
        MsgBox "Please Select a Journal and Journal Type Before Splitting a Transaction.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    gCHANGEITEM = False
        
    Select Case Index
    Case 0:     'Add
        LoadVBForm frmAPDetail
        If Val(Me.tagData) > 0 Then
            frmAPDetail.Tag = Me.tagData
        Else
            frmAPDetail.Tag = 0
        End If
        
        frmAPDetail.txtItem(0).Text = MaxLeg + 1
        If txtItem(6).Tag = "D" Then
            frmAPDetail.txtItem(1).Text = "Credit"
            frmAPDetail.txtItem(1).Tag = "C"
        ElseIf txtItem(6).Tag = "C" Then
            frmAPDetail.txtItem(1).Text = "Debit"
            frmAPDetail.txtItem(1).Tag = "D"
        End If
        frmAPDetail.cmbDesc.Text = ""
        frmAPDetail.lbl(3).Tag = txtItem(4).Text
        frmAPDetail.lblCur(0).Tag = lblCur(0).Caption
        frmAPDetail.lblCur(1).Tag = lblCur(1).Caption
        frmAPDetail.Show vbModal
        If CalcLen(Me.txtItem(7).Text) < 1 And CalcLen(frmAPDetail.txtItem(4).Text) > 0 Then
            Me.txtItem(7).Text = frmAPDetail.txtItem(4).Text
        End If
        
        If gCHANGEITEM Then
            MaxLeg = MaxLeg + 1
            ReDim Preserve detail_id(UBound(detail_id) + 1)
            detail_id(UBound(detail_id)).leg_number = Val(frmAPDetail.txtItem(0).Text)
            detail_id(UBound(detail_id)).debit_credit = frmAPDetail.txtItem(1).Tag
            detail_id(UBound(detail_id)).account_number = Left(frmAPDetail.cmbAcct.Text, InStr(frmAPDetail.cmbAcct.Text, "-") - 1)
            detail_id(UBound(detail_id)).ref_number = frmAPDetail.txtItem(2).Text
            If frmAPDetail.optApply(0).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmAPDetail.optApply(0).Tag
                If frmAPDetail.optBooking(0).Value = True Then  'Cost
                    detail_id(UBound(detail_id)).transaction_type = frmAPDetail.optBooking(0).Tag
                    
                    detail_id(UBound(detail_id)).trip_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 8)
                    detail_id(UBound(detail_id)).detail_date = Trim(frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 9))
                    detail_id(UBound(detail_id)).supplier_type = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 10)
                    detail_id(UBound(detail_id)).package_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 11)
                    detail_id(UBound(detail_id)).contract_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 12)
                    detail_id(UBound(detail_id)).supplier_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 13)
                    detail_id(UBound(detail_id)).guest_config_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 14)
                    detail_id(UBound(detail_id)).room_type_id = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 15)
                    detail_id(UBound(detail_id)).code1 = frmAPDetail.grd.TextMatrix(frmAPDetail.grd.row, 16)

                    detail_id(UBound(detail_id)).cost_detail = CInt(frmAPDetail.cmbContractType.ItemData(frmAPDetail.cmbContractType.ListIndex))
                    
                    detail_id(UBound(detail_id)).brand_id = frmAPDetail.cmbBrand.ItemData(frmAPDetail.cmbBrand.ListIndex)
                    detail_id(UBound(detail_id)).pckg_type = frmAPDetail.cmbPckgType.ItemData(frmAPDetail.cmbPckgType.ListIndex)
                    detail_id(UBound(detail_id)).tour_market_id = frmAPDetail.cmbTourMarket.ItemData(frmAPDetail.cmbTourMarket.ListIndex)
                    detail_id(UBound(detail_id)).tour_classification_id = frmAPDetail.cmbTourClass.ItemData(frmAPDetail.cmbTourClass.ListIndex)
                ElseIf frmAPDetail.optBooking(1).Value = True Then  'Notation
                    detail_id(UBound(detail_id)).transaction_type = frmAPDetail.optBooking(1).Tag
                    detail_id(UBound(detail_id)).cost_detail = 0
                    
                    detail_id(UBound(detail_id)).trip_id = 0
                    detail_id(UBound(detail_id)).detail_date = 0
                    detail_id(UBound(detail_id)).supplier_type = 0
                    detail_id(UBound(detail_id)).package_id = 0
                    detail_id(UBound(detail_id)).contract_id = 0
                    detail_id(UBound(detail_id)).supplier_id = 0
                    detail_id(UBound(detail_id)).guest_config_id = 0
                    detail_id(UBound(detail_id)).room_type_id = 0
                    detail_id(UBound(detail_id)).code1 = 0
                    
                    detail_id(UBound(detail_id)).brand_id = 0
                    detail_id(UBound(detail_id)).pckg_type = 0
                    detail_id(UBound(detail_id)).tour_market_id = 0
                    detail_id(UBound(detail_id)).tour_classification_id = 0
                ElseIf frmAPDetail.optBooking(2).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmAPDetail.optBooking(2).Tag
                    detail_id(UBound(detail_id)).cost_detail = 0
                    
                    detail_id(UBound(detail_id)).trip_id = 0
                    detail_id(UBound(detail_id)).detail_date = 0
                    detail_id(UBound(detail_id)).supplier_type = 0
                    detail_id(UBound(detail_id)).package_id = 0
                    detail_id(UBound(detail_id)).contract_id = 0
                    detail_id(UBound(detail_id)).supplier_id = 0
                    detail_id(UBound(detail_id)).guest_config_id = 0
                    detail_id(UBound(detail_id)).room_type_id = 0
                    detail_id(UBound(detail_id)).code1 = 0
                    
                    detail_id(UBound(detail_id)).brand_id = 0
                    detail_id(UBound(detail_id)).pckg_type = 0
                    detail_id(UBound(detail_id)).tour_market_id = 0
                    detail_id(UBound(detail_id)).tour_classification_id = 0
                End If
            ElseIf frmAPDetail.optApply(1).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmAPDetail.optApply(1).Tag
                detail_id(UBound(detail_id)).transaction_type = " "
                detail_id(UBound(detail_id)).cost_detail = 0
                
                detail_id(UBound(detail_id)).trip_id = 0
                detail_id(UBound(detail_id)).detail_date = 0
                detail_id(UBound(detail_id)).supplier_type = 0
                detail_id(UBound(detail_id)).package_id = 0
                detail_id(UBound(detail_id)).contract_id = 0
                detail_id(UBound(detail_id)).supplier_id = 0
                detail_id(UBound(detail_id)).guest_config_id = 0
                detail_id(UBound(detail_id)).room_type_id = 0
                detail_id(UBound(detail_id)).code1 = 0
                
                detail_id(UBound(detail_id)).brand_id = 0
                detail_id(UBound(detail_id)).pckg_type = 0
                detail_id(UBound(detail_id)).tour_market_id = 0
                detail_id(UBound(detail_id)).tour_classification_id = 0
            End If
            detail_id(UBound(detail_id)).Description = Left(Trim(frmAPDetail.cmbDesc.Text), 50)
            detail_id(UBound(detail_id)).app_local = Val(Format(frmAPDetail.txtItem(4).Text))
            detail_id(UBound(detail_id)).app_us = Val(Format(frmAPDetail.txtItem(5).Text))
            detail_id(UBound(detail_id)).created_by = 1
            If IsNumeric(frmAPDetail.txtTour(0).Text) Then
                detail_id(UBound(detail_id)).ref_2 = Val(frmAPDetail.txtTour(0).Text)
            End If
            If IsNumeric(frmAPDetail.txtTour(1).Text) Then
                detail_id(UBound(detail_id)).ref_2_group = Val(frmAPDetail.txtTour(1).Text)
            End If
            Unload frmAPDetail
            Set frmAPDetail = Nothing
            loadDetails
        End If
        
    Case 1:     'delete
        If UBound(detail_id) <= 0 Then Exit Sub
        
        'Cannot delete splits on existing transactions
        If Me.tagData > 0 Then
            Call MsgBox("Splits cannot be deleted on existing transactions!", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If MsgBox("Are you sure you want to Delete this Transaction Split", vbYesNo + vbQuestion, GetAppTitle) = vbNo Then Exit Sub
        
        For i = (grdTrans.row + 1) To UBound(detail_id)
            grdTrans.RowData(i - 1) = grdTrans.RowData(i)
            detail_id(i - 1).leg_number = detail_id(i).leg_number
            detail_id(i - 1).debit_credit = detail_id(i).debit_credit
            detail_id(i - 1).debit_credit = detail_id(i).debit_credit
            detail_id(i - 1).account_number = detail_id(i).account_number
            detail_id(i - 1).ref_number = detail_id(i).ref_number
            detail_id(i - 1).transaction_type = detail_id(i).transaction_type
            detail_id(i - 1).Description = detail_id(i).Description
            detail_id(i - 1).app_local = detail_id(i).app_local
            detail_id(i - 1).app_us = detail_id(i).app_us
            detail_id(i - 1).cost_detail = detail_id(i).cost_detail
            
            detail_id(i - 1).trip_id = detail_id(i).trip_id
            detail_id(i - 1).detail_date = detail_id(i).detail_date
            detail_id(i - 1).supplier_type = detail_id(i).supplier_type
            detail_id(i - 1).package_id = detail_id(i).package_id
            detail_id(i - 1).contract_id = detail_id(i).contract_id
            detail_id(i - 1).supplier_id = detail_id(i).supplier_id
            detail_id(i - 1).guest_config_id = detail_id(i).guest_config_id
            detail_id(i - 1).room_type_id = detail_id(i).room_type_id
            detail_id(i - 1).code1 = detail_id(i).code1

            detail_id(i - 1).brand_id = detail_id(i).brand_id
            detail_id(i - 1).pckg_type = detail_id(i).pckg_type
            detail_id(i - 1).tour_market_id = detail_id(i).tour_market_id
            detail_id(i - 1).tour_classification_id = detail_id(i).tour_classification_id

            detail_id(i - 1).created_by = detail_id(i).created_by
        Next i
        If UBound(detail_id) > 1 Then
            ReDim Preserve detail_id(UBound(detail_id) - 1)
        Else
            ReDim detail_id(0)
        End If
        loadDetails
            
    Case 2:     'modify
        If UBound(detail_id) <= 0 Then Exit Sub

        gMODIFYITEM = True
        LoadVBForm frmAPDetail
        frmAPDetail.Tag = Val(Me.tagData)
        frmAPDetail.txtItem(0).Text = grdTrans.RowData(grdTrans.row)
        frmAPDetail.txtItem(1).Tag = detail_id(grdTrans.row).debit_credit
        frmAPDetail.lblCur(0).Tag = lblCur(0).Caption
        frmAPDetail.lblCur(1).Tag = lblCur(1).Caption
        If detail_id(grdTrans.row).debit_credit = "D" Then
            frmAPDetail.txtItem(1).Text = "Debit"
        Else
            frmAPDetail.txtItem(1).Text = "Credit"
        End If
        Call ChooseText_wDash(frmAPDetail.cmbAcct, detail_id(grdTrans.row).account_number)
        frmAPDetail.txtItem(2).Text = detail_id(grdTrans.row).ref_number
        If detail_id(grdTrans.row).apply_to = frmAPDetail.optApply(0).Tag Then
            frmAPDetail.optApply(0).Value = True
        ElseIf detail_id(grdTrans.row).apply_to = frmAPDetail.optApply(1).Tag Then
            frmAPDetail.optApply(1).Value = True
        End If
        If detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(0).Tag Then
            frmAPDetail.optBooking(0).Value = True
        ElseIf detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(1).Tag Then
            frmAPDetail.optBooking(1).Value = True
        ElseIf detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(2).Tag Then
            frmAPDetail.optBooking(2).Value = True
        End If
        
        Call ChooseItem(frmAPDetail.cmbContractType, CInt(detail_id(grdTrans.row).cost_detail))
        
        Call ChooseItem(frmAPDetail.cmbBrand, detail_id(grdTrans.row).brand_id)
        Call ChooseItem(frmAPDetail.cmbPckgType, detail_id(grdTrans.row).pckg_type)
        Call ChooseItem(frmAPDetail.cmbTourMarket, detail_id(grdTrans.row).tour_market_id)
        Call ChooseItem(frmAPDetail.cmbTourClass, detail_id(grdTrans.row).tour_classification_id)

        frmAPDetail.txtTour(0).Text = detail_id(grdTrans.row).ref_2
        frmAPDetail.txtTour(1).Text = detail_id(grdTrans.row).ref_2_group
        frmAPDetail.cmbDesc.Text = detail_id(grdTrans.row).Description
        frmAPDetail.txtItem(4).Text = Format(detail_id(grdTrans.row).app_local, "0.00")
        frmAPDetail.txtItem(5).Text = Format(detail_id(grdTrans.row).app_us, "0.00")
        frmAPDetail.lbl(1).Tag = grdTrans.RowData(grdTrans.row)
        frmAPDetail.lbl(3).Tag = txtItem(4).Text
        frmAPDetail.fraApply.enabled = False
        frmAPDetail.fraBooking.enabled = False
        frmAPDetail.txtItem(2).enabled = False
        frmAPDetail.cmdAudit.enabled = False
        frmAPDetail.Show vbModal
        
        If gCHANGEITEM Then
            detail_id(grdTrans.row).leg_number = frmAPDetail.txtItem(0).Text
            detail_id(grdTrans.row).debit_credit = frmAPDetail.txtItem(1).Tag
            detail_id(grdTrans.row).account_number = Left(frmAPDetail.cmbAcct.Text, InStr(frmAPDetail.cmbAcct.Text, "-") - 1)
            If detail_id(grdTrans.row).ref_number <> frmAPDetail.txtItem(2).Text Then
                detail_id(grdTrans.row).ref_number = frmAPDetail.txtItem(2).Text
            End If
            If frmAPDetail.optApply(0).Value = True Then
                detail_id(grdTrans.row).apply_to = frmAPDetail.optApply(0).Tag
                If frmAPDetail.optBooking(0).Value = True Then
                    detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(0).Tag

                    detail_id(grdTrans.row).cost_detail = CInt(frmAPDetail.cmbContractType.ItemData(frmAPDetail.cmbContractType.ListIndex))
                    detail_id(grdTrans.row).brand_id = frmAPDetail.cmbBrand.ItemData(frmAPDetail.cmbBrand.ListIndex)
                    detail_id(grdTrans.row).pckg_type = frmAPDetail.cmbPckgType.ItemData(frmAPDetail.cmbPckgType.ListIndex)
                    detail_id(grdTrans.row).tour_market_id = frmAPDetail.cmbTourMarket.ItemData(frmAPDetail.cmbTourMarket.ListIndex)
                    detail_id(grdTrans.row).tour_classification_id = frmAPDetail.cmbTourClass.ItemData(frmAPDetail.cmbTourClass.ListIndex)
                    
                ElseIf frmAPDetail.optBooking(1).Value = True Then
                    detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(1).Tag
                    detail_id(grdTrans.row).cost_detail = 0
                    
                    detail_id(grdTrans.row).trip_id = 0
                    detail_id(grdTrans.row).detail_date = 0
                    detail_id(grdTrans.row).supplier_type = 0
                    detail_id(grdTrans.row).package_id = 0
                    detail_id(grdTrans.row).contract_id = 0
                    detail_id(grdTrans.row).supplier_id = 0
                    detail_id(grdTrans.row).guest_config_id = 0
                    detail_id(grdTrans.row).room_type_id = 0
                    detail_id(grdTrans.row).code1 = 0
                    
                    detail_id(grdTrans.row).brand_id = 0
                    detail_id(grdTrans.row).pckg_type = 0
                    detail_id(grdTrans.row).tour_market_id = 0
                    detail_id(grdTrans.row).tour_classification_id = 0
                ElseIf frmAPDetail.optBooking(2).Value = True Then
                    detail_id(grdTrans.row).transaction_type = frmAPDetail.optBooking(2).Tag
                    detail_id(grdTrans.row).cost_detail = 0
                    
                    detail_id(grdTrans.row).trip_id = 0
                    detail_id(grdTrans.row).detail_date = 0
                    detail_id(grdTrans.row).supplier_type = 0
                    detail_id(grdTrans.row).package_id = 0
                    detail_id(grdTrans.row).contract_id = 0
                    detail_id(grdTrans.row).supplier_id = 0
                    detail_id(grdTrans.row).guest_config_id = 0
                    detail_id(grdTrans.row).room_type_id = 0
                    detail_id(grdTrans.row).code1 = 0
                    
                    detail_id(grdTrans.row).brand_id = 0
                    detail_id(grdTrans.row).pckg_type = 0
                    detail_id(grdTrans.row).tour_market_id = 0
                    detail_id(grdTrans.row).tour_classification_id = 0
                End If
            ElseIf frmAPDetail.optApply(1).Value = True Then
                detail_id(grdTrans.row).apply_to = frmAPDetail.optApply(1).Tag
                detail_id(grdTrans.row).transaction_type = " "
                detail_id(grdTrans.row).cost_detail = 0
                
                detail_id(grdTrans.row).trip_id = 0
                detail_id(grdTrans.row).detail_date = 0
                detail_id(grdTrans.row).supplier_type = 0
                detail_id(grdTrans.row).package_id = 0
                detail_id(grdTrans.row).contract_id = 0
                detail_id(grdTrans.row).supplier_id = 0
                detail_id(grdTrans.row).guest_config_id = 0
                detail_id(grdTrans.row).room_type_id = 0
                detail_id(grdTrans.row).code1 = 0
                
                detail_id(grdTrans.row).brand_id = 0
                detail_id(grdTrans.row).pckg_type = 0
                detail_id(grdTrans.row).tour_market_id = 0
                detail_id(grdTrans.row).tour_classification_id = 0
            End If
            detail_id(grdTrans.row).Description = Left(Trim(frmAPDetail.cmbDesc.Text), 50)
            detail_id(grdTrans.row).app_local = frmAPDetail.txtItem(4).Text
            detail_id(grdTrans.row).app_us = frmAPDetail.txtItem(5).Text
            detail_id(grdTrans.row).created_by = 1
            detail_id(grdTrans.row).ref_2 = Val(frmAPDetail.txtTour(0).Text)
            detail_id(grdTrans.row).ref_2_group = Val(frmAPDetail.txtTour(1).Text)
            loadDetails
        End If
        Unload frmAPDetail
        Set frmAPDetail = Nothing
       
        fraSum.Visible = True
        fraInfo.Visible = False
    Case 4:     'Tour Series
        gCHANGEITEM = False
        LoadVBForm frmAPTourDistrib
        frmAPTourDistrib.Caption = "Tour Distribution"
        frmAPTourDistrib.Show vbModal
        
        If gCHANGEITEM Then
            If Val(txtItem(7).Text) <= 0 And Val(frmAPTourDistrib.txtBal.Text) > 0 Then
                txtItem(7).Text = frmAPTourDistrib.txtBal.Text
            End If
            For i = 1 To frmAPTourDistrib.grdTour.Rows - 1
                If Val(frmAPTourDistrib.grdTour.TextMatrix(i, 7)) > 0 Then
                    ReDim Preserve detail_id(UBound(detail_id) + 1)
                    MaxLeg = MaxLeg + 1
                    detail_id(UBound(detail_id)).leg_number = MaxLeg
                    If txtItem(6).Tag = "D" Then
                        detail_id(UBound(detail_id)).debit_credit = "C"
                    Else
                        detail_id(UBound(detail_id)).debit_credit = "D"
                    End If
                    If InStr(frmAPTourDistrib.cmbAcct.Text, "-") > 0 Then
                        detail_id(UBound(detail_id)).account_number = Left(frmAPTourDistrib.cmbAcct.Text, InStr(frmAPTourDistrib.cmbAcct.Text, "-") - 1)
                    Else
                        detail_id(UBound(detail_id)).account_number = frmAPTourDistrib.cmbAcct.Text
                    End If
                    detail_id(UBound(detail_id)).ref_number = frmAPTourDistrib.grdTour.RowData(i)
                    detail_id(UBound(detail_id)).apply_to = "B"
                    detail_id(UBound(detail_id)).transaction_type = "P"
                                        
                    detail_id(UBound(detail_id)).trip_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 10))
                    detail_id(UBound(detail_id)).detail_date = frmAPTourDistrib.grdTour.TextMatrix(i, 11)
                    detail_id(UBound(detail_id)).supplier_type = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 12))
                    detail_id(UBound(detail_id)).package_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 13))
                    detail_id(UBound(detail_id)).contract_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 14))
                    detail_id(UBound(detail_id)).supplier_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 15))
                    detail_id(UBound(detail_id)).guest_config_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 16))
                    detail_id(UBound(detail_id)).room_type_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 17))
                    detail_id(UBound(detail_id)).code1 = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 18))
                    
                    detail_id(UBound(detail_id)).cost_detail = CInt(frmAPTourDistrib.cmbContractType.ItemData(frmAPTourDistrib.cmbContractType.ListIndex))
                    
                    detail_id(UBound(detail_id)).brand_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 19))
                    detail_id(UBound(detail_id)).pckg_type = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 20))
                    detail_id(UBound(detail_id)).tour_market_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 21))
                    detail_id(UBound(detail_id)).tour_classification_id = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 22))
                    If frmAPTourDistrib.chk.Value = vbChecked Then
                        detail_id(UBound(detail_id)).ref_2 = 0
                        detail_id(UBound(detail_id)).ref_2_group = 0
                    Else
                        detail_id(UBound(detail_id)).ref_2 = frmAPTourDistrib.cmbTour.ItemData(frmAPTourDistrib.cmbTour.ListIndex)
                        detail_id(UBound(detail_id)).ref_2_group = frmAPTourDistrib.cboDate.ItemData(frmAPTourDistrib.cboDate.ListIndex)
                    End If
                    detail_id(UBound(detail_id)).Description = Left(frmAPTourDistrib.grdTour.TextArray(i * frmAPTourDistrib.grdTour.Cols + 4), 50)
                    detail_id(UBound(detail_id)).app_local = Val(frmAPTourDistrib.grdTour.TextMatrix(i, 7))
                    detail_id(UBound(detail_id)).app_us = Format(Val(frmAPTourDistrib.grdTour.TextMatrix(i, 7)) / Val(txtItem(4).Text), "###0.00;-###0.00")
                    detail_id(UBound(detail_id)).created_by = 1
                End If
            Next i
            loadDetails
            trans_ref.cust_sup = "S"
            If trans_ref.cust_sup_id = 0 Then
                trans_ref.cust_sup_id = frmAPTourDistrib.cboSupp.ItemData(frmAPTourDistrib.cboSupp.ListIndex)
                'KC MOD90
                'txtSQL$ = "SELECT bil_address_1,bil_address_2,bil_address_3,  FROM supplier_billing_view WHERE supplier_id = " & trans_ref.cust_sup_id & ""
                txtSQL$ = "SELECT bil_address_1,bil_address_2,bil_address_3, bil_city + ', ' + state + ' ' + bil_zip as bil_address_4  FROM supplier_billing_view WHERE supplier_id = " & trans_ref.cust_sup_id & ""  'KC MOD90
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    trans_ref.address_1 = RECSET(0)("bil_address_1")
                    trans_ref.address_2 = RECSET(0)("bil_address_2")
                    trans_ref.address_3 = RECSET(0)("bil_address_3")
                    trans_ref.address_4 = RECSET(0)("bil_address_4")    'KC MOD90
                End If
                trans_ref.Name = frmAPTourDistrib.cboSupp.Text
                txtRef.Text = trans_ref.Name
            Else
                txtRef.Text = trans_ref.Name
            End If
            Unload frmAPTourDistrib
            Set frmAPTourDistrib = Nothing
        End If
        
    End Select
    
End Sub

Private Sub dtPick_Change(Index As Integer)
Dim num As String
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    If Index = 0 Then
        DTPick(1).Value = Format(DateAdd("M", 1, DTPick(0).Value), gDateFmt)
    ElseIf Index = 1 Then
        With cib
            .BoxCaption = "Pay By"
            .BoxPromptText = "Enter Number of Days to Pay Day:"
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", num, m
        End With
        If m <> vbCancel Then
            If Val(num) > 0 Then
                DTPick(1).Value = Format(DateAdd("d", num, DTPick(0).Value), gDateFmt)
            End If
        End If
    End If
End Sub

Private Sub dtPick_Click(Index As Integer)
Dim num As String
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    If Loading Then Exit Sub
    If Index = 0 Then
        DTPick(1).Value = Format(DateAdd("M", 1, DTPick(0).Value), gDateFmt)
    ElseIf Index = 1 Then
        With cib
            .BoxCaption = "Pay By"
            .BoxPromptText = "Enter Number of Days to Pay Day:"
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", num, m
        End With
        If m <> vbCancel Then
            If Val(num) > 0 Then
                DTPick(1).Value = Format(DateAdd("d", num, DTPick(0).Value), gDateFmt)
            End If
        End If
    End If
    Call calTotal
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, txtSQL2$, tmpstr$
Dim cmptot As Currency
Dim loctot As Currency
Dim sc_name As String
Dim sup_cust    As String
Dim scap As String
Dim smsg_0  As String
Dim smsg_1 As String
Dim jType As String
Dim boxResult As Variant
Dim bFlag As Boolean
Dim itemCount As Integer
Dim sTrans As String
Dim i As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0:     'New
        Call clear_screen

    Case 1:     'Open
        With cib
            .BoxCaption = "Open Transaction"
            .BoxPromptText = "Enter Transaction #:"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", tmpstr$, m
        End With
        If m <> vbCancel Then
            If Val(tmpstr$) > 0 Then
                fraSum.Visible = False
                fraInfo.Visible = True
                Me.tagData = Val(tmpstr$)
                loadTrans
                flemnu(6).enabled = False
                btnSel(6).enabled = False
            End If
        End If
    Case 2:     'find
        LoadVBForm frmFindTrans
        frmFindTrans.Tag = 2
        frmFindTrans.lbl.Tag = "P"
        frmFindTrans.Caption = "Find Accounts Payable " & frmFindTrans.Caption
        Call ChooseItem(frmFindTrans.cmbComp, cmbComp.ItemData(cmbComp.ListIndex))
        smsg_1 = ""
        smsg_0 = ""
        frmFindTrans.Show vbModal
        If Val(Me.tagData) > 0 Then
            loadTrans
            flemnu(6).enabled = False
            btnSel(6).enabled = False
            
            fraSum.Visible = False
            fraInfo.Visible = True
       End If
    Case 4:     'Delete
        If Val(Me.tagData) > 0 Then
            txtSQL$ = "SELECT open_item, status1, paid_amt FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("paid_amt") <> 0 Then  'Payments have been made on this transaction, it cannot be DELETED until the other transactions are removed
                    txtSQL$ = "SELECT DISTINCT transaction_number FROM transaction_detail WHERE ref_number = '" & Me.tagData & "' AND apply_to = 'T' and leg_number > 0"
                    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then 'iv
                        Do Until RECSET(1).EOF
                            sTrans = sTrans & RECSET(1)("transaction_number") & ", "
                            RECSET(1).MoveNext
                        Loop
                        sTrans = mId(sTrans, 1, Len(sTrans) - 2)
                        Call MsgBox("The following transaction(s)  [" & sTrans & "] have been applied as partial payments to the current transaction.  Please delete these transactions first.", vbOKOnly, GetAppTitle)
                        flemnu(6).enabled = False
                        btnSel(6).enabled = False
                        Exit Sub
                    End If
                Else
                    txtSQL$ = "SELECT transaction_number, batch_no FROM disbursement WHERE transaction_number = " & Me.tagData
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        Call MsgBox("This transaction has been Selected for Payment [Batch " & RECSET(0).fields(1).Value & "].  Please Remove this Transaction from the Batch before Deleting.", vbOKOnly, GetAppTitle)
                        flemnu(6).enabled = False
                        btnSel(6).enabled = False
                        Exit Sub
                    End If
                End If
                'check for month closed
                txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
                txtSQL$ = txtSQL$ & " company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND"
                txtSQL$ = txtSQL$ & " fiscal_year = '" & Year(DTPick(0).Value) & "' AND month = " & Month(DTPick(0).Value)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0)("month") = Month(DTPick(0).Value) Then
                        MsgBox "Month has been closed.  Transactions cannot be Saved.", vbOKOnly, GetAppTitle
                        Exit Sub
                    End If
                End If
            End If
            
            If MsgBox("Are you sure you want to DELETE this Transaction [No " & Me.tagData & "]? ", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            gDB.BeginTrans
            txtSQL$ = "SELECT ref_number, app_us, app_local, transaction_type FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND apply_to = 'B' AND leg_number > 0"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Do Until RECSET(0).EOF
                    If RECSET(0)("transaction_type") = "R" And IsNumeric(RECSET(0)("ref_number")) Then   'refund
                        txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & RECSET(0)("app_us") & "), totRecf = (totRecf + " & RECSET(0)("app_local") & "), totRef = (totRef - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    ElseIf RECSET(0)("transaction_type") = "P" And IsNumeric(RECSET(0)("ref_number")) Then  'cost
                        txtSQL$ = "UPDATE trip_header SET totpay = (totpay - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            'Remove transaction# from fit_trip_detail_supplier resources
            txtSQL$ = "SELECT ref_number FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND apply_to = 'B' AND leg_number > 0"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Do Until RECSET(0).EOF
                    txtSQL$ = "UPDATE fit_trip_detail_supplier SET transaction_number = 0, actual_cost = 0 WHERE trip_id = " & Int(RECSET(0)("ref_number")) & " AND transaction_number = " & Me.tagData
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            
            'Note - There is a DELETE trigger on this file.
            ' It deletes records from transaction_detail, disbursements
            txtSQL$ = "DELETE FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            gDB.CommitTrans
            Call clear_screen
        End If
    Case 6:     'save
        If Len(Trim(txtItem(7).Text)) <= 1 Then
            loctot = 0
        Else
            loctot = Trim(txtItem(7).Text)
        End If
        If Len(lblSum.Tag) <= 1 Then
            cmptot = 0
        Else
            cmptot = lblSum.Tag
        End If
        If Len(Trim(txtItem(7).Text)) <= 1 Or Len(lblSum.Tag) <= 1 Or (loctot <> cmptot) Then
            Call MsgBox("Your transaction cannot be completed until the components total equals the local amount.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If Len(trans_ref.Name) <= 0 Then
            Call MsgBox("Please Select a Reference before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If trans_ref.cust_sup = "C" Then
            sc_name = "customer"
        ElseIf trans_ref.cust_sup = "S" Then
            sc_name = "supplier"
        Else
            sc_name = "supplier"
        End If
      
        If DTPick(0).Value > DTPick(1).Value Then  'check if due_date is less then the transaction_date
            MsgBox "The Transaction Date cannot be greater then the Pay By date. Please check dates.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If Val(Me.tagData) > 0 Then
            gMODIFY = True
            txtSQL$ = "SELECT open_item, status1 FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("open_item") = False Then
                ElseIf RECSET(0)("status1") = 0 Then
                    Call MsgBox("This transaction is closed due to month end closing.  Changes are not allowed.", vbOKOnly, GetAppTitle)
                    flemnu(6).enabled = False
                    btnSel(6).enabled = False
                    Exit Sub
                Else
                    txtSQL$ = "SELECT transaction_number, batch_no FROM disbursement WHERE transaction_number = " & Me.tagData
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        Call MsgBox("This transaction has been Selected for Payment [Batch " & RECSET(0).fields(1).Value & "].  Changes are not allowed.", vbOKOnly, GetAppTitle)
                        flemnu(6).enabled = False
                        btnSel(6).enabled = False
                        Exit Sub
                    End If
                End If
            End If
        Else
            gMODIFY = False
            'check for month closed
            txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
            txtSQL$ = txtSQL$ & " company_code=" & cmbComp.ItemData(cmbComp.ListIndex) & " AND "
            txtSQL$ = txtSQL$ & "fiscal_year = '" & Year(DTPick(0).Value) & "'"
            txtSQL$ = txtSQL$ & " AND month = " & Month(DTPick(0).Value) & ""
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("month") = Month(DTPick(0).Value) Then
                    MsgBox "Month has been already closed. New transactions are not allowed", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            End If
            
            'Check for existing Invoice #(if cheque/invoice# has been entered)
            If Trim(txtItem(5).Text) <> "" Then
                txtSQL$ = "SELECT transaction_number, check_MCO "
                txtSQL$ = txtSQL$ & "FROM transaction_detail_view "
                txtSQL$ = txtSQL$ & "WHERE leg_number = 0 AND type = 'P' AND check_MCO = '" & FixQuote(Trim(txtItem(5).Text)) & "' AND app_local = " & Val(lblSum.Caption)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Trim(RECSET(0)("check_MCO")) = Trim(txtItem(5).Text) Then
                        If MsgBox("A Transaction (" & RECSET(0)("transaction_number") & "), with the same amount, exists for Invoice # " & RECSET(0)("check_mco") & ".  Are you sure that you want to continue?", vbYesNo, "Possible Duplicate Invoice") = vbNo Then
                            Exit Sub
                        End If
                    End If
                End If
            End If
        End If
        
        'Check if Debit Acct # is the same as Credit Acct#
        For i = 1 To UBound(detail_id)
            If InStr(txtItem(0).Text, "-") > 0 Then
                If Trim(detail_id(i).account_number) = Trim(Left(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1)) Then
                    If txtItem(6).Tag = "D" Then 'Debit
                        boxResult = MsgBox("You are Attempting to Debit Account #" & txtItem(0).Text & " and " & vbCrLf & "Credit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo, GetAppTitle)
                        If CInt(boxResult) = vbNo Then
                            Exit Sub
                        Else
                            Exit For
                        End If
                    Else
                        boxResult = MsgBox("You are Attempting to Credit Account #" & txtItem(0).Text & " and " & vbCrLf & "Debit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo, GetAppTitle)
                        If CInt(boxResult) = vbNo Then
                            Exit Sub
                        Else
                            Exit For
                        End If
                    End If
                End If
            End If
        Next i
        
        If cmbJType.ListIndex > -1 Then
            jType = Trim(Left(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
        Else
            jType = ""
        End If

        If gMODIFY Then
        
            ' Check if record has already been exported to Sage
            txtSQL$ = "SELECT * FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and isnull(Posted_To_Sage, '') <> ''"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    MsgBox ("Transaction (" & Me.tagData & ") has already been exported to Sage. You are not allowed to modify it?"), vbCritical
                    Exit Sub
            End If
        
            gDB.BeginTrans
            'Undo Old legs
            For i = 1 To UBound(orig_id)
                If orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "R" Then    'Refund on Booking, Subtract from Total Received
                    txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & orig_id(i).app_us & "), totRecf = (totRecf + " & orig_id(i).app_local & "), totRef = (totRef - " & orig_id(i).app_us & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
               
                If orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "P" Then
                    txtSQL$ = "UPDATE trip_header SET totpay = (totpay - " & orig_id(i).app_us & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next i
            
            'update current transaction
            txtSQL$ = "UPDATE transaction_file SET transaction_date = '" & Format(DTPick(0).Value, gDateFmt) & "',"
            txtSQL$ = txtSQL$ & " company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ","
            txtSQL$ = txtSQL$ & " journal_code = '" & Left(Trim(cmbJour.Text), InStr(cmbJour.Text, "-") - 1) & "',"
            txtSQL$ = txtSQL$ & " journal_type = '" & jType & "', supplier_customer = '" & trans_ref.cust_sup & "',"
            txtSQL$ = txtSQL$ & " " & sc_name & " = " & trans_ref.cust_sup_id & ", name = '" & FixQuote(trans_ref.Name) & "',"
            txtSQL$ = txtSQL$ & " currency_code = '" & Left(Trim(cmbCurr.Text), InStr(cmbCurr.Text, "-") - 1) & "', exchange = " & txtItem(4).Text & ","
            txtSQL$ = txtSQL$ & " check_mco = '" & FixQuote(txtItem(5).Text) & "', gross = CONVERT(Money, '" & lblSum.Caption & "'),"
            txtSQL$ = txtSQL$ & " net = CONVERT(Money, '" & lblSum.Caption & "'), debit_credit = '" & txtItem(6).Tag & "',"
            txtSQL$ = txtSQL$ & " description = '" & FixQuote(txtItem(1).Text) & "', due_date = '" & Format(DTPick(1).Value, gDateFmt) & "',"
            txtSQL$ = txtSQL$ & " address_1 = '" & FixQuote(trans_ref.address_1) & "', address_2 = '" & FixQuote(trans_ref.address_2) & "',"
            txtSQL$ = txtSQL$ & " address_3 = '" & FixQuote(trans_ref.address_3) & "', address_4 = '" & FixQuote(trans_ref.address_4) & "',"
            txtSQL$ = txtSQL$ & " note = '" & FixQuote(txtItem(3).Text) & "'"
            txtSQL$ = txtSQL$ & " WHERE transaction_number = " & Me.tagData
            
            txtSQL$ = txtSQL$ & ";UPDATE transaction_detail SET debit_credit = '" & txtItem(6).Tag & "', account_number = '" & Left(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1) & "', apply_to = 'T', ref_number = '', app_local = CONVERT(Money, '" & txtItem(7).Text & "'), app_us = CONVERT(Money, '" & txtItem(2).Text & "'), created_by = 2, description = '" & FixQuote(txtItem(1).Text) & "', Posted_To_Sage = '' WHERE transaction_number = " & Me.tagData & " AND leg_number = 0"
            
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "R" Then    'Refund on Booking, Subtract from Total Received
                    txtSQL$ = txtSQL$ & ";UPDATE trip_header SET totRec = (totRec - " & detail_id(i).app_us & "), totRecf = (totRecf - " & detail_id(i).app_local & "), totRef = (totRef + " & detail_id(i).app_us & ") WHERE trip_id = " & Int(detail_id(i).ref_number)
                End If
                
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "P" Then
                    txtSQL$ = txtSQL$ & ";UPDATE trip_header SET totpay = (totpay + " & detail_id(i).app_us & ") WHERE trip_id = " & Int(detail_id(i).ref_number)
                End If
                    
                If i = 1 Then
                    txtSQL$ = txtSQL$ & ";DELETE FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
                End If
                
                txtSQL$ = txtSQL$ & ";INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail,ref_2,ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES (" & Me.tagData & ", " & grdTrans.RowData(i) & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1, " & detail_id(i).cost_detail & "," & detail_id(i).ref_2 & ",'" & detail_id(i).ref_2_group & "'," & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
                
                'Update specific resource item in fit_trip_detail_supplier with the transaction number
                'Apply to transaction = Reservation
                'Effect on Reservation = Cost
                'Only new splits added to this transaction will be used to update reservations, because
                'we don't have the keys for fit_trip_detail_supplier to update the previous splits in the transaction
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "P" Then
                    If detail_id(i).trip_id > 0 Then
                        
                        'Determine number of items to divide cost by
                        txtSQL2$ = "SELECT count(*) as noCount FROM fit_trip_detail_supplier WHERE trip_id = " & detail_id(i).trip_id & " AND detail_date = CONVERT(datetime, '" & detail_id(i).detail_date & "') AND supplier_type = " & detail_id(i).supplier_type & " AND package_id = " & detail_id(i).package_id & " AND contract_id = " & detail_id(i).contract_id & " AND supplier_id = " & detail_id(i).supplier_id & " AND guest_config_id = " & detail_id(i).guest_config_id & " AND room_type_id = " & detail_id(i).room_type_id & " AND code1 = " & detail_id(i).code1
                        If ATTEMPT(0, QUERY, txtSQL2$, True) > 0 Then
                            itemCount = Val(RECSET(0)("noCount"))
                        Else
                            itemCount = 1
                        End If
                        
                        txtSQL$ = txtSQL$ & ";UPDATE fit_trip_detail_supplier SET transaction_number = " & Me.tagData & ", actual_cost = " & detail_id(i).app_us / itemCount & " WHERE trip_id = " & detail_id(i).trip_id & " AND detail_date = CONVERT(datetime, '" & detail_id(i).detail_date & "') AND supplier_type = " & detail_id(i).supplier_type & " AND package_id = " & detail_id(i).package_id & " AND contract_id = " & detail_id(i).contract_id & " AND supplier_id = " & detail_id(i).supplier_id & " AND guest_config_id = " & detail_id(i).guest_config_id & " AND room_type_id = " & detail_id(i).room_type_id & " AND code1 = " & detail_id(i).code1
                    End If
                End If
            Next i
            
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                MsgBox "Error With Transaction.  Please Try Again.", vbExclamation, GetAppTitle
                Me.tagData = 0
                Exit Sub
            End If
            gDB.CommitTrans
        Else
            Me.tagData = GetId("TRANSACTION")
            If Val(Me.tagData) <= 0 Then
                Me.tagData = 0
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            
            gDB.BeginTrans
            
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & sc_name & ", name, currency_code, exchange, check_mco, gross, net, debit_credit, description, open_item, status1, due_date, address_1, address_2, address_3, address_4, creator_id, paid_amt, note) VALUES "
            txtSQL$ = txtSQL$ & "(" & Me.tagData & ", '" & Format(DTPick(0).Value, gDateFmt) & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left(Trim(cmbJour.Text), InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & Left(FixQuote(trans_ref.Name), 49) & "', '" & Left(Trim(cmbCurr.Text), InStr(cmbCurr.Text, "-") - 1) & "', " & Trim(txtItem(4).Text) & ", '" & FixQuote(Trim(txtItem(5).Text)) & "', CONVERT(Money, '" & lblSum.Caption & "'), CONVERT(Money, '" & lblSum.Caption & "'), '" & txtItem(6).Tag & "', '" & FixQuote(Trim(txtItem(1).Text)) & "', 1, 1, '" & Format(DTPick(1).Value, gDateFmt) & "', '" & Left(FixQuote(trans_ref.address_1), 49) & "', '" & Left(FixQuote(trans_ref.address_2), 49) & "', '" & Left(FixQuote(trans_ref.address_3), 49) & "', '" & Left(FixQuote(trans_ref.address_4), 49) & "', '" & FixQuote(gUSRID) & "', 0, '" & FixQuote(txtItem(3).Text) & "')"
           
            'Note : Update of fit_trip table not required here
            ' ...this is the summary record within transaction_detail
            txtSQL$ = txtSQL$ & ";INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, app_local, app_us, created_by, description) VALUES (" & Me.tagData & ", 0, '" & txtItem(6).Tag & "', '" & Left(Trim(txtItem(0).Text), InStr(txtItem(0).Text, "-") - 1) & "', 'T', '', " & Val(txtItem(7).Text) & ", " & Val(txtItem(2).Text) & ", 2,'" & FixQuote(txtItem(1).Text) & "' )"
            
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "R" And IsNumeric(detail_id(i).ref_number) Then    'Record total pay
                    txtSQL$ = txtSQL$ & ";UPDATE trip_header SET totRec = (totRec - " & detail_id(i).app_us & "), totRecf = (totRecf - " & detail_id(i).app_local & "), totRef = (totRef + " & detail_id(i).app_us & ") WHERE trip_id = " & Int(detail_id(i).ref_number)
                End If
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "P" And IsNumeric(detail_id(i).ref_number) Then
                    txtSQL$ = txtSQL$ & ";UPDATE trip_header SET totpay = (totpay + " & detail_id(i).app_us & " ) WHERE trip_id = " & CLng(detail_id(i).ref_number)
                End If
                
                txtSQL$ = txtSQL$ & ";INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES (" & Me.tagData & ", " & i & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1, " & CInt(detail_id(i).cost_detail) & ", " & detail_id(i).ref_2 & ", '" & detail_id(i).ref_2_group & "', " & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
            
                'Prevention of duplicate payables
                'Update specific resource item in fit_trip_detail_supplier with the transaction number
                'Apply to transaction = Reservation
                'Effect on Reservation = Cost
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "P" Then
                    If detail_id(i).trip_id > 0 Then

                        'Determine number of items to divide cost by
                        txtSQL2$ = "SELECT count(*) as noCount FROM fit_trip_detail_supplier WHERE trip_id = " & detail_id(i).trip_id & " AND detail_date = CONVERT(datetime, '" & detail_id(i).detail_date & "') AND supplier_type = " & detail_id(i).supplier_type & " AND package_id = " & detail_id(i).package_id & " AND contract_id = " & detail_id(i).contract_id & " AND supplier_id = " & detail_id(i).supplier_id & " AND guest_config_id = " & detail_id(i).guest_config_id & " AND room_type_id = " & detail_id(i).room_type_id & " AND code1 = " & detail_id(i).code1
                        If ATTEMPT(0, QUERY, txtSQL2$, True) > 0 Then
                            itemCount = Val(RECSET(0)("noCount"))
                        Else
                            itemCount = 1
                        End If
                        
                        txtSQL$ = txtSQL$ & ";UPDATE fit_trip_detail_supplier SET transaction_number = " & Me.tagData & ", actual_cost = " & detail_id(i).app_us / itemCount & " WHERE trip_id = " & detail_id(i).trip_id & " AND detail_date = CONVERT(datetime, '" & detail_id(i).detail_date & "') AND supplier_type = " & detail_id(i).supplier_type & " AND package_id = " & detail_id(i).package_id & " AND contract_id = " & detail_id(i).contract_id & " AND supplier_id = " & detail_id(i).supplier_id & " AND guest_config_id = " & detail_id(i).guest_config_id & " AND room_type_id = " & detail_id(i).room_type_id & " AND code1 = " & detail_id(i).code1
                    End If
                End If
            Next i
            
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("ERROR with Transaction. Please Try Again.", vbOKOnly, GetAppTitle)
                Me.tagData = 0
                Exit Sub
            End If
            gDB.CommitTrans
        End If
        
        Call MsgBox("Transaction Recorded: # " & Me.tagData, vbOKOnly, GetAppTitle)
        
        If MsgBox("Would you like to create another transaction with the same information?", vbYesNo, GetAppTitle) = vbYes Then
            Call keep_screen    'keep the info for transaction file from recorded trans
        Else
            Call clear_screen
        End If
        
    Case 8:     'close
        Unload Me
        
    End Select
    
End Sub
Private Sub Form_Activate()
    Dim i As Integer
    
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(6).enabled = prvModify
    Me.cmdOpt(0).enabled = prvModify
    Me.cmdOpt(2).enabled = prvModify
    Me.cmdOpt(1).enabled = prvDelete
    Me.cmdAdjust.enabled = prvModify
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(6).enabled = prvModify
    Me.flemnu(4).enabled = prvDelete
    Me.compmnu(0).enabled = prvModify
    Me.compmnu(2).enabled = prvModify
    Me.compmnu(1).enabled = prvDelete
    Me.mnu(2).enabled = prvModify
    
    If Loading Then
        loadTrans
        calTotal
        Loading = False
    End If
    
    Me.mnu.item(3).enabled = True
    For i = 0 To Me.rptmnu.count - 1
        Me.rptmnu.item(i).enabled = True
    Next i
        
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Value = Format(DateAdd("d", 30, Now), gDateFmt)
    
    ReDim detail_id(0)
    
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If

    Me.tagData = 0
    MaxLeg = 0
    
    trans_ref.cust_sup = ""
    trans_ref.cust_sup_id = 0
    trans_ref.Name = ""
    trans_ref.address_1 = ""
    trans_ref.address_2 = ""
    trans_ref.address_3 = ""
    trans_ref.address_4 = ""
    
    grdTrans.Cols = 6
    grdTrans.ColWidth(0) = 0
    grdTrans.ColWidth(1) = 750
    grdTrans.ColWidth(2) = 750
    grdTrans.ColWidth(3) = 800
    grdTrans.ColWidth(4) = 3000
    grdTrans.ColWidth(5) = 2000
    btnSel(6).enabled = False
    flemnu(6).enabled = False
    fraSum.Visible = True
    fraInfo.Visible = False

    Call InitForm(Me)
    
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim txtSQL$
Dim Tmp&
Dim sc_name As String
Dim sup_cust As String
Dim i As Integer
Dim jType As String

    If Me.tagData <= 0 And UBound(detail_id) > 0 Then
    
        Tmp& = MsgBox("You are attempting to close without saving.  Would you like to save this data to a temporary file?", vbYesNoCancel, GetAppTitle)
        If Tmp& = vbCancel Then
            Cancel = True
            Exit Sub
        ElseIf Tmp& = vbYes Then
            If cmbJType.ListIndex > -1 Then
                jType = Trim(Left(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
            Else
                jType = ""
            End If
            gDB.BeginTrans
            txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'P'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            If trans_ref.cust_sup = "C" Then
                sc_name = "customer"
            ElseIf trans_ref.cust_sup = "S" Then
                sc_name = "supplier"
            Else
                sc_name = "supplier"
                sup_cust = ""
            End If
            
            txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, company_code, journal_code, journal_type, supplier_customer, " & sc_name & ", name, address_1, address_2, address_3, address_4, currency_code, exchange, check_mco, debit_credit, description, net, net_us, due_date) VALUES "
            txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', -1, 'P', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & FixQuote(trans_ref.Name) & "', '" & FixQuote(trans_ref.address_1) & "', '" & FixQuote(trans_ref.address_2) & "', '" & FixQuote(trans_ref.address_3) & "', '" & FixQuote(trans_ref.address_4) & "', '" & Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", '" & FixQuote(Trim(txtItem(5).Text)) & "', '" & txtItem(6).Tag & "', '" & FixQuote(txtItem(1).Text) & "', " & Val(txtItem(7).Text) & ", " & Val(txtItem(2).Text) & ", '" & Format(DTPick(1).Value, gDateFmt) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            For i = 1 To UBound(detail_id)
                'Prevention of duplicate payables
                txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, trip_id, detail_date, supplier_type, package_id, contract_id, supplier_id, guest_config_id, room_type_id, code1, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES "
                txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', " & detail_id(i).leg_number & ", 'P', '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1, " & CInt(detail_id(i).cost_detail) & ", " & detail_id(i).ref_2 & ", " & detail_id(i).ref_2_group & ", " & detail_id(i).trip_id & ", CONVERT(DateTime, '" & detail_id(i).detail_date & "'), " & detail_id(i).supplier_type & ", " & detail_id(i).package_id & ", " & detail_id(i).contract_id & ", " & detail_id(i).supplier_id & ", " & detail_id(i).guest_config_id & ", " & detail_id(i).room_type_id & ", " & detail_id(i).code1 & ", " & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
            gDB.CommitTrans
        End If
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Select Case Index
    Case 0: 'air tickets
        LoadVBForm frmAir
        frmAir.Show vbModal
    Case 2: 'customer refund
        LoadVBForm frmAPRefund
        frmAPRefund.Show vbModal
    Case 4: 'AP Processing for Refunds/Commissions
        frmAPRefComm.Show vbModal
    End Select
End Sub
Private Sub clear_screen()
    Dim txtSQL$
    
    'Create New Transaction clearing all information on the screen
    Me.tagData = 0
    Me.Caption = title
    MaxLeg = 0
    
    fraSum.Visible = True
    fraInfo.Visible = False
    txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'P'"
    Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
    
    ReDim detail_id(0)
    ReDim orig_id(0)
    
    cmbComp.enabled = True
    Call cmbComp_Click
    cmbCurr.enabled = True
    If gAPCurr = "" Then
        Call ChooseText_wDash(cmbCurr, gCurr)
    Else
        Call ChooseText_wDash(cmbCurr, gAPCurr)
    End If
    txtItem(4).enabled = True
    DTPick(0).enabled = True
    DTPick(1).enabled = True
    txtItem(1).Text = ""
    txtItem(2).Text = ""
    txtItem(3).Text = ""
    txtItem(5).Text = ""
    txtItem(7).Text = ""
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Value = Format(DateAdd("d", 30, Now), gDateFmt)
    txtRef.Text = ""
    trans_ref.Name = ""
    trans_ref.address_1 = ""    'Reset trans_ref values
    trans_ref.address_2 = ""
    trans_ref.address_3 = ""
    trans_ref.address_4 = ""
    trans_ref.cust_sup_id = 0
    trans_ref.cust_sup = "S"
    cmbJour.enabled = True
    cmbJType.enabled = True
    loadDetails
End Sub
Private Sub keep_screen()
    Dim txtSQL$
    
    'Create New Transaction but Keep existing transaction_file information on the screen
    Me.tagData = 0
    Me.Caption = title
    MaxLeg = 0

    fraSum.Visible = True
    fraInfo.Visible = False
    txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'P'"
    Call ATTEMPT(0, TRANSACTION, txtSQL$, False)

    ReDim detail_id(0)
    ReDim orig_id(0)
    cmbComp.enabled = True
    cmbCurr.enabled = True
    DTPick(0).enabled = True
    DTPick(1).enabled = True
    cmbJour.enabled = True
    cmbJType.enabled = True
    txtItem(1).enabled = True
    txtItem(2).enabled = True
    txtItem(3).enabled = True
    txtItem(4).enabled = True
    txtItem(5).enabled = True
    txtItem(7).enabled = True
    txtItem(2).Text = ""
    txtItem(3).Text = ""
    txtItem(5).Text = ""
    txtItem(7).Text = ""
    loadDetails
   
End Sub
Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String

frmTxt = ""
    
    Select Case Index
    Case 0:     'daily transaction journal
        LoadVBForm frmJourRpt
        frmJourRpt.Caption = "Accounts Payable Daily Transaction Journal"
        frmJourRpt.tagData = "P"
        frmJourRpt.Show vbModal
        
    Case 2:     'Open Items
        LoadVBForm frmOpenItem
        frmOpenItem.Caption = "Open Payables"
        frmOpenItem.Tag = "P"
        frmOpenItem.DTPick.Visible = False
        frmOpenItem.lbl(2).Visible = False
        frmOpenItem.chk.Visible = True
        frmOpenItem.lbl(3).Visible = False
        frmOpenItem.cmbCustMarket.Visible = False
        frmOpenItem.lbl(4).Visible = True
        frmOpenItem.cmbCur.Visible = True
        frmOpenItem.fra(2).Visible = False
        frmOpenItem.lbl(6).Visible = True
        frmOpenItem.dtDbtDate(0).Visible = True
        frmOpenItem.lbl(7).Visible = True
        frmOpenItem.dtDbtDate(1).Visible = True
        frmOpenItem.Show vbModal
    
    Case 3:     'Aged Analysis
        LoadVBForm frmOpenItem
        frmOpenItem.Caption = "Aged Payables"
        frmOpenItem.Tag = "P1"
        frmOpenItem.lbl(3).Visible = False
        frmOpenItem.cmbCustMarket.Visible = False
        frmOpenItem.lbl(4).Visible = False
        frmOpenItem.cmbCur.Visible = False
        frmOpenItem.chk.Visible = True
        frmOpenItem.chk.Value = vbChecked
        frmOpenItem.fra(2).Visible = False
        frmOpenItem.Show vbModal
    
    Case 4, 5:     'Detailed Supplier History
        LoadVBForm frmOpenItem
        If Index = 4 Then
            frmOpenItem.Tag = "P2"
            frmOpenItem.Caption = "Detailed Supplier History"
        Else
            frmOpenItem.Tag = "P3"
            frmOpenItem.Caption = "Summarised Supplier History"
        End If
        frmOpenItem.lbl(0).Visible = False
        frmOpenItem.lstJour.Visible = False
        frmOpenItem.lbl(5).Visible = False
        frmOpenItem.cmbJType.Visible = False
        frmOpenItem.lbl(3).Visible = False
        frmOpenItem.cmbCustMarket.Visible = False
        frmOpenItem.fra(0).Visible = False
        frmOpenItem.chk.Visible = False
        frmOpenItem.lbl(4).Visible = False
        frmOpenItem.cmbCur.Visible = False
        frmOpenItem.fra(2).Visible = False
        
        
        frmOpenItem.lbl(2).Visible = False
        frmOpenItem.DTPick.Visible = False
        frmOpenItem.lbl(6).Visible = True
        frmOpenItem.dtDbtDate(0).Visible = True
        frmOpenItem.lbl(7).Visible = True
        frmOpenItem.dtDbtDate(1).Visible = True
        
        
        frmOpenItem.Show vbModal
        
    Case 7: 'print existing transaction
        If Me.tagData > 0 Then
            frmTxt$ = "{transaction_file.transaction_number} = " & Me.tagData & ""
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Transaction # " & Me.tagData & ""
            rptName = gRPTDIR & "curr_trans.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
            Exit Sub
        End If
    Case 8: 'rooming list
        LoadVBForm frmRooming
'        frmRooming.lbl(0).Tag = "0"
        frmRooming.chk.Value = vbUnchecked
        frmRooming.chk.enabled = False
        frmRooming.Show vbModal
    End Select
    
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    
If Loading Then Exit Sub
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Not Loading Then
        Select Case Index
        Case 0, 2, 6, 8
            KeyAscii = 0
        End Select
    End If
End Sub


Private Sub txtItem_LostFocus(Index As Integer)

If Loading Then Exit Sub
    Select Case Index
    Case 4:
        If Not IsNumeric(txtItem(4).Text) And Len(Trim(txtItem(4).Text)) > 0 Then
            Call MsgBox("Value must be numeric.", vbOKOnly, GetAppTitle)
            txtItem(4).Text = ""
            txtItem(4).SetFocus
            Exit Sub
        End If
        calTotal
    Case 7:
        If Not IsNumeric(txtItem(7).Text) And Len(Trim(txtItem(7).Text)) > 0 Then
            Call MsgBox("Value must be numeric.", vbOKOnly, GetAppTitle)
            txtItem(7).Text = ""
            txtItem(7).SetFocus
            Exit Sub
        End If
        calTotal
    Case 10:
        If Not IsNumeric(txtItem(7).Text) And Len(Trim(txtItem(7).Text)) > 0 Then
            Call MsgBox("Value must be numeric.", vbOKOnly, GetAppTitle)
            txtItem(7).Text = ""
            txtItem(7).SetFocus
            Exit Sub
        End If
      
    End Select
        
End Sub


Private Sub calTotal()
Dim cur As Double
Dim Amt As Double

    If Len(Trim(txtItem(7).Text)) > 0 And Len(Trim(txtItem(4).Text)) > 0 Then
        Amt = Trim(txtItem(7).Text) 'Foreign Amount
        cur = Trim(txtItem(4).Text) 'Exchange Rate
        txtItem(7).Text = Format(txtItem(7).Text, "###0.00;-###0.00")
        
        If cur <= 0 Then
            txtItem(2).Text = Trim(txtItem(7).Text)
        Else
            txtItem(2).Text = Format(Amt / cur, "###0.00;-###0.00")
        End If
        
        If Val(lblSum.Tag) <> 0 And Val(lblSum.Tag) = Amt Then   'If foreign amt is equal to the sum of app_local then set the base amount equal to the sum of app_us
            txtItem(2).Text = Format(Val(lblSum.Caption), "###0.00;-###0.00")
        End If
        
        lblTotal.Caption = Format(txtItem(2).Text, "###0.00;-###0.00")
    Else
        txtItem(2).Text = "0.00"
        lblTotal.Caption = "0.00"
    End If
    
    If Len(txtItem(2).Text) > 0 And Len(lblSum.Caption) > 0 Then
        lblRemain.Caption = Format(Val(txtItem(2).Text) - Val(lblSum.Caption), "###0.00;-###0.00")
    Else
        lblRemain.Caption = "0.00"
    End If
    
    If Val(txtItem(2).Text) = Val(lblSum.Caption) And UBound(detail_id) > 0 Then
        If prvModify Then
            flemnu(6).enabled = True
            btnSel(6).enabled = True
        End If
    Else
        flemnu(6).enabled = False
        btnSel(6).enabled = False
    End If
    
End Sub


Private Sub loadDetails()
Dim app_local As Currency
Dim app_us As Currency
Dim rcds&
Dim sTour As String
Dim i As Integer

    app_local = 0
    app_us = 0
    
    Call CLEARGrid(grdTrans, "Acct #" & vbTab & "Ref" & vbTab & "Amount" & vbTab & "Description" & vbTab & "Tour Series Info")
    
    If UBound(detail_id) > 0 Then
        cmbComp.enabled = False
        cmbCurr.enabled = False
        txtItem(4).enabled = False
        cmbJour.enabled = False
        cmbJType.enabled = False
        
        Call CLEARGrid(grdTrans, "Acct #" & vbTab & "Ref" & vbTab & "Amount" & vbTab & "Description" & vbTab & "Tour Series Info")

        app_local = 0
        app_us = 0
        
        'load grid, the first value is an ID and entered into the grid array
        grdTrans.Rows = UBound(detail_id) + 1
        grdTrans.row = 0
        grdTrans.col = 0
        For i = 1 To UBound(detail_id)
            grdTrans.RowData(i) = detail_id(i).leg_number
            grdTrans.TextMatrix(i, 1) = detail_id(i).account_number
            grdTrans.TextMatrix(i, 2) = detail_id(i).apply_to & "-" & detail_id(i).ref_number
            grdTrans.TextMatrix(i, 3) = Format(detail_id(i).app_local, "###0.00;-###0.00")
            grdTrans.TextMatrix(i, 4) = detail_id(i).Description
            If detail_id(i).ref_2 > 0 Then
                sTour = "TS - " & detail_id(i).ref_2
                sTour = sTour & " - " & detail_id(i).ref_2_group
                grdTrans.TextMatrix(i, 5) = sTour
            End If
            
            app_local = app_local + detail_id(i).app_local
            app_us = app_us + detail_id(i).app_us
        Next i
        grdTrans.row = 1
    Else
        cmbComp.enabled = True
        cmbCurr.enabled = True
        txtItem(4).enabled = True
        cmbJour.enabled = True
        cmbJType.enabled = True
    End If
    
    If app_local <> 0 Then
        lblSum.Caption = Format(app_us, "###0.00;-###0.00")
        lblSum.Tag = Format(app_local, "###0.00;-###0.00")
    Else
        lblSum.Caption = "0.00"
        lblSum.Tag = "0.00"
    End If
    calTotal
    
End Sub
Private Sub txtRef_GotFocus()
    If Not Loading Then
        txtRef.SelStart = 0
        txtRef.SelLength = Len(txtRef)
    End If
End Sub
