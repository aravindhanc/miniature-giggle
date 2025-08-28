VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDBMainRes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reservation Mass Changes"
   ClientHeight    =   5415
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7920
   Icon            =   "frmDBMainRes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5415
   ScaleWidth      =   7920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   3
      Left            =   240
      TabIndex        =   45
      Tag             =   "Step 3 - Enter Details for the New Item"
      Top             =   0
      Width           =   7575
      Begin VB.Frame FraNorec 
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   4935
         Left            =   0
         TabIndex        =   48
         Top             =   0
         Width           =   7575
         Begin VB.TextBox txtVouch 
            Height          =   495
            Left            =   1680
            TabIndex        =   32
            Top             =   3120
            Width           =   5895
         End
         Begin VB.Frame Frame4 
            Caption         =   "Inventory"
            Height          =   1335
            Left            =   240
            TabIndex        =   47
            Top             =   3600
            Width           =   3015
            Begin VB.OptionButton optallot 
               Caption         =   "On Request"
               Height          =   195
               Index           =   3
               Left            =   120
               TabIndex        =   74
               Top             =   960
               Width           =   1215
            End
            Begin VB.OptionButton optallot 
               Caption         =   "No Change"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   33
               Top             =   240
               Value           =   -1  'True
               Width           =   1335
            End
            Begin VB.OptionButton optallot 
               Caption         =   "Free Sale"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   34
               Top             =   440
               Width           =   975
            End
            Begin VB.OptionButton optallot 
               Caption         =   "Allotment"
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   35
               Top             =   700
               Width           =   975
            End
            Begin VB.TextBox txtallot 
               Height          =   315
               Left            =   1080
               TabIndex        =   36
               Top             =   600
               Width           =   1815
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Invoice"
            Height          =   1335
            Left            =   5520
            TabIndex        =   68
            Top             =   3600
            Width           =   2055
            Begin VB.OptionButton optInvoice 
               Caption         =   "Do Not Print Invoice"
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   71
               Top             =   960
               Width           =   1815
            End
            Begin VB.OptionButton optInvoice 
               Caption         =   "Print Invoice"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   70
               Top             =   660
               Width           =   1335
            End
            Begin VB.OptionButton optInvoice 
               Caption         =   "No Change"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   69
               Top             =   360
               Value           =   -1  'True
               Width           =   1215
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Voucher"
            Height          =   1335
            Left            =   3360
            TabIndex        =   67
            Top             =   3600
            Width           =   2055
            Begin VB.OptionButton optVoucher 
               Caption         =   "Do Not Print Voucher"
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   75
               Top             =   960
               Width           =   1815
            End
            Begin VB.OptionButton optVoucher 
               Caption         =   "Print Voucher"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   73
               Top             =   600
               Width           =   1815
            End
            Begin VB.OptionButton optVoucher 
               Caption         =   "No Change"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   72
               Top             =   240
               Value           =   -1  'True
               Width           =   1335
            End
         End
         Begin VB.Frame Frame3 
            Height          =   2295
            Left            =   240
            TabIndex        =   20
            Top             =   120
            Width           =   7335
            Begin VB.CommandButton btnopt 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   4080
               TabIndex        =   23
               Top             =   630
               Width           =   315
            End
            Begin VB.CommandButton btnopt 
               Caption         =   "..."
               Height          =   315
               Index           =   4
               Left            =   4080
               TabIndex        =   25
               Top             =   1020
               Width           =   315
            End
            Begin VB.ComboBox cmbCat2New 
               Height          =   315
               ItemData        =   "frmDBMainRes.frx":000C
               Left            =   960
               List            =   "frmDBMainRes.frx":0013
               Style           =   2  'Dropdown List
               TabIndex        =   27
               Top             =   1800
               Width           =   3135
            End
            Begin VB.ComboBox cmbCat1New 
               Height          =   315
               ItemData        =   "frmDBMainRes.frx":001F
               Left            =   960
               List            =   "frmDBMainRes.frx":0026
               Style           =   2  'Dropdown List
               TabIndex        =   26
               Top             =   1440
               Width           =   3135
            End
            Begin VB.TextBox txtSecnds 
               Height          =   315
               Left            =   6360
               TabIndex        =   30
               Text            =   "00"
               Top             =   1800
               Width           =   375
            End
            Begin VB.TextBox txtMint 
               Height          =   315
               Left            =   5880
               TabIndex        =   29
               Text            =   "00"
               Top             =   1800
               Width           =   375
            End
            Begin VB.TextBox txtHour 
               Height          =   315
               Left            =   5400
               TabIndex        =   28
               Text            =   "00"
               Top             =   1800
               Width           =   375
            End
            Begin VB.TextBox txtSupNew 
               Height          =   315
               Left            =   960
               TabIndex        =   24
               Top             =   1020
               Width           =   3135
            End
            Begin VB.TextBox txtCntNew 
               Height          =   315
               Left            =   960
               TabIndex        =   22
               Top             =   630
               Width           =   3135
            End
            Begin VB.ComboBox cmbSrvcNew 
               Height          =   315
               Left            =   960
               Style           =   2  'Dropdown List
               TabIndex        =   21
               Top             =   240
               Width           =   3135
            End
            Begin VB.Label lblmint 
               Alignment       =   2  'Center
               Caption         =   ":"
               Height          =   255
               Left            =   6240
               TabIndex        =   66
               Top             =   1800
               Width           =   135
            End
            Begin VB.Label lblhr 
               Alignment       =   2  'Center
               Caption         =   ":"
               Height          =   255
               Left            =   5760
               TabIndex        =   65
               Top             =   1800
               Width           =   135
            End
            Begin VB.Label Label15 
               Caption         =   "Time:"
               Height          =   255
               Left            =   4920
               TabIndex        =   64
               Top             =   1800
               Width           =   495
            End
            Begin VB.Label Label14 
               Caption         =   "Category2:"
               Height          =   255
               Left            =   120
               TabIndex        =   63
               Top             =   1800
               Width           =   855
            End
            Begin VB.Label Label13 
               Caption         =   "Category1:"
               Height          =   255
               Left            =   120
               TabIndex        =   62
               Top             =   1440
               Width           =   735
            End
            Begin VB.Label Label12 
               Caption         =   "Supplier:"
               Height          =   255
               Left            =   120
               TabIndex        =   61
               Top             =   960
               Width           =   615
            End
            Begin VB.Label Label11 
               Caption         =   "Contract:"
               Height          =   255
               Left            =   120
               TabIndex        =   60
               Top             =   600
               Width           =   735
            End
            Begin VB.Label Label10 
               Caption         =   "Service:"
               Height          =   255
               Left            =   120
               TabIndex        =   59
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.TextBox txtnewInvoice 
            Height          =   495
            Left            =   1680
            TabIndex        =   31
            Top             =   2520
            Width           =   5895
         End
         Begin VB.Label Label17 
            Caption         =   "Voucher Comments:"
            Height          =   495
            Left            =   240
            TabIndex        =   58
            Top             =   3120
            Width           =   1455
         End
         Begin VB.Label Label16 
            Caption         =   "Invoice Comments:"
            Height          =   255
            Left            =   240
            TabIndex        =   57
            Top             =   2520
            Width           =   1455
         End
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   1
      Left            =   120
      TabIndex        =   42
      Tag             =   "Step 1 - Select Item(s) to Replace"
      Top             =   0
      Width           =   7695
      Begin VB.CommandButton btnopt 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   3960
         TabIndex        =   9
         Top             =   3720
         Width           =   255
      End
      Begin VB.Frame Frame2 
         Caption         =   "Date Range:"
         Height          =   1455
         Left            =   4560
         TabIndex        =   12
         Top             =   2880
         Width           =   2895
         Begin MSComCtl2.DTPicker dtpPackTo 
            Height          =   315
            Left            =   840
            TabIndex        =   14
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   60751875
            CurrentDate     =   37284
         End
         Begin MSComCtl2.DTPicker dtpPackFrom 
            Height          =   315
            Left            =   840
            TabIndex        =   13
            Top             =   360
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "d MMM yyyy"
            Format          =   60751875
            CurrentDate     =   37284
         End
         Begin VB.Label Label9 
            Caption         =   "To:"
            Height          =   255
            Left            =   480
            TabIndex        =   56
            Top             =   840
            Width           =   375
         End
         Begin VB.Label Label8 
            Caption         =   "From:"
            Height          =   255
            Left            =   360
            TabIndex        =   55
            Top             =   360
            Width           =   495
         End
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   3960
         TabIndex        =   7
         Top             =   3300
         Width           =   255
      End
      Begin VB.ComboBox cmbCat1 
         Height          =   315
         ItemData        =   "frmDBMainRes.frx":0032
         Left            =   1080
         List            =   "frmDBMainRes.frx":0034
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   4140
         Width           =   2895
      End
      Begin VB.ComboBox cmbCat2 
         Height          =   315
         ItemData        =   "frmDBMainRes.frx":0036
         Left            =   1080
         List            =   "frmDBMainRes.frx":003D
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   4560
         Width           =   2895
      End
      Begin VB.ComboBox cmbSupplier 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   3720
         Width           =   2895
      End
      Begin VB.ComboBox cmbContract 
         Height          =   315
         ItemData        =   "frmDBMainRes.frx":0048
         Left            =   1080
         List            =   "frmDBMainRes.frx":004F
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   3300
         Width           =   2895
      End
      Begin VB.ComboBox cmbService 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   2880
         Width           =   2895
      End
      Begin VB.Frame Frame1 
         Caption         =   "Packages:"
         Height          =   2655
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   7335
         Begin MSFlexGridLib.MSFlexGrid grdPack 
            Height          =   1695
            Left            =   120
            TabIndex        =   4
            Top             =   840
            Width           =   7095
            _ExtentX        =   12515
            _ExtentY        =   2990
            _Version        =   393216
            Cols            =   5
            BackColorBkg    =   12632256
            WordWrap        =   -1  'True
            AllowBigSelection=   0   'False
            SelectionMode   =   1
            AllowUserResizing=   3
         End
         Begin VB.CommandButton cmdPackFind 
            Caption         =   "Search"
            Height          =   285
            Left            =   3720
            TabIndex        =   3
            Top             =   480
            Width           =   1095
         End
         Begin VB.TextBox txtpackdes 
            Height          =   285
            Left            =   120
            TabIndex        =   2
            Top             =   480
            Width           =   3495
         End
         Begin VB.Label Label1 
            BackColor       =   &H8000000B&
            Caption         =   "Enter a Package # or Description:"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   240
            Width           =   2775
         End
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Category 2:"
         Height          =   255
         Left            =   120
         TabIndex        =   54
         Top             =   4560
         Width           =   855
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Category 1:"
         Height          =   255
         Left            =   120
         TabIndex        =   53
         Top             =   4200
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Supplier:"
         Height          =   255
         Left            =   360
         TabIndex        =   52
         Top             =   3720
         Width           =   615
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract:"
         Height          =   255
         Left            =   240
         TabIndex        =   51
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Service:"
         Height          =   255
         Left            =   360
         TabIndex        =   50
         Top             =   2880
         Width           =   615
      End
   End
   Begin VB.Frame FraPrdcts 
      Height          =   4815
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Tag             =   "Reservation Mass Changes"
      Top             =   120
      Width           =   7695
      Begin VB.Label lbl 
         Caption         =   "This wizard will take you though the steps of maintaining  your Database."
         Height          =   255
         Index           =   4
         Left            =   1080
         TabIndex        =   44
         Top             =   2280
         Width           =   5295
      End
      Begin VB.Label Label2 
         Caption         =   "Welcome to the Database Maintenance Wizard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   43
         Top             =   1440
         Width           =   5295
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   4
      Left            =   0
      TabIndex        =   46
      Tag             =   "Step 4 - Confirm Changes"
      Top             =   0
      Width           =   7815
      Begin VB.Frame Frame5 
         Caption         =   "Update Statement:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4455
         Left            =   240
         TabIndex        =   18
         Top             =   240
         Width           =   7335
         Begin VB.TextBox txtUpdate 
            BackColor       =   &H80000004&
            ForeColor       =   &H00C00000&
            Height          =   3855
            Left            =   240
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   19
            Top             =   360
            Width           =   6855
         End
      End
   End
   Begin VB.Frame FraPrdcts 
      Height          =   4815
      Index           =   2
      Left            =   240
      TabIndex        =   15
      Tag             =   "Step 2 - Select Reservation(s) to Replace"
      Top             =   120
      Width           =   7575
      Begin VB.CheckBox cmdchk1 
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   5640
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   240
         Width           =   1695
      End
      Begin MSComctlLib.ListView lstVUpdate 
         Height          =   3855
         Left            =   120
         TabIndex        =   17
         Top             =   480
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   6800
         View            =   3
         LabelEdit       =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   1
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Object.Width           =   88
         EndProperty
      End
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "&Finish"
      Height          =   315
      Index           =   4
      Left            =   6720
      MaskColor       =   &H00000000&
      TabIndex        =   41
      Tag             =   "104"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "&Next >"
      Height          =   315
      Index           =   3
      Left            =   5040
      MaskColor       =   &H00000000&
      TabIndex        =   40
      Tag             =   "103"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "< &Back"
      Height          =   315
      Index           =   2
      Left            =   3960
      MaskColor       =   &H00000000&
      TabIndex        =   39
      Tag             =   "102"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   315
      Index           =   1
      Left            =   2280
      MaskColor       =   &H00000000&
      TabIndex        =   38
      Tag             =   "101"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "Help"
      Height          =   315
      Index           =   0
      Left            =   480
      MaskColor       =   &H00000000&
      TabIndex        =   37
      Tag             =   "100"
      Top             =   5040
      Width           =   1092
   End
End
Attribute VB_Name = "frmDBMainRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const Title As String = "Reservation Mass Changes"
Dim FraArry()
Dim boolSupStat As Boolean
Dim Loading As Integer
Dim NextClick As Integer
Dim FraArray() As Integer
Dim AllotQty As Long
Dim mynode As Node
Dim whereQry As String
Dim WhereQry1 As String  'Holding Where Condition For the Record Selection
Dim RoomType As String
Dim code1 As String
Dim invoice As String
Dim Vouch As String 'Holding Fit_Trip_Detail_Supplier Category1,Category2,Invoice,Voucher Values
Dim DetTime, FitPackID, FitCntID, FitRoomID, UpdSetQry, FitCode1 As String 'Variables Holding Fit_Trip_Detail_Supplier_VIEW
Dim DetTime1 As String
Dim FitPackID1 As String
Dim FitCntID1 As String
Dim FitRoomID1 As String
Dim FitCode11 As String 'Variables Holding Fit_Trip_Detail_Supplier Data
Dim cmbStat As Boolean
Dim Chk As Boolean
Dim CommStr As String
Dim Packstr As String
Dim txtSQL As String 'Holding Fit_trip_supplier Comments,Package Values

'************************************************************************************
'This SubRoutine Loads Category1,Category2 Combo Boxes When There Exists  Contract
' From Lookup Table + Contract_Detail
'************************************************************************************
Private Sub LoadCat1cat2Contract(ByVal suptype As Integer, ByRef cmbCatOne As ComboBox, ByRef cmbCatTwo As ComboBox, ByVal txtcntnewtag As Long)
Dim txtSQL$
'Dim txtcntnewtag As Long

    txtSQL = ""
   '---------------------------Room type------------------------------------
    Select Case suptype
    Case 1:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='HOTEL CATEGORY' AND lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 2:
         txtSQL = ""
         'cmbCatOne.AddItem ""
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='TRANSFER CATEGORY' AND lookup.id>0 order by lookup.description " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 3:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='GUIDE CATEGORY' AND lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 4:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='BUS CATEGORY' AND lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 11, 5: '5
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='MISC CATEGORY' AND lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 8:
        txtSQL = ""
        cmbCatOne.AddItem ""
        ' txtsql = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtCntNewTag) & " AND lookup.type='FIT PRICE CATEGORY' AND lookup.id>0 "'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 10:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.room_type_id=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='CRUISE CATEGORY' AND lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
          Do Until RECSET(1).EOF
              cmbCatOne.AddItem RECSET(1)("description")
              cmbCatOne.ItemData(cmbCatOne.NewIndex) = RECSET(1)("id")
          RECSET(1).MoveNext
          Loop
        Else
           Call LoadCat1Cat2(suptype, cmbCatOne, cmbCatTwo)
        End If
    End If
    '------------------Code1---------------------------------------------------------
    txtSQL = ""
    Select Case suptype
    Case 1, 10:
       'cmbCat2.AddItem "[All]"
       txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.code1=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='BOARD ARRANGEMENT' and lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 8, 11, 5, 2, 4: '4,5
       'cmbCat2.AddItem "[All]"
       txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM contract_detail INNER JOIN lookup ON contract_detail.code1=lookup.id where  contract_detail.contract_id=" & Val(txtcntnewtag) & " AND lookup.type='FIT PRICE CATEGORY' and lookup.id>0 " 'AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 3:
        txtSQL = ""
        cmbCatTwo.clear
        cmbCatTwo.AddItem ""
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
          Do Until RECSET(1).EOF
              cmbCatTwo.AddItem RECSET(1)("description")
              cmbCatTwo.ItemData(cmbCatTwo.NewIndex) = RECSET(1)("id")
          RECSET(1).MoveNext
          Loop
        End If
    End If
    cmbCatOne.ListIndex = cmbCatOne.NewIndex
    cmbCatTwo.ListIndex = cmbCatTwo.NewIndex
    
End Sub

Private Sub btnopt_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim StrService As Integer
Dim pckg_name As String
    
    If Index = 0 Or Index = 1 Then
        StrService = Len(cmbService.Text)
    Else
        StrService = Len(cmbSrvcNew.Text)
    End If
 
    If StrService > 0 Then
        Select Case Index
        Case 0, 2:    'Find Supplier Contract
            LoadVBForm frmAddLay2
            gCHANGEITEM = False
            If Index = 0 Then
                Call ChooseItem(frmAddLay2.cmbType, cmbService.ItemData(cmbService.ListIndex))
            ElseIf Index = 2 Then
                Call ChooseItem(frmAddLay2.cmbType, cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex))
            End If
            frmAddLay2.Show vbModal
            If gCHANGEITEM Then
                txtSQL = "SELECT supplier_code FROM contract WHERE contract_id = " & frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.Row)
                If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                    If Index = 0 Then
                        Call ChooseItem(cmbService, RECSET(0)("supplier_code"))
                    End If
                    Call ChooseItem(cmbSrvcNew, RECSET(0)("supplier_code"))
                End If
                
                If Index = 0 Then  'Old Values Combo
                    btnopt(0).Tag = frmAddLay2.grdCnt.RowData(frmAddLay2.grdCnt.Row)
                    cmbContract.AddItem "# " & frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 1) & " - " & frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 2)
                    cmbContract.ItemData(cmbContract.NewIndex) = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 1)
                    cmbContract.ListIndex = cmbContract.NewIndex
                    cmbSupplier.AddItem Trim$(frmAddLay2.lstSup.List(frmAddLay2.lstSup.ListIndex))
                    cmbSupplier.ItemData(cmbSupplier.NewIndex) = frmAddLay2.lstSup.ItemData(frmAddLay2.lstSup.ListIndex)
                    cmbSupplier.ListIndex = cmbSupplier.NewIndex
                ElseIf Index = 2 Then 'New Values Combo
                    txtCntNew.Text = "# " & frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 1) & " - " & Trim$(frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 2))
                    txtCntNew.Tag = frmAddLay2.grdCnt.TextMatrix(frmAddLay2.grdCnt.Row, 1)
                    txtSupNew.Text = "# " & frmAddLay2.lstSup.ItemData(frmAddLay2.lstSup.ListIndex) & " - " & Trim$(frmAddLay2.lstSup.List(frmAddLay2.lstSup.ListIndex))
                    txtSupNew.Tag = frmAddLay2.lstSup.ItemData(frmAddLay2.lstSup.ListIndex)
                    If Len(txtCntNew.Text) > 0 Then
                        cmbCat1New.clear
                        cmbCat2New.clear
                        Call LoadCat1cat2Contract(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex), cmbCat1New, cmbCat2New, Val(txtCntNew.Tag))
                    Else
                        cmbCat1New.clear
                        cmbCat2New.clear
                        Call LoadCat1Cat2(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex), cmbCat1New, cmbCat2New)
                    End If
                End If
                Unload frmAddLay2
            End If
            
        Case 1, 4:    'Supplier
            LoadVBForm frmFindRefSel
            frmFindRefSel.optRef(0).enabled = False
            frmFindRefSel.optRef(1).Value = True
            gCHANGEITEM = False
            frmFindRefSel.Show vbModal
            If gCHANGE Then
                If Index = 1 Then 'Old values Combo
                    cmbSupplier.AddItem "# " & frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row) & " - " & frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.Row * frmFindRefSel.grdRef.Cols + 1)
                    cmbSupplier.ItemData(cmbSupplier.NewIndex) = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
                    cmbSupplier.ListIndex = cmbSupplier.NewIndex
                ElseIf Index = 4 Then 'New Values Combo
                    txtSupNew.Text = "# " & frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row) & " - " & frmFindRefSel.grdRef.TextArray(frmFindRefSel.grdRef.Row * frmFindRefSel.grdRef.Cols + 1)
                    txtSupNew.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.Row)
                End If
                Unload frmFindRefSel
           End If
        End Select
    End If

End Sub

Private Sub cmbContract_Click()
Dim txtSQL$
    
    If cmbContract.ListIndex <= 0 Then Exit Sub
    
    txtSQL = "SELECT DISTINCT package_detail_supplier.Supplier_id,supplier.name FROM package_detail_supplier INNER JOIN supplier ON package_detail_supplier.supplier_id=supplier.supplier_id where package_detail_supplier.contract_id=" & Val(cmbContract.ItemData(cmbContract.ListIndex)) & " AND package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row))
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            Call ChooseItem(cmbSupplier, RECSET(0)("supplier_id"))
        RECSET(0).MoveNext
        Loop
    End If
    
End Sub

Private Sub cmbService_Click()
Dim txtSQL$

    boolSupStat = False
    cmbContract.clear
    cmbSupplier.clear
    cmbCat1.clear
    cmbCat2.clear
    cmbContract.AddItem "[None]"
    'cmbContract.ListIndex = 0
    '--------IF a Package is Selected LoadVBForm Contract,Supplier Combo Boxes with Items Present in package_detail_Supplier
    If Len(txtpackdes.Text) > 0 Then
        txtSQL = "SELECT DISTINCT package_detail_supplier.contract_id,contract.description FROM package_detail_supplier INNER JOIN contract ON package_detail_supplier.contract_id=contract.contract_id where package_detail_supplier.supplier_type=" & Val(cmbService.ItemData(cmbService.ListIndex)) & " AND package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row))
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbContract.AddItem RECSET(0)("description")
                cmbContract.ItemData(cmbContract.NewIndex) = RECSET(0)("contract_id")
                RECSET(0).MoveNext
            Loop
        cmbContract.ListIndex = 0
        Else
         cmbContract.ListIndex = 0
        End If
        txtSQL = "SELECT DISTINCT package_detail_supplier.Supplier_id,supplier.name FROM package_detail_supplier INNER JOIN supplier ON package_detail_supplier.supplier_id=supplier.supplier_id where package_detail_supplier.supplier_type=" & Val(cmbService.ItemData(cmbService.ListIndex)) & " AND package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row))
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(0).EOF
                cmbSupplier.AddItem RECSET(0)("name")
                cmbSupplier.ItemData(cmbSupplier.NewIndex) = RECSET(0)("supplier_id")
                RECSET(0).MoveNext
            Loop
        boolSupStat = True
        End If
        If cmbContract.ListCount > 0 Then
            cmbContract_Click
        Else
            cmbSupplier.ListIndex = 0
        End If
    Else
        cmbContract.ListIndex = 0
    End If
    
    If Len(txtpackdes.Text) <= 0 Then 'If Package is not Selected
        cmbCat2.clear
        cmbCat1.clear
        cmbCat2.AddItem "[All]"
        Call LoadCat1Cat2(cmbService.ItemData(cmbService.ListIndex), cmbCat1, cmbCat2)
        
    End If
    Call ChooseItem(cmbSrvcNew, cmbService.ItemData(cmbService.ListIndex))

End Sub

Private Sub cmbSrvcNew_Click()
Dim txtSQL$

    txtSQL = ""
    cmbCat1New.clear
    cmbCat2New.clear

    If Len(cmbSrvcNew.Text) > 0 Then
        Call LoadCat1Cat2(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex), cmbCat1New, cmbCat2New)
    End If
    If cmbCat1New.ListCount > 0 Then cmbCat1New.ListIndex = 0
    If cmbCat2New.ListCount > 0 Then cmbCat2New.ListIndex = 0
    
End Sub

Private Sub cmbSupplier_Click()
Dim txtSQL$

    If cmbService.ListIndex < 0 Then Exit Sub
    
    If Len(txtpackdes.Text) <= 0 And Len(cmbContract.Text) <= 0 Then
        cmbCat2.clear
        cmbCat1.clear
        cmbCat2.AddItem "[All]"
        Call LoadCat1Cat2(cmbService.ItemData(cmbService.ListIndex), cmbCat1, cmbCat2)
    End If
   ' If cmbContract.ListCount > 0 Then
    If Val(cmbContract.ItemData(cmbContract.ListIndex)) > 0 Then
        cmbCat2.clear
        cmbCat1.clear
        cmbCat2.AddItem "[All]"
        Call LoadCat1cat2Contract(cmbService.ItemData(cmbService.ListIndex), cmbCat1, cmbCat2, cmbContract.ItemData(cmbContract.ListIndex))
    Else
        cmbCat2.clear
        cmbCat1.clear
        cmbCat2.AddItem "[All]"
        Call LoadCat1Cat2(cmbService.ItemData(cmbService.ListIndex), cmbCat1, cmbCat2)
    End If
    If Len(txtpackdes.Text) > 0 And cmbService.ListIndex > 0 Then
'        cmbCat2.Clear
'        cmbCat1.Clear
'        cmbCat2.AddItem "[All]"
        Call LoadCat1Cat2Packg(cmbService.ItemData(cmbService.ListIndex), cmbCat1, cmbCat2)
        
'    ElseIf Len(txtpackdes.Text) > 0 And cmbService.ListIndex < 0 Then
'        Call LoadCat1Cat2(0, cmbCat1, cmbCat2)
    End If
    
End Sub

Private Sub cmdchk1_Click()
'-----------------------------------------------------------
'Checking And Unchecking The Selected Records In the ListBox
'-----------------------------------------------------------
Dim i%

    If lstVUpdate.ListItems.count <= 0 Then Exit Sub
    
    If Chk = True Then
        For i = 1 To lstVUpdate.ListItems.count
            lstVUpdate.ListItems.item(i).checked = True
        Next i
        cmdchk1.Caption = "Uncheck All"
        lstVUpdate.enabled = False
        Chk = False
    Else
        For i = 1 To lstVUpdate.ListItems.count
           lstVUpdate.ListItems.item(i).checked = False
        Next i
        cmdchk1.Caption = "Check All"
        lstVUpdate.enabled = True
        Chk = True
    End If
    
End Sub

'*******************************************************
'Navigating  through Frames
'Creating Update Query And Loading the List Box
'Building the Update Statement
'Executing UPdate Statem
'**********************************************************
Private Sub cmdNav_Click(Index As Integer)
Dim i%
Dim txtSQL$
Dim TrvCheck As Boolean
    
    TrvCheck = False

    '-----Navigating through Frames
    Select Case Index
    Case 0:     'Help Button
    
    Case 1:     'Cancel Button
        Unload Me
    
    Case 2: '--BACK Button
        If NextClick = 0 Then
            cmdNav(2).enabled = False
        Else
            cmdNav(2).enabled = True
        End If
        NextClick = NextClick - 1
        
        For i = 0 To FraPrdcts.count - 1
            If i = FraArray(NextClick) Then
                FraPrdcts(i).enabled = True
                Me.Caption = FraPrdcts(i).Tag
                FraPrdcts(i).ZOrder 0
            Else
                FraPrdcts(i).enabled = False
            End If
        Next i
        If NextClick = 0 Then
            cmdNav(2).enabled = False
        Else
            cmdNav(2).enabled = True
        End If
        
        If NextClick = UBound(FraArray) - 1 Then
            cmdNav(3).enabled = False
        Else
            cmdNav(3).enabled = True
        End If
        
    Case 3:     '-- Next Button
        NextClick = NextClick + 1
        
        If NextClick = 2 Then ' -------Pulling Selected Records
            whereQry = ""
            Call LoadLstAdv 'Loading List Box
        End If
        If NextClick = 4 Then  '-------Creating Update Query
            Call BuildUpdateQry
        End If
        
        For i = 0 To FraPrdcts.count - 1
            If i = FraArray(NextClick) Then
                FraPrdcts(i).enabled = True
                Me.Caption = FraPrdcts(i).Tag
                FraPrdcts(i).ZOrder 0
            Else
                FraPrdcts(i).enabled = False
            End If
        Next i
        If NextClick = 0 Then
            cmdNav(2).enabled = False
        Else
            cmdNav(2).enabled = True
        End If
        
        If NextClick = UBound(FraArray) - 1 Then
            cmdNav(3).enabled = False
        Else
            cmdNav(3).enabled = True
        End If
          
    Case 4: '-----FINISH Button
        txtSQL = UpdSetQry
'        If Len(txtCntNew.Text) <= 0 Then
'            If Len(txtCntNew.Text) <= 0 Then MsgBox "Please Select a Contract", vbInformation, getapptitle: txtCntNew.SetFocus: Exit Sub
'        End If
        If Len(txtSupNew.Text) <= 0 Then
            If Len(txtSupNew.Text) <= 0 Then MsgBox "Please Select a Supplier", vbInformation, GetAppTitle: FraPrdcts(3).ZOrder 0: FraPrdcts(3).enabled = True: Exit Sub
        End If
'        If Len(txtVouch.Text) <= 0 Then
'            If MsgBox(" You Are Trying to Update Voucher Comments With a Null String", vbInformation + vbYesNo, getapptitle) = vbNo Then
'                FraPrdcts(3).Enabled = True
'                FraPrdcts(3).ZOrder 0
'                'If txtVouch.Visible Then txtVouch.SetFocus
'                Exit Sub
'            End If
'        End If
'        If Len(txtVouch.Text) <= 0 Then
'            If MsgBox(" You Are Trying to Update Invoice Comments With a Null String", vbInformation + vbYesNo, getapptitle) = vbNo Then
'                FraPrdcts(3).Enabled = True
'                FraPrdcts(3).ZOrder 0
'                'If txtVouch.Visible Then txtVouch.SetFocus
'                Exit Sub
'            End If
'        End If
        If optallot(2).Value = True Then
            If Len(txtallot.Text) <= 0 Then MsgBox "Please Enter An Allotment Code", vbInformation, GetAppTitle: FraPrdcts(3).ZOrder 0: FraPrdcts(3).enabled = True: Exit Sub
        End If
        Call ExecuteUpdateQry(txtSQL)
        If lstVUpdate.ListItems.count > 0 Then
            Call MsgBox("Selected Records has been successfully Updated.", vbExclamation, GetAppTitle)
            cmdNav(4).enabled = False
        End If
        
    End Select
    
End Sub
'Finding a Package
Private Sub cmdPackFind_Click()
Dim txtSQL$
    grdPack.clear
    cmbService.clear
    cmbSupplier.clear
    cmbContract.clear
    cmbCat1.clear
    cmbCat2.clear
    If Len(Trim$(txtpackdes.Text)) > 0 Then
        If IsNumeric(txtpackdes) Then
            txtSQL = "SELECT DISTINCT package_header_view.package_id,package_header_view.package_id,package_header_view.pckg_description ,status,type_description FROM package_detail_supplier INNER JOIN package_header_view ON package_detail_supplier.package_id=package_header_view.package_id WHERE package_detail_supplier.package_id=" & Val(Trim$(txtpackdes))
        Else
             txtSQL = "SELECT DISTINCT package_header_view.package_id,package_header_view.package_id,package_header_view.pckg_description,status,type_description  FROM package_detail_supplier INNER JOIN package_header_view ON package_detail_supplier.package_id=package_header_view.package_id WHERE package_header_view.pckg_description  like '%" & Trim$(txtpackdes) & "%'"
        End If
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
           Call LoadGrid(grdPack, txtSQL, "Package ID" & vbTab & "Package Name" & vbTab & "Status" & vbTab & "Type")
           Call grdPack_Click
        End If
    Else
        cmbService.clear
        txtSQL = "SELECT id,description from lookup where type='CONTRACT TYPE' and id>0 and id<>9"
        If ATTEMPT(0, QUERY, txtSQL, False) Then
           Call LoadBox(cmbService, txtSQL, -1)
        End If
       cmbService.ListIndex = 0
     End If

End Sub

Private Sub Form_Activate()
Dim txtSQL$

    lstVUpdate.ColumnHeaders.clear
    lstVUpdate.ColumnHeaders.Add , , , 300
    lstVUpdate.ColumnHeaders.Add , , "Res #", 1000
    lstVUpdate.ColumnHeaders.Add , , "Date", 1200
    lstVUpdate.ColumnHeaders.Add , , "Time", 1000
    lstVUpdate.ColumnHeaders.Add , , "Lead Pax", 3000
   
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim rcds As Integer
Dim i As Integer

    cmbStat = False
    NextClick = 0
    Call PositionForm(Me, Screen.ActiveForm, 200, 200)
    dtpPackFrom.Value = Format(Now, gDateFmt)
    dtpPackTo.Value = Format(Now, gDateFmt)
    FraPrdcts(0).ZOrder 0
    cmdNav(4).enabled = False
    cmdNav(2).enabled = False
    For i = 0 To 4
        FraPrdcts(i).ZOrder 1
    Next i
    Call FillFraAray
    cmdchk1.Caption = "Check All"
    grdPack.ColAlignment(1) = flexAlignLeftCenter
    grdPack.ColAlignment(2) = flexAlignLeftCenter
    grdPack.ColWidth(0) = 0
    grdPack.ColWidth(2) = 4000
    Chk = True
    
    txtSQL = "SELECT id, description FROM lookup where type = 'CONTRACT TYPE' and id NOT IN (0, 9)"
    If ATTEMPT(0, QUERY, txtSQL, False) Then
       Call LoadBox(cmbSrvcNew, txtSQL, 0) 'loading Service Types into Old,New Combo Boxes
       Call LoadBox(cmbService, txtSQL, 0)
    End If
    Call optAllot_Click(0) 'Allotment Code Option Setting
    
End Sub

'********************************************************************************
'this SubRoutine Loads the ListBox With Records that user is going to Update.
'This is Called By cmdNav_Click event
'********************************************************************************
Private Sub LoadLstAdv()
Dim i%
Dim txtSQL$

    whereQry = ""
    WhereQry1 = ""
    FitPackID = ""
    FitPackID1 = ""
    FitCntID = ""
    FitCntID1 = ""
    FitRoomID = ""
    FitRoomID1 = ""
    FitCode1 = ""
    FitCode11 = ""
    i = 0
    txtSQL = ""
    If Len(cmbSupplier.Text) > 0 Then
        txtSQL = "SELECT fit_trip_supplier_view.trip_id, detail_date, trip_header.group_name, contract_id, supplier_id, guest_config_id, " _
             & " room_type_id, code1, package_id, pool_code, pool_quantity, no_days, quantity, cost, price, non_commission, commission, cstat, currency_code,  " _
             & " gst_net, gst, fit_trip_supplier_view.exchange, sub_package_id, pricef, third_party_id, third_voucher, non_commissionf,invoice,voucher,supplier_type,comments" _
             & " FROM fit_trip_supplier_view INNER JOIN trip_header ON fit_trip_supplier_view.trip_id = trip_header.trip_id "
        whereQry = "  fit_trip_supplier_view.Supplier_id = " & cmbSupplier.ItemData(cmbSupplier.ListIndex) & "" _
                & " AND fit_trip_supplier_view.detail_date> = '" & Format(dtpPackFrom.Value, gDateFmt) & "' AND fit_trip_supplier_view.detail_date <= '" & Format(DateAdd("d", 1, dtpPackTo.Value), gDateFmt) & "'"
        WhereQry1 = "  fit_trip_detail_supplier.Supplier_id = " & cmbSupplier.ItemData(cmbSupplier.ListIndex) & "" _
                & " AND fit_trip_detail_supplier.detail_date> = '" & Format(dtpPackFrom.Value, gDateFmt) & "' AND fit_trip_detail_supplier.detail_date <= '" & Format(DateAdd("d", 1, dtpPackTo.Value), gDateFmt) & "'"
        txtSQL = txtSQL & "WHERE " & whereQry
       ' FitPackID= " AND fit_trip_supplier_view.package_id  = " & grdPack.RowData(grdPack.Row)
        If Len(txtpackdes.Text) > 0 Then
             FitPackID = " AND fit_trip_supplier_view.package_id  = " & grdPack.RowData(grdPack.Row)
             FitPackID1 = " AND fit_trip_detail_supplier.package_id  = " & grdPack.RowData(grdPack.Row)
             txtSQL = txtSQL & FitPackID
        End If
        If Len(cmbContract.Text) > 0 Then
            If cmbContract.ItemData(cmbContract.ListIndex) > 0 Then
                FitCntID = "  AND fit_trip_supplier_view.Contract_id = " & cmbContract.ItemData(cmbContract.ListIndex)
                FitCntID1 = "  AND fit_trip_detail_supplier.Contract_id = " & cmbContract.ItemData(cmbContract.ListIndex)
                txtSQL = txtSQL & FitCntID
            End If
        End If
        If Len(cmbCat1.Text) > 0 Then
            If cmbCat1.ItemData(cmbCat1.ListIndex) > 0 Then
                FitRoomID = " AND fit_trip_supplier_view.room_type_id = " & cmbCat1.ItemData(cmbCat1.ListIndex)
                FitRoomID1 = " AND fit_trip_detail_supplier.room_type_id = " & cmbCat1.ItemData(cmbCat1.ListIndex)
                txtSQL = txtSQL & FitRoomID
            End If
        End If
        If Len(cmbCat2.Text) > 0 Then
           If cmbCat2.ItemData(cmbCat2.ListIndex) > 0 Then
                FitCode1 = " AND fit_trip_supplier_view.code1 = " & cmbCat2.ItemData(cmbCat2.ListIndex)
                FitCode11 = " AND fit_trip_detail_supplier.code1 = " & cmbCat2.ItemData(cmbCat2.ListIndex)
                txtSQL = txtSQL & FitCode1
           End If
       End If
        lstVUpdate.ListItems.clear
        lstVUpdate.Visible = False
        SetMousePointer vb6Hourglass
        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
            FraPrdcts(2).Caption = RECSET(0).RecordCount & " Record(s) Selected For Updation"
            Do Until RECSET(0).EOF
            i = i + 1
                lstVUpdate.ListItems.Add , "a" & i & RECSET(0).Fields(0)
                lstVUpdate.ListItems(lstVUpdate.ListItems.count).subItems(1) = Trim$(RECSET(0).Fields(0))
                lstVUpdate.ListItems(lstVUpdate.ListItems.count).subItems(2) = Format(Trim$(RECSET(0).Fields(1)), gDateFmt)
                lstVUpdate.ListItems(lstVUpdate.ListItems.count).subItems(3) = Format(Trim$(RECSET(0).Fields(1)), "hh:mm:ss")
                lstVUpdate.ListItems(lstVUpdate.ListItems.count).subItems(4) = Trim$(RECSET(0).Fields(2))
                lstVUpdate.ListItems(lstVUpdate.ListItems.count).Key = i & "-" & RECSET(0)("trip_id") & "-" & RECSET(0)("package_id") & "-" & RECSET(0)("detail_date") & "-" & RECSET(0)("contract_id") & "-" & RECSET(0)("supplier_id") & "-" & RECSET(0)("guest_config_id") & "-" & RECSET(0)("room_type_id") & "-" & RECSET(0)("code1") & "-" & RECSET(0)("pool_code") & "-" & RECSET(0)("pool_quantity") & "-" & RECSET(0)("no_days") & "-" & RECSET(0)("quantity") _
                & "-" & RECSET(0)("cost") & "-" & RECSET(0)("price") & "-" & RECSET(0)("non_commission") & "-" & RECSET(0)("commission") & "-" & gUSRID & "-" & Format(Now, gDateFmt) & "-" & RECSET(0)("cstat") & "-" & RECSET(0)("currency_code") & "-" & RECSET(0)("gst_net") & "-" & RECSET(0)("gst") & "-" & RECSET(0)("exchange") & "-" & RECSET(0)("Sub_package_id") & "-" & RECSET(0)("pricef") & "-" & RECSET(0)("third_party_id") & "-" & RECSET(0)("third_voucher") & "-" & RECSET(0)("non_commissionf") & "-" & RECSET(0)("invoice") & "-" & RECSET(0)("voucher") & "-" & RECSET(0)("supplier_type") & "-" & RECSET(0)("comments") & "\"
                RECSET(0).MoveNext
            Loop
            cmdNav(4).enabled = True
        Else
            FraPrdcts(2).Caption = "0 Record(s) Selected For Updation"
            lstVUpdate.ListItems.clear
        End If
        SetMousePointer vb6Default
        lstVUpdate.Visible = True
    End If
    
End Sub
'***************************************************************
'this SubRoutine Fills Frames for Navigation Into  FraArray
'it is called by the Lstprdcts_Click Event by Passing Listindex
'******************************************************************
Private Sub FillFraAray()
    ReDim FraArray(5)
    FraArray(0) = 0
    FraArray(1) = 1
    FraArray(2) = 2
    FraArray(3) = 3
    FraArray(4) = 4
 
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Call cmdNav_Click(1)
End Sub

Private Sub grdPack_Click()
Dim txtSQL$

    If grdPack.RowData(grdPack.Row) = 0 Then Exit Sub
    'Loads Services into Service Combo box Belonging to the Package Selected
    cmbService.clear
    txtSQL = "SELECT DISTINCT supplier_type FROM package_detail_supplier where package_id=" & grdPack.RowData(grdPack.Row)
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            txtSQL = "SELECT id, description FROM lookup WHERE type='CONTRACT TYPE' AND  id > 0 and id<>9 and  id=" & RECSET(0)("supplier_type")
            If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(1).EOF
                cmbService.AddItem RECSET(1)("description")
                cmbService.ItemData(cmbService.NewIndex) = RECSET(1)("id")
                RECSET(1).MoveNext
            Loop
            End If
            RECSET(0).MoveNext
        Loop
    End If
    If cmbService.ListCount > 0 Then
        cmbService.ListIndex = 0
'    Else
'        cmbSrvcNew.Clear
    End If
    'call ChooseItem(cmbSrvcNew,
End Sub

Private Sub optAllot_Click(Index As Integer)
    If Index = 0 Then
        txtallot.enabled = False
    ElseIf Index = 1 Then
        txtallot.enabled = False
        txtallot.Text = "FREESALE"
    ElseIf Index = 2 Then
        txtallot.Text = ""
        txtallot.enabled = True
    ElseIf Index = 3 Then
        txtallot.Text = "ONREQUEST"
        txtallot.enabled = False
    End If
    
End Sub

Private Sub txtallot_KeyPress(KeyAscii As Integer)
    KeyAscii = UCaseAscii(KeyAscii)
End Sub

Private Sub txtCntNew_Change()
    If Len(txtCntNew.Text) > 0 Then
        cmbCat1New.clear
        cmbCat2New.clear
        Call LoadCat1cat2Contract(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex), cmbCat1New, cmbCat2New, Val(txtCntNew.Tag))
    Else
        cmbCat1New.clear
        cmbCat2New.clear
        Call LoadCat1Cat2(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex), cmbCat1New, cmbCat2New)
    End If
End Sub

Private Sub txtHour_GotFocus()
    txtHour.SelStart = 0
    txtHour.SelLength = Len(txtHour.Text)
End Sub


Private Sub txtMint_GotFocus()
    txtMint.SelStart = 0
    txtMint.SelLength = Len(txtMint.Text)
End Sub


Private Sub txtpackdes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call cmdPackFind_Click
    End If
End Sub

Private Sub txtSecnds_GotFocus()
    txtSecnds.SelStart = 0
    txtSecnds.SelLength = Len(txtSecnds.Text)
End Sub


Private Sub txtSupNew_Change()
    cmbStat = True
    If Len(txtCntNew.Text) <= 0 Then
        cmbCat1New.clear
        cmbCat2New.clear
        cmbSrvcNew_Click
    End If
End Sub

'************************************************************************************
'This SubRoutine Loads Category1,Category2 Combo Boxes When There Exists No Contracts
'Only From Lookup Table
'************************************************************************************
Private Sub LoadCat1Cat2(ByVal suptype As Integer, ByRef cmbCatOne As ComboBox, ByRef cmbCatTwo As ComboBox)
Dim txtSQL$
  
    Select Case suptype
    Case 1:
          txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM  lookup where   lookup.type='HOTEL CATEGORY' AND lookup.id>0 "
    Case 2:
         txtSQL = ""
         'cmbCatOne.AddItem ""
          txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM lookup  where  lookup.type='TRANSFER CATEGORY' AND lookup.id>0 ORDER BY description"
    Case 3:
         txtSQL = ""
         'cmbCatOne.AddItem ""
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM  lookup where lookup.type='GUIDE CATEGORY' AND lookup.id>0 "
    Case 4:
         txtSQL = ""
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM lookup where lookup.type='BUS CATEGORY' AND lookup.id>0 "
    Case 11, 5: '5
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM  lookup where  lookup.type='MISC CATEGORY' AND lookup.id>0 "
    Case 8:
         txtSQL = ""
         cmbCatOne.AddItem ""
        ' txtsql = "SELECT DISTINCT lookup.id,lookup.description FROM  lookup   where  lookup.type='FIT PRICE CATEGORY' AND lookup.id>0 "
    Case 10:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM lookup where  lookup.type='CRUISE CATEGORY' AND lookup.id>0 "
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
            Do Until RECSET(1).EOF
                cmbCatOne.AddItem RECSET(1)("description")
                cmbCatOne.ItemData(cmbCatOne.NewIndex) = RECSET(1)("id")
                RECSET(1).MoveNext
            Loop
        End If
    End If
    txtSQL = ""
    Select Case suptype
    Case 1, 10:
       ' cmbCat2.AddItem "[All]"
        txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM lookup  where   lookup.type='BOARD ARRANGEMENT' and lookup.id>0 "
    Case 8, 11, 5, 2, 4: '4,5
        'cmbCat2.AddItem "[All]"
        txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM lookup  where  lookup.type='FIT PRICE CATEGORY' and lookup.id>0 "
    Case 3, 4:
        txtSQL = ""
        cmbCatTwo.clear
        cmbCatTwo.AddItem ""
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
          Do Until RECSET(1).EOF
            cmbCatTwo.AddItem RECSET(1)("description")
            cmbCatTwo.ItemData(cmbCatTwo.NewIndex) = RECSET(1)("id")
            RECSET(1).MoveNext
          Loop
        End If
    End If
   If cmbCatOne.ListCount > 0 Then cmbCatOne.ListIndex = 0
   If cmbCatTwo.ListCount > 0 Then cmbCatTwo.ListIndex = 0
   
End Sub

'**************************************************************************************
'This Sub Routine Creates Update Query According to Trips Selected,Old and  New Values
'***************************************************************************************
Private Sub BuildUpdateQry()
Dim i%

    UpdSetQry = "": DetTime = ""
    txtUpdate.Text = "": Packstr = ""
    DetTime = Trim$(txtHour.Text) + ":" + Trim$(txtMint.Text) + ":" + Trim$(txtSecnds.Text)
    
    If optVoucher(0).Value = True Then  'Voucher
        Vouch = ""
    ElseIf optVoucher(1).Value = True Then
        Vouch = ", voucher =  1"
    ElseIf optVoucher(2).Value = True Then
        Vouch = ", voucher = 0"
    End If
    If optInvoice(0).Value = True Then  'Invoice
        invoice = ""
    ElseIf optInvoice(1).Value = True Then
        invoice = ", Invoice = 1"
    ElseIf optInvoice(2).Value = True Then
        invoice = ", Invoice = 0"
    End If
    If Len(cmbCat1New.Text) > 0 Then
        RoomType = " , room_type_id = " & Val(cmbCat1New.ItemData(cmbCat1New.ListIndex))
    End If
    If Len(cmbCat2New.Text) > 0 Then
        code1 = " ,code1 =" & Val(cmbCat2New.ItemData(cmbCat2New.ListIndex))
    End If
   ' CommStr = " , Comments = '" & BuildComments & "'" 'Comments
    If Len(txtpackdes.Text) > 0 Then
        Packstr = " , package_id= " & Val(txtpackdes.Tag) 'package
    End If
    '-------------UPdate Query---------------------
    'RJC - bug fix
    'Change convert(VarChar(24), detail_date, 1) to convert(VarChar(24), detail_date, 3)
    If optallot(0).Value = False Then
        UpdSetQry = "UPDATE fit_trip_detail_supplier SET pool_code = '" & Trim$(txtallot.Text) & "'" & Vouch & invoice & " , Contract_id = " & Val(txtCntNew.Tag) & ", comments3 = '" & Trim$(txtnewInvoice.Text) & "' , comments2 = '" & Trim$(txtVouch.Text) & "', detail_date = convert(DateTime, convert(VarChar(24), detail_date, 3)+' " + Trim$(DetTime) + "')" & ",  Supplier_id = " & Val(txtSupNew.Tag) & " , Supplier_type = " & Val(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex)) & "" & Packstr & RoomType & code1    '& " WHERE " & "" & WhereQry1 & " " & updcdpsetqry1 & "" & FitCntID1 & "" & FitRoomID1 & "" & FitCode11
    Else
        UpdSetQry = "UPDATE fit_trip_detail_supplier SET Contract_id = " & Val(txtCntNew.Tag) & " , comments3 = '" & Trim$(txtnewInvoice.Text) & "' " & Vouch & invoice & ", comments2 = '" & Trim$(txtVouch.Text) & "' , detail_date = convert(DateTime, convert(VarChar(24), detail_date, 3) +' " + Trim$(DetTime) + "')" & " ,  Supplier_id = " & Val(txtSupNew.Tag) & " , Supplier_type = " & Val(cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex)) & "" & Packstr & RoomType & code1 '& " WHERE " & "" & WhereQry1 & " " & updcdpsetqry1 & "" & FitCntID1 & "" & FitRoomID1 & "" & FitCode11
    End If
    cmdNav(4).enabled = True
    txtUpdate.Text = ""
    
End Sub


Private Sub LoadCat1Cat2Packg(ByVal suptype As Integer, ByRef cmbCatOne As ComboBox, ByRef cmbCatTwo As ComboBox)
Dim txtSQL$
'cmbCat1.Clear
'cmbCat2.Clear
    txtSQL = ""
   '---------------------------Room type------------------------------------
    Select Case suptype
    Case 1:
          txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='HOTEL CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 2:
         txtSQL = ""
         'cmbCatOne.AddItem ""
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='TRANSFER CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex) & " ORDER BY lookup.description"
    Case 3:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='GUIDE CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 4:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='BUS CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 11, 5: '5
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='MISC CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 8:
        txtSQL = ""
        cmbCatOne.AddItem ""
        ' txtsql = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='FIT PRICE CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    'Case 9:
        ' txtsql = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='FIT PRICE CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 10:
         txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.room_type_id=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='CRUISE CATEGORY' AND lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
          Call ChooseItem(cmbCat1, RECSET(1)("id"))
'          Do Until RECSET(1).EOF
'            '  cmbCatOne.AddItem RECSET(1)("description")
'              cmbCatOne.ItemData(cmbCatOne.NewIndex) = RECSET(1)("id")
'          RECSET(1).MoveNext
'          Loop
       ' Else
           'Call LoadCat1Cat2(supType, cmbCatOne, cmbCatTwo)
        End If
    End If
    '------------------Code1---------------------------------------------------------
    txtSQL = ""
    Select Case suptype
    Case 1, 10:
        txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.code1=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='BOARD ARRANGEMENT' and lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 8, 11, 5, 2, 4: '4,5
        txtSQL = "SELECT DISTINCT lookup.id,lookup.description FROM package_detail_supplier INNER JOIN lookup ON package_detail_supplier.code1=lookup.id where  package_detail_supplier.package_id=" & Val(grdPack.RowData(grdPack.Row)) & " AND lookup.type='FIT PRICE CATEGORY' and lookup.id>0 AND Supplier_id=" & cmbSupplier.ItemData(cmbSupplier.ListIndex)
    Case 3:
        txtSQL = ""
        cmbCatTwo.clear
        cmbCatTwo.AddItem ""
    End Select
    If Len(txtSQL) > 0 Then
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
          Call ChooseItem(cmbCat2, RECSET(1)("id"))
'          Do Until RECSET(1).EOF
'              cmbCatTwo.AddItem RECSET(1)("description")
'              cmbCatTwo.ItemData(cmbCatTwo.NewIndex) = RECSET(1)("id")
'          RECSET(1).MoveNext
'          Loop
        End If
    End If
   ' cmbCatOne.ListIndex = cmbCatOne.NewIndex
  '  cmbCatTwo.ListIndex = cmbCatTwo.NewIndex
End Sub '

'******************************************************************************************
'This Sub Routine Creates Fit_Trip_Detail_Supplier Comments Field according to the Updation
'******************************************************************************************
Private Function BuildComments(ByVal i As Long) As String
Dim txtSQL$

    If Len(txtSupNew.Text) > 0 Then
        Select Case cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex)
        Case 1:     'Hotel
            txtSQL = " rtrim(name) + ' - ' + rtrim(city_name) + ' - ' + rtrim(supplier_guest_config_view.description) + ' - ' + rtrim(b.description) + ' - ' + rtrim(c.description)     FROM supplier, city, supplier_guest_config_view, lookup As b, lookup As c WHERE supplier.supplier_id =" & Val(txtSupNew.Tag) & "  AND supplier.city_id = city.city_id AND supplier_guest_config_view.guest_config_id =" & Split(lstVUpdate.ListItems(i).Key, "-")(6) & " AND b.type = 'HOTEL CATEGORY' AND b.id =" & cmbCat1New.ItemData(cmbCat1New.ListIndex) & "  AND c.type = 'BOARD ARRANGEMENT' AND c.id =" & cmbCat2New.ItemData(cmbCat2New.ListIndex)
        Case 2:     'Transfer
            If Val(txtCntNew.Tag) > 0 Then  'If contract_id > 0
                If Split(lstVUpdate.ListItems(i).Key, "-")(6) = 1 Then
                    txtSQL = " rtrim(contract.description) FROM contract WHERE contract_id = " & Val(txtCntNew.Tag)
                ElseIf Split(lstVUpdate.ListItems(i).Key, "-")(6) = 2 Then
                    txtSQL = " rtrim(contract.description) + ' - ' + rtrim(b.description) FROM contract, lookup AS b WHERE contract_id =" & Val(txtCntNew.Tag) & " AND b.id = " & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'FIT PRICE CATEGORY'"
                End If
            Else
                txtSQL = " rtrim(description) FROM lookup WHERE lookup.type = 'CONTRACT TYPE' and id =" & cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex)
            End If
        Case 3:     'Guide
            If Val(txtCntNew.Tag) > 0 Then
                If Split(lstVUpdate.ListItems(i).Key, "-")(6) = 1 Then
                    txtSQL = " rtrim(contract.description)   FROM contract WHERE contract_id =" & Val(txtCntNew.Tag)
                ElseIf Split(lstVUpdate.ListItems(i).Key, "-")(6) = 2 Then
                    txtSQL = " rtrim(contract.description) + ' - ' + rtrim(a.description) + ' - ' + rtrim(b.description)  FROM contract, lookup AS a, lookup AS b  WHERE contract_id =" & Val(txtCntNew.Tag) & " AND a.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND a.type = 'GUIDE CATEGORY' AND b.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'FIT PRICE CATEGORY'"
                End If
            Else
                txtSQL = " rtrim(b.description) + ' - ' + rtrim(a.description) FROM lookup as a, lookup as b WHERE a.type = 'GUIDE CATEGORY' and a.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'CONTRACT TYPE' AND b.id = " & cmbSrvcNew.ItemData(cmbSrvcNew.ListIndex)
            End If
        Case 4:     'Bus
            If Val(txtCntNew.Tag) > 0 Then
                If Split(lstVUpdate.ListItems(i).Key, "-")(6) = 1 Then
                    txtSQL = " rtrim(contract.description)   FROM contract WHERE contract_id = " & Val(txtCntNew.Tag)
                ElseIf Split(lstVUpdate.ListItems(i).Key, "-")(6) = 2 Then
                    txtSQL = " rtrim(contract.description) + ' - ' + rtrim(a.description) + ' - ' + rtrim(b.description)  FROM contract, lookup AS a, lookup AS b WHERE contract_id = " & Val(txtCntNew.Tag) & " AND a.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND a.type = 'BUS CATEGORY' AND b.id = " & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'FIT PRICE CATEGORY'"
                End If
            Else
                txtSQL = " rtrim(b.description) + ' - ' + rtrim(a.description)  FROM lookup as a, lookup as b WHERE a.type = 'BUS CATEGORY' AND a.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'CONTRACT TYPE' AND b.id =" & Split(lstVUpdate.ListItems(i).Key, "-")(8)
            End If
        Case 5:     'Misc
            If Val(txtCntNew.Tag) > 0 Then
                If Split(lstVUpdate.ListItems(i).Key, "-")(6) = 1 Then
                    txtSQL = " rtrim(contract.description)  FROM contract WHERE contract_id =" & Val(txtCntNew.Tag)
                ElseIf Split(lstVUpdate.ListItems(i).Key, "-")(6) = 2 Then
                    txtSQL = " rtrim(contract.description) + ' - ' + rtrim(b.description)     FROM contract, lookup AS b WHERE contract_id =" & Val(txtCntNew.Tag) & " AND b.id = " & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND b.type = 'FIT PRICE CATEGORY'"
                End If
            Else
                txtSQL = "''"
            End If
        Case 8:     'Foreign Op
            If cmbContract.ItemData(cmbContract.ListIndex) > 0 And Val(txtCntNew.Tag) > 0 Then
                'only change Foreign Operation comments if contract has changed
                txtSQL = " REPLACE(comments, rtrim(old.description), rtrim(new.description) FROM contract AS old, contract AS new WHERE old.contract_id = " & cmbContract.ItemData(cmbContract.ListIndex) & " AND new.contract_id = " & Val(txtCntNew.Tag)
            Else
                txtSQL = "''"
            End If
        Case 10:    'Cruise
            txtSQL = " rtrim(name) + ' - ' + rtrim(supplier_guest_config_view.description) + ' - ' + rtrim(b.description) + ' - ' + rtrim(c.description)    FROM fit_trip_supplier_view,supplier_view, supplier_guest_config_view, lookup As b, lookup As c WHERE supplier.supplier_id =" & Val(txtSupNew.Tag) & " AND supplier_guest_config_view.guest_config_id = fit_trip_supplier_view.guest_config_id AND b.type = 'CRUISE CATEGORY' AND b.id =" & cmbCat1New.ItemData(cmbCat1New.ListIndex) & " AND c.type = 'BOARD ARRANGEMENT' AND c.id =" & cmbCat2New.ItemData(cmbCat2New.ListIndex)
        End Select
     End If
    
    txtSQL = "SELECT " & txtSQL
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        BuildComments = RECSET(0).Fields(0).Value
    End If
    
End Function

'************************************************************************************
'This Sub Routine Executes the Update Query According to Various Conditions
'************************************************************************************
Private Sub ExecuteUpdateQry(ByVal updateQry As String)
Dim txtSQL$, txtsql1$
Dim SplitStr As String
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim AllotStat As Integer
Dim MaxRoomID As Long
Dim RoomType As Integer
Dim code1 As Integer
Dim inv As Integer
Dim Vchr As Integer

CommStr = ""
    If Len(updateQry) <= 0 Then Exit Sub
    
    gDB.BeginTrans
    SetMousePointer vb6Hourglass
    If lstVUpdate.ListItems.count <= 0 Then MsgBox "You have not Selected any Records to Update", vbInformation, GetAppTitle: SetMousePointer vb6Normal: Exit Sub
    For i = 1 To lstVUpdate.ListItems.count
        For l = 32 To UBound(Split(lstVUpdate.ListItems(i).Key, "-"))
            SplitStr = SplitStr & Split(lstVUpdate.ListItems(i).Key, "-")(l) & " - "
        Next l
        If Len(cmbCat1New.Text) > 0 Then
            RoomType = cmbCat1New.ItemData(cmbCat1New.ListIndex)
        Else
            RoomType = Split(lstVUpdate.ListItems(i).Key, "-")(7)
        End If
        If Len(cmbCat2New.Text) > 0 Then
            code1 = cmbCat2New.ItemData(cmbCat2New.ListIndex)
        Else
            code1 = Split(lstVUpdate.ListItems(i).Key, "-")(8)
        End If
        If invoice = "" Then
            inv = Split(lstVUpdate.ListItems(i).Key, "-")(29)
        Else
            inv = invoice
        End If
        If Vouch = "" Then
            Vchr = Split(lstVUpdate.ListItems(i).Key, "-")(30)
        Else
            Vchr = Vouch
        End If
        If lstVUpdate.ListItems(i).checked = True Then
            CommStr = " , Comments = '" & FixQuote(BuildComments(i)) & "'" 'Comments
            'If allotment has Not changed from the original------------------------------------
            If optallot(0).Value = True Then
               ' CommStr = " , Comments = '" & FixQuote(BuildComments(i)) & "'" 'Comments
                txtSQL = "SELECT max(seq_no) AS Seq FROM fit_trip_history"
                If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                  
                    txtSQL = " INSERT INTO fit_trip_history(trip_id, package_id, detail_date, contract_id, supplier_id,guest_config_id,room_type_id,code1,pool_code,pool_quantity,no_days, " _
                    & " cost,price,non_commission,commission,creator_id,creation_date,currency_code,gst_net,gst,exchange,sub_package_id,invoice,voucher,comments,supplier_type ,seq_no,history_creator,history_action) VALUES " _
                    & " (" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & ", " & Split(lstVUpdate.ListItems(i).Key, "-")(2) & ", '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & " " & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "hh:mm:ss") & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(4) & "," _
                    & Split(lstVUpdate.ListItems(i).Key, "-")(5) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(6) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(7) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(8) & ",'" _
                    & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(12) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(11) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(13) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(14) & "," _
                    & Split(lstVUpdate.ListItems(i).Key, "-")(15) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(16) & ",'" & Split(lstVUpdate.ListItems(i).Key, "-")(17) & "','" & Split(lstVUpdate.ListItems(i).Key, "-")(18) & "','" _
                    & Split(lstVUpdate.ListItems(i).Key, "-")(20) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(21) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(22) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(23) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(24) & "," _
                    & Split(lstVUpdate.ListItems(i).Key, "-")(29) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(30) & ",'" & SplitStr & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(31) & "," & RECSET(0)("Seq") & ",'" & gUSRID & "','" & "U" & "')"
                    If ATTEMPT(4, TRANSACTION, txtSQL, False) <= 0 Then
                        gDB.RollbackTrans
                        SetMousePointer vb6Default
                        Exit Sub
                    End If
                End If
                txtSQL = updateQry & CommStr & " WHERE " & "" & WhereQry1 & " " & FitPackID1 & "" & FitCntID1 & "" & FitRoomID1 & "" & FitCode11 _
                 & " AND fit_trip_detail_supplier.trip_id = " & Split(lstVUpdate.ListItems(i).Key, "-")(1)
                If ATTEMPT(4, TRANSACTION, txtSQL, False) <= 0 Then
                    gDB.RollbackTrans
                    SetMousePointer vb6Default
                    Exit Sub
                End If
              '  txtUpdate.Text = txtUpdate.Text & txtSQL & vbCrLf & vbCrLf
            Else
                'Pull the room_id from the original items to use for the new items
                txtSQL = "SELECT distinct room_id from fit_trip_detail_supplier WHERE fit_trip_detail_supplier.trip_id = " & Split(lstVUpdate.ListItems(i).Key, "-")(1) & " AND " _
                        & " fit_trip_detail_supplier.package_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(2) & " AND fit_trip_detail_supplier.detail_date='" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "dd mmm yyyy hh:mm:ss") & "' AND " _
                        & " fit_trip_detail_supplier.contract_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(4) & " AND fit_trip_detail_supplier.supplier_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(5) & " AND " _
                        & " fit_trip_detail_supplier.guest_config_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(6) & " AND fit_trip_detail_supplier.room_type_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(7) & " AND " _
                        & " fit_trip_detail_supplier.code1 = " & Split(lstVUpdate.ListItems(i).Key, "-")(8)
                If ATTEMPT(2, QUERY, txtSQL, False) > 0 Then
                    'If the original item was confirmed from allotment
                    If (Split(lstVUpdate.ListItems(i).Key, "-")(9) <> "FREESALE" Or Split(lstVUpdate.ListItems(i).Key, "-")(9) <> "ONREQUEST" Or Split(lstVUpdate.ListItems(i).Key, "-")(9) <> "MANUAL") And Split(lstVUpdate.ListItems(i).Key, "-")(10) = 1 Then
                        txtSQL = "SELECT allotment_date, current_allotment, allotment_sold FROM inventory_detail WHERE allotment_id = '" & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "' AND (allotment_date BETWEEN '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & "' AND '" & Format(DateAdd("d", Split(lstVUpdate.ListItems(i).Key, "-")(11) - 1, Split(lstVUpdate.ListItems(i).Key, "-")(3)), gDateFmt) & "')"
                        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                            Do Until RECSET(1).EOF
                                'If Allotment has not been released
                                If RECSET(1)("current_allotment") > 0 Then
                                    'Return Allotment
                                    txtSQL = "UPDATE inventory_detail SET allotment_sold = allotment_sold - " & Val(Split(lstVUpdate.ListItems(i).Key, "-")(12)) & " WHERE allotment_id='" & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "' AND allotment_date = '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & "'"
                                    If ATTEMPT(4, TRANSACTION, txtSQL, False) < 0 Then
                                        gDB.RollbackTrans
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                    txtUpdate.Text = txtUpdate.Text & txtSQL & vbCrLf & vbCrLf
                                End If
                                RECSET(1).MoveNext
                            Loop
                        End If
                        
                        '------Get Maximum Room ID From Fit_trip_detail_supplier in order to TAg Item as cancelled----
                        txtSQL = "SELECT max(room_id) as MaxID FROM fit_trip_detail_supplier WHERE fit_trip_detail_supplier.trip_id = " & Split(lstVUpdate.ListItems(i).Key, "-")(1) & " AND fit_trip_detail_supplier.detail_date = '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "dd MMM yyyy hh:mm:ss") & "'"
                        If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                            MaxRoomID = RECSET(3)("MaxID")
                            Do Until RECSET(3).EOF
                                MaxRoomID = MaxRoomID + 1
                                '-----Tag Item as Cancelled, pool_quantity = 3-------
                                txtSQL = " UPDATE fit_trip_detail_supplier SET room_id = " & MaxRoomID & ", pool_quantity = 3 WHERE fit_trip_detail_supplier.trip_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & " AND " _
                                    & " fit_trip_detail_supplier.package_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(2) & " AND fit_trip_detail_supplier.detail_date='" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "dd mmm yyyy hh:mm:ss") & "' AND " _
                                    & " fit_trip_detail_supplier.contract_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(4) & " AND fit_trip_detail_supplier.supplier_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(5) & " AND " _
                                    & " fit_trip_detail_supplier.guest_config_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(6) & " AND fit_trip_detail_supplier.room_type_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(7) & " AND " _
                                    & " fit_trip_detail_supplier.code1 = " & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND fit_trip_detail_supplier.pool_code='" & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "' AND room_id = " & RECSET(2)("room_id")
                                If ATTEMPT(4, TRANSACTION, txtSQL$, True) < 0 Then
                                    gDB.RollbackTrans
                                    SetMousePointer vb6Default
                                    Exit Sub
                                End If
                                RECSET(3).MoveNext
                            Loop
                        End If
                    Else
                        'Delete item from fit_Trip_detail_supplier since item was not confirmed from allotment
                        Do Until RECSET(2).EOF
                            txtSQL = "SELECT max(seq_no) AS Seq FROM fit_trip_history"
                            If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                                txtSQL = " INSERT INTO fit_trip_history(trip_id, package_id, detail_date, contract_id, supplier_id,guest_config_id,room_type_id,code1,pool_code,pool_quantity,no_days, " _
                                & " cost,price,non_commission,commission,creator_id,creation_date,currency_code,gst_net,gst,exchange,sub_package_id,invoice,voucher,comments,supplier_type ,seq_no,history_creator,history_action) VALUES " _
                                & " (" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & ", " & Split(lstVUpdate.ListItems(i).Key, "-")(2) & ", '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & " " & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "hh:mm:ss") & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(4) & "," _
                                & Split(lstVUpdate.ListItems(i).Key, "-")(5) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(6) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(7) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(8) & ",'" _
                                & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(12) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(11) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(13) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(14) & "," _
                                & Split(lstVUpdate.ListItems(i).Key, "-")(15) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(16) & ",'" & Split(lstVUpdate.ListItems(i).Key, "-")(17) & "','" & Split(lstVUpdate.ListItems(i).Key, "-")(18) & "','" _
                                & Split(lstVUpdate.ListItems(i).Key, "-")(20) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(21) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(22) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(23) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(24) & "," _
                                & Split(lstVUpdate.ListItems(i).Key, "-")(29) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(30) & ",'" & SplitStr & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(31) & "," & RECSET(0)("Seq") & ",'" & gUSRID & "','" & "U" & "')"
                                If ATTEMPT(4, TRANSACTION, txtSQL, False) <= 0 Then
                                    gDB.RollbackTrans
                                    SetMousePointer vb6Default
                                    Exit Sub
                                End If
                            End If
                            txtSQL = " DELETE FROM fit_trip_detail_supplier WHERE fit_trip_detail_supplier.trip_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & " AND " _
                                & " fit_trip_detail_supplier.package_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(2) & " AND fit_trip_detail_supplier.detail_date='" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "dd MMM yyyy hh:mm:ss") & "' AND " _
                                & " fit_trip_detail_supplier.contract_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(4) & " AND fit_trip_detail_supplier.supplier_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(5) & " AND " _
                                & " fit_trip_detail_supplier.guest_config_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(6) & " AND fit_trip_detail_supplier.room_type_id=" & Split(lstVUpdate.ListItems(i).Key, "-")(7) & " AND " _
                                & " fit_trip_detail_supplier.code1 = " & Split(lstVUpdate.ListItems(i).Key, "-")(8) & " AND fit_trip_detail_supplier.pool_code='" & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "' AND room_id = " & RECSET(2)("room_id")
                            If ATTEMPT(4, TRANSACTION, txtSQL$, True) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer vb6Default
                                Exit Sub
                            End If
                            RECSET(2).MoveNext
                        Loop
                    End If
                    
                    RECSET(2).MoveFirst
                    '----If New Item has a real allotment--------------------------------
                    If optallot(2).Value = True Then
                        AllotStat = CheckAvailAllot(Trim$(txtallot.Text), Split(lstVUpdate.ListItems(i).Key, "-")(12), Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt), Split(lstVUpdate.ListItems(i).Key, "-")(11))
                        Select Case AllotStat
                        Case 0: 'Closed
                            gDB.RollbackTrans
                            SetMousePointer vb6Default
                            MsgBox "Allotment [" & txtallot.Text & "] is not available for Reservation # " & Split(lstVUpdate.ListItems(i).Key, "-")(1) & " from " & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & " to " & Format(DateAdd("d", Split(lstVUpdate.ListItems(i).Key, "-")(11) - 1, Split(lstVUpdate.ListItems(i).Key, "-")(3)), gDateFmt) & ".", vbExclamation, GetAppTitle
                            Exit Sub
                        Case 1, -2: 'Confirm From Allotment
                            For k = 0 To RECSET(2).RecordCount - 1
                                If FitInsert(1, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                    gDB.RollbackTrans
                                    SetMousePointer vb6Default
                                    Exit Sub
                                End If
                                RECSET(2).MoveNext
                            Next k
                        Case -1:    'On Request
                            For k = 0 To RECSET(2).RecordCount - 1
                                 If FitInsert(0, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                    gDB.RollbackTrans
                                    SetMousePointer vb6Default
                                    Exit Sub
                                 End If
                                RECSET(2).MoveNext
                            Next k
                        Case -3:    'Confirm portion from Allotment, Remaining on WaitList
                            For k = 0 To RECSET(2).RecordCount - 1
                                If Split(lstVUpdate.ListItems(i).Key, "-")(12) < AllotQty Then
                                    If FitInsert(1, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                        gDB.RollbackTrans
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                Else
                                    If FitInsert(4, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                        gDB.RollbackTrans
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                End If
                                RECSET(2).MoveNext
                            Next k
                        End Select
                    ElseIf optallot(1).Value = True Then '---- If there is no Real Allotment---
                        For k = 0 To RECSET(2).RecordCount - 1
                            If FitInsert(1, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer vb6Default
                                Exit Sub
                            End If
                            RECSET(2).MoveNext
                        Next k
                    ElseIf optallot(3).Value = True Then '---- If there is no Real Allotment---
                        For k = 0 To RECSET(2).RecordCount - 1
                            If FitInsert(0, Split(lstVUpdate.ListItems(i).Key, "-")(12), RECSET(2)("room_id"), i, SplitStr) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer vb6Default
                                Exit Sub
                            End If
                            RECSET(2).MoveNext
                        Next k
                    End If
                End If
            End If
        End If
    SplitStr = ""
    Next i
    gDB.CommitTrans
    SetMousePointer vb6Default
End Sub

'************************************************************************************
'This Function Checks the Availability Of Allotment Code and returns Allotment Status
'************************************************************************************
Private Function CheckAvailAllot(ByVal allot As String, ByVal qty As Long, ByVal Detldate As String, ByVal noDays As Integer) As Integer
Dim txtSQL$
Dim CurAllot As Integer

    txtSQL = "SELECT DISTINCT allot_available,allotment_status,inv_type FROM inventory_view WHERE allotment_id='" & allot & "' AND Allotment_date >='" & Detldate & "'  AND allotment_date <='" & Format(DateAdd("d", noDays, Detldate), gDateFmt) & "' ORDER BY allotment_status"
    If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
        CurAllot = 0
        AllotQty = qty
        Do Until RECSET(1).EOF
            If Left$(RECSET(1)("inv_type"), 1) = "F" Then
                If Trim$(RECSET(1)("allotment_status")) = "C" Then
                    CurAllot = 0
                    Exit Do
                Else
                    CurAllot = -2
                End If
            Else        'A
                Select Case RECSET(1)("allotment_status")
                Case "C":   'Closed
                    CurAllot = 0
                    Exit Do
                Case "R":   'Wait List/Must Request
                    If CurAllot < 1 Then
                        CurAllot = -1
                        Exit Do
                    End If
                    
                Case "W":   'Wait List if Not Avaiable
                    If CurAllot < 1 Then
                        If RECSET(1)("allot_available") <= 0 Then
                            CurAllot = -1
                        Else
                            CurAllot = -3
                        End If
                        If RECSET(1)("allot_available") <= AllotQty Then
                            AllotQty = RECSET(1)("allot_available")
                        End If
                    End If
                    
                Case Else   'on sale
                    CurAllot = 1
                    If RECSET(1)("allot_available") <= 0 Then
                        CurAllot = 0
                        Exit Do
                    ElseIf RECSET(1)("allot_available") <= AllotQty Then
                        AllotQty = RECSET(1)("allot_available")
                    End If
                End Select
            End If
            RECSET(1).MoveNext
        Loop
    End If
    CheckAvailAllot = CurAllot
End Function

'************************************************************************************
'This Function Inserts Records Into Fit_Trip_Detail_Supplier
'************************************************************************************
Private Function FitInsert(ByVal Pool_Qty As String, ByVal Avalble As Long, ByVal RoomId As Long, ByVal i As Integer, ByVal SplitStr) As Integer
Dim txtSQL$
Dim RoomType As Integer
Dim code1 As Integer
Dim inv As Integer
Dim Vchr As Integer
    If Len(cmbCat1New.Text) > 0 Then
        RoomType = cmbCat1New.ItemData(cmbCat1New.ListIndex)
    Else
        RoomType = Split(lstVUpdate.ListItems(i).Key, "-")(7)
    End If
    If Len(cmbCat2New.Text) > 0 Then
        code1 = cmbCat2New.ItemData(cmbCat2New.ListIndex)
    Else
        code1 = Split(lstVUpdate.ListItems(i).Key, "-")(8)
    End If
    If invoice = "" Then
        inv = Split(lstVUpdate.ListItems(i).Key, "-")(29)
    Else
        inv = invoice
    End If
    If Vouch = "" Then
        Vchr = Split(lstVUpdate.ListItems(i).Key, "-")(30)
    Else
        Vchr = Vouch
    End If
    'RJC - Bug Fix
    'Removed Quantity field
    txtSQL = "SELECT max(seq_no) AS Seq FROM fit_trip_history"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        txtSQL = " INSERT INTO fit_trip_history(trip_id, package_id, detail_date, contract_id, supplier_id,guest_config_id,room_type_id,code1,pool_code,pool_quantity,no_days, " _
        & " cost,price,non_commission,commission,creator_id,creation_date,currency_code,gst_net,gst,exchange,sub_package_id,invoice,voucher,comments,supplier_type ,seq_no,history_creator,history_action) VALUES " _
        & " (" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & ", " & Split(lstVUpdate.ListItems(i).Key, "-")(2) & ", '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & " " & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), "hh:mm:ss") & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(4) & "," _
        & Split(lstVUpdate.ListItems(i).Key, "-")(5) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(6) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(7) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(8) & ",'" _
        & Split(lstVUpdate.ListItems(i).Key, "-")(9) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(12) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(11) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(13) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(14) & "," _
        & Split(lstVUpdate.ListItems(i).Key, "-")(15) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(16) & ",'" & Split(lstVUpdate.ListItems(i).Key, "-")(17) & "','" & Split(lstVUpdate.ListItems(i).Key, "-")(18) & "','" _
        & Split(lstVUpdate.ListItems(i).Key, "-")(20) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(21) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(22) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(23) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(24) & "," _
        & Split(lstVUpdate.ListItems(i).Key, "-")(29) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(30) & ",'" & SplitStr & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(31) & "," & RECSET(0)("Seq") & ",'" & gUSRID & "','" & "U" & "')"
        If ATTEMPT(4, TRANSACTION, txtSQL, False) <= 0 Then
            gDB.RollbackTrans
            SetMousePointer vb6Default
            Exit Function
        End If
    End If
    txtSQL = " INSERT INTO fit_trip_detail_supplier(trip_id, package_id, detail_date, contract_id, supplier_id,guest_config_id,room_type_id,code1,pool_code,pool_quantity,no_days,room_id, " _
        & " cost,price,non_commission,commission,creator_id,creation_date,cstat,currency_code,gst_net,gst,exchange,sub_package_id,pricef,third_party_id,third_voucher,non_commissionf,invoice,voucher,comments,comments2,comments3,supplier_type) VALUES " _
        & " (" & Split(lstVUpdate.ListItems(i).Key, "-")(1) & ", " & Val(txtpackdes.Tag) & ", '" & Format(Split(lstVUpdate.ListItems(i).Key, "-")(3), gDateFmt) & " " & DetTime & "'," & Val(txtCntNew.Tag) & "," _
        & Val(txtSupNew.Tag) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(6) & "," & RoomType & "," & code1 & ",'" _
        & Trim$(txtallot.Text) & "'," & Pool_Qty & "," & Split(lstVUpdate.ListItems(i).Key, "-")(11) & "," & RoomId & "," & Split(lstVUpdate.ListItems(i).Key, "-")(13) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(14) & "," _
        & Split(lstVUpdate.ListItems(i).Key, "-")(15) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(16) & ",'" & Split(lstVUpdate.ListItems(i).Key, "-")(17) & "','" & Split(lstVUpdate.ListItems(i).Key, "-")(18) & "','" & Split(lstVUpdate.ListItems(i).Key, "-")(19) & "','" _
        & Split(lstVUpdate.ListItems(i).Key, "-")(20) & "'," & Split(lstVUpdate.ListItems(i).Key, "-")(21) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(22) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(23) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(24) & "," _
        & Split(lstVUpdate.ListItems(i).Key, "-")(25) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(26) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(27) & "," & Split(lstVUpdate.ListItems(i).Key, "-")(28) & "," _
        & inv & "," & Vchr & "," & Trim$(Split(CommStr, "=")(1)) & ", '" & Trim$(txtVouch.Text) & "', '" & Trim$(txtnewInvoice.Text) & "', " & Split(lstVUpdate.ListItems(i).Key, "-")(31) & ")"
    FitInsert = ATTEMPT(4, TRANSACTION, txtSQL, True)
    
End Function
        
'If optAllot(0).Value = False Then
'    UpdSetQry = "UPDATE fit_trip_detail_supplier SET pool_code = '" & Trim$(txtallot.Text) & "' , voucher = " & Val(Vouch) & " , invoice = " & Val(invoice) & CntStr & RoomStr & Packstr & " ," & Comm3Str & Comm2Str & DateStr & SupStr & ServStr & " WHERE " & WhereQry1 & " " & updcdpsetqry1 & "" & FitCntID1 & "" & FitRoomID1 & "" & FitCode11
'Else
'    UpdSetQry = "UPDATE fit_trip_detail_supplier SET " & Comm3Str & Vouch & invoice & CntStr & RoomStr & Packstr & Comm2Str & DateStr & SupStr & ServStr & " WHERE " & WhereQry1 & " " & updcdpsetqry1 & "" & FitCntID1 & "" & FitRoomID1 & "" & FitCode11
'End If

