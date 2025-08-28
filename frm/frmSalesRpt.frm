VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSalesRpt 
   Caption         =   "Sales Reports"
   ClientHeight    =   7365
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   ScaleHeight     =   7365
   ScaleWidth      =   9210
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   6600
      TabIndex        =   40
      Top             =   840
      Width           =   2535
   End
   Begin VB.ListBox lstCustomer 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0000
      Left            =   2280
      List            =   "frmSalesRpt.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   39
      Top             =   3360
      Width           =   2175
   End
   Begin VB.ListBox lstContractType 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0004
      Left            =   4560
      List            =   "frmSalesRpt.frx":0006
      Style           =   1  'Checkbox
      TabIndex        =   37
      Top             =   5040
      Width           =   2175
   End
   Begin VB.ListBox lstTourClassification 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0008
      Left            =   2280
      List            =   "frmSalesRpt.frx":000A
      Style           =   1  'Checkbox
      TabIndex        =   36
      Top             =   5040
      Width           =   2175
   End
   Begin VB.ListBox lstTourMarket 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":000C
      Left            =   0
      List            =   "frmSalesRpt.frx":000E
      Style           =   1  'Checkbox
      TabIndex        =   35
      Top             =   5040
      Width           =   2175
   End
   Begin VB.ListBox lstProductType 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0010
      Left            =   6840
      List            =   "frmSalesRpt.frx":0012
      Style           =   1  'Checkbox
      TabIndex        =   34
      Top             =   3360
      Width           =   2175
   End
   Begin VB.ListBox lstBrand 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0014
      Left            =   4560
      List            =   "frmSalesRpt.frx":0016
      Style           =   1  'Checkbox
      TabIndex        =   33
      Top             =   3360
      Width           =   2175
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0018
      Left            =   0
      List            =   "frmSalesRpt.frx":001A
      Style           =   1  'Checkbox
      TabIndex        =   27
      Top             =   3360
      Width           =   2175
   End
   Begin VB.ListBox lstAgentStatus 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":001C
      Left            =   6840
      List            =   "frmSalesRpt.frx":001E
      Style           =   1  'Checkbox
      TabIndex        =   26
      Top             =   1560
      Width           =   2175
   End
   Begin VB.ListBox lstAgentType 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0020
      Left            =   4560
      List            =   "frmSalesRpt.frx":0022
      Style           =   1  'Checkbox
      TabIndex        =   25
      Top             =   1560
      Width           =   2175
   End
   Begin VB.ListBox lstAgentChain 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0024
      Left            =   2280
      List            =   "frmSalesRpt.frx":0026
      Style           =   1  'Checkbox
      TabIndex        =   24
      Top             =   1560
      Width           =   2175
   End
   Begin VB.ListBox lstCustType 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":0028
      Left            =   0
      List            =   "frmSalesRpt.frx":002A
      Style           =   1  'Checkbox
      TabIndex        =   23
      Top             =   1560
      Width           =   2175
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Run Report"
      Height          =   495
      Index           =   1
      Left            =   6120
      TabIndex        =   15
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Cancel"
      Height          =   495
      Index           =   2
      Left            =   7560
      TabIndex        =   14
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Preview Report"
      Height          =   495
      Index           =   0
      Left            =   4680
      TabIndex        =   13
      Top             =   6840
      Width           =   1335
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   7440
      TabIndex        =   12
      Top             =   0
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame fme 
      Caption         =   "Select a Date :"
      Height          =   1095
      Index           =   0
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   6495
      Begin VB.OptionButton optDate 
         Caption         =   "Date Range"
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optDate 
         Caption         =   "By Month"
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton optDate 
         Caption         =   "By Year"
         Height          =   255
         Index           =   2
         Left            =   4920
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin MSComCtl2.DTPicker dtRange 
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   56033281
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtRange 
         Height          =   315
         Index           =   1
         Left            =   1680
         TabIndex        =   7
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   56033281
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtMonth 
         Height          =   315
         Left            =   3360
         TabIndex        =   8
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMMM"
         Format          =   56033283
         CurrentDate     =   36892
      End
      Begin MSComCtl2.DTPicker dtYear 
         Height          =   315
         Left            =   4920
         TabIndex        =   9
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyy"
         Format          =   56033283
         CurrentDate     =   36892
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Bookings To:"
         Height          =   255
         Index           =   3
         Left            =   1680
         TabIndex        =   11
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Bookings From:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.ListBox lstStatus 
      Height          =   1410
      ItemData        =   "frmSalesRpt.frx":002C
      Left            =   6840
      List            =   "frmSalesRpt.frx":002E
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   5040
      Width           =   2175
   End
   Begin VB.CommandButton cmdCheck 
      Caption         =   "Check All"
      Height          =   315
      Index           =   1
      Left            =   2400
      TabIndex        =   0
      Top             =   6480
      Width           =   1815
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Company:"
      Height          =   255
      Index           =   15
      Left            =   6600
      TabIndex        =   41
      Top             =   480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Customer:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   14
      Left            =   2400
      TabIndex        =   38
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Contract Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   13
      Left            =   4680
      TabIndex        =   32
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Tour Classification:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   12
      Left            =   2280
      TabIndex        =   31
      Top             =   4800
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Tour Market:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   120
      TabIndex        =   30
      Top             =   4800
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Product Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   6840
      TabIndex        =   29
      Top             =   3000
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Brand:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   9
      Left            =   4680
      TabIndex        =   28
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Customer Market:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   0
      TabIndex        =   22
      Top             =   3000
      Width           =   1455
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Agent Status:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   6840
      TabIndex        =   21
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Agent Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   4560
      TabIndex        =   20
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Agent Chain:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   2280
      TabIndex        =   19
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Customer Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   18
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Currency:"
      Height          =   255
      Index           =   6
      Left            =   6600
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Status Of Bookings:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   6960
      TabIndex        =   16
      Top             =   4800
      Width           =   1695
   End
End
Attribute VB_Name = "frmSalesRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Click(Index As Integer)
Select Case Index
Case 0
Case 1
Case 2
    Unload Me
End Select

End Sub

Private Sub Form_Load()
Dim txtSQL$
    'load booking status
    lstStatus.clear
    lstStatus.AddItem "On Request", 0
    lstStatus.AddItem "Quotation", 1
    lstStatus.AddItem "Operation", 2
    lstStatus.AddItem "Cancelled", 3
    
    'Load Company list
    txtSQL$ = "SELECT company_code, company_name FROM company"
    Call LoadBox(cmbCompany, txtSQL, 0)
    
    'load customer type list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER' order by description"
    Call LoadBox(lstCustType, txtSQL$, 0)

    'load agent type list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT TYPE' order by description"
    Call LoadBox(lstAgentType, txtSQL$, 0)

    'load agent chain list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENCY CHAIN' order by description"
    Call LoadBox(lstAgentChain, txtSQL$, 0)

    'load agency status list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENT STATUS' order by description"
    Call LoadBox(lstAgentStatus, txtSQL$, 0)
    
    'load customer market list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox(lstCustMarket, txtSQL$, 0)
    
    'load customer list
    txtSQL$ = "select customer_id, name from customer where customer_code > 1 order by name"
    Call LoadBox(lstCustomer, txtSQL$, 0)
    
    'Load Currency combo box
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(cmbCurr, txtSQL, 0, " ")

    'load brand list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox(lstBrand, txtSQL, 0)
    
    'load product type list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox(lstProductType, txtSQL, 0)
    
    'load tour market list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox(lstTourMarket, txtSQL, 0)
    
    'load tour classification list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox(lstTourClassification, txtSQL, 0)
    
    'load contract type list
    txtSQL$ = "select id, description from lookup where id NOT IN (0, 3, 6, 9, 11) and type = 'CONTRACT TYPE' order by description"
    Call LoadBox(lstContractType, txtSQL, 0)
        
End Sub

