VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARTrans 
   Caption         =   "Accounts Receivable Transaction Entry"
   ClientHeight    =   7110
   ClientLeft      =   240
   ClientTop       =   2415
   ClientWidth     =   10140
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7110
   ScaleWidth      =   10140
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   1185
      Index           =   1
      Left            =   2640
      MaxLength       =   1000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   22
      Top             =   3480
      Width           =   6465
   End
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   360
      TabIndex        =   58
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   0
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   88014851
      CurrentDate     =   36942
   End
   Begin VB.Frame Frame1 
      Caption         =   "Transaction Splits"
      Height          =   2175
      Left            =   120
      TabIndex        =   33
      Top             =   4800
      Width           =   7215
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Add ..."
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   26
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Delete"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   27
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Modify ..."
         Height          =   255
         Index           =   2
         Left            =   5520
         TabIndex        =   28
         Top             =   1800
         Width           =   975
      End
      Begin MSFlexGridLib.MSFlexGrid grdTrans 
         Height          =   1455
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   6975
         _ExtentX        =   12303
         _ExtentY        =   2566
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.TextBox txtDesc 
      Height          =   255
      Left            =   2640
      TabIndex        =   19
      Top             =   2760
      Width           =   4815
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   8
      Left            =   8760
      TabIndex        =   30
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Rec&ord"
      Height          =   375
      Index           =   6
      Left            =   8760
      TabIndex        =   29
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "F&ind ..."
      Height          =   375
      Index           =   2
      Left            =   240
      TabIndex        =   35
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&New"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   34
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   7680
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   3000
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   7
      Left            =   7680
      TabIndex        =   24
      Top             =   2400
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   21
      Top             =   3120
      Width           =   4785
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   6000
      TabIndex        =   17
      Top             =   2400
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   6
      Left            =   6600
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   2040
      Width           =   825
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   2640
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2040
      Width           =   3825
   End
   Begin VB.TextBox txtRef 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Left            =   2640
      MaxLength       =   50
      TabIndex        =   5
      Top             =   600
      Width           =   4545
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "Nam&e:"
      Height          =   255
      Left            =   1800
      TabIndex        =   4
      Top             =   600
      Width           =   735
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   2400
      Width           =   3135
   End
   Begin VB.ComboBox cmbJType 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1680
      Width           =   4815
   End
   Begin VB.ComboBox cmbJour 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1320
      Width           =   4815
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   960
      Width           =   3375
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   1
      Left            =   5760
      TabIndex        =   3
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   88014851
      CurrentDate     =   36942
   End
   Begin VB.Frame fraInfo 
      Caption         =   "Information"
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
      Height          =   2175
      Left            =   7440
      TabIndex        =   43
      Top             =   4800
      Width           =   2655
      Begin VB.ListBox lstMsg 
         BackColor       =   &H80000004&
         ForeColor       =   &H80000001&
         Height          =   255
         Left            =   120
         TabIndex        =   57
         Top             =   480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label lbl 
         Caption         =   "Created On:"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   54
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Created By:"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   53
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   5
         Left            =   1200
         TabIndex        =   52
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   4
         Left            =   1200
         TabIndex        =   51
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Bank Status:"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   50
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Period Status:"
         Height          =   255
         Index           =   16
         Left            =   120
         TabIndex        =   49
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label lbl 
         Caption         =   "Trans Status:"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   48
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   3
         Left            =   1200
         TabIndex        =   47
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   2
         Left            =   1200
         TabIndex        =   46
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   0
         Left            =   1200
         TabIndex        =   45
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000B&
         ForeColor       =   &H8000000D&
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   44
         Top             =   600
         Width           =   2415
      End
   End
   Begin VB.Frame fraSum 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   7440
      TabIndex        =   36
      Top             =   4800
      Width           =   2655
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Splits:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   42
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Unassigned:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   41
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lblSum 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1200
         TabIndex        =   40
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblRemain 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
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
         Left            =   1200
         TabIndex        =   39
         Top             =   720
         Width           =   1095
      End
      Begin VB.Line Line3 
         X1              =   120
         X2              =   2400
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Transaction:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   38
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1440
         TabIndex        =   37
         Top             =   1320
         Width           =   855
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Note:"
      Height          =   255
      Index           =   8
      Left            =   960
      TabIndex        =   59
      Top             =   3480
      Width           =   1575
   End
   Begin VB.Label lblCur 
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   7680
      TabIndex        =   56
      Top             =   2160
      Width           =   375
   End
   Begin VB.Label lblCur 
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   7680
      TabIndex        =   55
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Pay By:"
      Height          =   255
      Index           =   14
      Left            =   5040
      TabIndex        =   2
      Top             =   270
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Description:"
      Height          =   255
      Index           =   13
      Left            =   1320
      TabIndex        =   18
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      Index           =   1
      X1              =   0
      X2              =   10080
      Y1              =   0
      Y2              =   0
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
      Caption         =   "Amount :"
      Height          =   255
      Index           =   3
      Left            =   8160
      TabIndex        =   31
      Top             =   2760
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "&Amount:"
      Height          =   255
      Index           =   11
      Left            =   8160
      TabIndex        =   23
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Account #/ Trans:"
      Height          =   255
      Index           =   10
      Left            =   960
      TabIndex        =   12
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currenc&y/Rate:"
      Height          =   255
      Index           =   9
      Left            =   1320
      TabIndex        =   15
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Cheque/CC#:"
      Height          =   255
      Index           =   7
      Left            =   1320
      TabIndex        =   20
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Date:"
      Height          =   255
      Index           =   6
      Left            =   1920
      TabIndex        =   0
      Top             =   270
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal &Type:"
      Height          =   255
      Index           =   2
      Left            =   1560
      TabIndex        =   10
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Journal:"
      Height          =   255
      Index           =   1
      Left            =   1560
      TabIndex        =   8
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   0
      Left            =   1560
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
         Caption         =   "&Find Transaction "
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
      Caption         =   "Transaction S&plits"
      Index           =   1
      Begin VB.Menu compmnu 
         Caption         =   "&Add "
         Index           =   0
      End
      Begin VB.Menu compmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu compmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Credit Card Transactions"
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Select Bookings for Automatic Receivables"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Print/Move Receivables"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Post Receivables"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Account Reconciliation (DeskBank)"
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Current Transaction "
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Transaction Journal"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Open Receivables"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Aged Receivables"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Open Item Reservation &Statement"
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Outstanding Deposits"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Deposit Slip Report"
         Index           =   8
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Banking Reports"
         Index           =   10
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Balance Due Report"
         Index           =   11
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Debtors Statement"
         Index           =   12
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Detailed Debtors History"
         Index           =   13
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Monthly Balance Due Report"
         Index           =   14
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   15
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Bank Account Reconciliation Report"
         Index           =   16
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Invoice"
         Index           =   17
      End
   End
End
Attribute VB_Name = "frmARTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const title As String = "Accounts Receivable Transaction Entry"
' kt-mod #APP-2915  2015-08-12 Antarctica Flights Invoice not working for tour class Itin TBA
' kt-mod #APP-4245  2016-09-08 Tour Sales Team Invoice Changes
Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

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
End Type

Private detail_id() As detailType       'Current array of transaction legs
Private orig_id() As detailType
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$
    
    cmbJour.clear
    cmbJType.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'R' ORDER by journal_code"
        Call LoadBox(cmbJour, txtSQL, 0)
        If Len(Trim(gARJour)) > 0 Then
            Call ChooseText_wDash(cmbJour, gARJour)
        End If
    End If
    
    txtSQL$ = "SELECT currency_code FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        lblCur(0).Caption = RECSET(4)("currency_code")
    End If
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & lblCur(0).Caption & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    If gARCurr = "" Then
        Call ChooseText_wDash(cmbCurr, lblCur(0).Caption)
        lblCur(1).Caption = Left(cmbCurr.List(cmbCurr.ListIndex), 3)
    Else
        Call ChooseText_wDash(cmbCurr, gARCurr)
        lblCur(1).Caption = gARCurr
    End If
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
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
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
        If RECSET(4)("open_sw") = "1" Then
            cmbJour.Tag = 1
            DTPick(1).Visible = True
            DTPick(1).Value = Format(DateAdd("d", 28, DTPick(0).Value), gDateFmt)
            lbl(14).Visible = True
        Else
            cmbJour.Tag = 0
            DTPick(1).Visible = False
            lbl(14).Visible = False
        End If
    End If

End Sub
Private Sub cmdFind_Click()

    LoadVBForm frmFindRef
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
        trans_ref.Name = Trim$(frmFindRef.txtItem(0).Text)
        Me.txtRef.Text = trans_ref.Name
        trans_ref.address_1 = Trim(frmFindRef.txtItem(1).Text)
        trans_ref.address_2 = Trim(frmFindRef.txtItem(2).Text)
        trans_ref.address_3 = Trim(frmFindRef.txtItem(3).Text)
        trans_ref.address_4 = Trim(frmFindRef.txtItem(4).Text)
    End If
    
    Unload frmFindRef
    Set frmFindRef = Nothing
    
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
        If UBound(detail_id) >= 1 Then
            Call MsgBox("Only one split is allowed", vbOK, GetAppTitle)
            Exit Sub
        End If
        gMODIFYITEM = False
        LoadVBForm frmARDetail
        frmARDetail.Tag = Val(Me.tagData)
        frmARDetail.txtItem(0).Text = UBound(detail_id) + 1
        If txtItem(6).Tag = "D" Then
            frmARDetail.txtItem(1).Text = "Credit"
            frmARDetail.txtItem(1).Tag = "C"
        ElseIf txtItem(6).Tag = "C" Then
            frmARDetail.txtItem(1).Text = "Debit"
            frmARDetail.txtItem(1).Tag = "D"
        End If
        frmARDetail.lbl(3).Tag = Trim(txtItem(4).Text)
        frmARDetail.lblCur(0).Tag = lblCur(0).Caption
        frmARDetail.lblCur(1).Tag = lblCur(1).Caption
        frmARDetail.Show vbModal
        If gCHANGEITEM Then
            ReDim Preserve detail_id(UBound(detail_id) + 1)
            detail_id(UBound(detail_id)).leg_number = Trim(frmARDetail.txtItem(0).Text)
            detail_id(UBound(detail_id)).debit_credit = frmARDetail.txtItem(1).Tag
            detail_id(UBound(detail_id)).account_number = Left(frmARDetail.cmbAcct.Text, InStr(frmARDetail.cmbAcct.Text, "-") - 1)
            detail_id(UBound(detail_id)).ref_number = Trim(frmARDetail.txtItem(2).Text)
            If frmARDetail.optApply(0).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmARDetail.optApply(0).Tag
                For i = 0 To 2
                    If frmARDetail.optBooking(i).Value = True Then
                        detail_id(UBound(detail_id)).transaction_type = frmARDetail.optBooking(i).Tag
                    End If
                Next i
            ElseIf frmARDetail.optApply(1).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmARDetail.optApply(1).Tag
                detail_id(UBound(detail_id)).transaction_type = " "
            ElseIf frmARDetail.optApply(2).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmARDetail.optApply(2).Tag
                detail_id(UBound(detail_id)).transaction_type = " "
            End If
            detail_id(UBound(detail_id)).Description = Trim(Left(frmARDetail.cmbDesc.Text, 50))
            detail_id(UBound(detail_id)).app_local = Val(frmARDetail.txtItem(4).Text)
            detail_id(UBound(detail_id)).app_us = Val(frmARDetail.txtItem(5).Text)
            detail_id(UBound(detail_id)).created_by = 1
            Unload frmARDetail
            Set frmARDetail = Nothing
            loadDetails
        End If
        
    Case 1:     'delete
        If UBound(detail_id) <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Transaction Split", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        For i = (grdTrans.RowData(grdTrans.row) + 1) To UBound(detail_id)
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
        LoadVBForm frmARDetail
        frmARDetail.Tag = Me.tagData
        frmARDetail.txtItem(0).Text = grdTrans.RowData(grdTrans.row)
        frmARDetail.txtItem(1).Tag = detail_id(grdTrans.row).debit_credit
        If detail_id(grdTrans.row).debit_credit = "D" Then
            frmARDetail.txtItem(1).Text = "Debit"
        Else
            frmARDetail.txtItem(1).Text = "Credit"
        End If
        Call ChooseText_wDash(frmARDetail.cmbAcct, Trim(detail_id(grdTrans.row).account_number))
        frmARDetail.txtItem(2).Text = detail_id(grdTrans.row).ref_number
        frmARDetail.fraBooking.enabled = False
        If detail_id(grdTrans.row).apply_to = frmARDetail.optApply(0).Tag Then
            frmARDetail.optApply(0).Value = True
            For i = 0 To 2
                If detail_id(grdTrans.row).transaction_type = frmARDetail.optBooking(i).Tag Then
                    frmARDetail.fraBooking.enabled = True
                    frmARDetail.optBooking(i).Value = True
                End If
            Next i
        ElseIf detail_id(grdTrans.row).apply_to = frmARDetail.optApply(1).Tag Then
            frmARDetail.optApply(1).Value = True
        ElseIf detail_id(grdTrans.row).apply_to = frmARDetail.optApply(2).Tag Then
            frmARDetail.optApply(2).Value = True
        End If
        frmARDetail.cmbDesc.Text = detail_id(grdTrans.row).Description
        frmARDetail.txtItem(4).Text = Format(detail_id(grdTrans.row).app_local, "0.00")
        frmARDetail.txtItem(5).Text = Format(detail_id(grdTrans.row).app_us, "0.00")
        frmARDetail.lbl(1).Tag = grdTrans.RowData(grdTrans.row)
        frmARDetail.lbl(3).Tag = txtItem(4).Text
        frmARDetail.lblCur(0).Tag = lblCur(0).Caption
        frmARDetail.lblCur(1).Tag = lblCur(1).Caption
        frmARDetail.Show vbModal
        If gCHANGEITEM Then
            detail_id(grdTrans.row).leg_number = frmARDetail.txtItem(0).Text
            detail_id(grdTrans.row).debit_credit = frmARDetail.txtItem(1).Tag
            detail_id(grdTrans.row).account_number = Left(frmARDetail.cmbAcct.Text, InStr(frmARDetail.cmbAcct.Text, "-") - 1)
            If detail_id(grdTrans.row).ref_number <> frmARDetail.txtItem(2).Text Then
                detail_id(grdTrans.row).ref_number = frmARDetail.txtItem(2).Text
            End If
            If frmARDetail.optApply(0).Value = True Then
                detail_id(grdTrans.row).apply_to = frmARDetail.optApply(0).Tag
                For i = 0 To 2
                    If frmARDetail.optBooking(i).Value = True Then
                        detail_id(grdTrans.row).transaction_type = frmARDetail.optBooking(i).Tag
                    End If
                Next i
            ElseIf frmARDetail.optApply(1).Value = True Then
                detail_id(grdTrans.row).apply_to = frmARDetail.optApply(1).Tag
                detail_id(grdTrans.row).transaction_type = ""
            ElseIf frmARDetail.optApply(2).Value = True Then
                detail_id(grdTrans.row).apply_to = frmARDetail.optApply(2).Tag
                detail_id(grdTrans.row).transaction_type = ""
            End If
            detail_id(grdTrans.row).Description = Trim(Left(frmARDetail.cmbDesc.Text, 50))
            detail_id(grdTrans.row).app_local = frmARDetail.txtItem(4).Text
            detail_id(grdTrans.row).app_us = frmARDetail.txtItem(5).Text
            detail_id(grdTrans.row).created_by = 1
            loadDetails
            Unload frmARDetail
            Set frmARDetail = Nothing
        End If
    End Select
    fraSum.Visible = True
    fraInfo.Visible = False
        
End Sub
Private Sub dtPick_Click(Index As Integer)
    If Not Loading Then Call calTotal
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, tmpstr$
Dim cmptot As Currency
Dim loctot As Currency
Dim jType As String
Dim sc_name As String
Dim sup_cust As String
Dim due_date As String
Dim smsg_0 As String
Dim smsg_1 As String
Dim smsg_2 As String
Dim smsg_3 As String
Dim sTrans As String
Dim boxResult As Variant
Dim i As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox
Dim fx  As Integer

    Select Case Index
    Case 0:     'New
        Me.tagData = 0
        Me.Caption = title
        
        fraSum.Visible = True
        fraInfo.Visible = False
        
        txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'R'"
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
        ReDim detail_id(0)
        ReDim orig_id(0)
        
        cmbComp.enabled = True
        Call cmbComp_Click
        cmbCurr.enabled = True
        If gARCurr = "" Then
            Call ChooseText_wDash(cmbCurr, gCurr)
        Else
            Call ChooseText_wDash(cmbCurr, gARCurr)
        End If
        txtItem(4).enabled = True
        txtItem(1).Text = ""
        txtItem(2).Text = ""
        txtItem(5).Text = ""
        txtItem(7).Text = ""
        txtDesc.Text = ""
        txtRef.Text = ""
        trans_ref.cust_sup = "C"
        trans_ref.cust_sup_id = 0
        trans_ref.Name = ""
        trans_ref.address_1 = ""
        trans_ref.address_2 = ""
        trans_ref.address_3 = ""
        trans_ref.address_4 = ""
        lstMsg.clear
        
        cmbJour.enabled = True
        cmbJType.enabled = True
            
        loadDetails
        flemnu(6).enabled = False
        btnsel(6).enabled = False
        DTPick(0).Value = Format(Now, gDateFmt)
        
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
                btnsel(6).enabled = False
            End If
        End If
    Case 2:     'find
        LoadVBForm frmFindTrans
        fx = LoadedFormIndex("frmFindTrans")
        frmFindTrans.Tag = 1
        frmFindTrans.lbl.Tag = "R"
        frmFindTrans.Caption = "Find Accounts Receivable " & frmFindTrans.Caption
        Call ChooseItem(frmFindTrans.cmbComp, cmbComp.ItemData(cmbComp.ListIndex))

        smsg_0 = ""
        smsg_1 = ""
        smsg_2 = ""
        smsg_3 = ""
        
        fraSum.Visible = False
        fraInfo.Visible = True
        
        frmFindTrans.Show vbModal
        Unload frmFindTrans
        If Val(Me.tagData) > 0 Then
            loadTrans
            flemnu(6).enabled = False
            btnsel(6).enabled = False
        End If
        
    Case 4:     'Delete
       
        ' Check if record has already been exported to Sage
        txtSQL$ = "SELECT * FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and isnull(Posted_To_Sage, '') <> ''"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                MsgBox ("Transaction (" & Me.tagData & ") has already been exported to Sage. You are not allowed to modify it?"), vbCritical
                Exit Sub
        End If
       
        If Val(Me.tagData) > 0 Then
            txtSQL$ = "SELECT open_item, status1, rec_status, net, paid_amt FROM transaction_file WHERE transaction_number = " & Me.tagData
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
                        btnsel(6).enabled = False
                        Exit Sub
                    End If
                End If
                    
                If RECSET(0)("rec_status") = "R" Then     'reconciled
                    Call MsgBox("This transaction is closed due to Bank Reconcilliation.  Changes are not allowed.", vbOKOnly, GetAppTitle)
                    flemnu(6).enabled = False
                    btnsel(6).enabled = False
                    Exit Sub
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
            
            If MsgBox("Are you sure you want to DELETE this Transaction [No " & Me.tagData & "]? ", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
            
            gDB.BeginTrans
            txtSQL$ = "SELECT ref_number, app_us, apply_to, transaction_type, app_local FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Do Until RECSET(0).EOF
                    If RECSET(0)("apply_to") = "B" And RECSET(0)("transaction_type") = "P" Then
                        txtSQL$ = "UPDATE trip_header SET totRec = (totRec - " & RECSET(0)("app_us") & "), totRecf = (totRecf - " & RECSET(0)("app_local") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    ElseIf RECSET(0)("apply_to") = "B" And RECSET(0)("transaction_type") = "S" Then    'Change booking status
                        txtSQL$ = "UPDATE trip_header SET totPay = (totPay + " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    ElseIf RECSET(0)("apply_to") = "T" And IsNumeric(RECSET(0)("ref_number")) Then
                        txtSQL$ = "UPDATE transaction_file SET open_item = 1, paid_amt = (paid_amt - " & RECSET(0)("app_us") & ") WHERE transaction_number = CONVERT(float, " & RECSET(0)("ref_number") & ")"
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
                        
            txtSQL$ = "DELETE FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
            Call flemnu_Click(0)
        End If
        
    Case 6:     'save
    
        ' Check if record has already been exported to Sage
        txtSQL$ = "SELECT * FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and isnull(Posted_To_Sage, '') <> ''"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                MsgBox ("Transaction (" & Me.tagData & ") has already been exported to Sage. You are not allowed to modify it?"), vbCritical
                Exit Sub
        End If

        If Len(txtItem(7).Text) <= 1 Then
            loctot = 0
        Else
            loctot = Trim(txtItem(7).Text)
        End If
        If Len(lblSum.Tag) <= 1 Then
            cmptot = 0
        Else
            cmptot = lblSum.Tag
        End If
        If Len(txtItem(7).Text) < 2 Or Len(lblSum.Tag) < 2 Or loctot <> cmptot Then
            Call MsgBox("Your transaction cannot be completed until the components total equals the local amount.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If Len(trans_ref.Name) < 1 Then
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
        
        If cmbJour.Tag = 1 Then     'Open Item
            due_date = DTPick(1).Value
        Else
            due_date = ""
        End If
        If cmbJour.Tag > 0 Then
            If DTPick(0).Value > DTPick(1).Value Then  'check if due_date is less then the transaction_date
                MsgBox "The Transaction Date cannot be greater then the Pay By date. Please check dates.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If

        'check for month closed
        txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
        txtSQL$ = txtSQL$ & " company_code=" & cmbComp.ItemData(cmbComp.ListIndex) & " AND "
        txtSQL$ = txtSQL$ & "fiscal_year = " & Year(DTPick(0).Value) & " AND month = " & Month(DTPick(0).Value)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("month") = Month(DTPick(0).Value) Then
                MsgBox "Month has been closed.  Transactions cannot be Saved.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Check if Debit Acct # is the same as Credit Acct#
        For i = 1 To UBound(detail_id)
            If InStr(txtItem(0).Text, "-") > 0 Then
                If Trim(detail_id(i).account_number) = Trim(Left(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1)) Then
                    If txtItem(6).Tag = "D" Then 'Debit
                        boxResult = MsgBox("You are Attempting to Debit Account #" & txtItem(0).Text & " and " & vbCrLf & "Credit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo + vbQuestion, GetAppTitle)
                        If CInt(boxResult) = vbNo Then
                            Exit Sub
                        Else
                            Exit For
                        End If
                    Else
                        boxResult = MsgBox("You are Attempting to Credit Account #" & txtItem(0).Text & " and " & vbCrLf & "Debit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo + vbQuestion, GetAppTitle)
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
        
        If Val(Me.tagData) > 0 Then
            gMODIFY = True
            txtSQL$ = "SELECT rec_status FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("rec_status") = "R" Then
                    If MsgBox("This transaction has been reconciled.  Changes can affect other transactions.  Are you sure you wish to Save?", vbYesNo, GetAppTitle) = vbNo Then
                        Exit Sub
                    End If
                End If
            End If
        Else
            gMODIFY = False
        End If
        
        If gMODIFY Then
            gDB.BeginTrans
            'Undo Old legs
            For i = 1 To UBound(orig_id)
                If orig_id(i).apply_to = "T" Then     'open item for receivable
                    txtSQL$ = "UPDATE transaction_file SET open_item = 1, paid_amt = (paid_amt - " & orig_id(i).app_us & ") WHERE transaction_number = CONVERT(float, " & orig_id(i).ref_number & ")"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
                
                If orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "P" Then    'Change booking status
                    txtSQL$ = "UPDATE trip_header SET totRec = (totRec - " & orig_id(i).app_us & "), totRecf = (totRecf - " & orig_id(i).app_local & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                ElseIf orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "S" Then    'Change booking status
                    txtSQL$ = "UPDATE trip_header SET totPay = (totPay + " & orig_id(i).app_us & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next i
            
            'Update transaction_file
            txtSQL$ = "UPDATE transaction_file SET transaction_date = '" & Format(DTPick(0).Value, gDateFmt) & "', company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ", journal_code = '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', journal_type = '" & jType & "', supplier_customer = '" & trans_ref.cust_sup & "', " & sc_name & " = " & trans_ref.cust_sup_id & ", name = '" & FixQuote(trans_ref.Name) & "', currency_code = '" & Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', exchange = " & Trim(txtItem(4).Text) & ", check_mco = '" & Trim(FixQuote(txtItem(5).Text)) & "', gross = CONVERT(Money, '" & txtItem(2).Text & "'), net = CONVERT(Money, '" & txtItem(2).Text & "'),description='" & FixQuote(Trim(txtDesc.Text)) & "' , debit_credit = '" & txtItem(6).Tag & "', address_1 = '" & FixQuote(trans_ref.address_1) & "', address_2 = '" & FixQuote(trans_ref.address_2) & "', address_3 = '" & FixQuote(trans_ref.address_3) & "', address_4 = '" & FixQuote(trans_ref.address_4) & "'"
            txtSQL$ = txtSQL$ & ", note = '" & Trim(FixQuote(txtItem(1).Text)) & "'"
            txtSQL$ = txtSQL$ & " Where transaction_number = " & Me.tagData  'iv"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            'Update transaction_detail for leg_number=0
            txtSQL$ = "UPDATE transaction_detail SET debit_credit = '" & txtItem(6).Tag & "', account_number = '" & Left(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1) & "', apply_to = 'T', ref_number = '', app_local = CONVERT(Money, '" & txtItem(7).Text & "'), app_us = CONVERT(Money, '" & txtItem(2).Text & "'), created_by = 2, description = '" & FixQuote(txtDesc.Text) & "', Posted_To_Sage = '' WHERE transaction_number = " & Me.tagData & " AND leg_number = 0"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            'Insert new legs
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "T" Then     'open item for receivable
                    txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & detail_id(i).ref_number & ""
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If RECSET(0)("net") = RECSET(0)("paid_amt") + detail_id(i).app_us Then
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & ", open_item = 0 WHERE transaction_number = " & detail_id(i).ref_number & ""
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        Else
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & " WHERE transaction_number = " & detail_id(i).ref_number
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        End If
                    End If
                End If
                
                If detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "P" Then   'Change booking status
                    txtSQL$ = "SELECT status1, totRec, market_code FROM trip_header WHERE trip_id = " & Int(detail_id(i).ref_number)
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If RECSET(0)("status1") = "Q" Then    'Quote
                            txtSQL$ = "UPDATE trip_header SET status1 = 'O', option_date = '" & Format(DTPick(0).Value, gDateFmt) & "' WHERE trip_id = " & Int(detail_id(i).ref_number)
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                        ElseIf RECSET(0)("status1") = "O" And RECSET(0)("totREC") <= 0 Then    'Quote
                            txtSQL$ = "UPDATE trip_header SET option_date = '" & Format(DTPick(0).Value, gDateFmt) & "' WHERE trip_id = " & Int(detail_id(i).ref_number)
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                        End If
                        
                        txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & detail_id(i).app_us & "), totRecf = totRecf + " & detail_id(i).app_local & " WHERE trip_id = " & Int(detail_id(i).ref_number)
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    End If
                ElseIf detail_id(i).apply_to = "B" And detail_id(i).transaction_type = "S" Then   'Supplier Refund
                    txtSQL$ = "UPDATE trip_header SET totPay = (totPay - " & detail_id(i).app_us & ") WHERE trip_id = " & Int(detail_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
                
                If i = 1 Then
                    txtSQL$ = "DELETE FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
                
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & i & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
            gDB.CommitTrans
        Else
            Me.tagData = GetId("TRANSACTION")
            If Val(Me.tagData) <= 0 Then
                Me.tagData = 0
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbCritical, GetAppTitle
                Exit Sub
            End If
        
            gDB.BeginTrans
            
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & sc_name & ", name, currency_code, exchange, check_mco, gross, net, debit_credit, open_item, status1, address_1, address_2, address_3, address_4, due_date, creator_id,description, paid_amt, note) VALUES"
            txtSQL$ = txtSQL$ & "(" & Me.tagData & ", '" & Format(DTPick(0).Value, gDateFmt) & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & FixQuote(Left(trans_ref.Name, 49)) & "', '" & Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & Trim(txtItem(4).Text) & ", '" & Trim(txtItem(5).Text) & "', CONVERT(Money, '" & txtItem(2).Text & "'), CONVERT(Money, '" & txtItem(2).Text & "'), '" & txtItem(6).Tag & "', " & cmbJour.Tag & ", 1, '" & Left(FixQuote(trans_ref.address_1), 49) & "', '" & Left(FixQuote(trans_ref.address_2), 49) & "', '" & Left(FixQuote(trans_ref.address_3), 49) & "', '" & Left(FixQuote(trans_ref.address_4), 49) & "', '" & Format(due_date, gDateFmt) & "', '" & FixQuote(gUSRID) & "','" & Left(FixQuote(Trim(txtDesc.Text)), 49) & "', 0, '" & FixQuote(txtItem(1).Text) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                Exit Sub
            End If
           
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, app_local, app_us, created_by, description) VALUES (" & Me.tagData & ", 0, '" & txtItem(6).Tag & "', '" & Left(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1) & "', 'T', '', CONVERT(Money, '" & txtItem(7).Text & "'), CONVERT(Money, '" & txtItem(2).Text & "'), 2, '" & FixQuote(txtDesc.Text) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                Exit Sub
            End If
            
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "T" Then
                    txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & detail_id(i).ref_number & ""
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If RECSET(0)("net") = RECSET(0)("paid_amt") + detail_id(i).app_us Then
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & ", open_item = 0 WHERE transaction_number = " & detail_id(i).ref_number
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        Else
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & " WHERE transaction_number = " & detail_id(i).ref_number
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        End If
                    End If
                End If
                
                If detail_id(i).apply_to = "B" And IsNumeric(detail_id(i).ref_number) Then    'Change booking status
                    txtSQL$ = "SELECT status1, totRec, market_code FROM trip_header WHERE trip_id = " & Int(detail_id(i).ref_number)
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If detail_id(i).transaction_type = "P" Then     'Payment to Booking, Add to Total Received
                            If RECSET(0)("status1") = "Q" Or RECSET(0)("status1") = "R" Then    'Quote or On Request
                                txtSQL$ = "UPDATE trip_header SET status1 = 'O', option_date = '" & Format(DTPick(0).Value, gDateFmt) & "' WHERE trip_id = " & Int(detail_id(i).ref_number)
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Me.tagData = 0
                                    Exit Sub
                                End If
                            ElseIf RECSET(0)("status1") = "O" And RECSET(0)("totREC") <= 0 Then    'Tagged as Operation but no money received
                                txtSQL$ = "UPDATE trip_header SET option_date = '" & Format(DTPick(0).Value, gDateFmt) & "' WHERE trip_id = " & Int(detail_id(i).ref_number)
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Me.tagData = 0
                                    Exit Sub
                                End If
                            End If
                            txtSQL$ = "UPDATE trip_header SET totRec = totRec + " & detail_id(i).app_us & ", totRecf = totRecf + " & detail_id(i).app_local & " WHERE trip_id = " & Int(detail_id(i).ref_number)
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        ElseIf detail_id(i).transaction_type = "S" Then     'Supplier Refund
                            txtSQL$ = "UPDATE trip_header SET totPay = totPay - " & detail_id(i).app_us & " WHERE trip_id = " & Int(detail_id(i).ref_number)
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                Exit Sub
                            End If
                        End If
                    End If
                End If
                
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & i & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Me.tagData = 0
                    Exit Sub
                End If
            Next i
            gDB.CommitTrans
        End If
        Call MsgBox("Transaction Recorded: # " & Me.tagData, vbOKOnly, GetAppTitle)
        Call flemnu_Click(0)
        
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
    
    Me.mnu(2).enabled = prvModify
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(6).enabled = prvModify
    Me.cmdOpt(0).enabled = prvModify
    Me.cmdOpt(2).enabled = prvModify
    Me.cmdOpt(1).enabled = prvDelete
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(6).enabled = prvModify
    Me.flemnu(4).enabled = prvDelete
    Me.compmnu(0).enabled = prvModify
    Me.compmnu(2).enabled = prvModify
    Me.compmnu(1).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(4).enabled = prvModify
    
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
Dim sCur As String

    Loading = True
    Me.tagData = 0
    ReDim detail_id(0)
    fraSum.Visible = True
    fraInfo.Visible = False
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Value = Format(Now, gDateFmt)

    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    txtDesc.Text = ""
    grdTrans.Cols = 5
    grdTrans.ColWidth(0) = 0
    grdTrans.ColWidth(1) = 700
    grdTrans.ColWidth(2) = 750
    grdTrans.ColWidth(3) = 900
    grdTrans.ColWidth(4) = 4000
    
    trans_ref.cust_sup = ""
    trans_ref.cust_sup_id = 0
    trans_ref.Name = ""
    trans_ref.address_1 = ""
    trans_ref.address_2 = ""
    trans_ref.address_3 = ""
    trans_ref.address_4 = ""
    
    flemnu(6).enabled = False
    btnsel(6).enabled = False
    
    Call InitForm(Me)
    
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim txtSQL$
Dim Tmp&
Dim i As Integer
Dim sc_name As String
Dim sup_cust As String
Dim jType As String
    On Error Resume Next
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
            txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'R'"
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
            txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', -1, 'R', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & FixQuote(trans_ref.Name) & "', '" & FixQuote(trans_ref.address_1) & "', '" & FixQuote(trans_ref.address_2) & "', '" & FixQuote(trans_ref.address_3) & "', '" & FixQuote(trans_ref.address_4) & "', '" & Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", '" & FixQuote(Trim(txtItem(5).Text)) & "', '" & txtItem(6).Tag & "', '" & FixQuote(txtDesc.Text) & "', " & Val(txtItem(7).Text) & ", " & Val(txtItem(2).Text) & ", '" & Format(DTPick(1).Value, gDateFmt) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            For i = 1 To UBound(detail_id)
                txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by) VALUES "
                txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', " & detail_id(i).leg_number & ", 'R', '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1)"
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

Private Sub grdTrans_DblClick()
    compmnu_Click (2)
End Sub
Private Sub optmnu_Click(Index As Integer)
    Select Case Index
        Case 2:
            LoadVBForm frmDisbSel
            frmDisbSel.Tag = "ARP"
            frmDisbSel.Caption = "Batches (Accounts Receivables)"
            frmDisbSel.Show vbModal
        Case 3:
            frmARPrintBatch.Show vbModal
        Case 4:
            frmARClearBatch.Show vbModal
        Case 6:
            frmAcctRecon.Show vbModal
    End Select
End Sub
Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim txtSQL$

Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim i   As Long
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox
Dim Office As Integer
Dim Country As Integer
Dim Market As Integer
Dim ANT As Integer
Dim AWP As Integer
Dim Brand As Integer

Dim cmd As ADODB.Command


    Select Case Index
        Case 0: 'print current transaction
            If Me.tagData > 0 Then
                frmTxt$ = "{transaction_file.transaction_number} = " & Me.tagData & ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                frmGrpTxt = ""
                rptTitle = "Transaction # " & Me.tagData & ""
                rptName = gRPTDIR & "curr_trans.rpt"
                Exit Sub
            End If
        Case 1:     'daily transaction journal
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "Accounts Receivable Daily Transaction Journal"
            frmJourRpt.tagData = "R"
            frmJourRpt.Show vbModal
        Case 3:     'open receivables
            LoadVBForm frmOpenItem
            frmOpenItem.Tag = "R"
            frmOpenItem.Caption = "Open Receivables"
            frmOpenItem.DTPick.Visible = True
            frmOpenItem.lbl(2).Visible = True
            frmOpenItem.chk.Visible = True
            frmOpenItem.fme.Visible = True
            frmOpenItem.lbl(3).Visible = False
            frmOpenItem.cmbCustMarket.Visible = False
            frmOpenItem.lbl(4).Visible = False
            frmOpenItem.cmbCur.Visible = False
            frmOpenItem.fra(2).Visible = False
            frmOpenItem.Show vbModal
        Case 4:     'Aged Receivables
            LoadVBForm frmOpenItem
            frmOpenItem.Tag = "R1"
            frmOpenItem.Caption = "Aged Receivables"
            frmOpenItem.lbl(3).Visible = False
            frmOpenItem.cmbCustMarket.Visible = False
            frmOpenItem.lbl(4).Visible = False
            frmOpenItem.cmbCur.Visible = False
            frmOpenItem.chk.Visible = True
            frmOpenItem.chk.Value = vbChecked
            frmOpenItem.fra(2).Visible = False
            frmOpenItem.Show vbModal
        Case 5: 'open item reservation statement
            LoadVBForm frmOpenItem
            frmOpenItem.Tag = "R2"
            frmOpenItem.Caption = "Open Item Reservation Statement"
            frmOpenItem.lbl(3).Visible = False
            frmOpenItem.cmbCustMarket.Visible = False
            frmOpenItem.lbl(4).Visible = False
            frmOpenItem.cmbCur.Visible = False
            frmOpenItem.fra(2).Visible = False
            frmOpenItem.Show vbModal
        Case 7: 'Outstanding Deposits
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "Outstanding Deposits"
            frmJourRpt.tagData = "OD"
            frmJourRpt.Show vbModal   'last
        Case 8: 'deposit slip
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "Deposit Slip Report"
            frmJourRpt.tagData = "H"
            frmJourRpt.Show vbModal   'last
        Case 10: 'banking reports
            LoadVBForm frmBankRpts
            frmBankRpts.Show vbModal
        Case 11: 'balance outstanding reports
            LoadVBForm frmRptBal
            frmRptBal.Show vbModal
        Case 12:     'debtors statement
            Unload frmOpenItem
            LoadVBForm frmOpenItem
            frmOpenItem.Tag = "DS"
            frmOpenItem.Caption = "Debtors Statement"
            frmOpenItem.lbl(0).Visible = True
            frmOpenItem.lstJour.Visible = True
            frmOpenItem.lbl(5).Visible = True
            frmOpenItem.cmbJType.Visible = True
            frmOpenItem.fra(1).Visible = False
            frmOpenItem.lbl(2).Visible = False
            frmOpenItem.DTPick.Visible = False
            frmOpenItem.chk.Visible = False
            frmOpenItem.lbl(3).Visible = True
            frmOpenItem.cmbCustMarket.Visible = True
            frmOpenItem.lbl(4).Visible = False
            frmOpenItem.cmbCur.Visible = False
            frmOpenItem.fra(2).Visible = True
            frmOpenItem.Show vbModal
        Case 13:     'Detailed Debtors History
            LoadVBForm frmOpenItem
            frmOpenItem.Tag = "R3"
            frmOpenItem.Caption = "Detailed Debtors History"
            frmOpenItem.lbl(0).Visible = True
            frmOpenItem.lstJour.Visible = True
            frmOpenItem.lbl(5).Visible = False
            frmOpenItem.cmbJType.Visible = False
            frmOpenItem.lbl(3).Visible = False
            frmOpenItem.cmbCustMarket.Visible = False
            frmOpenItem.fra(1).Visible = False
            frmOpenItem.chk.Visible = False
            frmOpenItem.lbl(4).Visible = False
            frmOpenItem.cmbCur.Visible = False
            frmOpenItem.lbl(2).Visible = True
            frmOpenItem.DTPick.Visible = True
            frmOpenItem.lbl(6).Visible = True
            frmOpenItem.lbl(7).Visible = True
            frmOpenItem.dtDbtDate(0).Visible = True
            frmOpenItem.dtDbtDate(1).Visible = True
            frmOpenItem.dtDbtDate(0).enabled = False
            frmOpenItem.dtDbtDate(1).enabled = False
            frmOpenItem.chk1.Visible = True
            frmOpenItem.fra(2).Visible = False
            frmOpenItem.Show vbModal
        Case 14: 'Monthly Balance Due Report
            frmMthBalDue.Show vbModal
        Case 16: 'Account Reconciliation Report
            frmAcctRecon2.Show vbModal
        Case 17: 'Print Invoice
            With cib
                .BoxCaption = "Enter Reservation#"
                .BoxPromptText = "Please Enter a reservation number:"
                .BoxDataType = ibxLongInteger
                .ShowDataTypeDescription = False
                .InputBoxValue "", i, m
            End With
            If m <> vbCancel Then
                If i > 0 Then
                    ReDim param(8)
                    param(1) = ""
                    param(2) = ""
                    param(3) = ""
                    param(4) = ""
                    param(5) = ""
                    param(6) = 0
                    param(7) = "N"
                    param(8) = 0
                
                    If MsgBox("Display Open Item Balances in Invoice?", vbYesNo, "Invoice - Open Item Balance") = vbYes Then
                        param(7) = "Y"
                    End If
                    
                    frmTxt$ = "{trip_header_view.trip_id} = " & CLng(i)
                    
                    ANT = False
                    AWP = False
                    
                    Brand = 1
                    ' APP-4245
                    txtSQL$ = "SELECT brand, department_id FROM dbo.trip_header_view (nolock) WHERE trip_id = " & CLng(i)
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If Not IsNull(RECSET(0)("brand")) Then
                            Brand = RECSET(0)("brand")
                        End If
                    End If
                    
                    'KC Mod 1794 7/7/5
                    'If Hampton office and customer is NZ, print NZ invoice.
                    Office = gOffID
                    ' APP-4245 Start
                    If RECSET(0)("department_id") = "105" And (Brand = 10 Or Brand = 20) Then Office = 18
                    ' APP-4245 End
                    If Office = 1 Or Office = 14 Then 'if hampton or Connections office
                        Set cmd = New ADODB.Command
                        cmd.ActiveConnection = gDB
                        cmd.CommandText = "usp_get_cust_country_from_trip_header"
                        cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, , CLng(i))
                        cmd.Parameters.Append cmd.CreateParameter("@country", adSmallInt, adParamOutput, , 0)
                        cmd.Parameters.Append cmd.CreateParameter("@market", adSmallInt, adParamOutput, , 0)
                        cmd.Execute Options:=adExecuteNoRecords
                        Country = cmd(1).Value
                        Market = cmd(2).Value
                        Set cmd = Nothing
                        If (Brand <> 13 Or Office = 1) And (Country = 79) Then  'NZ
                            Office = 7
                        'KC 9 Oct 2006
                        'Mod 2166
                        'If customer is in US/Canada, get LA invoice
                        'KC Mod 2407, 5 July 2007
                        'add Brazil, Mexico, and Argentina
                        ElseIf (Brand <> 13 Or Office = 1) And (Country = 1 Or Country = 46 Or Country = 45 Or Country = 70 Or Country = 95) Then   'USA/Canada
                            Office = 9
                        'KC 16 July 2006
                        'Mod 2037
                        'If UK/Europe/German market code, get UK invoice
                        ElseIf (Brand <> 13 Or Office = 1) And (Market = 7 Or Market = 8 Or Market = 9) Then
                            'Market in UK, Europe, or Germany
                            Office = 8
                        End If
                    ElseIf Office = 18 Then
                        ' #APP-2915
                        txtSQL$ = "SELECT DISTINCT brand_id FROM dbo.fit_trip_detail_supplier (nolock) WHERE trip_id = " & CLng(i) & " AND brand_id = 20"
                        'txtSQL$ = "SELECT distinct tour_classification_id FROM fit_trip_detail_supplier WHERE trip_id = " & CLng(i) & " AND tour_classification_id = 47"
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            If Not IsNull(RECSET(0)("brand_id")) Then
                                ANT = True
                            End If
                        End If
                    'All Ways Travel office
                    ElseIf Office = 20 Then
                        If Brand = 10 Then
                            AWP = False
                        Else
                            AWP = True
                        End If
                    End If
                    'For Top Deck Bookings there is a visa page which is required
                    'to be printed along with the invoice.
                    'The visa page is determined by a code in the comments field
                    'of a particular layour item, ie...Visa-HTAC
                    ' #810 - Remove from Invoices coding relating to 'VISA' KT 11/3/14
                    param(5) = ""
'                    txtSQL$ = "SELECT RTRIM(SUBSTRING(comments3, CHARINDEX('-', comments3) + 1, 50)) AS VisaCode FROM fit_trip_detail_supplier WHERE trip_id = " & CLng(i) & " AND supplier_type = 5 AND room_type_id = 198"
'                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                        Do Until RECSET(0).EOF
'                            If param(5) = "" Then
'                                param(5) = RECSET(0)("VisaCode")
'                            Else
'                                param(5) = param(5) + "-" + RECSET(0)("VisaCode")
'                            End If
'                            RECSET(0).MoveNext
'                        Loop
'                    End If
                    ReDim sort(0)
                    ReDim subfrmTxt(0)
                    frmGrpTxt = ""
                    rptTitle = "Invoice"
                    rptName = gRPTDIR & "invoice" & gCoID & "_" & Office
                    If ANT Then
                        rptName = rptName & "_ANT"
                    End If
                    If AWP Then
                        rptName = rptName & "_AWP"
                    End If
                    rptName = rptName & ".rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
            End If
    End Select
End Sub
Private Sub txtDesc_Change()
    If Not Loading Then Call calTotal
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    If Not Loading Then
        txtItem(Index).SelStart = 0
        txtItem(Index).SelLength = Len(txtItem(Index))
    End If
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
    If Not Loading Then
        Select Case Index
        Case 4:
            txtItem(4).Text = Format(txtItem(4).Text, "#0.00000000")
            Call calTotal
            
        Case 7:
            If Not IsNumeric(txtItem(7).Text) And Len(Trim(txtItem(7).Text)) > 0 Then
                txtItem(7).Text = ""
                Exit Sub
            End If
            
        End Select
        calTotal
    End If
End Sub
Private Sub calTotal()
Dim cur As Double
Dim Amt As Double

    If Len(Trim(txtItem(7).Text)) > 0 And Len(Trim(txtItem(4).Text)) > 0 Then
        Amt = Trim(txtItem(7).Text)     'Foreign Amount
        cur = Trim(txtItem(4).Text)     'Exchange Rate
        
        txtItem(7).Text = Format(txtItem(7).Text, "###0.00;-###0.00")
        
        If cur <= 0 Then
            txtItem(2).Text = txtItem(7).Text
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
            btnsel(6).enabled = True
        End If
    Else
        flemnu(6).enabled = False
        btnsel(6).enabled = False
    End If

End Sub
Private Sub loadDetails()
Dim app_local As Currency
Dim app_us As Currency
Dim rcds&
Dim i As Integer

    app_local = 0
    app_us = 0
    
    If UBound(detail_id) > 0 Then
        cmbComp.enabled = False
        cmbCurr.enabled = False
        txtItem(4).enabled = False
        cmbJour.enabled = False
        cmbJType.enabled = False
        
        Call CLEARGrid(grdTrans, "Acct #" & vbTab & "Ref" & vbTab & "Amount" & vbTab & "Description")
        
        'load grid, the first value is an ID and entered into the grid array
        grdTrans.Rows = UBound(detail_id) + 1
        grdTrans.col = 0
        For i = 1 To UBound(detail_id)
            grdTrans.RowData(i) = i
            grdTrans.TextMatrix(i, 1) = detail_id(i).account_number
            grdTrans.TextMatrix(i, 2) = detail_id(i).apply_to & "-" & detail_id(i).ref_number
            grdTrans.TextMatrix(i, 3) = Format(detail_id(i).app_local, "###0.00;-###0.00")
            grdTrans.TextMatrix(i, 4) = detail_id(i).Description
            
            app_local = app_local + detail_id(i).app_local
            app_us = app_us + detail_id(i).app_us
        Next i
        grdTrans.row = 1
    Else
        Call CLEARGrid(grdTrans, "Acct #" & vbTab & "Ref" & vbTab & "Amount" & vbTab & "Description")
        grdTrans.Rows = 2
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
Private Sub loadTrans()
Dim txtSQL$, f_year$
Dim rcds&
Dim i As Integer
Dim mnth As Integer
Dim iTrans As Long
Dim smsg_0 As String
Dim smsg_1 As String
Dim smsg_2 As String
Dim smsg_3 As String
Dim mLegSum As Currency
    
    mLegSum = 0
    If Val(tagData.Text) > 0 Then
        txtSQL$ = "SELECT transaction_number, transaction_date, company_code, "
        txtSQL$ = txtSQL$ & "journal_code, journal_type, "
        txtSQL$ = txtSQL$ & "supplier_customer, customer, supplier, "
        txtSQL$ = txtSQL$ & "name, currency_code, exchange, check_mco, "
        txtSQL$ = txtSQL$ & "gross, net, debit_credit, "
        txtSQL$ = txtSQL$ & "address_1, address_2, address_3, address_4, description, "
        txtSQL$ = txtSQL$ & "open_item , status1, rec_status, "
        txtSQL$ = txtSQL$ & "creator_id, creation_date, due_date, paid_amt, note "
        txtSQL$ = txtSQL$ & "FROM transaction_file "
        txtSQL$ = txtSQL$ & "WHERE transaction_number = " & Me.tagData
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtSQL$ = "SELECT type FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Format(RECSET(1)("type")) <> "R" Then
                    Call flemnu_Click(0)
                    Exit Sub
                End If
            Else
                Call flemnu_Click(0)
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
            
            lstMsg.clear
            If RECSET(0)("paid_amt") <> 0 Then      'if any payments have been made, show partial payments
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
            txtSQL$ = "SELECT account_number FROM balance"
            txtSQL$ = txtSQL$ & " WHERE company_code = " & RECSET(0)("company_code") & " AND month = " & mnth & " AND "
            txtSQL$ = txtSQL$ & " account_number = 'FISCAL' AND fiscal_year = '" & f_year & "'"
            If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                smsg_2 = "Closed"
            Else
                smsg_2 = "Open"
            End If
            lblMsg(2).Caption = smsg_2
                
            If RECSET(0)("rec_status") = "R" Then
                smsg_3 = "Reconciled"
            Else
                smsg_3 = "Not Reconciled"
            End If
            lblMsg(3).Caption = smsg_3
            lblMsg(4).Caption = RECSET(0)("creator_id")
            lblMsg(5).Caption = Format(RECSET(0)("creation_date"), "dMMMYY h:mmAMPM")
          
            Me.tagData = RECSET(0)("transaction_number")
            DTPick(0).Value = Format(RECSET(0)("transaction_date"), gDateFmt)
            
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            
            If cmbJType.ListCount > 0 Then
                Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            End If

            'The code below to set due date must be placed after the setting of cmbComp, cmbJour & cmbJType
            If Not vb6IsNull(RECSET(0)("due_date")) Then
                If CDate(RECSET(0)("due_date")) < CDate(RECSET(0)("transaction_date")) Then
                    DTPick(1).Value = Format(RECSET(0)("transaction_date"), gDateFmt)
                Else
                    DTPick(1).Value = Format(RECSET(0)("due_date"), gDateFmt)
                End If
            Else
                DTPick(1).Value = Format(RECSET(0)("transaction_date"), gDateFmt)
            End If
            
            trans_ref.cust_sup = RECSET(0)("supplier_customer")
            If RECSET(0)("supplier_customer") = "C" Then
                trans_ref.cust_sup_id = RECSET(0)("customer")
            Else
                trans_ref.cust_sup_id = RECSET(0)("supplier")
            End If
            trans_ref.Name = Trim$(RECSET(0)("name"))
            txtRef.Text = trans_ref.Name
            trans_ref.address_1 = Trim$(RECSET(0).fields(15).Value)
            trans_ref.address_2 = Trim$(RECSET(0).fields(16).Value)
            trans_ref.address_3 = Trim$(RECSET(0).fields(17).Value)
            trans_ref.address_4 = Trim$(RECSET(0).fields(18).Value)

            Call ChooseText_wDash(cmbCurr, Format(RECSET(0)("currency_code")))
            txtItem(4).Text = Format(RECSET(0)("exchange"), "#0.00000000")
            txtItem(5).Text = Format(RECSET(0)("check_mco"))
            txtItem(2).Text = Format(RECSET(0)("net"), "###0.00;-###0.00")
            txtItem(1).Text = Format(RECSET(0)("note"))
            txtDesc.Text = Format(RECSET(0)("description"))
            'Pull app_local from leg=0
            txtSQL = "SELECT app_local FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(7).Text = RECSET(0)("app_local")
            End If
        Else
            Call flemnu_Click(0)
            Exit Sub
        End If
    Else
        txtSQL$ = "SELECT company_code, journal_code, journal_type, supplier_customer, customer, supplier, name, currency_code, exchange, check_mco, debit_credit, description, due_date, address_1, address_2, address_3, address_4, net, net_us FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'R' AND leg_number = -1"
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
            
            txtItem(4).Text = Format(RECSET(0)("exchange"), "##.00000000")
            txtItem(5).Text = RECSET(0)("check_mco")
            txtItem(1).Text = ""
            txtItem(7).Text = Format(RECSET(0)("net"), "###0.00;-###0.00")
            txtItem(2).Text = Format(RECSET(0)("net_us"), "###0.00;-###0.00")
            txtDesc.Text = "" & RECSET(0)("description")
            
            DTPick(1).Value = Format(RECSET(0)("due_date"), gDateFmt)
        End If
    End If
    
    txtSQL$ = "SELECT leg_number, debit_credit, account_number, apply_to, ref_number, description, transaction_type, app_local, app_us, created_by FROM "
    If Val(Me.tagData) > 0 Then
        txtSQL$ = txtSQL$ & "transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number > 0 ORDER by leg_number"
    Else
        txtSQL$ = txtSQL$ & "temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'R' AND leg_number > 0 ORDER by leg_number"
    End If
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        If Val(Me.tagData) > 0 Then
            ReDim detail_id(rcds&)
            ReDim orig_id(rcds&)
            For i = 1 To rcds&
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).transaction_type = RECSET(0)("transaction_type")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                detail_id(i).created_by = RECSET(0)("created_by")
                
                orig_id(i).leg_number = RECSET(0)("leg_number")
                orig_id(i).debit_credit = RECSET(0)("debit_credit")
                orig_id(i).account_number = RECSET(0)("account_number")
                orig_id(i).apply_to = RECSET(0)("apply_to")
                orig_id(i).transaction_type = RECSET(0)("transaction_type")
                orig_id(i).ref_number = RECSET(0)("ref_number")
                orig_id(i).Description = RECSET(0)("description")
                orig_id(i).app_local = RECSET(0)("app_local")
                orig_id(i).app_us = RECSET(0)("app_us")
                orig_id(i).created_by = RECSET(0)("created_by")
                
                RECSET(0).MoveNext
            Next i
        Else
            ReDim detail_id(rcds&)
            For i = 1 To rcds&
                detail_id(i).leg_number = RECSET(0)("leg_number")
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).transaction_type = RECSET(0)("transaction_type")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                detail_id(i).created_by = RECSET(0)("created_by")
                RECSET(0).MoveNext
            Next i
        End If
        loadDetails
    End If
    
End Sub

