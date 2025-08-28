VERSION 5.00
Begin VB.Form frmDeptPayment 
   Caption         =   "Journal Defaults for Departments(Web ONLY)"
   ClientHeight    =   5280
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   6930
   LinkTopic       =   "Form1"
   ScaleHeight     =   5280
   ScaleWidth      =   6930
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "Delete"
      Height          =   375
      Index           =   1
      Left            =   600
      TabIndex        =   9
      Top             =   4680
      Width           =   975
   End
   Begin VB.ComboBox cmbPaymentType 
      Height          =   315
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1680
      Width           =   3135
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   5400
      TabIndex        =   8
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   3000
      TabIndex        =   7
      Top             =   4680
      Width           =   1095
   End
   Begin VB.ComboBox cmbDepartment 
      Height          =   315
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   3135
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   3135
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   690
      Width           =   3135
   End
   Begin VB.Frame fme 
      Height          =   1815
      Left            =   360
      TabIndex        =   13
      Top             =   2640
      Width           =   6135
      Begin VB.ComboBox cmbJour 
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         Top             =   240
         Width           =   3975
      End
      Begin VB.ComboBox cmbJourType 
         Height          =   315
         Left            =   1920
         TabIndex        =   5
         Top             =   600
         Width           =   3975
      End
      Begin VB.ComboBox cmbAccount 
         Height          =   315
         Left            =   1920
         TabIndex        =   6
         Top             =   1320
         Width           =   3975
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   1
         X1              =   240
         X2              =   6000
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Line Line1 
         Index           =   0
         X1              =   240
         X2              =   6000
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Credit"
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
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   19
         Top             =   1320
         Width           =   510
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Debit"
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
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   18
         Top             =   480
         Width           =   465
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Journal"
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   16
         Top             =   270
         Width           =   615
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Journal Type"
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   15
         Top             =   630
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Account"
         Height          =   255
         Index           =   3
         Left            =   840
         TabIndex        =   14
         Top             =   1320
         Width           =   975
      End
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   6840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      Index           =   0
      X1              =   0
      X2              =   6600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Web Apply Payment Type :"
      Height          =   255
      Index           =   10
      Left            =   240
      TabIndex        =   20
      Top             =   1680
      Width           =   1935
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Default journal entries when this department applies payment over the web :"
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
      Index           =   3
      Left            =   240
      TabIndex        =   17
      Top             =   2400
      Width           =   6495
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Department :"
      Height          =   255
      Index           =   2
      Left            =   1200
      TabIndex        =   12
      Top             =   1230
      Width           =   975
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Operational Office:"
      Height          =   255
      Index           =   1
      Left            =   720
      TabIndex        =   11
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Accounting Company:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   10
      Top             =   270
      Width           =   1695
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Exit"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmDeptPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim txtSQL              As String

Private Sub cmbAccount_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If cmbCompany.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbAccount.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbAccount.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND active = 1 AND account_number like '" & Trim$(FixQuote(cmbAccount.Text)) & "%' ORDER BY acc_no"
        Call LoadBox(cmbAccount, txtSQL$, 0)
    End If
End Sub
Private Sub cmbAccount_LostFocus()
    If Loading Then Exit Sub
    If cmbCompany.ListIndex < 0 Then Exit Sub
    If cmbAccount.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbAccount.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND active = 1 AND account_number like '" & Trim$(FixQuote(cmbAccount.Text)) & "%' ORDER BY acc_no"
    Call LoadBox(cmbAccount, txtSQL$, 0)
End Sub
Private Sub cmbCompany_Click()
    If Loading Then Exit Sub
    
    If cmbCompany.ListIndex > -1 Then
        cmbDepartment.ListIndex = -1
        cmbPaymentType.ListIndex = -1
        cmbJour.clear
        cmbJourType.clear
        cmbAccount.clear
        
        txtSQL$ = "SELECT office_id, office_name FROM office WHERE office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
        Call LoadBox(cmbOffice, txtSQL$, -1)
        
    End If
End Sub
Private Sub cmbDepartment_Click()
Dim i As Integer
    
    If cmbDepartment.ListIndex > -1 Then
        cmbPaymentType.ListIndex = -1
        cmbJour.clear
        cmbJourType.clear
        cmbAccount.clear
    End If
End Sub
Private Sub cmbJour_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        If cmbJour.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbJour.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND journal_code like '" & Trim$(FixQuote(cmbJour.Text)) & "%'"
        Call LoadBox(cmbJour, txtSQL$, 0)
    End If
End Sub
Private Sub cmbJour_LostFocus()
    If Loading Then Exit Sub
    If cmbJour.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbJour.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND journal_code like '" & Trim$(FixQuote(cmbJour.Text)) & "%'"
    Call LoadBox(cmbJour, txtSQL$, 0)

End Sub
Private Sub cmbJourType_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If cmbJour.ListIndex < 0 Then Exit Sub
    If KeyAscii = 13 Then
        If cmbJourType.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbJourType.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND journal_code = '" & Left$(Trim$(cmbJour.Text), (InStr(cmbJour.Text, "-")) - 1) & "' AND journal_type like '" & Trim$(FixQuote(cmbJourType.Text)) & "%'"
        Call LoadBox(cmbJourType, txtSQL$, 0)
    End If
End Sub
Private Sub cmbJourType_LostFocus()
    If Loading Then Exit Sub
    If cmbJour.ListIndex < 0 Then Exit Sub
    If cmbJourType.ListIndex >= 0 Then Exit Sub
    If Len(Trim$(cmbJourType.Text)) <= 0 Then Exit Sub
    txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND journal_code = '" & Left$(Trim$(cmbJour.Text), (InStr(cmbJour.Text, "-")) - 1) & "' AND journal_type like '" & Trim$(FixQuote(cmbJourType.Text)) & "%'"
    Call LoadBox(cmbJourType, txtSQL$, 0)
End Sub
Private Sub cmbOffice_Click()
Dim i As Integer
    If cmbOffice.ListIndex > -1 Then
        cmbPaymentType.ListIndex = -1
        'Load Department combo box
        txtSQL$ = "SELECT department_id, department FROM department WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
        Call LoadBox(cmbDepartment, txtSQL$, -1)
        'Load Payment Type combo box
        txtSQL$ = "SELECT web_pay_type, web_pay_desc FROM web_payment_types WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY web_pay_desc"
        Call LoadBox(cmbPaymentType, txtSQL$, -1)
        cmbJour.clear
        cmbJourType.clear
        cmbAccount.clear
    End If
End Sub
Private Sub cmbPaymentType_Click()
    If cmbCompany.ListIndex > -1 And cmbOffice.ListIndex > -1 And cmbDepartment.ListIndex > -1 And cmbPaymentType.ListIndex > -1 Then
        txtSQL$ = "SELECT payment_method, journal_code + '-' + journal_code_desc AS journal_code_desc, journal_type + '-' + journal_type_desc AS journal_type_desc, account_number + '-' + account_number_desc As account_number_desc FROM dept_acct_payment_view WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND department_id = " & cmbDepartment.ItemData(cmbDepartment.ListIndex) & " AND payment_method = " & cmbPaymentType.ItemData(cmbPaymentType.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbJour.clear
            cmbJour.AddItem RECSET(0)("journal_code_desc")
            cmbJour.ItemData(cmbJour.NewIndex) = 0
            cmbJour.ListIndex = 0
            cmbJourType.clear
            cmbJourType.AddItem RECSET(0)("journal_type_desc")
            cmbJourType.ItemData(cmbJourType.NewIndex) = 0
            cmbJourType.ListIndex = 0
            cmbAccount.clear
            cmbAccount.AddItem RECSET(0)("account_number_desc")
            cmbAccount.ItemData(cmbAccount.NewIndex) = 0
            cmbAccount.ListIndex = 0
        Else
            cmbJour.clear
            cmbJourType.clear
            cmbAccount.clear
        End If
    End If
    
End Sub

Private Sub cmd_Click(Index As Integer)
Dim i As Integer
Dim journal As String
Dim journalType As String
Dim accountNo As String

    'Save data
    If Index = 0 Then
        If cmbCompany.ListIndex <= -1 Then
            Call MsgBox("Select a company.", vbExclamation, GetAppTitle)
            cmbCompany.SetFocus
            Exit Sub
        End If
        If cmbOffice.ListIndex <= -1 Then
            Call MsgBox("Select an office.", vbExclamation, GetAppTitle)
            cmbOffice.SetFocus
            Exit Sub
        End If
        If cmbDepartment.ListIndex <= -1 Then
            Call MsgBox("Select a department.", vbExclamation, GetAppTitle)
            cmbDepartment.SetFocus
            Exit Sub
        End If
        If cmbPaymentType.ListIndex <= -1 Then
            Call MsgBox("Select a payment type.", vbExclamation, GetAppTitle)
            cmbPaymentType.SetFocus
            Exit Sub
        End If
        
        If cmbJour.ListIndex <= -1 Then
            Call MsgBox("Select a journal.", vbExclamation, GetAppTitle)
            cmbJour.SetFocus
            Exit Sub
        End If
        If cmbJourType.ListIndex <= -1 Then
            Call MsgBox("Select a journal type.", vbExclamation, GetAppTitle)
            cmbJourType.SetFocus
            Exit Sub
        End If
        If cmbAccount.ListIndex <= -1 Then
            Call MsgBox("Select an account.", vbExclamation, GetAppTitle)
            cmbAccount.SetFocus
            Exit Sub
        End If
                    
        journal = Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1)
        journalType = Left$(cmbJourType.Text, InStr(cmbJourType.Text, "-") - 1)
        accountNo = Left$(cmbAccount.Text, InStr(cmbAccount.Text, "-") - 1)

        gDB.BeginTrans
        'Delete previous records for this department, and
        'Insert records for this department
        txtSQL$ = "DELETE FROM dept_acct_payment WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND department_id = " & cmbDepartment.ItemData(cmbDepartment.ListIndex) & " AND payment_method = " & cmbPaymentType.ItemData(cmbPaymentType.ListIndex)
        txtSQL$ = txtSQL$ & "; INSERT INTO dept_acct_payment (company_code, office_id, department_id, payment_method, journal_code, journal_type, account_number) "
        txtSQL$ = txtSQL$ & " VALUES (" & cmbCompany.ItemData(cmbCompany.ListIndex) & ", " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & cmbDepartment.ItemData(cmbDepartment.ListIndex) & ", " & cmbPaymentType.ItemData(cmbPaymentType.ListIndex) & ", '" & journal & "', '" & journalType & "', '" & accountNo & "')"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        Call MsgBox("Data was successfully saved!", vbOKOnly, GetAppTitle)
    'Delete record
    ElseIf Index = 1 Then
        If cmbCompany.ListIndex <= -1 Then
            Call MsgBox("Select a company.", vbExclamation, GetAppTitle)
            cmbCompany.SetFocus
            Exit Sub
        End If
        If cmbOffice.ListIndex <= -1 Then
            Call MsgBox("Select an office.", vbExclamation, GetAppTitle)
            cmbOffice.SetFocus
            Exit Sub
        End If
        If cmbDepartment.ListIndex <= -1 Then
            Call MsgBox("Select a department.", vbExclamation, GetAppTitle)
            cmbDepartment.SetFocus
            Exit Sub
        End If
        If cmbPaymentType.ListIndex <= -1 Then
            Call MsgBox("Select a payment type.", vbExclamation, GetAppTitle)
            cmbPaymentType.SetFocus
            Exit Sub
        End If
        
        If cmbJour.ListIndex <= -1 Then
            Call MsgBox("Select a journal.", vbExclamation, GetAppTitle)
            cmbJour.SetFocus
            Exit Sub
        End If
        If cmbJourType.ListIndex <= -1 Then
            Call MsgBox("Select a journal type.", vbExclamation, GetAppTitle)
            cmbJourType.SetFocus
            Exit Sub
        End If
        If cmbAccount.ListIndex <= -1 Then
            Call MsgBox("Select an account.", vbExclamation, GetAppTitle)
            cmbAccount.SetFocus
            Exit Sub
        End If
            
        If MsgBox("Are you sure you want to Delete these default details for this Payment Method?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        journal = Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1)
        journalType = Left$(cmbJourType.Text, InStr(cmbJourType.Text, "-") - 1)
        accountNo = Left$(cmbAccount.Text, InStr(cmbAccount.Text, "-") - 1)
                
        gDB.BeginTrans
        'Delete previous records for this department, and
        'Insert records for this department
        txtSQL$ = "DELETE FROM dept_acct_payment WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND department_id = " & cmbDepartment.ItemData(cmbDepartment.ListIndex) & " AND payment_method = " & cmbPaymentType.ItemData(cmbPaymentType.ListIndex)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Data cannot be deleted!", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            gDB.CommitTrans
            cmbJour.clear
            cmbJourType.clear
            cmbAccount.clear
            Call MsgBox("Data was deleted!", vbOKOnly, GetAppTitle)
        End If
    Else    'exit
        Unload Me
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String

Select Case Index
    Case 0:
        frmTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Web Default Journals"
        rptName = gRPTDIR & "dept_journals.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 1:
        Unload Me
    Case Else:
        Exit Sub
End Select

End Sub
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Me.cmd(0).enabled = prvModify
    Me.cmd(1).enabled = prvDelete
End Sub
Private Sub Form_Load()
    Loading = True
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_name"
    'Load company combo box
    Call LoadBox(cmbCompany, txtSQL$, -1)
    Loading = False
End Sub

