VERSION 5.00
Begin VB.Form frmCompany 
   Caption         =   "Companies"
   ClientHeight    =   5550
   ClientLeft      =   2400
   ClientTop       =   1590
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5550
   ScaleWidth      =   9465
   Begin VB.Frame Frame2 
      Caption         =   "Company Details"
      Height          =   3495
      Left            =   120
      TabIndex        =   23
      Top             =   1920
      Width           =   9255
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   9
         Left            =   6960
         MaxLength       =   30
         TabIndex        =   9
         Top             =   960
         Width           =   2145
      End
      Begin VB.ComboBox cmbCur 
         Height          =   315
         Left            =   6960
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   6
         Top             =   960
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   5
         Top             =   600
         Width           =   3825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   4
         Top             =   240
         Width           =   3825
      End
      Begin VB.ComboBox cmbMonth 
         Height          =   315
         Left            =   6960
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   2055
      End
      Begin VB.Frame Frame3 
         Caption         =   "Bank Account Details"
         Enabled         =   0   'False
         Height          =   3015
         Left            =   1320
         TabIndex        =   29
         Top             =   480
         Visible         =   0   'False
         Width           =   5895
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   4
            Left            =   1200
            MaxLength       =   50
            TabIndex        =   10
            Top             =   240
            Width           =   3825
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   5
            Left            =   1200
            MaxLength       =   50
            TabIndex        =   11
            Top             =   600
            Width           =   3825
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   6
            Left            =   1200
            MaxLength       =   50
            TabIndex        =   12
            Top             =   960
            Width           =   3825
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   7
            Left            =   1200
            MaxLength       =   30
            TabIndex        =   13
            Top             =   1320
            Width           =   2145
         End
         Begin VB.TextBox txtItem 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   8
            Left            =   4800
            MaxLength       =   5
            TabIndex        =   14
            Top             =   1320
            Width           =   945
         End
         Begin VB.ComboBox cmbCountry 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox cmbState 
            Height          =   315
            Left            =   4440
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1680
            Width           =   1335
         End
         Begin VB.ListBox lstAccounts 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   840
            Left            =   1200
            TabIndex        =   17
            Top             =   2040
            Width           =   3495
         End
         Begin VB.CommandButton optAccNo 
            Caption         =   "&Add"
            Height          =   375
            Index           =   0
            Left            =   4800
            TabIndex        =   18
            Top             =   2040
            Width           =   735
         End
         Begin VB.CommandButton optAccNo 
            Caption         =   "&Delete"
            Height          =   375
            Index           =   1
            Left            =   4800
            TabIndex        =   19
            Top             =   2520
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&Address 1:"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   37
            Top             =   240
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&Address 2:"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   36
            Top             =   600
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&Address 3:"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   35
            Top             =   960
            Width           =   855
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&City:"
            Height          =   255
            Index           =   8
            Left            =   480
            TabIndex        =   34
            Top             =   1320
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&PostCode/Zip:"
            Height          =   255
            Index           =   11
            Left            =   3600
            TabIndex        =   33
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&Country:"
            Height          =   255
            Index           =   10
            Left            =   240
            TabIndex        =   32
            Top             =   1710
            Width           =   735
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&State:"
            Height          =   255
            Index           =   9
            Left            =   3600
            TabIndex        =   31
            Top             =   1680
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Caption         =   "&Accounts:"
            Height          =   255
            Index           =   12
            Left            =   240
            TabIndex        =   30
            Top             =   2040
            Width           =   735
         End
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Tax #:"
         Height          =   255
         Index           =   13
         Left            =   6120
         TabIndex        =   38
         Top             =   960
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Currency:"
         Height          =   255
         Index           =   0
         Left            =   6000
         TabIndex        =   28
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Fiscal Month Begins:"
         Height          =   255
         Index           =   4
         Left            =   5280
         TabIndex        =   27
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 2:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   26
         Top             =   960
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Address 1:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   25
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Name:"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   24
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   5
      Left            =   8040
      TabIndex        =   21
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   8040
      TabIndex        =   20
      Top             =   480
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "List of Companies"
      Height          =   1815
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   5655
      Begin VB.CommandButton optsel 
         Caption         =   "&Modify"
         Height          =   375
         Index           =   2
         Left            =   4680
         TabIndex        =   3
         Top             =   1200
         Width           =   855
      End
      Begin VB.CommandButton optsel 
         Caption         =   "&Delete"
         Height          =   375
         Index           =   1
         Left            =   4680
         TabIndex        =   2
         Top             =   720
         Width           =   855
      End
      Begin VB.CommandButton optsel 
         Caption         =   "&Add"
         Height          =   375
         Index           =   0
         Left            =   4680
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
      Begin VB.ListBox lstComp 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1425
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   4455
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Frame3(Bank Account Details is not used anymore. This may be deleted at a later stage."
      ForeColor       =   &H000000FF&
      Height          =   975
      Left            =   6000
      TabIndex        =   39
      Top             =   360
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   9720
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9720
      Y1              =   0
      Y2              =   0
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
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmCompany"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbCountry_Click()
Dim txtSQL$
    
    txtSQL$ = "SELECT state_id, state_name FROM state WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " ORDER BY state_name"
    Call LoadBox(cmbState, txtSQL$, 0)
    
    If Loading Then Exit Sub
    If prvModify Then
        flemnu(0).enabled = True
        btnSel(0).enabled = True
    End If
End Sub
Private Sub cmbCur_Click()
    If Loading Then Exit Sub
    If gMODIFY = True Then
        If lstComp.ListIndex > -1 Then
            If prvModify Then
                btnSel(0).enabled = True
                flemnu(0).enabled = True
            End If
        End If
    End If
End Sub
Private Sub cmbMonth_Click()
    If Loading Then Exit Sub
    If gMODIFY = True Then
        If lstComp.ListIndex > -1 Then
            If prvModify Then
                btnSel(0).enabled = True
                flemnu(0).enabled = True
            End If
        End If
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, comp$, sCur$
Dim company_id As Long
Dim cmpold As Long
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
Dim bank_state_id As Long
Dim bank_country_id As Long
Dim x As Integer
Dim i&
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0:         'Save
        If Len(txtItem(1).Text) < 1 Then
            MsgBox ("You must enter a Company Name.")
            Exit Sub
        End If
        
        'Save currency code
        If cmbCur.ListIndex = 0 Then
            sCur$ = ""
        Else
            sCur$ = mId(cmbCur.List(cmbCur.ListIndex), 1, InStr(1, cmbCur.List(cmbCur.ListIndex), "-") - 2)
        End If
        
        'Save bank details state
        If cmbState.ListIndex > -1 Then
            bank_state_id = Format(cmbState.ItemData(cmbState.ListIndex))
        Else
            bank_state_id = Format(0)
        End If
        
        'Save bank details country
        If cmbCountry.ListIndex > -1 Then
            bank_country_id = Format(cmbCountry.ItemData(cmbCountry.ListIndex))
        Else
            bank_country_id = Format(0)
        End If

        gDB.BeginTrans
        If gMODIFY Then
            txtSQL$ = "UPDATE company SET company_name = '" & FixQuote(Trim$(txtItem(1).Text)) & "', address1 = '" & FixQuote(Trim$(txtItem(2).Text)) & "', address2 = '" & FixQuote(Trim$(txtItem(3).Text)) & "', fiscal_mo_begin = " & cmbMonth.ItemData(cmbMonth.ListIndex) & ", currency_code = '" & sCur$ & "', abn_vat = '" & Trim$(txtItem(9).Text) & "', bank_address1 = '" & FixQuote(Trim$(txtItem(4).Text)) & "', bank_address2 = '" & FixQuote(Trim$(txtItem(5).Text)) & "', bank_address3 = '" & FixQuote(Trim$(txtItem(6).Text)) & "', bank_city = '" & FixQuote(Trim$(txtItem(7).Text)) & "', bank_zip = '" & FixQuote(Trim$(txtItem(8).Text)) & "', bank_state_id = " & bank_state_id & ", bank_country_id = " & bank_country_id & " WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            'Delete bank account details
            txtSQL$ = "DELETE FROM company_bank_accounts WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            'Insert bank account details
            If lstAccounts.ListCount > 0 Then
                For x = 0 To lstAccounts.ListCount - 1
                    txtSQL$ = "INSERT INTO company_bank_accounts (company_code, account_id, account_name) VALUES (" & lstComp.ItemData(lstComp.ListIndex) & ", " & x & ", '" & lstAccounts.List(x) & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next x
            End If
        Else
            txtSQL$ = "SELECT company_code FROM company ORDER by company_code DESC"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                company_id = RECSET(0).fields(0).Value + 1
            Else
                company_id = 1
            End If
            btnSel(0).Tag = company_id
            txtSQL$ = "INSERT INTO company (company_code, company_name, address1, address2, fiscal_mo_begin, currency_code, abn_vat, bank_address1, bank_address2, bank_address3, bank_city, bank_zip, bank_state_id, bank_country_id) VALUES (" & company_id & ", '" & Trim$(txtItem(1).Text) & "',  '" & Trim$(txtItem(2).Text) & "','" & Trim$(txtItem(3).Text) & "', " & cmbMonth.ItemData(cmbMonth.ListIndex) & ", '" & mId(cmbCur.List(cmbCur.ListIndex), 1, InStr(1, cmbCur.List(cmbCur.ListIndex), "-") - 1) & "','" & Trim$(txtItem(9).Text) & "','" & Trim$(txtItem(4).Text) & "','" & Trim$(txtItem(5).Text) & "','" & Trim$(txtItem(6).Text) & "','" & Trim$(txtItem(7).Text) & "','" & Trim$(txtItem(8).Text) & "'," & bank_state_id & "," & bank_country_id & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            'Delete bank account details
            txtSQL$ = "DELETE FROM company_bank_accounts WHERE company_code = " & company_id
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            'Insert bank account details
            If lstAccounts.ListCount > 0 Then
                For x = 0 To lstAccounts.ListCount - 1
                    txtSQL$ = "INSERT INTO company_bank_accounts (company_code, account_id, account_name) VALUES (" & company_id & ", " & x & ", '" & lstAccounts.List(x) & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next x
            End If
        End If
        gDB.CommitTrans
        MsgBox "Your data was successfully saved.", vbInformation, GetAppTitle
        gMODIFY = False
        LoadCompanies
        btnSel(0).enabled = False
        flemnu(0).enabled = False
        
    Case 1:         'Save As
        If MsgBox("This will Copy all Accounts and Journals to a new Company.  Are you sure you want to Continue?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        cmpold = lstComp.ItemData(lstComp.ListIndex)
        With cib
            .BoxCaption = "Save Company As"
            .BoxPromptText = "Enter a New Company Name:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue cmpold, comp$, m
        End With
        If m <> vbCancel Then
            If Len(Trim$(comp$)) > 0 Then
                txtItem(1).Text = comp$
                For i& = 1 To 9
                    txtItem(i&).Text = ""
                Next i&
                gMODIFY = False
                With cib
                    .BoxCaption = "Save Company As"
                    .BoxPromptText = "Enter a New Company Name:"
                    .BoxDataType = ibxText
                    .ShowDataTypeDescription = False
                    .InputBoxValue cmpold, comp$, m
                End With
                If m <> vbCancel Then
                    If Len(Trim$(comp$)) > 0 Then
                        Call flemnu_Click(0)
                        gDB.BeginTrans
                        txtSQL$ = "INSERT INTO gl (company_code, account_number, description, debit_credit, statement, equivalent_export, active, GLCompanyID, NaturalAccountNo, CostCentre, Product) SELECT " & btnSel(0).Tag & ", account_number, description, debit_credit, statement, equivalent_export, active, GLCompanyID, NaturalAccountNo, CostCentre, Product FROM gl WHERE company_code = " & cmpold
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        txtSQL$ = "INSERT INTO journal (company_code, journal_code, description, account_number, debit_credit, type, open_sw) SELECT " & btnSel(0).Tag & ", journal_code, description, account_number, debit_credit, type, open_sw FROM journal WHERE company_code = " & cmpold
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        txtSQL$ = "INSERT INTO journal_type (company_code, journal_code, journal_type, description) SELECT " & btnSel(0).Tag & ", journal_code, journal_type, description FROM journal_type WHERE company_code = " & cmpold
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        gDB.CommitTrans
                    End If
                End If
            End If
        End If
    Case 3:         'print
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt = ""
        rptTitle = "Companies"
        rptName = gRPTDIR & "company.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 5:         'Close
        gMODIFY = False
        Unload Me
    End Select
End Sub
Private Sub Form_Activate()
    Loading = False
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.flemnu(0).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.btnSel(0).enabled = prvModify
    Me.optSel(0).enabled = prvModify
    Me.optSel(2).enabled = prvModify
    Me.optSel(1).enabled = prvDelete
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    
    optAccNo(0).enabled = False
    optAccNo(1).enabled = False
     
    'Load Month combo box
    cmbMonth.AddItem "January"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 1
    cmbMonth.AddItem "February"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 2
    cmbMonth.AddItem "March"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 3
    cmbMonth.AddItem "April"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 4
    cmbMonth.AddItem "May"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 5
    cmbMonth.AddItem "June"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 6
    cmbMonth.AddItem "July"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 7
    cmbMonth.AddItem "August"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 8
    cmbMonth.AddItem "September"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 9
    cmbMonth.AddItem "October"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 10
    cmbMonth.AddItem "November"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 11
    cmbMonth.AddItem "December"
    cmbMonth.ItemData(cmbMonth.NewIndex) = 12
    cmbMonth.ListIndex = 0
    
    'Load Currency combo box
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(cmbCur, txtSQL, 0, "[None]")
        
    'Load Country combo box
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER by country_name"
    Call LoadBox_wText(cmbCountry, txtSQL$, 0, " ")

    LoadCompanies
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstComp_Click()
Dim txtSQL$

    If lstComp.ListIndex > -1 Then
        txtSQL = "SELECT company_code, company_name, address1, address2, fiscal_mo_begin, currency_code, abn_vat, bank_address1, bank_address2, bank_address3, bank_city, bank_state_id, bank_zip, bank_country_id FROM company WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtItem(1).Text = RECSET(0)("company_name")
            txtItem(2).Text = RECSET(0)("address1")
            txtItem(3).Text = RECSET(0)("address2")
            txtItem(4).Text = RECSET(0)("bank_address1")
            txtItem(5).Text = RECSET(0)("bank_address2")
            txtItem(6).Text = RECSET(0)("bank_address3")
            txtItem(7).Text = RECSET(0)("bank_city")
            txtItem(8).Text = RECSET(0)("bank_zip")
            txtItem(9).Text = RECSET(0)("abn_vat")
            Call ChooseItem(cmbMonth, RECSET(0)("fiscal_mo_begin"))
            If Not vb6IsNull(RECSET(0)("currency_code")) Then
                Call ChooseText_wDash(cmbCur, RECSET(0)("currency_code"))
            Else
                cmbCur.ListIndex = 0
            End If
            Call ChooseItem(cmbCountry, RECSET(0)("bank_country_id"))
            Call ChooseItem(cmbState, RECSET(0)("bank_state_id"))
            
            txtSQL = "SELECT account_id, account_name FROM company_bank_accounts WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Call LoadBox(lstAccounts, txtSQL, 0)
            End If
        End If
        
        flemnu(0).enabled = False
        btnSel(0).enabled = False
    End If
    
End Sub
Private Sub optAccNo_Click(Index As Integer)
Dim Account As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    If Index = 0 Then
        With cib
            .BoxCaption = "Account Description"
            .BoxPromptText = "Enter Account# and Description:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", Account, m
        End With
        If m <> vbCancel Then
            If Len(Trim$(Account)) > 0 Then
                lstAccounts.AddItem Account
                lstAccounts.ItemData(lstAccounts.NewIndex) = Val(lstAccounts.ListCount + 1)
            End If
        End If
    Else
        If lstAccounts.ListIndex < 0 Then Exit Sub
        If lstAccounts.ListCount = 1 Then
            lstAccounts.clear
        Else
            lstAccounts.RemoveItem (lstAccounts.ListIndex)
            lstAccounts.ListIndex = 0
        End If
    End If
End Sub
Private Sub loadBankAccounts()
    Dim txtSQL$
    txtSQL$ = "SELECT account_id, account_name FROM company_bank_accounts ORDER BY account_id"
    Call LoadBox(lstAccounts, txtSQL, 0)
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i&
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = False
        For i& = 1 To 9
            txtItem(i&).Text = ""
        Next i&
        lstAccounts.clear
        cmbMonth.ListIndex = 0
        cmbCountry.ListIndex = 0
        btnSel(0).enabled = True
        flemnu(0).enabled = True
        optAccNo(0).enabled = True
        optAccNo(1).enabled = True
        txtItem(1).SetFocus
    Case 1:     'Delete
        txtSQL = "SELECT account_number FROM gl WHERE company_code= " & lstComp.ItemData(lstComp.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("There are accounts assiciated with this company exist in the system.  Please delete accounts first. ", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If lstComp.ListIndex > -1 Then
            If MsgBox("This will DELETE all Company Information.  It is highly recommended that you DO NOT DELETE this information.  Are you sure you want to DELETE this Company?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            
            txtSQL = "DELETE FROM company WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            'Delete bank account details
            txtSQL$ = "DELETE FROM company_bank_accounts WHERE company_code = " & lstComp.ItemData(lstComp.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            Call MsgBox("Your data was successfully deleted.", vbOKOnly, GetAppTitle)
            
            LoadCompanies
            flemnu(0).enabled = False
            btnSel(0).enabled = False
            optAccNo(0).enabled = False
            optAccNo(1).enabled = False
        End If
    Case 2:     'Modify
        gMODIFY = True
        btnSel(0).enabled = True
        flemnu(0).enabled = True
        optAccNo(0).enabled = True
        optAccNo(1).enabled = True
        txtItem(1).SetFocus
    End Select
    
End Sub
Private Sub optsel_Click(Index As Integer)
    optmnu_Click (Index)
End Sub
Private Sub LoadCompanies()
Dim txtSQL$
Dim i&
    lstComp.clear
    For i& = 1 To 9
        txtItem(i&).Text = ""
    Next i&
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox(lstComp, txtSQL, 0)
    If lstComp.ListCount > 0 Then
        optSel(1).enabled = prvDelete
        optSel(2).enabled = prvModify
    End If
    
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
