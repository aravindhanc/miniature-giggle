VERSION 5.00
Begin VB.Form frmEOPbal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Set Initial Balance"
   ClientHeight    =   2970
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   4860
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   4860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtFY 
      Height          =   285
      Left            =   1920
      MaxLength       =   4
      TabIndex        =   13
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox txtBal 
      Height          =   285
      Left            =   1920
      TabIndex        =   10
      Top             =   2040
      Width           =   2775
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1680
      Width           =   2775
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   1320
      Width           =   2775
   End
   Begin VB.ComboBox cmbMonth 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   960
      Width           =   2775
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2775
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   2400
      TabIndex        =   11
      Top             =   2520
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   3600
      TabIndex        =   12
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Beginning Balance:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   9
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account #:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Balance &Type:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Month:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Fiscal Year:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Com&pany:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1455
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
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmEOPbal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub cmbAcct_Click()

    Call loadBalance
    
End Sub

Private Sub cmbComp_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT DISTINCT 0, account_number + '- ' + description FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
    Call LoadBox(cmbAcct, txtSQL$, 0)
    
End Sub

Private Sub cmbMonth_Click()

    Call loadBalance
    
End Sub

Private Sub cmbType_Click()

    Call loadBalance
    
End Sub

Private Sub cmd_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim Description As String
Dim statement As String
Dim debit_credit As String
Dim fiscal_month As Integer

    Select Case Index
    Case 0: 'save
        'validate data
        If Val(txtFY) < 1999 Then
            MsgBox "Please Check the fiscal Year", vbOKOnly, GetAppTitle
            txtFY.SetFocus
            Exit Sub
        End If
        If IsNumeric(txtBal) = False Then
            MsgBox "Please Check the Beginning Balance", vbOKOnly, GetAppTitle
            txtBal.SetFocus
            Exit Sub
        End If
        
        'Remove previous entry for this year and month
        txtSQL$ = "DELETE FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
        txtSQL$ = txtSQL$ & " AND fiscal_year = '" & Trim$(txtFY.Text) & "'"
        txtSQL$ = txtSQL$ & " AND account_number = '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "'"
        txtSQL$ = txtSQL$ & " AND month = " & cmbMonth.ItemData(cmbMonth.ListIndex) & " "
        txtSQL$ = txtSQL$ & " AND balance_type = '" & Left$(Trim$(cmbType.Text), 1) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        
        'retrieve information on this account
        txtSQL$ = "SELECT description, statement, debit_credit FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Description = RECSET(0)("description")
            statement = RECSET(0)("statement")
            debit_credit = RECSET(0)("debit_credit")
        Else
            MsgBox "Account does not exist in General Ledger", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        'retrieve fiscal beginning month for this company
        txtSQL$ = "SELECT fiscal_mo_begin FROM company WHERE company_code=" & cmbComp.ItemData(cmbComp.ListIndex) & ""
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            fiscal_month = RECSET(0)("fiscal_mo_begin")
        Else
            MsgBox "Fiscal Month is not set for company", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        'Retrieve all the years & months already setup
        'Insert a default record for this account into the BALANCE table for every year and month, if it does not already exist
        txtSQL$ = "SELECT DISTINCT fiscal_year, month FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY fiscal_year ASC, month ASC"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                txtSQL$ = "SELECT company_code FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim$(RECSET(0)("fiscal_year")) & "' AND account_number = '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "' AND balance_type = '" & Left$(Trim$(cmbType.Text), 1) & "' AND month = " & RECSET(0)("month")
                'Do nothing if it already exists
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                   'Do Nothing
                Else
                    'Insert a deafult record for this month and year
                    txtSQL$ = "INSERT INTO balance (company_code, fiscal_year, account_number,"
                    txtSQL$ = txtSQL$ & " month, beg_bal, balance_type, description, statement,"
                    txtSQL$ = txtSQL$ & " fiscal_mo_begin, debit_credit)"
                    txtSQL$ = txtSQL$ & " VALUES ("
                    txtSQL$ = txtSQL$ & "" & cmbComp.ItemData(cmbComp.ListIndex) & ","
                    txtSQL$ = txtSQL$ & " '" & RECSET(0)("fiscal_year") & "',"
                    txtSQL$ = txtSQL$ & " '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "',"
                    txtSQL$ = txtSQL$ & " " & RECSET(0)("month") & ","
                    txtSQL$ = txtSQL$ & " CONVERT(Money, '" & Trim$(txtBal.Text) & "'),"
                    txtSQL$ = txtSQL$ & " '" & Left$(Trim$(cmbType.Text), 1) & "',"
                    txtSQL$ = txtSQL$ & "'" & FixQuote(Description) & "', '" & statement & "',"
                    txtSQL$ = txtSQL$ & "" & fiscal_month & ", '" & debit_credit & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        Exit Sub
                    End If
                    gCHANGE = True
                End If
                RECSET(0).MoveNext
            Loop
        End If
        
    Case 1: 'dash
    
    Case 2: 'cancel
       
    End Select
    Unload Me
    
End Sub

Private Sub Form_Activate()

    If Loading Then
        cmbComp.ListIndex = cmbComp.Tag
        Call cmbComp_Click
        
        txtFY.Text = txtFY.Tag
        cmbType.ListIndex = cmbType.Tag
        
        Call ChooseText_wDash(cmbAcct, cmbAcct.Tag)
        
        Loading = False
        
        Call loadBalance
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL As String

    Loading = True
    gCHANGE = False
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
        
    cmbType.AddItem "Actual"
    cmbType.AddItem "Budget"
    cmbType.ListIndex = 1

With cmbMonth
     .AddItem "January"
     .ItemData(cmbMonth.NewIndex) = 1
     .AddItem "February"
     .ItemData(cmbMonth.NewIndex) = 2
     .AddItem "March"
     .ItemData(cmbMonth.NewIndex) = 3
     .AddItem "April"
     .ItemData(cmbMonth.NewIndex) = 4
     .AddItem "May"
     .ItemData(cmbMonth.NewIndex) = 5
     .AddItem "June"
     .ItemData(cmbMonth.NewIndex) = 6
     .AddItem "July"
     .ItemData(cmbMonth.NewIndex) = 7
     .AddItem "August"
     .ItemData(cmbMonth.NewIndex) = 8
     .AddItem "September"
     .ItemData(cmbMonth.NewIndex) = 9
     .AddItem "October"
     .ItemData(cmbMonth.NewIndex) = 10
     .AddItem "November"
     .ItemData(cmbMonth.NewIndex) = 11
     .AddItem "December"
     .ItemData(cmbMonth.NewIndex) = 12
     .ListIndex = 1
End With
    
End Sub

Private Sub hlpmnu_Click(Index As Integer)
Select Case Index
    Case 0: 'contents
    Case 1: 'dash
    Case 2: 'about
End Select
End Sub


Private Sub loadBalance()
    Dim txtSQL$
    If Loading Then Exit Sub

    If cmbComp.ListIndex < 0 Or Len(Trim$(txtFY.Text)) <= 0 Or cmbAcct.ListIndex < 0 Then Exit Sub
    
    txtBal.Text = ""
    txtSQL$ = "SELECT beg_bal FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
    txtSQL$ = txtSQL$ & " AND fiscal_year = '" & Trim$(txtFY.Text) & "'"
    txtSQL$ = txtSQL$ & " AND account_number = '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "'"
    txtSQL$ = txtSQL$ & " AND month = " & cmbMonth.ItemData(cmbMonth.ListIndex) & " "
    txtSQL$ = txtSQL$ & " AND balance_type = '" & Left$(Trim$(cmbType.Text), 1) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtBal.Text = Format(RECSET(0)("beg_bal"), "0.00;-0.00")
    End If
    
End Sub

Private Sub txtFY_LostFocus()

    If IsNumeric(txtFY.Text) Then
        Call loadBalance
    End If
    
End Sub
