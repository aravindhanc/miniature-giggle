VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEOPYear 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Year Closing"
   ClientHeight    =   1725
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   5310
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.UpDown UpDown1 
      Height          =   285
      Left            =   1920
      TabIndex        =   6
      Top             =   1200
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   503
      _Version        =   393216
      Value           =   1900
      AutoBuddy       =   -1  'True
      BuddyControl    =   "txtItem(0)"
      BuddyDispid     =   196611
      BuddyIndex      =   0
      OrigLeft        =   1800
      OrigTop         =   1200
      OrigRight       =   2040
      OrigBottom      =   1485
      Max             =   2100
      Min             =   1900
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin VB.TextBox txtRetEarning 
      Height          =   285
      Left            =   2400
      TabIndex        =   3
      Top             =   720
      Width           =   2775
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3975
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   5
      Top             =   1200
      Width           =   705
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1200
      Width           =   1095
   End
   Begin VB.CommandButton btn 
      Caption         =   "Close &Year"
      Height          =   375
      Index           =   0
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Fiscal &Year:"
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   4
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "&Retained Earnings Account #:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   2295
   End
   Begin VB.Label lbl 
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   855
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Close &Year"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmEOPYear"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Private Sub btn_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim iLastMonth As Integer
Dim iBegMon As Integer  'month variables
Dim iNext_Year As Integer 'last month been closed

    Select Case Index
    Case 0:     'Close Year
        If txtRetEarning.Text = "" Then
            MsgBox "Please enter an appropriate Retained Earnings Account #", vbOKOnly, "Error Entering Data"
            Exit Sub
        End If
        
        'pull fiscal_mo_begin for particular company
        txtSQL$ = "SELECT fiscal_mo_begin FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            iBegMon = RECSET(0)("fiscal_mo_begin")
        End If
        
        'pull max month
        If iBegMon <= 1 Then
            txtSQL$ = "SELECT month FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim$(txtItem(0).Text) & "' AND month = 12 AND account_number = 'FISCAL' "
        Else
            txtSQL$ = "SELECT month FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim$(txtItem(0).Text) & "' AND month = " & iBegMon - 1 & " AND account_number = 'FISCAL' "
        End If
        If ATTEMPT(0, QUERY, txtSQL$, True) <= 0 Then 'all months are NOT closed
            MsgBox "You cannot close a year before all months been closed.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        gDB.BeginTrans
        'here calculate the sum for the retained earnings account
        txtSQL$ = "SELECT SUM(beg_bal) AS retained FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim$(txtItem(0).Text) & "' AND month = 13 AND balance_type = 'A' AND statement = 'B'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            iNext_Year = Val(Trim$(txtItem(0).Text)) + 1
            
            txtSQL$ = "DELETE FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " and fiscal_year = '" & iNext_Year & "' AND balance_type = 'A'"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            txtSQL$ = "SELECT account_number, description, statement, beg_bal, fiscal_mo_begin, debit_credit FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim$(txtItem(0).Text) & "' AND month = 13 AND balance_type = 'A'"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                Do Until RECSET(1).EOF
                    If Trim$(RECSET(1)("account_number")) = Trim$(txtRetEarning.Text) Then     'Post retained Earnings
                        'Insert for next year
                        txtSQL$ = "INSERT INTO balance (company_code, fiscal_year, account_number, balance_type, description, statement, month, beg_bal, fiscal_mo_begin, debit_credit) VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & iNext_Year & "', '" & Trim$(RECSET(1)("account_number")) & "', 'A', '" & FixQuote(RECSET(1)("description")) & "', '" & RECSET(1)("statement") & "', " & RECSET(1)("fiscal_mo_begin") & ", " & Val(Format(RECSET(1)("beg_bal"))) - Val(Format(RECSET(0)("retained"))) & ", " & RECSET(1)("fiscal_mo_begin") & ", '" & RECSET(1)("debit_credit") & "')"
                        If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    ElseIf RECSET(1)("statement") = "B" Then     'Balance Sheet - carry over balance
                        txtSQL$ = "INSERT INTO balance (company_code, fiscal_year, account_number, balance_type, description, statement, month, beg_bal, fiscal_mo_begin, debit_credit) VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & iNext_Year & "', '" & Trim$(RECSET(1)("account_number")) & "', 'A', '" & FixQuote(RECSET(1)("description")) & "', '" & RECSET(1)("statement") & "', " & RECSET(1)("fiscal_mo_begin") & ", " & RECSET(1)("beg_bal") & ", " & RECSET(1)("fiscal_mo_begin") & ", '" & RECSET(1)("debit_credit") & "')"
                        If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    ElseIf RECSET(1)("statement") = "I" Then     'Income Statement - set balance = 0
                        txtSQL$ = "INSERT INTO balance (company_code, fiscal_year, account_number, balance_type, description, statement, month, beg_bal, fiscal_mo_begin, debit_credit) VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & iNext_Year & "', '" & Trim$(RECSET(1)("account_number")) & "', 'A', '" & FixQuote(RECSET(1)("description")) & "', '" & RECSET(1)("statement") & "', " & RECSET(1)("fiscal_mo_begin") & ", 0," & RECSET(1)("fiscal_mo_begin") & ", '" & RECSET(1)("debit_credit") & "')"
                        If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    End If
                    
                    RECSET(1).MoveNext
                Loop
            End If
        End If
        
        gDB.CommitTrans
        MsgBox "Fiscal Year " & txtItem(0).Text & " has been sucessfully closed.", vbOKOnly, "Fiscal Year Closing"
        
    End Select
    Unload Me

    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    txtItem(0).Text = Year(Now)
    Loading = False
    
End Sub
