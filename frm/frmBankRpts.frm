VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmBankRpts 
   Caption         =   "Banking Reports"
   ClientHeight    =   7290
   ClientLeft      =   2040
   ClientTop       =   855
   ClientWidth     =   7980
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   7980
   Begin VB.ListBox lstOffice 
      Height          =   1635
      Left            =   2040
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   1560
      Width           =   4215
   End
   Begin VB.ListBox lstCurrency 
      Height          =   1410
      Left            =   2040
      Style           =   1  'Checkbox
      TabIndex        =   5
      Top             =   5280
      Width           =   4215
   End
   Begin VB.ComboBox cmbJournal 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   3360
      Width           =   4215
   End
   Begin VB.ListBox lstReport 
      Height          =   840
      Left            =   2040
      TabIndex        =   0
      Top             =   120
      Width           =   4215
   End
   Begin VB.ListBox lstJournalType 
      Height          =   1410
      Left            =   2040
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   3720
      Width           =   4215
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1080
      Width           =   4215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "View Report"
      Height          =   375
      Index           =   0
      Left            =   6720
      TabIndex        =   8
      Top             =   5520
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Exit"
      Default         =   -1  'True
      Height          =   375
      Index           =   1
      Left            =   6720
      TabIndex        =   9
      Top             =   6240
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   0
      Left            =   2040
      TabIndex        =   6
      Top             =   6840
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   163577857
      CurrentDate     =   36804
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Index           =   1
      Left            =   4800
      TabIndex        =   7
      Top             =   6840
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   163577857
      CurrentDate     =   36804
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency :"
      Height          =   255
      Index           =   2
      Left            =   1200
      TabIndex        =   17
      Top             =   5280
      Width           =   735
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal Type :"
      Height          =   255
      Index           =   0
      Left            =   720
      TabIndex        =   16
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Select Report Type :"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   15
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "F&rom:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1440
      TabIndex        =   14
      Top             =   6870
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&To:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   4440
      TabIndex        =   13
      Top             =   6870
      Width           =   255
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal :"
      Height          =   255
      Index           =   1
      Left            =   1320
      TabIndex        =   12
      Top             =   3360
      Width           =   615
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Company :"
      Height          =   255
      Index           =   0
      Left            =   1080
      TabIndex        =   11
      Top             =   1110
      Width           =   855
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Operational Office:"
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   10
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Line Line2 
      Index           =   0
      X1              =   0
      X2              =   7920
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   6600
      Y1              =   0
      Y2              =   0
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
Attribute VB_Name = "frmBankRpts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL As String
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmbCompany_Click()
  
    If Loading Then Exit Sub
    
    If cmbCompany.ListIndex > -1 Then
        txtSQL = "SELECT office_id, office_name FROM office WHERE office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
        txtSQL = txtSQL & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND type = 'R' ORDER BY journal_code"
        
        'Load operating offices
        Call LoadBox_wText(lstOffice, txtSQL, 0, vALL)

        'Load Journal
        Call LoadBox_wText2(cmbJournal, RECSET(4).NextRecordset, 0, vALL)
    End If
End Sub

Private Sub cmbJournal_Click()
    If cmbJournal.ListIndex > 0 Then
        txtSQL = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND journal_code = '" & Left(Trim(cmbJournal.Text), (InStr(cmbJournal.Text, "-")) - 1) & "'"
        Call LoadBox_wText(lstJournalType, txtSQL, 0, vALL)
        lstJournalType.Selected(0) = True
    Else
        lstJournalType.clear
    End If
End Sub
Private Sub cmd_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt As String
Dim frmGrpTxt As String
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim journalCode As String
Dim journalTypes As String
Dim offices As String
Dim currencies As String
Dim i As Integer
Dim stDate As String
Dim endDate As String
    
    Select Case Index
    Case 0:
        If Trim(cmbJournal.Text) = "" Then
            Call MsgBox("Select a journal.", vbExclamation, GetAppTitle)
            GoTo FL_END
        End If
        If cmbJournal.ListIndex > 0 Then
            If lstJournalType.selCount <= 0 Then
                Call MsgBox("Select a journal type.", vbExclamation, GetAppTitle)
                GoTo FL_END
            End If
        End If
        If lstOffice.ListCount > 0 Then
            If lstOffice.selCount <= 0 Then
                Call MsgBox("Select an office(s).", vbExclamation, GetAppTitle)
                GoTo FL_END
            End If
        End If
        If lstCurrency.ListCount > 0 Then
            If lstCurrency.selCount <= 0 Then
                Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
                GoTo FL_END
            End If
        End If
        
        stDate = "Date(" & Year(dtPick(0).Value) & ", " & Month(dtPick(0).Value) & ", " & day(dtPick(0).Value) & ")"
        endDate = "Date(" & Year(dtPick(1).Value) & ", " & Month(dtPick(1).Value) & ", " & day(dtPick(1).Value) & ")"
        
        offices = ""
        If lstOffice.Selected(0) = False Then
            For i = 1 To lstOffice.ListCount - 1
                If lstOffice.Selected(i) = True Then
                    If Len(offices) = 0 Then
                        offices = lstOffice.ItemData(i)
                    Else
                        offices = offices & ", " & lstOffice.ItemData(i)
                    End If
                End If
            Next i
        End If
        
        If cmbJournal.ListIndex > 0 Then
            journalCode = Trim(Left(cmbJournal.Text, InStr(cmbJournal.Text, "-") - 1))
        
            'Determine journal type selection criteria
            journalTypes = ""
            If lstJournalType.Selected(0) = False Then
                For i = 1 To lstJournalType.ListCount - 1
                    If lstJournalType.Selected(i) = True Then
                        If Len(journalTypes) = 0 Then
                            journalTypes = "'" & Left(lstJournalType.List(i), InStr(lstJournalType.List(i), "-") - 1) & "'"
                        Else
                            journalTypes = journalTypes & ", '" & Left(lstJournalType.List(i), InStr(lstJournalType.List(i), "-") - 1) & "'"
                        End If
                    End If
                Next i
            End If
        End If
        
        'Determine currency selection criteria
        currencies = ""
        If lstCurrency.Selected(0) = False Then
            For i = 1 To lstCurrency.ListCount - 1
                If lstCurrency.Selected(i) = True Then
                    If Len(currencies) = 0 Then
                        currencies = "'" & Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1) & "'"
                    Else
                        currencies = currencies & ", '" & Left(lstCurrency.List(i), InStr(lstCurrency.List(i), "-") - 1) & "'"
                    End If
                End If
            Next i
        End If
        
        ReDim param(7)
        param(1) = Trim(cmbCompany.Text)
        If lstOffice.Selected(0) = True Then
            param(2) = vALL
        Else
            param(2) = Trim(offices)
        End If
        param(3) = Format(dtPick(0).Value, gDateFmt)
        param(4) = Format(dtPick(1).Value, gDateFmt)
        param(5) = Trim(cmbJournal.Text)
        If cmbJournal.ListIndex = 0 Then
            param(6) = vALL
        Else
            If lstJournalType.Selected(0) = True Then
                param(6) = vALL
            Else
                param(6) = Trim(journalTypes)
            End If
        End If
        If lstCurrency.Selected(0) = True Then
            param(7) = vALL
        Else
            param(7) = Trim(currencies)
        End If

        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        Select Case lstReport.ListIndex
        Case 0:
            frmTxt = "{transaction_file.transaction_date} in " & stDate & " to " & endDate & " AND {transaction_detail.leg_number} = 0.00 and {journal.type} = 'R'"
            If offices <> "" Then
                frmTxt = frmTxt & " AND {users_view.office_id} in [" & offices & "]"
            End If
            If cmbJournal.ListIndex > 0 Then
                frmTxt = frmTxt & " AND {transaction_file.journal_code} = '" & journalCode & "'"
            End If
            If journalTypes <> "" Then
                frmTxt = frmTxt & " and {transaction_file.journal_type} in [" & journalTypes & "]"
            End If
            If currencies <> "" Then
                frmTxt = frmTxt & " AND {transaction_file.currency_code} in [" & currencies & "]"
            End If
            rptTitle = "Banking Report - Summary by Users"
            rptName = gRPTDIR & "BankRpt1.rpt"
        Case 1:
            frmTxt = "{transaction_file.transaction_date} in " & stDate & " to " & endDate & " AND {transaction_detail.leg_number} = 0.00 and {journal.type} = 'R'"
            If offices <> "" Then
                frmTxt = frmTxt & " AND {users_view.office_id} in [" & offices & "]"
            End If
            If cmbJournal.ListIndex > 0 Then
                frmTxt = frmTxt & " AND {transaction_file.journal_code} = '" & journalCode & "'"
            End If
            If journalTypes <> "" Then
                frmTxt = frmTxt & " and {transaction_file.journal_type} in [" & journalTypes & "]"
            End If
            If currencies <> "" Then
                frmTxt = frmTxt & " AND {transaction_file.currency_code} in [" & currencies & "]"
            End If
            rptTitle = "Banking Report - Summary by Journal/Journal Types"
            rptName = gRPTDIR & "BankRpt2.rpt"
        Case 2:
            frmTxt = "{transaction_file.transaction_date} in " & stDate & " to " & endDate & " AND {transaction_detail.leg_number} = 0.00 and {journal.type} = 'R'"
            If offices <> "" Then
                frmTxt = frmTxt & " AND {users_view.office_id} in [" & offices & "]"
            End If
            If cmbJournal.ListIndex > 0 Then
                frmTxt = frmTxt & " AND {transaction_file.journal_code} = '" & journalCode & "'"
            End If
            If journalTypes <> "" Then
                frmTxt = frmTxt & " and {transaction_file.journal_type} in [" & journalTypes & "]"
            End If
            If currencies <> "" Then
                frmTxt = frmTxt & " AND {transaction_file.currency_code} in [" & currencies & "]"
            End If
            rptTitle = "Banking Report - Detailed Banking Transactions per user"
            rptName = gRPTDIR & "BankRpt1_det.rpt"
        End Select
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 1:
        Unload Me
    End Select
FL_END:
    
End Sub

Private Sub Form_Load()
    Loading = True
    
    lstReport.clear
    lstReport.AddItem "Summary by Users", 0
    lstReport.AddItem "Summary by Journal/Journal Types", 1
    lstReport.AddItem "Detailed banking transactions per user", 2
    lstReport.ListIndex = 0
    
    txtSQL = "SELECT company_code, company_name FROM company ORDER BY company_name"
    txtSQL = txtSQL & "; SELECT office_id, office_name FROM office WHERE office.company_code = " & gCoID & " ORDER BY office_name"
    txtSQL = txtSQL & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'R' ORDER BY journal_code"
    txtSQL = txtSQL & "; SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"

    'Load company combo box
    Call LoadBox(cmbCompany, txtSQL, 0)
    Call ChooseItem(cmbCompany, gCoID)
    
    'Load Office combo box
    Call LoadBox_wText2(lstOffice, RECSET(4).NextRecordset, 0, vALL)
    lstOffice.Selected(0) = True
        
    'Load Journal combo box
    Call LoadBox_wText2(cmbJournal, RECSET(4).NextRecordset, 0, vALL)
    
    'Load Currency combo box
    Call LoadBox_wText2(lstCurrency, RECSET(4).NextRecordset, 0, vALL)
    lstCurrency.Selected(0) = True

    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Now

    Loading = False
    
    Call InitForm(Me)
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstCurrency_Click()
Dim i As Integer
    
    'Select/Deselect appropriate currencies within the list
    If lstCurrency.ListIndex = 0 Then
        For i = 1 To lstCurrency.ListCount - 1
            lstCurrency.Selected(i) = False
        Next i
    Else
        lstCurrency.Selected(0) = False
    End If

End Sub

Private Sub lstJournalType_Click()
Dim i As Integer
    
    'Select/Deselect appropriate journal types within the list
    If lstJournalType.ListIndex = 0 Then
        For i = 1 To lstJournalType.ListCount - 1
            lstJournalType.Selected(i) = False
        Next i
    Else
        lstJournalType.Selected(0) = False
    End If
End Sub

Private Sub lstOffice_Click()
Dim i As Integer
    
    'Select/Deselect appropriate offices within the list
    If lstOffice.ListIndex = 0 Then
        For i = 1 To lstOffice.ListCount - 1
            lstOffice.Selected(i) = False
        Next i
    Else
        lstOffice.Selected(0) = False
    End If
End Sub
