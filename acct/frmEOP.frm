VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEOP 
   Caption         =   "End of Period"
   ClientHeight    =   6660
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   6015
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   6015
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.UpDown UpDown1 
      Height          =   285
      Left            =   1920
      TabIndex        =   6
      Top             =   960
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   503
      _Version        =   393216
      Value           =   1980
      AutoBuddy       =   -1  'True
      BuddyControl    =   "txtItem(0)"
      BuddyDispid     =   196615
      BuddyIndex      =   0
      OrigLeft        =   2160
      OrigTop         =   960
      OrigRight       =   2400
      OrigBottom      =   1245
      Max             =   2100
      Min             =   1900
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin VB.Frame frm 
      Caption         =   "View Balances by"
      Height          =   1095
      Left            =   120
      TabIndex        =   9
      Top             =   1320
      Width           =   5775
      Begin VB.ComboBox cmbMonth 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   600
         Width           =   4335
      End
      Begin VB.OptionButton Opt 
         Caption         =   "&Month"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   11
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton Opt 
         Caption         =   "&Account"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   1320
         TabIndex        =   16
         Text            =   "cmbAcct"
         Top             =   600
         Width           =   3615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&GL Account:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   12
         Top             =   600
         Width           =   975
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdEOP 
      Height          =   3615
      Left            =   120
      TabIndex        =   14
      Top             =   2520
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   6376
      _Version        =   393216
      Cols            =   3
      FixedCols       =   0
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Close"
      Height          =   375
      Index           =   5
      Left            =   4680
      TabIndex        =   15
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   5
      Top             =   960
      Width           =   585
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   3720
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   960
      Width           =   2055
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   4575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Balance Type:"
      Height          =   255
      Index           =   3
      Left            =   2520
      TabIndex        =   7
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lblMonth 
      Caption         =   "lblMonth"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1680
      TabIndex        =   3
      Top             =   600
      Width           =   2535
   End
   Begin VB.Label lbl1 
      Caption         =   "Last month closed:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Fiscal &Year:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   0
      Top             =   240
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Close &Month (Accounting)"
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close &Year (Accounting)"
         Index           =   1
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Open Month (Accounting)"
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close &Month (Reservations)"
         Index           =   4
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close &Year (Reservations)"
         Index           =   5
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Open Month (Reservations)"
         Index           =   6
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
         Visible         =   0   'False
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Set Initial Balance"
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "De&lete Initial Balance"
         Enabled         =   0   'False
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Bank Reconciliation"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Update Reservation Costs"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   2
      Begin VB.Menu rptmnu 
         Caption         =   "Monthly &G/L Distribution..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Trial Balance Report"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Account Activity Analysis"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Account &Balances by Month"
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Cost Breakdown by Reservation"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Supplier Cost Summary by Service Date"
         Index           =   8
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Schedule of Paid/Unpaid Services"
         Index           =   9
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Cost Allocation Setup"
         Index           =   10
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Revenue Allocation Setup"
         Index           =   11
      End
   End
End
Attribute VB_Name = "frmEOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btn_Click(Index As Integer)
    Call flemnu_Click(8)
End Sub
Private Sub cmbAcct_Click()
   Load_Balance_Grid
End Sub
Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call cmbAcct_LostFocus
    End If
End Sub
Private Sub cmbAcct_LostFocus()
Dim txtSQL$
Dim txt$

    If InStr(cmbAcct.Text, "-") > 0 Then
        txt$ = Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)
    Else
        txt$ = cmbAcct.Text
    End If
    If Len(Trim(txt$)) > 0 Then
        txtSQL$ = "SELECT DISTINCT 0, account_number + '- ' + description FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number LIKE '" & FixQuote(txt$) & "%'"
        Call LoadBox(cmbAcct, txtSQL$, 0)
        Load_Balance_Grid
    End If
   
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$
Dim mnth As Integer
Dim lastmnth As Integer
Dim fiscYear As Integer

    txtSQL$ = "SELECT fiscal_mo_begin FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Tag = RECSET(0).fields(0).Value
    End If
    
    cmbAcct.clear
    Call CLEARGrid(grdEOP, "")
    
    txtSQL$ = "SELECT fiscal_year, month FROM balance WHERE company_code = 1 AND account_number = 'FISCAL' ORDER BY fiscal_year DESC, month DESC"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl1.Visible = True
        lblMonth.Visible = True
        lblMonth.Caption = MonthName(RECSET(0)("month")) & " " & RECSET(0)("fiscal_year")
        flemnu(3).enabled = True
    Else
        lbl1.Visible = False
        lblMonth.Visible = False
        lblMonth.Caption = "Previous Year"
        flemnu(3).enabled = False
    End If
    
    If Opt(0).Value = True Then
        Load_Balance_Grid
    Else
        Load_Balance_Grid_month
    End If

End Sub
Private Sub cmbMonth_Click()
    Load_Balance_Grid_month
End Sub
Private Sub cmbType_Click()
    If Not Loading Then
        If Opt(0).Value = True Then
            Load_Balance_Grid
        Else
            Load_Balance_Grid_month
        End If
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)

    Select Case Index
'    Case 0:     'Close Month(Accounting)
'        LoadVBForm frmEOPClose
'        frmEOPClose.Caption = "Month " & frmEOPClose.Caption
'        frmEOPClose.Tag = "M"
'        frmEOPClose.Top = Me.Top
'        frmEOPClose.Show vbModal
'        Load_Balance_Grid
'
'    'NOT USED
'    Case 1:     'Close Year(Accounting)
'        LoadVBForm frmEOPYear
'        frmEOPYear.Caption = "Year Closing"
'        frmEOPYear.Tag = "Y"
'        frmEOPYear.Top = Me.Top
'        frmEOPYear.Show vbModal
'
'    Case 2:     'Reopen Month(Accounting)
'        LoadVBForm frmEOPClose
'        frmEOPClose.Tag = "O"   'Open
'        frmEOPClose.Show vbModal
'
'    Case 4:     'Close Month(Reservations)
'        LoadVBForm frmCloseRes
'        frmCloseRes.Caption = "Select Reservation Month To CLOSE to"
'        frmCloseRes.lbl(3).Caption = "Select Date to CLOSE Reservations to :"
'        frmCloseRes.Tag = "C"
'        frmCloseRes.Show vbModal
'
'    Case 6:     'Reopen Month(Reservations)
'        LoadVBForm frmCloseRes
'        frmCloseRes.Caption = "Select Reservation Month To OPEN from"
'        frmCloseRes.lbl(3).Caption = "Select Date to OPEN Reservations from :"
'        frmCloseRes.Tag = "O"
'        frmCloseRes.Show vbModal
        
    Case 8:     'Close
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
    Me.mnu.item(2).enabled = True
    For i = 0 To Me.rptmnu.count - 1
       Me.rptmnu.item(i).enabled = True
    Next i
    Me.mnu(0).enabled = prvModify
    Me.mnu(1).enabled = prvModify
    Me.rptmnu(10).enabled = prvModify
    Me.rptmnu(11).enabled = prvModify
    Me.optmnu.item(3).enabled = True
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim sMonth As String

    gCHANGE = False
    Loading = True
    
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    txtItem(0).Text = Year(Now)
    
    cmbType.AddItem "Actual"
    cmbType.AddItem "Budget"
    cmbType.ListIndex = 0
    
    cmbAcct.clear
    
    grdEOP.ColWidth(0) = 1600
    grdEOP.ColWidth(1) = 1600
    grdEOP.ColWidth(2) = 1300

    lbl1.Caption = "Last month closed:"
    
    Opt(0).Value = True
    lbl(2).Caption = "&GL Account:"
    cmbAcct.Visible = True
    cmbMonth.Visible = False
    
    Loading = False
    
End Sub
Private Sub grdEOP_DblClick()
    If prvModify Then Call optmnu_Click(0)
End Sub
Private Sub grdEOP_KeyPress(KeyAscii As Integer)
    If grdEOP.row > 0 Then
        If KeyAscii = 13 Then
            If prvModify Then Call optmnu_Click(0)
        End If
    End If
End Sub
Private Sub opt_Click(Index As Integer)
    If Not Loading Then
        Select Case Index
        Case 0: 'by acct
                cmbAcct.Tag = "A"
                lbl(2).Caption = "Account #"
                cmbAcct.Visible = True
                cmbMonth.Visible = False
                Call CLEARGrid(grdEOP, "")
               
        Case 1: 'by month
                lbl(2).Caption = "Month"
                cmbAcct.Tag = "M"
                cmbAcct.Visible = False
                cmbMonth.Visible = True
                Call CLEARGrid(grdEOP, "")
                cmbMonth.clear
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
                     .ListIndex = 0
                End With
                'Call Load_Balance_Grid_month
        End Select
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txt$, txtSQL$
    
    If cmbAcct.Tag = "" Then
        If Opt(0).Value = True Then
            cmbAcct.Tag = "A"
        Else
            cmbAcct.Tag = "A"
        End If
    End If

    Select Case Index
    Case 0: 'Set initial balance
        LoadVBForm frmEOPbal
        frmEOPbal.cmbComp.Tag = cmbComp.ListIndex
        frmEOPbal.txtFY.Tag = txtItem(0).Text
        frmEOPbal.cmbType.Tag = cmbType.ListIndex
        If Opt(0).Value = True Then     'By Acct
            If cmbAcct.ListIndex > -1 Then
                frmEOPbal.cmbAcct.Tag = Trim(Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1))
            End If
            If Len(grdEOP.TextMatrix(grdEOP.row, 0)) > 0 Then
                Call ChooseText(frmEOPbal.cmbMonth, grdEOP.TextMatrix(grdEOP.row, 0))
            End If
        Else
            If Len(grdEOP.TextMatrix(grdEOP.row, 1)) > 0 Then
                frmEOPbal.cmbAcct.Tag = grdEOP.TextMatrix(grdEOP.row, 1)
            End If
            If cmbMonth.ListIndex > -1 Then
                Call ChooseItem(frmEOPbal.cmbMonth, cmbMonth.ItemData(cmbMonth.ListIndex))
            End If
            
        End If
        frmEOPbal.Show vbModal
        If gCHANGE Then
            If Opt(0).Value = True Then     'By Acct
                Call cmbAcct_Click
            Else
                Call cmbMonth_Click
            End If
        End If
        
    Case 1:  'Delete Initial Balance
        If cmbAcct.Tag = "A" Then
            If grdEOP.row <= 0 Or cmbAcct.ListIndex < 0 Then Exit Sub
            txtSQL$ = "DELETE FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & txtItem(0).Text & "' AND account_number = '" & Trim(Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "' AND month = " & grdEOP.RowData(grdEOP.row)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            Load_Balance_Grid
        Else        'delete initial balance when grid sorted by month
            If grdEOP.row <= 0 Or cmbMonth.ListIndex < 0 Then Exit Sub
            txtSQL$ = "DELETE FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim(txtItem(0).Text) & "' AND account_number = '" & Trim(grdEOP.TextArray(grdEOP.row * grdEOP.Cols + 1)) & "' AND month = " & cmbMonth.ItemData(cmbMonth.ListIndex) & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            Load_Balance_Grid_month
        End If
        
    Case 3: 'Bank reconcilation
        frmBankReconcilDet.Show vbModal
    
    Case 4: 'Update Reservation Costs
        frmUpdCosts.Show vbModal
    End Select
    
End Sub
Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String

    If Index = 0 Then  'monthly G/L Distribution
        LoadVBForm frmJourRpt
        frmJourRpt.Caption = "G/L Account Distribution"
        frmJourRpt.tagData = "G2"
        frmJourRpt.Show vbModal
    
    ElseIf Index = 2 Then 'Trial Balance Report
        LoadVBForm frmJourRpt
        frmJourRpt.Caption = "Trial Balance Report"
        frmJourRpt.tagData = "TB"
        frmJourRpt.Show vbModal
    
    ElseIf Index = 4 Then    'Acccount activity Report
       
        LoadVBForm frmJourRpt
        frmJourRpt.Caption = "Account Activity Report"
        frmJourRpt.tagData = "AAR"
        frmJourRpt.Show vbModal
    
    ElseIf Index = 5 Then    'Account Balances by Month
        LoadVBForm frmJourRpt
        frmJourRpt.Caption = "Account Balances by Month"
        frmJourRpt.tagData = "ABM"
        frmJourRpt.Show vbModal
    
    ElseIf Index = 7 Then    'Cost Breakdown by Reservation
        load frmCostRes
        frmCostRes.Caption = "Cost Breakdown by Reservation"
        frmCostRes.Tag = "1"
        frmCostRes.Show vbModal
    
    ElseIf Index = 8 Then    'Supplier Cost Summary
        load frmCostRes
        frmCostRes.Caption = "Supplier Cost Summary by Service Date"
        frmCostRes.Tag = "2"
        frmCostRes.Show vbModal

    ElseIf Index = 9 Then    'Schedule of Paid/Unpaid Services"
        load frmCostRes
        frmCostRes.Caption = "Schedule of Paid/Unpaid Services"
        frmCostRes.Tag = "3"
        frmCostRes.Show vbModal

    ElseIf Index = 10 Then    'Cost Allocation
        frmTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Cost Allocation Setup"
        rptName = gRPTDIR & "costAlloc.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

    ElseIf Index = 11 Then    'Revenue Allocation
        frmTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Revenue Allocation Setup"
        rptName = gRPTDIR & "revenueAlloc.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End If
    
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
    If Not IsNumeric(txtItem(0).Text) Then
        txtItem(0).Text = Format(Now, "yyyy")
        Load_Balance_Grid
    Else
        Load_Balance_Grid
    End If
End Sub
Private Sub UpDown1_Change()
    If Opt(0).Value = True Then
        Load_Balance_Grid
    Else
        Load_Balance_Grid_month
    End If
End Sub
Private Sub Load_Balance_Grid_month()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim rcds&
     With grdEOP
        .Cols = 3
        .FixedCols = 1
        .FixedRows = 1
        .ColWidth(0) = 200
        .ColWidth(1) = 1500
        .ColWidth(2) = 1500
     End With
    txtSQL$ = "SELECT 0,account_number, beg_bal "
    txtSQL$ = txtSQL$ & "FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " "
    txtSQL$ = txtSQL$ & " AND fiscal_year = '" & Trim(txtItem(0).Text) & "'"
    txtSQL$ = txtSQL$ & " AND month = " & cmbMonth.ItemData(cmbMonth.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND balance_type = '" & Left(cmbType.Text, 1) & "'"
    txtSQL$ = txtSQL$ & " AND account_number NOT IN ('FISCAL', 'ADJ', 'GEN')"
    txtSQL$ = txtSQL$ & " ORDER BY account_number"
    Call LoadGrid(grdEOP, txtSQL, "Account Number" & vbTab & "Beginning Balance")

End Sub
Private Sub Load_Balance_Grid()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim rcds&
Dim beg_month As Long

    Call CLEARGrid(grdEOP, "")

    With grdEOP
        .Cols = 3
        .ColWidth(0) = 1500
        .ColWidth(1) = 1500
        .ColWidth(2) = 1500
        .FixedCols = 0
        .FixedRows = 1
        .Rows = 14
        .col = 0
        .row = 0
        .Text = "Month"
        .col = 1
        .row = 0
        .Text = "Beginning Balance"
        .col = 2
        .row = 0
        .Text = "Difference"
    End With
  
    If cmbAcct.ListIndex < 0 Then Exit Sub
    
        txtSQL$ = "SELECT fiscal_mo_begin, month, beg_bal FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & Trim(txtItem(0).Text) & "' AND account_number = '" & Trim(Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "' AND balance_type = '" & Left(cmbType.Text, 1) & "' ORDER BY month"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        
        If rcds& > 0 Then
            beg_month = RECSET(0)("fiscal_mo_begin")
            
            For i = 1 To 12
                                
                grdEOP.TextArray(i * grdEOP.Cols) = MonthName(beg_month)
                If vb6IsNull(beg_month) = True Then
                    beg_month = 0
                End If
                grdEOP.RowData(i) = beg_month
                If beg_month = 12 Then beg_month = 0
                beg_month = beg_month + 1
            Next i
            grdEOP.TextArray(13 * grdEOP.Cols) = "Next Year"
            grdEOP.RowData(13) = 13
            
            Do Until RECSET(0).EOF
                For i = 1 To grdEOP.Rows - 1
                    If RECSET(0)("month") = grdEOP.RowData(i) Then
                        grdEOP.TextArray(i * grdEOP.Cols + 1) = Format(RECSET(0)("beg_bal"), "###0.00;-###0.00")
                    End If
                Next i
            
                RECSET(0).MoveNext
            Loop
            For i = 1 To grdEOP.Rows - 2
                If Len(grdEOP.TextArray(i * grdEOP.Cols + 1)) > 0 And Len(grdEOP.TextArray((i + 1) * grdEOP.Cols + 1)) Then
                    grdEOP.TextArray(i * grdEOP.Cols + 2) = Format(grdEOP.TextArray((i + 1) * grdEOP.Cols + 1) - grdEOP.TextArray(i * grdEOP.Cols + 1), "###0.00;-###0.00")
                End If
            Next i

        Else
            beg_month = lbl(0).Tag
            For i = 1 To 12
                grdEOP.TextArray(i * grdEOP.Cols) = Format(beg_month & "/1/2000", "mmmm")
                If beg_month = 12 Then beg_month = 0
                beg_month = beg_month + 1
            Next i
            grdEOP.TextArray(13 * grdEOP.Cols) = "Next Year"
        End If
    'End If
    grdEOP.row = 1
    grdEOP.col = 1
    
End Sub

