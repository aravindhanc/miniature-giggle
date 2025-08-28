VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEOPClose 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "End Closing"
   ClientHeight    =   2115
   ClientLeft      =   3000
   ClientTop       =   3750
   ClientWidth     =   5400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   5400
   ShowInTaskbar   =   0   'False
   Begin MSComCtl2.UpDown UpDown1 
      Height          =   285
      Left            =   2026
      TabIndex        =   6
      Top             =   960
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   503
      _Version        =   393216
      Value           =   1900
      AutoBuddy       =   -1  'True
      BuddyControl    =   "txtItem(0)"
      BuddyDispid     =   196610
      BuddyIndex      =   0
      OrigLeft        =   1920
      OrigTop         =   960
      OrigRight       =   2160
      OrigBottom      =   1245
      Max             =   2100
      Min             =   1900
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin VB.CommandButton btn 
      Caption         =   "Close &Period"
      Height          =   375
      Index           =   0
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1560
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   5
      Top             =   960
      Width           =   825
   End
   Begin VB.ComboBox cmbMonth 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   2175
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Month:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Fiscal &Year:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Close &Period"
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
Attribute VB_Name = "frmEOPClose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub btn_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmbComp_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT fiscal_mo_begin FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Tag = RECSET(0).fields(0).Value
    Else
        lbl(0).Tag = 1
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim newMonth As Integer
Dim tNewYear As Integer
Dim newBalance As Currency
Dim ACCT$, desc$, stmt$
Dim dbMonth As Integer
Dim closeMonth As Integer
Dim fiscal_mo_beg As Integer
Dim fiscal_mo_end As Integer
Dim tmpMonth As Integer
Dim beg_mnth As String
Dim dc As String
Dim first_date As Date
Dim last_date As Date
Dim RetainedAccount As String

    ' calculate the date range of the month to be closed
    first_date = CDate("1" & " " & MonthName(cmbMonth.ItemData(cmbMonth.ListIndex)) & " " & Val(txtItem(0).Text))
    last_date = DateAdd("m", 1, first_date)

    Select Case Index
    Case 0:     'Close Period
        
        Select Case Me.Tag
        Case "M":       'Month End Closing
            fiscal_mo_beg = CInt(lbl(0).Tag)
            fiscal_mo_end = Month(DateAdd("m", -1, DateSerial(Val(txtItem(0).Text), Val(fiscal_mo_beg), 1)))

            txtSQL$ = "SELECT TOP 1 fiscal_year, month FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = 'FISCAL' ORDER BY fiscal_year DESC, month DESC"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If DateSerial(Val(txtItem(0).Text), Val(cmbMonth.ItemData(cmbMonth.ListIndex)), 1) <= DateSerial(Val(RECSET(0)("fiscal_year")), Val(RECSET(0)("month")), 1) Then
                    Call MsgBox("Month is already closed.", vbOKOnly, GetAppTitle)
                    Exit Sub
                ElseIf DateSerial(Val(txtItem(0).Text), Val(cmbMonth.ItemData(cmbMonth.ListIndex)), 1) = DateAdd("m", 1, DateSerial(Val(RECSET(0)("fiscal_year")), Val(RECSET(0)("month")), 1)) Then
                    txtSQL$ = "exec dbo.usp_eop_month_close " & cmbComp.ItemData(cmbComp.ListIndex) & ", " & fiscal_mo_beg & ", '" & cmbMonth.ItemData(cmbMonth.ListIndex) & "', '" & Trim(txtItem(0).Text) & "'"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If Not RECSET(0).EOF Then
                            If CInt(RECSET(0)("return_status")) = 0 Then
                                Call MsgBox(cmbMonth.Text & " has been sucessfully closed.", vbOKOnly, GetAppTitle)
                                Exit Sub
                            Else
                                Call MsgBox("Close of Month Failed. Please try again.", vbOKOnly, GetAppTitle)
                                Exit Sub
                            End If
                        End If
                    Else
                        Call MsgBox("Close of Month Failed. Please try again.", vbOKOnly, GetAppTitle)
                        Exit Sub
                    End If
                Else
                    Call MsgBox("You are attempting to close a month out of order.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
            
        Case "O":       'Open Month
            txtSQL$ = "SELECT fiscal_year, month FROM balance WHERE company_code = 1 AND account_number = 'FISCAL' ORDER BY fiscal_year DESC, month DESC"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If DateSerial(Val(txtItem(0).Text), Val(cmbMonth.ItemData(cmbMonth.ListIndex)), 1) = DateSerial(Val(RECSET(0)("fiscal_year")), Val(RECSET(0)("month")), 1) Then
                    If MsgBox("This command will reopen existing transactions for " & cmbMonth.Text & " " & txtItem(0).Text & ". This will also allow new transactions to be entered for the period. After you make any changes you would need to reclose this month again.  Are you sure you wish to continue?", vbYesNo, GetAppTitle) = vbYes Then
                        last_date = DateAdd("d", -1, Format(first_date, gDateFmt)) 'Make last_date = last day of the month that is being closed
                        txtSQL$ = "DELETE FROM balance WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND fiscal_year = '" & txtItem(0).Text & "' AND month = " & cmbMonth.ItemData(cmbMonth.ListIndex) & " AND account_number = 'FISCAL'"
                        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
                    End If
                Else
                    Call MsgBox("ONLY the latest closed month can be reopened.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
        End Select
    Case 2:     'Cancel
        'do nothing
    End Select
    Unload Me

End Sub

Private Sub Form_Activate()
Dim i As Integer

    If Me.Tag = "O" Then    'Open
        Me.Caption = "Open Month"
        btn(0).Caption = "&Open Period"
        flemnu(0).Caption = "&Open Period"
        If frmEOPClose.Tag = "O" Then
            For i = 1 To 12
                cmbMonth.AddItem MonthName(i, False)
                cmbMonth.ItemData(cmbMonth.NewIndex) = i
            Next i
           cmbMonth.ListIndex = 0
           txtItem(0).Text = Year(Now)
        End If
    Else
        cmbMonth.clear
        For i = 1 To 12
            cmbMonth.AddItem MonthName(i, False)
            cmbMonth.ItemData(cmbMonth.NewIndex) = i
        Next i
        cmbMonth.ListIndex = 0
        txtItem(0).Text = Year(Now)
    End If
    
End Sub
Private Sub Form_Load()
Dim txtSQL$
    Loading = True
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    Loading = False
    Call ChooseItem(cmbComp, frmEOP.cmbComp.ItemData(frmEOP.cmbComp.ListIndex))
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not IsNumeric(txtItem(0).Text) Then
        txtItem(0).Text = Format(Now, "yyyy")
    End If
End Sub


