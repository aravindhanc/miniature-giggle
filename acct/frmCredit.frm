VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCredit 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Credit Card Transactions"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   7950
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog CMD1 
      Left            =   6480
      Top             =   480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7950
      TabIndex        =   11
      Top             =   4890
      Width           =   7950
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Close"
         Height          =   375
         Index           =   6
         Left            =   6600
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Record"
         Height          =   375
         Index           =   3
         Left            =   5160
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3375
   End
   Begin VB.ComboBox cmbStatus 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   3375
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   4920
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4320
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdCC 
      Height          =   3015
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   5318
      _Version        =   393216
      SelectionMode   =   1
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   2
      Left            =   600
      TabIndex        =   0
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Transaction Status:"
      Height          =   255
      Index           =   1
      Left            =   600
      TabIndex        =   2
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label lbl 
      Caption         =   "List of Transactions:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   2055
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Export for Authorisation"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Import Authorised Transactions"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Record Transactions ..."
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "Copy to Reservation &Notations"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Transaction"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Transaction"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Transaction"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   2
      Begin VB.Menu srtmnu 
         Caption         =   "By &Date"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Card&holder"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Card &Number"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Reference #"
         Index           =   3
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Amount"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Print"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmCredit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$

Private Sub loadCC()
Dim txtSQL$
Dim rcds&

    If cmbStatus.ListIndex < 0 Then Exit Sub
    
    If cmbComp.ListIndex > 0 Then
        txtSQL$ = "SELECT credit_card.transaction_id, credit_card.transactionopendate, "
        txtSQL$ = txtSQL$ & "credit_card.cardholder, credit_card.cardnumber, "
        txtSQL$ = txtSQL$ & "credit_card.employeeid, "
        txtSQL$ = txtSQL$ & "CONVERT(money, credit_card.transactionamount) as amount "
        txtSQL$ = txtSQL$ & "FROM credit_card INNER JOIN trip_header ON "
        txtSQL$ = txtSQL$ & "trip_header.trip_id = credit_card.employeeid "
        txtSQL$ = txtSQL$ & "WHERE credit_card.status1 = " & cmbStatus.ListIndex & " "
        txtSQL$ = txtSQL$ & "AND trip_header.company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    Else
        txtSQL$ = "SELECT transaction_id, transactionopendate, cardholder, cardnumber, employeeid, CONVERT(money, credit_card.transactionamount) as amount FROM credit_card "
        txtSQL$ = txtSQL$ & "WHERE credit_card.status1 = " & cmbStatus.ListIndex
    End If
    If srtmnu(0).checked Then
        txtSQL$ = txtSQL$ & " order by transactionopendate"
    ElseIf srtmnu(1).checked Then
        txtSQL$ = txtSQL$ & " order by cardholder"
    ElseIf srtmnu(2).checked Then
        txtSQL$ = txtSQL$ & " order by cardnumber"
    ElseIf srtmnu(3).checked Then
        txtSQL$ = txtSQL$ & " order by employeeid"
    ElseIf srtmnu(4).checked Then
        txtSQL$ = txtSQL$ & " order by amount"
    End If
    rcds& = LoadGrid(grdCC, txtSQL, "Date" & vbTab & "Cardholder" & vbTab & "CC #" & vbTab & "Res #" & vbTab & "Amount")
    grdCC.ColAlignment(3) = 1
    If rcds& > 0 Then
        If cmbStatus.ListIndex = 0 Then
            flemnu(0).enabled = True
            flemnu(1).enabled = False
            flemnu(3).enabled = False
            btnAdm(3).enabled = False
            flemnu(4).enabled = False
        ElseIf cmbStatus.ListIndex = 1 Then
            flemnu(0).enabled = False
            flemnu(1).enabled = True
            flemnu(3).enabled = False
            btnAdm(3).enabled = False
            flemnu(4).enabled = False
        ElseIf cmbStatus.ListIndex = 2 Then
            flemnu(0).enabled = False
            flemnu(1).enabled = False
            flemnu(3).enabled = True
            btnAdm(3).enabled = True
            flemnu(4).enabled = False
        ElseIf cmbStatus.ListIndex = 3 Then
            flemnu(0).enabled = False
            flemnu(1).enabled = False
            flemnu(3).enabled = False
            btnAdm(3).enabled = False
            flemnu(4).enabled = True
       End If
    Else
        flemnu(0).enabled = False
        flemnu(1).enabled = False
        flemnu(3).enabled = False
        btnAdm(3).enabled = False
        flemnu(4).enabled = False
    End If
    
End Sub
Private Sub btnAdm_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call optmnu_Click(Index)
    
End Sub

Private Sub cmbComp_Click()

    Call loadCC
    
End Sub

Private Sub cmbStatus_Click()
    
    Call loadCC
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, prnt$, flename$
Dim i As Long
Dim j As Integer
Dim k As Integer
Dim lastChar As Integer
Dim inLine() As String

    Select Case Index
    Case 0:     'Export
        If cmbComp.ListIndex > 0 Then
            txtSQL$ = "SELECT version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip "
            txtSQL$ = txtSQL$ & "FROM credit_card INNER JOIN trip_header ON "
            txtSQL$ = txtSQL$ & "trip_header.trip_id = credit_card.employeeid "
            txtSQL$ = txtSQL$ & "WHERE credit_card.status1 = " & cmbStatus.ListIndex & " "
            txtSQL$ = txtSQL$ & "AND trip_header.company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
        Else
            txtSQL$ = "SELECT version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip FROM credit_card "
            txtSQL$ = txtSQL$ & "WHERE credit_card.status1 = " & cmbStatus.ListIndex
        End If
        'txtSQL$ = "SELECT version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip FROM credit_card WHERE status1 = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            CMD1.Filename = ""
            CMD1.DialogTitle = "Export Credit Card"
            CMD1.InitDir = "C:\"
            CMD1.Filter = "Text Files (*.txt; *.csv)|*.txt;*.csv|All Files (*.*)|*.*"
            CMD1.ShowSave
            If Len(CMD1.Filename) > 0 Then
                flename = CMD1.Filename
                i = FreeFile
                Open flename$ For Output As #i
                
                Do Until RECSET(0).EOF
                    prnt$ = ""
                    For j = 0 To RECSET(0).Fields.Count - 1
                            If j > 0 Then
                                If vb6IsNull(RECSET(0).Fields(j).Value) Or Len(Trim$(RECSET(0).Fields(j).Value)) <= 0 Then
                                    prnt$ = prnt$ & ","" """
                                 Else
                                    If j = 7 Or j = 8 Then
                                        prnt$ = prnt$ & ",""" & Format(RECSET(0).Fields(j).Value, "00000.00") & """"
                                    Else
                                        prnt$ = prnt$ & ",""" & RECSET(0).Fields(j).Value & """"
                                    End If
                                End If
                            Else
                               If j = 7 Or j = 8 Then
                                    prnt$ = prnt$ & """" & Format(RECSET(0).Fields(j).Value, "00000.00") & """"
                                Else
                                    prnt$ = prnt$ & """" & RECSET(0).Fields(j).Value & """"
                                End If
                            End If
                            
                    Next j
                    'prnt$ = prnt$ & vbLf
                    Print #i, prnt$
                    RECSET(0).MoveNext
                Loop
        
                Close i
                txtSQL$ = "UPDATE credit_card SET status1 = 1 WHERE status1 = 0"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                End If
                
                Call MsgBox("Export Complete.", vbExclamation, GetAppTitle)
                cmbStatus.ListIndex = 1
            End If
        End If
        
    Case 1:     'Import
        If grdCC.Rows > 1 Then
            CMD1.Filename = ""
            CMD1.DialogTitle = "Import Credit Card"
            CMD1.InitDir = "C:\"
            CMD1.Filter = "Text Files (*.txt; *.csv)|*.txt;*.csv|All Files (*.*)|*.*"
            CMD1.ShowOpen
            If Len(CMD1.Filename) Then
                flename = CMD1.Filename
                i = FreeFile
                Open flename$ For Input As #i Len = 32767
                gDB.BeginTrans
                While Not EOF(i)
                    Line Input #i, prnt$
                
                    ReDim inLine(1)
                    inLine(1) = prnt$

                    txtSQL$ = "SELECT transaction_id, version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip FROM credit_card WHERE status1 = 1"
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        For j = 1 To UBound(inLine)
                            RECSET(0).MoveFirst
                            lastChar = 0
                            Do Until RECSET(0).EOF
                                If Format(RECSET(0)("cardnumber")) = Format(Split(inLine(j), ",")(2)) Then
                                    Select Case Int(Split(inLine(j), ",")(1))
                                    Case 4:         'Ready for deposit
                                        txtSQL$ = "UPDATE credit_card SET transactionamount = " & Trim$(Split(inLine(j), ",")(7)) & ", authorizedamount = " & Trim$(Split(inLine(j), ",")(8)) & ", status1 = 2, approvalcode = '" & Trim$(Split(inLine(j), ",")(15)) & "', responsecode = '" & Trim$(Split(inLine(j), ",")(16)) & "' WHERE transaction_id = " & RECSET(0)("transaction_id")
                                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                            gDB.RollbackTrans
                                            Close i
                                            Exit Sub
                                        End If
                                        lastChar = 1
                                        Exit Do
                                    Case 0, 2, 6:   'Declined
                                        txtSQL$ = "UPDATE credit_card SET status1 = 3, approvalcode = '" & Trim$(Split(inLine(j), ",")(15)) & "', responsecode = '" & Trim$(Split(inLine(j), ",")(16)) & "' WHERE transaction_id = " & RECSET(0)("transaction_id")
                                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                            gDB.RollbackTrans
                                            Close i
                                            Exit Sub
                                        End If
                                        lastChar = 1
                                        Exit Do
                                    End Select
                                End If
                                RECSET(0).MoveNext
                            Loop
                            If Int(Split(inLine(j), ",")(1)) = 4 And lastChar = 0 Then   'Ready for deposit
                                'If line does not match a transaction, insert into credit card
                                txtSQL$ = "INSERT INTO credit_card (version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip, status1) VALUES "
                                For k = 0 To 18
                                    If k = 0 Then
                                        prnt$ = "'" & Split(inLine(j), ",")(k) & "'"
                                    Else
                                        If k = 7 Or k = 8 Then
                                            prnt$ = prnt$ & ", " & Split(inLine(j), ",")(k)
                                        Else
                                            prnt$ = prnt$ & ", '" & Split(inLine(j), ",")(k) & "'"
                                        End If
                                    End If
                                Next k
                                txtSQL$ = txtSQL$ & "(" & prnt$ & ", 2)"
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Close i
                                    Exit Sub
                                End If
                            End If
                        Next j
                    End If
                Wend
                gDB.CommitTrans
                Close i
                
                Call MsgBox("Import Complete.", vbExclamation, GetAppTitle)
                cmbStatus.ListIndex = 2
            End If
        End If
        
    Case 3:     'record Transactions
        'frmCreditRecTr.Show vbModal
                
    Case 4:     'Copy Declined Trans into Res Notations
        txtSQL$ = "SELECT version, transactionstatus, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip "
        txtSQL$ = txtSQL$ & "FROM credit_card INNER JOIN trip_header ON "
        txtSQL$ = txtSQL$ & "(trip_header.trip_id = credit_card.employeeid) "
        txtSQL$ = txtSQL$ & "WHERE credit_card.status1 = " & cmbStatus.ListIndex
        If cmbComp.ListIndex > 0 Then
            txtSQL$ = txtSQL$ & " AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
        End If
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            gDB.BeginTrans
            Do Until RECSET(0).EOF
                prnt$ = "Credit Card Declined - " & RECSET(0)("approvalcode") & vbCrLf
                prnt$ = prnt$ & RECSET(0)("cardtype") & " " & RECSET(0)("cardnumber") & " " & RECSET(0)("expirationdate") & "; " & vbCrLf
                prnt$ = prnt$ & RECSET(0)("cardholder") & "; " & vbCrLf
                prnt$ = prnt$ & RECSET(0)("cardtype") & " " & RECSET(0)("cardholderaddress") & " " & RECSET(0)("cardholderzip") & "; " & vbCrLf
                prnt$ = prnt$ & FormatCurrency(RECSET(0)("transactionamount"))
                txtSQL$ = "INSERT INTO notes (trip_id, note_id, usr_id, usr_name, note_date, note_text, reminder_date, notation_code, notation_source, status1, completed_on) "
                txtSQL$ = txtSQL$ & " VALUES (" & RECSET(0)("employeeid") & ", " & GetId("NOTE") & ", '" & FixQuote(gUSRID) & "', '" & FixQuote(gUSRName) & "', CONVERT(varchar(24), GETDATE(), 0), '" & FixQuote(prnt$) & "', CONVERT(varchar(24), GETDATE(), 1), 8, 'B', '', CONVERT(varchar(24), GETDATE(), 1))"
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                RECSET(0).MoveNext
            Loop
            If cmbComp.ListIndex <= 0 Then
                txtSQL$ = "DELETE FROM credit_card WHERE status1 = " & cmbStatus.ListIndex
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Else
                txtSQL$ = "DELETE credit_card FROM credit_card, trip_header WHERE trip_header.trip_id = credit_card.employeeid AND credit_card.status1 = " & cmbStatus.ListIndex & " AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
            gDB.CommitTrans
        End If
        Call cmbStatus_Click
        
    Case 5:     'Dash
    
    Case 6:     'Close
        Unload Me
        
    End Select
    
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    SetMousePointer vb6Hourglass
    grdCC.Cols = 6
    grdCC.Row = 0
    grdCC.ColWidth(0) = 200
    grdCC.ColWidth(1) = 1000
    grdCC.ColWidth(2) = 2000
    grdCC.ColWidth(3) = 2000
    grdCC.ColWidth(4) = 1000
    grdCC.ColWidth(5) = 1000
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox_wText(cmbComp, txtSQL, 0, "[All]")
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    cmbStatus.AddItem "Awaiting Authorization"
    cmbStatus.AddItem "Authorization in Progress"
    cmbStatus.AddItem "Ready for Deposit"
    cmbStatus.AddItem "Declined"
    cmbStatus.ListIndex = 0
    
    SetMousePointer vb6Default
    
End Sub

Private Sub grdCC_DblClick()

    Call optmnu_Click(2)
    
End Sub


Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0: 'add
        gMODIFY = False
        
        LoadVBForm frmAddCredit
        frmAddCredit.Caption = "Add " & frmAddCredit.Caption
        frmAddCredit.Show vbModal
        If gCHANGE = True Then
            Call cmbStatus_Click
        End If
        
    Case 1: 'delete
        If grdCC.RowData(grdCC.Row) <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to DELETE Transaction for " & grdCC.TextArray(grdCC.Row * grdCC.Cols + 2) & " ?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        txtSQL = "DELETE FROM credit_card WHERE transaction_id = " & grdCC.RowData(grdCC.Row)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        Call cmbStatus_Click
    
    Case 2: ' modify
        If grdCC.RowData(grdCC.Row) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddCredit
        frmAddCredit.Caption = "Modify " & frmAddCredit.Caption
        frmAddCredit.Tag = grdCC.RowData(grdCC.Row)
        frmAddCredit.Show vbModal
        If gCHANGE = True Then
            Call cmbStatus_Click
        End If
        
    End Select
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String

    frmTxt$ = "{credit_card.status1} = " & cmbStatus.ListIndex & ""
    If cmbComp.Text <> "[All]" Then
        frmTxt$ = frmTxt$ & " AND {trip_header.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex)
    End If
    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    rptTitle = "Credit Card"
    rptName = gRPTDIR & "credit_card.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
 
End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer

    SetMousePointer vb6Hourglass
    
    For i = 0 To 4
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load Add ons with new sort
    Call loadCC
    
    SetMousePointer vb6Default

End Sub
