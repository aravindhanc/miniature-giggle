VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAPRefund 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Customer Refund"
   ClientHeight    =   6105
   ClientLeft      =   2895
   ClientTop       =   885
   ClientWidth     =   8625
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   8625
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8415
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   315
         Index           =   0
         Left            =   6720
         TabIndex        =   11
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54591489
         CurrentDate     =   37305
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "On Request"
         Height          =   255
         Index           =   3
         Left            =   4440
         TabIndex        =   9
         Top             =   960
         Width           =   1335
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Cancelled"
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   8
         Top             =   960
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Quotation"
         Height          =   255
         Index           =   1
         Left            =   2160
         TabIndex        =   7
         Top             =   960
         Width           =   1095
      End
      Begin VB.CheckBox chkStatus 
         Caption         =   "Operation"
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   6
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox cmbMarket 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   600
         Width           =   3015
      End
      Begin VB.ComboBox cmbComp 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   3015
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "F&ind"
         Height          =   375
         Index           =   0
         Left            =   6720
         TabIndex        =   14
         Top             =   960
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   315
         Index           =   1
         Left            =   6720
         TabIndex        =   13
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54591489
         CurrentDate     =   37305
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Status: "
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Market: "
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   3
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Departure Date  From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   4920
         TabIndex        =   10
         Top             =   240
         Width           =   1695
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
         Left            =   6360
         TabIndex        =   12
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Compa&ny:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   600
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Height          =   4455
      Left            =   120
      TabIndex        =   15
      Top             =   1560
      Width           =   8415
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   2175
         Left            =   120
         TabIndex        =   17
         Top             =   480
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   3836
         _Version        =   393216
         WordWrap        =   -1  'True
         AllowUserResizing=   3
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000013&
         BorderStyle     =   0  'None
         ForeColor       =   &H000000FF&
         Height          =   285
         Index           =   2
         Left            =   3960
         TabIndex        =   29
         Top             =   3480
         Width           =   615
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000013&
         BorderStyle     =   0  'None
         ForeColor       =   &H00C00000&
         Height          =   285
         Index           =   1
         Left            =   3960
         TabIndex        =   27
         Top             =   3120
         Width           =   615
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H80000013&
         ForeColor       =   &H00C00000&
         Height          =   285
         Index           =   0
         Left            =   4680
         TabIndex        =   26
         Text            =   "txtItem"
         Top             =   3120
         Width           =   3495
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   4680
         TabIndex        =   25
         Text            =   "cmbAcct"
         Top             =   3480
         Width           =   3495
      End
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   2760
         Width           =   1095
      End
      Begin VB.ComboBox cmbJTSave 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   3480
         Width           =   2535
      End
      Begin VB.ComboBox cmbJourSave 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   3120
         Width           =   2535
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   2
         Left            =   5640
         TabIndex        =   23
         Top             =   3960
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   4
         Left            =   6960
         TabIndex        =   24
         Top             =   3960
         Width           =   1215
      End
      Begin VB.Label lblInfo 
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   1560
         TabIndex        =   28
         Top             =   2760
         Width           =   6615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Journal Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   21
         Top             =   3480
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   480
         TabIndex        =   19
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column or use 'Tab'  in highlighted row  to select a reservation for creating payable transaction"
         ForeColor       =   &H00000080&
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   240
         Width           =   8175
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "F&ind"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "S&ort"
      Index           =   1
      Begin VB.Menu srtmnu 
         Caption         =   "By &Date"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Supplier"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAPRefund"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim fx  As Integer

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub chk_Click()
    Dim i As Integer
    If Chk.Value = 1 Then

        For i = 1 To grd.Rows - 1
                 grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else

        For i = 1 To grd.Rows - 1
                 grd.TextArray(i * grd.Cols + 1) = ""
        Next i
    End If
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$

    cmbJourSave.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'P' ORDER by journal_code"
        Call LoadBox(cmbJourSave, txtSQL, 0)
        If Len(Trim$(gDSBJour)) > 0 Then
            Call ChooseText_wDash(cmbJourSave, gDSBJour)
        End If
    End If
    If Loading = True Then Exit Sub
    gCHANGE = True
    
End Sub
Private Sub cmbJourSave_Click()
Dim txtSQL$

    If cmbJourSave.Text = vALL Then Exit Sub
        cmbJTSave.clear
    If cmbJourSave.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJourSave.Text, (InStr(cmbJourSave.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJTSave, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT journal.account_number + '-' + gl.description, journal.debit_credit, open_sw FROM journal, gl WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJourSave.Text, (InStr(cmbJourSave.Text, "-")) - 1) & "'"
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        txtItem(0).Text = RECSET(4).Fields(0).Value
        If RECSET(4).Fields(1).Value = "C" Then
            txtItem(1).Text = "Credit"
            txtItem(2).Text = "Debit"
            txtItem(1).Tag = "C"
            txtItem(2).Tag = "D"
        ElseIf RECSET(4).Fields(1).Value = "D" Then
            txtItem(1).Text = "Debit"
            txtItem(2).Text = "Credit"
            txtItem(1).Tag = "D"
            txtItem(2).Tag = "C"
        End If
    End If
    
    txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND active = 1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, 0)
    
    If Loading Then Exit Sub
    gCHANGE = True
    
End Sub
Private Sub cmbJTSave_Click()
    If Not Loading Then gCHANGE = True
End Sub
Private Sub cmbJType_Click()
    If Not Loading Then gCHANGE = True
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim sc_id As Long
Dim jType As String
Dim jSave As String
Dim i As Integer
'KC fix batch overflow error
'Dim batch As Integer
Dim batch As Long

    Select Case Index
    Case 0:     'Find transaction
        If CDate(dtPick(0).Value) > CDate(dtPick(1).Value) Then
            MsgBox "Please check the dates", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        Call FindTransactions
        
    Case 2:     'Save
        gCHANGE = False
        If cmbJTSave.ListIndex > -1 Then
            jType = Trim$(Left$(cmbJTSave.Text, InStr(cmbJTSave.Text, "-") - 1))
        Else
            jType = ""
        End If
       
        If cmbJourSave.ListIndex > -1 Then
            jSave = Trim$(Left$(cmbJourSave.Text, InStr(cmbJourSave.Text, "-") - 1))
        Else
            jSave = ""
        End If
        
        gDB.BeginTrans
        
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" Then
                Me.Tag = GetId("TRANSACTION")
                'trip_header
                txtSQL$ = "INSERT INTO trip_header(transaction_number, transaction_date,"
                txtSQL$ = txtSQL$ & " company_code, journal_code, journal_type, supplier_customer,"
                txtSQL$ = txtSQL$ & " supplier, name, status1, open_item, gross, commission,"
                txtSQL$ = txtSQL$ & " net, description, debit_credit, due_date,"
                txtSQL$ = txtSQL$ & " address_1, address_2, address_3, creator_id, creation_date, paid_amt) VALUES"
                txtSQL$ = txtSQL$ & " (" & Me.Tag & ", getdate(), " & cmbComp.ItemData(cmbComp.ListIndex) & ","
                txtSQL$ = txtSQL$ & " '" & jSave & "', '" & jType & "', 'C', '', '" & grd.TextMatrix(grd.row, 3) & "'"
                txtSQL$ = txtSQL$ & " '', 0, CONVERT(money,'" & grd.TextMatrix(grd.row, 6) & "'"
                txtSQL$ = txtSQL$ & " CONVERT(money,'" & grd.TextMatrix(grd.row, 7) & "'"
                txtSQL$ = txtSQL$ & " CONVERT(money,'" & grd.TextMatrix(grd.row, 6) - grd.TextMatrix(grd.row, 7) & "'"
                txtSQL$ = txtSQL$ & " 'Refund', '" & txtItem(0).Tag & "', CONVERT(money,'')"
                txtSQL$ = txtSQL$ & " '" & grd.TextMatrix(grd.row, 15) & "', '" & grd.TextMatrix(grd.row, 16) & "', '" & grd.TextMatrix(grd.row, 17) & "',"
                txtSQL$ = txtSQL$ & " '" & FixQuote(gUSRID) & "', getdate() , '" & grd.TextMatrix(grd.row, 8) & "')"
                
                'leg 0
                txtSQL$ = "INSERT INTO trip_detail(transaction_number, leg_number, debit_credit,"
                txtSQL$ = txtSQL$ & " account_number, apply_to, ref_number, transaction_type"
                txtSQL$ = txtSQL$ & " description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group VALUES"
                txtSQL$ = txtSQL$ & " ()"
                'leg 1
                txtSQL$ = "INSERT INTO trip_detail(transaction_number, leg_number, debit_credit,"
                txtSQL$ = txtSQL$ & " account_number, apply_to, ref_number, transaction_type"
                txtSQL$ = txtSQL$ & " description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group VALUES"
                txtSQL$ = txtSQL$ & " ()"
            End If
        Next i
        
        gDB.CommitTrans
        MsgBox "Receivable transactions successfully saved.", vbExclamation, GetAppTitle
        Unload Me
        
    Case 4:     'Cancel
        Unload Me
        
    End Select
        
End Sub
Private Sub Form_Activate()
Dim txtSQL$
    Loading = False
End Sub
Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    Loading = True
    fx = LoadedFormIndex("frmAPTrans")
    Call PlaceForm(Me)
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    txtSQL$ = "SELECT id, description FROM lookup "
    txtSQL$ = txtSQL$ & "WHERE type='MARKETING CODE' "
    txtSQL$ = txtSQL$ & "AND id > 0 "
    Call LoadBox_wText(cmbMarket, txtSQL, 0, vALL)
    
    grd.Cols = 18
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 200
    grd.ColWidth(2) = 600 'trip_id
    grd.ColWidth(3) = 1800 'name
    grd.ColWidth(4) = 900 'group_name
    grd.ColWidth(5) = 900 'start_date
    grd.ColWidth(6) = 900  'totPrice
    grd.ColWidth(7) = 900  'totComm
    grd.ColWidth(8) = 900  'totPay
    grd.ColWidth(9) = 900  'totRec
    grd.ColWidth(10) = 900  'totDue
    grd.ColWidth(11) = 900  'status
    grd.ColWidth(12) = 900  'creator
    grd.ColWidth(13) = 900  'operator
    grd.ColWidth(14) = 0 'customer_id
    grd.ColWidth(15) = 0 'address_1
    grd.ColWidth(16) = 0 'address_2
    grd.ColWidth(17) = 0 'address_3
        
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Format(Now, gDateFmt)
    
    For i = 0 To 3
        chkStatus(i).Value = vbChecked
    Next i
    
    gCHANGE = False
    
End Sub
Private Sub FindTransactions()
Dim txtSQL$
Dim sstat As String
Dim bFlag As Boolean
    
    sstat = ""
    bFlag = False
    If chkStatus(0).Value = vbChecked Then
        sstat = "'O',"
    End If
    If chkStatus(1).Value = vbChecked Then
        sstat = sstat & "'Q',"
    End If
    If chkStatus(2).Value = vbChecked Then
        sstat = sstat & "'X',"
    End If
    If chkStatus(3).Value = vbChecked Then
        sstat = sstat & "'R',"
    End If
    If Len(sstat) > 0 Then
        sstat = mId(sstat, 1, Len(sstat) - 1)
        sstat = "(" & sstat & ")"
    Else
        MsgBox "Plese check at least one status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
   
    txtSQL$ = "SELECT trip_id, '', trip_id, name, group_name, start_date, totPrice, totComm, totPay,"
    txtSQL$ = txtSQL$ & " totRec, (totPrice - TotComm - TotRec) as totDue, status, creator, operator, customer_id,"
    txtSQL$ = txtSQL$ & " address_1, address_2, city + ', ' + state as address_3"
    txtSQL$ = txtSQL$ & " FROM trip_header_view1 WHERE trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND status1 IN " & sstat & " "
    txtSQL$ = txtSQL$ & " AND (totPrice - TotComm - TotRec) < 0"
    txtSQL$ = txtSQL$ & " AND start_date >= CONVERT(datetime, '" & dtPick(0).Value & "')"
    txtSQL$ = txtSQL$ & " AND start_date <= CONVERT(datetime, '" & dtPick(1).Value & "')"
    If cmbMarket.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND market_code = " & cmbMarket.ItemData(cmbMarket.ListIndex) & ""
    End If
    txtSQL$ = txtSQL$ & " ORDER BY start_date, trip_id"
       
    Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res #" & vbTab & "Customer" & vbTab & "Group" & vbTab & "DepDate" & vbTab & "Price" & vbTab & "Comm" & vbTab & "Paid" & vbTab & "Rcvd" & vbTab & "Due" & vbTab & "Status" & vbTab & "Creator" & vbTab & "Operator")
    lblInfo.Caption = grd.Rows - 1 & " Records Found"
End Sub
Private Sub grd_Click()
    If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
        grd.Text = "x"
    Else
        grd.Text = ""
    End If
End Sub
Private Sub grd_KeyDown(KeyCode As Integer, Shift As Integer)
    If vbKeyTab Then
        Call grd_Click
    End If
End Sub
Private Sub grd_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
   
    For i = 0 To 1
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i
    srtmnu(Index).checked = True
    Call FindTransactions
    
End Sub

