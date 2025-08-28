VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDisbFind 
   Caption         =   "Search for Payables to make Disbursements on"
   ClientHeight    =   8445
   ClientLeft      =   2910
   ClientTop       =   900
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   ScaleHeight     =   8445
   ScaleWidth      =   10350
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   10095
      Begin VB.ComboBox cmbCurr 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   1600
         Width           =   3615
      End
      Begin VB.CommandButton cmdCust_Supp 
         Caption         =   "..."
         Height          =   255
         Left            =   6720
         TabIndex        =   8
         Top             =   1320
         Width           =   315
      End
      Begin VB.OptionButton optRef 
         Caption         =   "Search by Transaction Date"
         Height          =   255
         Index           =   0
         Left            =   7560
         TabIndex        =   9
         Top             =   220
         Value           =   -1  'True
         Width           =   2415
      End
      Begin VB.OptionButton optRef 
         Caption         =   "Search by Due Date"
         Height          =   255
         Index           =   1
         Left            =   7560
         TabIndex        =   10
         Top             =   500
         Width           =   1815
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   960
         Width           =   5415
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   600
         Width           =   5415
      End
      Begin VB.ComboBox cmbComp 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   4575
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "F&ind"
         Height          =   375
         Index           =   0
         Left            =   8280
         TabIndex        =   15
         Top             =   1560
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   300
         Index           =   0
         Left            =   8280
         TabIndex        =   12
         Top             =   840
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   60293121
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   300
         Index           =   2
         Left            =   8280
         TabIndex        =   14
         Top             =   1200
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   60293121
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Currency:"
         Height          =   255
         Index           =   12
         Left            =   720
         TabIndex        =   29
         Top             =   1630
         Width           =   855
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
         Left            =   7560
         TabIndex        =   13
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblCust_Supp 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Left            =   1680
         TabIndex        =   25
         Top             =   1320
         Width           =   4935
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Customer/Supplier:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   7
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Journal &Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   600
         TabIndex        =   5
         Top             =   960
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   3
         Top             =   600
         Width           =   735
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
         Left            =   840
         TabIndex        =   1
         Top             =   240
         Width           =   735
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
         Left            =   7560
         TabIndex        =   11
         Top             =   840
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Height          =   6135
      Left            =   120
      TabIndex        =   27
      Top             =   2040
      Width           =   10095
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   4800
         Width           =   1095
      End
      Begin VB.ComboBox cmbJTSave 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   5640
         Width           =   4095
      End
      Begin VB.ComboBox cmbJourSave 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   5280
         Width           =   4095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   2
         Left            =   7560
         TabIndex        =   23
         Top             =   5160
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   4
         Left            =   7560
         TabIndex        =   24
         Top             =   5640
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   4215
         Left            =   120
         TabIndex        =   16
         Top             =   480
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   7435
         _Version        =   393216
         Cols            =   8
         SelectionMode   =   1
         AllowUserResizing=   1
      End
      Begin VB.Label lblEstTot 
         Height          =   255
         Left            =   5520
         TabIndex        =   33
         Top             =   4920
         Width           =   1575
      End
      Begin VB.Label lbl 
         Caption         =   "Total Costs:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   15
         Left            =   4440
         TabIndex        =   32
         Top             =   4920
         Width           =   1095
      End
      Begin VB.Label lblBatch 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "99"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2760
         TabIndex        =   30
         Top             =   4920
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Sav&e as Journal Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   840
         TabIndex        =   21
         Top             =   5640
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Sa&ve as Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   1320
         TabIndex        =   19
         Top             =   5280
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Batch # :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   1680
         TabIndex        =   18
         Top             =   4920
         Width           =   975
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to select a transaction for payment."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   4575
      End
   End
   Begin VB.Label lblBatchType 
      Caption         =   "Batch Type - Hidden Field"
      ForeColor       =   &H000000FF&
      Height          =   735
      Left            =   0
      TabIndex        =   31
      Top             =   720
      Visible         =   0   'False
      Width           =   1095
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
Attribute VB_Name = "frmDisbFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub

Private Sub chk_Click()
    Dim i As Integer
    If chk.Value = 1 Then
        For i = 1 To grd.Rows - 1
                 grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else
        For i = 1 To grd.Rows - 1
                 grd.TextArray(i * grd.Cols + 1) = ""
        Next i
    End If
    Call Res_Total
End Sub

Private Sub cmbComp_Click()
 Dim txtSQL$

    cmbJour.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'P' ORDER by journal_code"
        Call LoadBox_wText(cmbJour, txtSQL, 0, vALL)
    End If
    cmbJourSave.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'D' ORDER by journal_code"
        Call LoadBox(cmbJourSave, txtSQL, 0)
        If Len(Trim$(gDSBJour)) > 0 Then
            Call ChooseText_wDash(cmbJourSave, gDSBJour)
        End If
    End If
    If Loading = True Then Exit Sub
    gCHANGE = True

End Sub

Private Sub cmbJour_Click()
Dim txtSQL$

    If cmbJour.Text = vALL Then Exit Sub
    cmbJType.clear
    If cmbJour.ListIndex > 0 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox_wText(cmbJType, txtSQL, 0, vALL)
    End If
    If Loading Then Exit Sub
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
    If Loading Then Exit Sub
    gCHANGE = True
    
End Sub

Private Sub cmbJTSave_Click()

    If Loading Then Exit Sub
    gCHANGE = True
    
End Sub


Private Sub cmbJType_Click()

    If Loading Then Exit Sub
    gCHANGE = True
    
End Sub

Private Sub cmdCust_Supp_Click()
Dim txtSQL$
Dim s_id As String

    lblCust_Supp.Caption = ""
    frmFindRef.Tag = "CSR"
    LoadVBForm frmFindRef
    gCHANGE = False
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If frmFindRef.optRef(0).Value = True Then   'Customer
            If Val(frmFindRef.Tag) > 0 Then
                txtSQL$ = "Select customer_id, name FROM customer "
                txtSQL$ = txtSQL$ & " WHERE customer_id= " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    cmdCust_Supp.Tag = "C"
                    lblCust_Supp.Visible = True
                    lblCust_Supp.Caption = Format(RECSET(0)("name"))
                    lblCust_Supp.Tag = Val(frmFindRef.Tag)
                End If
                cmdCust_Supp.Tag = "C"
            End If
        Else    'Supplier
            If frmFindRef.grdList.row > 0 Then
                txtSQL$ = "Select supplier_id,name FROM supplier "
                txtSQL$ = txtSQL$ & " WHERE supplier_id = " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    lblCust_Supp.Visible = True
                    cmdCust_Supp.Tag = "S"
                    lblCust_Supp.Caption = RECSET(0)("name")
                    lblCust_Supp.Tag = Val(frmFindRef.Tag)
                End If
                cmdCust_Supp.Tag = "S"
            End If
        End If
        Unload frmFindRef
        Set frmFindRef = Nothing
   End If
   
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim sc_id As Long
Dim jCode As String
Dim jType As String
Dim i, batch As Integer
Dim batch_type As String
Dim rowSelected As Boolean

    Select Case Index
    Case 0:     'Find transaction
        If CDate(DTPick(0).Value) > CDate(DTPick(2).Value) Then
            MsgBox "Please check the dates", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        Call FindTransactions
        
    Case 2:     'Save
        gCHANGE = False
        If Me.Tag = 0 Then
            batch = Val(lblBatch.Caption)
        Else
            batch = Me.Tag
        End If
       
        If cmbJourSave.ListIndex > -1 Then
            jCode = Trim$(Left$(cmbJourSave.Text, InStr(cmbJourSave.Text, "-") - 1))
        Else
            jCode = ""
        End If
        If cmbJTSave.ListIndex > -1 Then
            jType = Trim$(Left$(cmbJTSave.Text, InStr(cmbJTSave.Text, "-") - 1))
        Else
            jType = ""
        End If
        
        rowSelected = False
        gDB.BeginTrans
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                rowSelected = True
                
                txtSQL$ = "SELECT company_code, supplier_customer, supplier, customer, name, address_1, address_2, address_3, address_4, check_MCO + ' - ' + description, ROUND((net - paid_amt) * exchange, 2) AS net FROM transaction_file WHERE transaction_number = " & grd.RowData(i) & ""
                If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                    If RECSET(0).fields(1).Value = "S" Then
                        sc_id = RECSET(0).fields(2).Value
                    ElseIf RECSET(0).fields(1).Value = "C" Then
                        sc_id = RECSET(0).fields(3).Value
                    Else
                        sc_id = 0
                    End If
                    'Insert leg_number 0
                    txtSQL$ = "INSERT INTO disbursement (batch_no, transaction_number, company_code, journal_code, journal_type, supplier_customer, sup_cust_id, description, net, currency_code, office_id, creator_id, creation_date)"
                    txtSQL$ = txtSQL$ & " VALUES (" & batch & ", " & grd.RowData(i) & ", " & RECSET(0).fields(0).Value & ", '" & jCode & "', '" & jType & "', '" & RECSET(0).fields(1).Value & "', " & sc_id & ", '" & Trim$(FixQuote(RECSET(0).fields(9).Value)) & "', " & RECSET(0)("net") & ", '" & Trim$(Left$(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1)) & "', " & gOffID & ", '" & FixQuote(gUSRID) & "', '" & Now & "')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
        Next i
        
        If rowSelected = True Then
            MsgBox "Batch # : " & lblBatch.Caption & " successfully saved.", vbExclamation, GetAppTitle
        End If

        gDB.CommitTrans
        Unload Me
        
    Case 4:     'Cancel
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
     
    If Val(Me.Tag) > 0 Then
        txtSQL$ = "SELECT distinct batch_no from disbursement WHERE batch_no = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            lblBatch.Caption = RECSET(0)("batch_no")
        End If
        txtSQL$ = "SELECT TOP 1 * from disbursement WHERE batch_no = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("posted") = 1 Then
                Call MsgBox("Batch has already been posted and cannot be added to!", vbOKOnly, GetAppTitle)
                Unload Me
                Exit Sub
            End If
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            cmbComp.enabled = False
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            cmbCurr.enabled = False
        End If
    
    Else
        lblBatch.Caption = GetId("CHQ_Batch")
    End If
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
        
    Call InitForm(Me)
    Call PlaceForm(Me)
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    'Load currency combo box
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    If gDSBCurr = "" Then
        Call ChooseText_wDash(cmbCurr, gCurr)
    Else
        Call ChooseText_wDash(cmbCurr, gDSBCurr)
    End If

    grd.Cols = 9
    grd.ColWidth(0) = 0     'trans#(hidden)
    grd.ColWidth(1) = 200   'x
    grd.ColWidth(2) = 1200  'trans_num
    grd.ColWidth(3) = 1200  'transaction_date
    grd.ColWidth(4) = 1000  'due_date
    grd.ColWidth(5) = 1200  'Amount
    grd.ColWidth(6) = 1200  'Currency
    grd.ColWidth(7) = 2500  'Name
    grd.ColWidth(8) = 2500  'Description
    
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(2).Format = dtpCustom
    DTPick(2).CustomFormat = gDateFmt
    DTPick(2).Value = Format(Now, gDateFmt)
    
    gCHANGE = False
    
End Sub


Private Sub FindTransactions()
Dim txtSQL$

    If optRef(0).Value = True Then
        txtSQL$ = "SELECT DISTINCT transaction_number, '', transaction_number as trans_num, transaction_date, due_date, ROUND((net - paid_amt) * exchange, 2), currency_code, name, description FROM disburse_view WHERE "
        txtSQL$ = txtSQL$ & "company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND disburse_view.type = 'P' AND disburse_view.open_item = 1 AND disburse_view.transaction_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND disburse_view.transaction_date < '" & Format(DateAdd("d", 1, DTPick(2).Value), gDateFmt) & "'"
        If cmbJour <> vALL And cmbJour.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "' "
        End If
        If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.journal_type = '" & Left$(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
        End If
        If lblCust_Supp.Caption <> "" Then
            If cmdCust_Supp.Tag = "C" Then
                txtSQL$ = txtSQL$ & " AND disburse_view.customer = " & lblCust_Supp.Tag & ""
            Else
                txtSQL$ = txtSQL$ & " AND disburse_view.supplier = " & lblCust_Supp.Tag & ""
            End If
        End If
        If cmbCurr <> vALL And cmbCurr.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.currency_code = '" & Trim$(Left$(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1)) & "' "
        End If
        If srtmnu(0).checked Then
            txtSQL$ = txtSQL$ & " order by transaction_date"
        ElseIf srtmnu(1).checked Then
            txtSQL$ = txtSQL$ & " order by name"
        End If
    Else
        txtSQL$ = "SELECT transaction_number, '', transaction_number as trans_num, transaction_date, due_date, ROUND((net - paid_amt) * exchange, 2), currency_code, name, description FROM disburse_view WHERE "
        txtSQL$ = txtSQL$ & "disburse_view.open_item = 1 AND disburse_view.type = 'P' AND disburse_view.due_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND disburse_view.due_date <= '" & Format(DTPick(2).Value, gDateFmt) & "'"
        txtSQL$ = txtSQL$ & "AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
        If cmbJour <> vALL And cmbJour.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "' "
        End If
        If cmbJType <> vALL And cmbJType.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.journal_type = '" & Left$(cmbJType.Text, (InStr(cmbJType.Text, "-")) - 1) & "' "
        End If
        If lblCust_Supp.Caption <> "" Then
            If cmdCust_Supp.Tag = "C" Then
                txtSQL$ = txtSQL$ & " AND disburse_view.customer = " & lblCust_Supp.Tag & ""
            Else
                txtSQL$ = txtSQL$ & " AND disburse_view.supplier = " & lblCust_Supp.Tag & ""
            End If
        End If
        If cmbCurr <> vALL And cmbCurr.ListIndex > -1 Then
            txtSQL$ = txtSQL$ & " AND disburse_view.currency_code = '" & Trim$(Left$(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1)) & "' "
        End If
        If srtmnu(0).checked Then
            txtSQL$ = txtSQL$ & " order by due_date"
        ElseIf srtmnu(1).checked Then
            txtSQL$ = txtSQL$ & " order by name"
        End If
    End If
    Call CLEARGrid(grd, "x" & vbTab & "Transaction" & vbTab & "TransDate" & vbTab & "DueDate" & vbTab & "Net" & vbTab & "Currency" & vbTab & "Name" & vbTab & "Description")
    Call LoadGrid(grd, txtSQL, "x" & vbTab & "Transaction" & vbTab & "TransDate" & vbTab & "DueDate" & vbTab & "Net" & vbTab & "Currency" & vbTab & "Name" & vbTab & "Description")
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    
    If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
        grd.Text = "x"
    Else
        grd.Text = ""
    End If
    Call Res_Total

End Sub
Public Sub Res_Total()
    Dim i As Integer
    'This procedure culculates total amount selected in the batch
    lblEstTot.Caption = 0
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" Then
            lblEstTot = Val(lblEstTot) + Val(grd.TextMatrix(i, 5))
        End If
    Next i
    lblEstTot.Caption = Format(lblEstTot.Caption, "###0.00;-###0.00")
End Sub


Private Sub grd_KeyDown(KeyCode As Integer, Shift As Integer)
If vbKeyTab Then
    Call grd_Click
End If
End Sub

Private Sub grd_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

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

