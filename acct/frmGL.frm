VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmGL 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "General Ledger Setup"
   ClientHeight    =   7170
   ClientLeft      =   510
   ClientTop       =   1590
   ClientWidth     =   10725
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7170
   ScaleWidth      =   10725
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   4335
   End
   Begin VB.CommandButton optsel 
      Caption         =   "&Modify"
      Height          =   375
      Index           =   2
      Left            =   2520
      TabIndex        =   4
      Top             =   5160
      Width           =   975
   End
   Begin VB.CommandButton optsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   1440
      TabIndex        =   3
      Top             =   5160
      Width           =   975
   End
   Begin VB.CommandButton optsel 
      Caption         =   "&Add"
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   2
      Top             =   5160
      Width           =   975
   End
   Begin VB.Frame fraDetail 
      Caption         =   "Account Details"
      Height          =   6495
      Left            =   5880
      TabIndex        =   5
      Top             =   120
      Width           =   4695
      Begin VB.TextBox txtGlCostCentre 
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   29
         Top             =   4560
         Width           =   615
      End
      Begin VB.TextBox txtGlProduct 
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   28
         Top             =   4920
         Width           =   615
      End
      Begin VB.TextBox txtNaturalAcc 
         Height          =   285
         Left            =   1800
         MaxLength       =   5
         TabIndex        =   27
         Top             =   4200
         Width           =   735
      End
      Begin VB.TextBox txtGlCompany 
         Height          =   285
         Left            =   1800
         MaxLength       =   5
         TabIndex        =   26
         Top             =   3840
         Width           =   735
      End
      Begin VB.TextBox txtAcct 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         MaxLength       =   9
         TabIndex        =   7
         Top             =   600
         Width           =   2025
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   120
         MaxLength       =   50
         TabIndex        =   10
         Top             =   1200
         Width           =   4425
      End
      Begin VB.CheckBox chkActive 
         Caption         =   "Active Account"
         Height          =   255
         Left            =   2160
         TabIndex        =   8
         Top             =   600
         Width           =   1455
      End
      Begin VB.Frame Frame4 
         Caption         =   "Account Type"
         Height          =   615
         Left            =   120
         TabIndex        =   11
         Top             =   1560
         Width           =   2895
         Begin VB.OptionButton optDC 
            Caption         =   "Credit"
            Height          =   255
            Index           =   1
            Left            =   1440
            TabIndex        =   13
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optDC 
            Caption         =   "Debit"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   12
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Statement Type"
         Height          =   855
         Left            =   120
         TabIndex        =   14
         Top             =   2280
         Width           =   3495
         Begin VB.OptionButton optstate 
            Caption         =   "Other"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   17
            Top             =   480
            Width           =   855
         End
         Begin VB.OptionButton optstate 
            Caption         =   "Income Statement"
            Height          =   255
            Index           =   1
            Left            =   1680
            TabIndex        =   16
            Top             =   240
            Width           =   1695
         End
         Begin VB.OptionButton optstate 
            Caption         =   "Balance Sheet"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   15
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
         Begin VB.TextBox txtType 
            BackColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   1080
            MaxLength       =   2
            TabIndex        =   18
            Top             =   480
            Width           =   1545
         End
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   240
         MaxLength       =   50
         TabIndex        =   22
         Top             =   5640
         Width           =   3435
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   23
         Top             =   6000
         Width           =   1335
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   120
         MaxLength       =   50
         TabIndex        =   20
         Top             =   3480
         Width           =   3465
      End
      Begin VB.Label Label4 
         Caption         =   "GL Cost Centre:"
         Height          =   255
         Left            =   240
         TabIndex        =   33
         Top             =   4560
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "GL Product:"
         Height          =   255
         Left            =   240
         TabIndex        =   32
         Top             =   4920
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Natural Account No:"
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   4200
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "GL Company:"
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   3840
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "Descri&ption:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Account &Number:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label lbl 
         Caption         =   "&Equivalent Export Account:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   21
         Top             =   5280
         Width           =   2175
      End
      Begin VB.Label lbl 
         Caption         =   "&Bank Account Number:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   19
         Top             =   3240
         Width           =   2895
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   4
      Left            =   9120
      TabIndex        =   24
      Top             =   6720
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdAcct 
      Height          =   4335
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   7646
      _Version        =   393216
      WordWrap        =   -1  'True
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Caption         =   "Company:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   25
      Top             =   120
      Width           =   735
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
         Caption         =   "&Print"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   4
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
   Begin VB.Menu mnu 
      Caption         =   "So&rt"
      Index           =   2
      Begin VB.Menu srtmnu 
         Caption         =   "By Account &Number"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Description"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmGL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$
    txtSQL$ = "SELECT fiscal_mo_begin FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Tag = RECSET(0).fields(0).Value
    End If
    loadGL
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim dedcred As String
Dim glType As String
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
Dim debCred As String

    Select Case Index
    Case 0:         'Save
        If Len(txtAcct.Text) < 1 Then
            Call MsgBox("You must enter an account number.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        If optstate(2).Value = True Then
            If Len(txtType.Text) < 1 Then
                Call MsgBox("You must enter a statement type.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If optDC(0).Value = True Then
            debCred = "D"
        ElseIf optDC(1).Value = True Then
            debCred = "C"
        End If
        If optstate(0).Value = True Then
            glType = "B"
        ElseIf optstate(1).Value = True Then
            glType = "I"
        ElseIf optstate(2).Value = True Then
            glType = Trim$(txtType.Text)
        End If
        If gMODIFY Then
            txtSQL$ = "UPDATE gl SET company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ", account_number = '" & txtAcct.Text & "', description = '" & FixQuote(txtItem(0).Text) & "', "
            txtSQL$ = txtSQL$ & " debit_credit = '" & debCred & "', statement = '" & glType & "', equivalent_export = '" & Trim$(txtItem(1).Text) & "', bank_account_no='" & Trim$(txtItem(2).Text) & "', "
            txtSQL$ = txtSQL$ & " active = " & chkActive.Value & ", "
            txtSQL$ = txtSQL$ & " GLCompanyID = '" & Trim$(txtGlCompany.Text) & "', NaturalAccountNo = '" & Trim$(txtNaturalAcc.Text) & "', CostCentre = '" & Trim$(txtGlCostCentre.Text) & "', Product = '" & Trim$(txtGlProduct.Text) & "'"
            txtSQL$ = txtSQL$ & " WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & grdAcct.TextArray(grdAcct.row * grdAcct.Cols + 1) & "' "
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            
            txtSQL$ = "UPDATE balance set description = '" & FixQuote(txtItem(0).Text) & "', statement = '" & glType & "', debit_credit = '" & debCred & "' WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & grdAcct.TextArray(grdAcct.row * grdAcct.Cols + 1) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            
            Call MsgBox("Your data was successfully saved.", vbOKOnly, GetAppTitle)
            
        Else
            
            txtSQL$ = "INSERT INTO gl "
            txtSQL$ = txtSQL & "(company_code, account_number, description, debit_credit, "
            txtSQL$ = txtSQL & "statement, equivalent_export, bank_account_no ,active, GLCompanyID, NaturalAccountNo, CostCentre, Product) "
            txtSQL$ = txtSQL & "VALUES ("
            txtSQL$ = txtSQL & "" & cmbComp.ItemData(cmbComp.ListIndex) & ", "
            txtSQL$ = txtSQL & "'" & txtAcct.Text & "', "
            txtSQL$ = txtSQL & "'" & FixQuote(Trim$(txtItem(0).Text)) & "', "
            txtSQL$ = txtSQL & "'" & debCred & "', "
            txtSQL$ = txtSQL & "'" & glType & "', "
            txtSQL$ = txtSQL & "'" & Trim$(txtItem(1).Text) & "', "
            txtSQL$ = txtSQL & "'" & Trim$(txtItem(2).Text) & "', "
            txtSQL$ = txtSQL & "" & chkActive.Value & ", "
            txtSQL$ = txtSQL & "'" & txtGlCompany.Text & "', "
            txtSQL$ = txtSQL & "'" & txtNaturalAcc.Text & "', "
            txtSQL$ = txtSQL & "'" & txtGlCostCentre.Text & "', "
            txtSQL$ = txtSQL & "'" & txtGlProduct.Text & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            LoadVBForm frmEOPbal
            frmEOPbal.cmbComp.Tag = cmbComp.ListIndex
            frmEOPbal.txtFY.Tag = Year(Now)
            frmEOPbal.cmbType.Tag = 0
            frmEOPbal.cmbAcct.Tag = txtAcct.Text
            Call ChooseItem(frmEOPbal.cmbMonth, Month(Now))
            frmEOPbal.txtBal.Text = "0.00"
            frmEOPbal.Show vbModal
            
            '////////
            Do Until gCHANGE = True
                MsgBox "The new account cannot be saved without setting a beginning balance. Please set the beginning balance", vbOKOnly, GetAppTitle
                LoadVBForm frmEOPbal
                frmEOPbal.cmbComp.Tag = cmbComp.ListIndex
                frmEOPbal.txtFY.Tag = Year(Now)
                frmEOPbal.cmbType.Tag = 0
                frmEOPbal.cmbAcct.Tag = txtAcct.Text
                Call ChooseItem(frmEOPbal.cmbMonth, Month(Now))
                frmEOPbal.txtBal.Text = "0.00"
                frmEOPbal.Show vbModal
            Loop
            '////////
          
            Call MsgBox("Your data was successfully saved.", vbOKOnly, GetAppTitle)
            
        End If
        
        gMODIFY = False
        loadGL
        btnSel(0).enabled = False
    Case 2:         'Print
        frmTxt = "{gl_view.company_name} = '" & cmbComp.Text & "'"
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "General Ledger"
        rptName = gRPTDIR & "gl.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 4:         'Close
        gMODIFY = False
        Unload Me
    End Select
    
    Exit Sub
        
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If

    'Me.btnSel(0).enabled = prvModify
    Me.optsel(0).enabled = prvModify
    Me.optsel(2).enabled = prvModify
    Me.optsel(1).enabled = prvDelete
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(2).enabled = prvModify
    Me.flemnu(1).enabled = prvDelete
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    
End Sub
Private Sub Form_Load()
Dim txtSQL$
       
    grdAcct.Cols = 3
    grdAcct.ColWidth(0) = 0
    grdAcct.ColWidth(1) = 1000
    grdAcct.ColWidth(2) = 4000
    grdAcct.ColAlignment(2) = flexAlignLeftCenter
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    btnSel(0).enabled = False
    
End Sub
Private Sub loadGL()
Dim txtSQL$
Dim rcds&

    If cmbComp.ListIndex > -1 Then
        txtAcct.Text = ""
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        txtItem(2).Text = ""
        optstate(0).Value = True
        optDC(0).Value = True
        chkActive.Value = 1
        txtSQL$ = "SELECT 0, account_number, description FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
        If srtmnu(0).checked Then
            txtSQL$ = txtSQL$ & " order by account_number"
        ElseIf srtmnu(1).checked Then
            txtSQL$ = txtSQL$ & " order by description"
        End If
        rcds& = LoadGrid(grdAcct, txtSQL, "Account #" & vbTab & "Description")
        If rcds& > 0 Then
            If prvModify Then
                optsel(1).enabled = True
                optsel(2).enabled = True
            End If
        End If
        Call grdAcct_RowColChange
        
    End If
    
End Sub
Private Sub grdAcct_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub grdAcct_RowColChange()
Dim txtSQL$

    If grdAcct.row < 1 Then Exit Sub
    
    txtSQL = "SELECT account_number, description, debit_credit, statement, equivalent_export, bank_account_no, active, GLCompanyID, NaturalAccountNo, CostCentre, Product FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & grdAcct.TextArray(grdAcct.row * grdAcct.Cols + 1) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtAcct.Text = RECSET(0)("account_number")
        txtItem(0).Text = RECSET(0)("description")
        If Not vb6IsNull(RECSET(0)("equivalent_export")) Then
            txtItem(1).Text = RECSET(0)("equivalent_export")
        Else
            txtItem(1).Text = ""
        End If
        If Not vb6IsNull(RECSET(0)("bank_account_no")) Then
            txtItem(2).Text = RECSET(0)("bank_account_no")
        Else
            txtItem(2).Text = ""
        End If
        If RECSET(0)("debit_credit") = "D" Then
            optDC(0).Value = True
        ElseIf RECSET(0)("debit_credit") = "C" Then
            optDC(1).Value = True
        End If
        If RECSET(0)("statement") = "B" Then
            optstate(0).Value = True
        ElseIf RECSET(0)("statement") = "I" Then
            optstate(1).Value = True
        Else
            optstate(2).Value = True
            txtType.Text = RECSET(0)("statement")
        End If
        If RECSET(0)("active") = True Then
            chkActive.Value = 1
        Else
            chkActive.Value = False
        End If
        txtGlCompany.Text = RECSET(0)("GLCompanyID")
        txtGlCostCentre.Text = RECSET(0)("CostCentre")
        txtGlProduct.Text = RECSET(0)("Product")
        txtNaturalAcc.Text = RECSET(0)("NaturalAccountNo")
    End If
    btnSel(0).enabled = False
    flemnu(0).enabled = False
    txtGlCompany.enabled = False
    txtNaturalAcc.enabled = False
    txtGlCostCentre.enabled = False
    txtGlProduct.enabled = False
    
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim i&, rcds&

    Select Case Index
    Case 0:     'Add
        txtAcct.enabled = True
        gMODIFY = False
        For i& = 0 To 1
            txtItem(i&).Text = ""
        Next i&
        txtType.Text = ""
        txtAcct.Text = ""
        txtItem(1).Text = ""
        txtItem(2).Text = ""
        chkActive.Value = 1
        optstate(0).Value = True
        btnSel(0).enabled = True
        flemnu(0).enabled = True
        txtGlCompany.enabled = True
        txtNaturalAcc.enabled = True
        txtGlCostCentre.enabled = True
        txtGlProduct.enabled = True
        txtAcct.SetFocus
        
    Case 1:     'Delete
        txtAcct.enabled = True
        If grdAcct.row < 1 Then Exit Sub
        
        txtSQL$ = "SELECT DISTINCT transaction_number FROM transaction_detail_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & grdAcct.TextMatrix(grdAcct.row, 1) & "'"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            Call MsgBox(rcds& & " Transactions have been Recorded for Account #" & grdAcct.TextMatrix(grdAcct.row, 1) & ".  The Account cannot be Removed.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If MsgBox("Are you sure you want to DELETE Account #" & grdAcct.TextArray(grdAcct.row * grdAcct.Cols + 1) & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        gDB.BeginTrans
        txtSQL = "DELETE FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number = '" & grdAcct.TextArray(grdAcct.row * grdAcct.Cols + 1) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        Else
            gDB.CommitTrans
            Call MsgBox("Your data was successfully Deleted.", vbOKOnly, GetAppTitle)
        End If
        loadGL
        btnSel(0).enabled = False
        flemnu(0).enabled = False

    Case 2:     'Modify
        txtAcct.enabled = False
        gMODIFY = True
        btnSel(0).enabled = True
        flemnu(0).enabled = True
        txtGlCompany.enabled = True
        txtNaturalAcc.enabled = True
        txtGlCostCentre.enabled = True
        txtGlProduct.enabled = True
    End Select
    
End Sub
Private Sub optsel_Click(Index As Integer)
    optmnu_Click (Index)
End Sub
Private Sub optstate_Click(Index As Integer)
    If Index = 2 Then
        txtType.SetFocus
    Else
        txtType = ""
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
    'load Add ons with new sort
    Call loadGL

End Sub
Private Sub txtAcct_GotFocus()
    'select text on focus
    txtAcct.SelStart = 0
    txtAcct.SelLength = Len(txtAcct)
End Sub
Private Sub txtacct_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            KeyAscii = 0
        End If
    End If
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtType_GotFocus()
    'select text on focus
    txtType.SelStart = 0
    txtType.SelLength = Len(txtType)
End Sub
