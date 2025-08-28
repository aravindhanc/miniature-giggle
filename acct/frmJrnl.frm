VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmJrnl 
   Caption         =   "Journals"
   ClientHeight    =   9165
   ClientLeft      =   690
   ClientTop       =   1320
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9165
   ScaleWidth      =   10230
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   5280
      TabIndex        =   7
      Top             =   720
      Width           =   4815
      Begin VB.CheckBox chkSageDebtors 
         Caption         =   "Credit Card Use"
         Height          =   255
         Left            =   2520
         TabIndex        =   33
         Top             =   720
         Width           =   1455
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   120
         MaxLength       =   6
         TabIndex        =   9
         Top             =   480
         Width           =   2265
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   120
         MaxLength       =   50
         TabIndex        =   12
         Top             =   1080
         Width           =   4065
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   120
         TabIndex        =   14
         Text            =   "cmbAcct"
         Top             =   1560
         Width           =   3135
      End
      Begin VB.ComboBox cmbCat 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   2160
         Width           =   3975
      End
      Begin VB.CheckBox chkOpen 
         Caption         =   "Allow Open &Items"
         Height          =   195
         Left            =   2520
         TabIndex        =   10
         Top             =   480
         Value           =   1  'Checked
         Width           =   1695
      End
      Begin VB.Frame Frame5 
         Caption         =   "&Effect on Account:"
         Height          =   615
         Left            =   120
         TabIndex        =   17
         Top             =   2520
         Width           =   1935
         Begin VB.OptionButton optDC 
            Caption         =   "C&redit"
            Height          =   255
            Index           =   1
            Left            =   960
            TabIndex        =   19
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optDC 
            Caption         =   "Debit"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save Journal"
         Height          =   375
         Index           =   0
         Left            =   2160
         TabIndex        =   20
         Top             =   2760
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Journal Cate&gory:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   15
         Top             =   1920
         Width           =   1275
      End
      Begin VB.Label lbl 
         Caption         =   "Account &Number:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   13
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label lbl 
         Caption         =   "Descri&ption:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   11
         Top             =   840
         Width           =   915
      End
      Begin VB.Label lbl 
         Caption         =   "&Journal Code:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1035
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Journal Type"
      Height          =   4695
      Left            =   5280
      TabIndex        =   26
      Top             =   4200
      Width           =   4815
      Begin VB.ListBox lstCurr 
         Height          =   2085
         Left            =   3360
         Style           =   1  'Checkbox
         TabIndex        =   39
         Top             =   1920
         Width           =   1335
      End
      Begin VB.ListBox lstCustMarket 
         Height          =   2085
         Left            =   1800
         Style           =   1  'Checkbox
         TabIndex        =   38
         Top             =   1920
         Width           =   1455
      End
      Begin VB.ListBox lstBrand 
         Height          =   2085
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   37
         Top             =   1920
         Width           =   1575
      End
      Begin VB.TextBox txtCCSurchargeAmount 
         Height          =   285
         Left            =   1560
         MaxLength       =   5
         TabIndex        =   35
         Top             =   1200
         Width           =   615
      End
      Begin VB.CheckBox chkCCSurchage 
         Alignment       =   1  'Right Justify
         Caption         =   "CC Surcharge"
         Height          =   255
         Left            =   120
         TabIndex        =   34
         Top             =   1200
         Width           =   1335
      End
      Begin VB.CheckBox chkCredit 
         Alignment       =   1  'Right Justify
         Caption         =   "Verisign Credit Card"
         Height          =   255
         Left            =   2400
         TabIndex        =   32
         Top             =   240
         Width           =   1815
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save Journal Type"
         Height          =   375
         Index           =   1
         Left            =   3120
         TabIndex        =   30
         Top             =   4200
         Width           =   1575
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   120
         MaxLength       =   50
         TabIndex        =   29
         Top             =   840
         Width           =   4095
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   120
         MaxLength       =   3
         TabIndex        =   27
         Top             =   240
         Width           =   2025
      End
      Begin VB.Label Label4 
         Caption         =   "Currency"
         Height          =   255
         Left            =   3360
         TabIndex        =   42
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "Customer Market"
         Height          =   255
         Left            =   1800
         TabIndex        =   41
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Brand"
         Height          =   255
         Left            =   120
         TabIndex        =   40
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "%"
         Height          =   255
         Left            =   2265
         TabIndex        =   36
         Top             =   1245
         Width           =   255
      End
      Begin VB.Label lbl 
         Caption         =   "Description:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   28
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Journals"
      Height          =   3375
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   5055
      Begin VB.CommandButton btnjnl 
         Caption         =   "Modify"
         Height          =   375
         Index           =   2
         Left            =   3720
         TabIndex        =   6
         Top             =   2880
         Width           =   735
      End
      Begin VB.CommandButton btnjnl 
         Caption         =   "Delete"
         Height          =   375
         Index           =   1
         Left            =   2160
         TabIndex        =   5
         Top             =   2880
         Width           =   735
      End
      Begin VB.CommandButton btnjnl 
         Caption         =   "Add"
         Height          =   375
         Index           =   0
         Left            =   480
         TabIndex        =   4
         Top             =   2880
         Width           =   735
      End
      Begin MSFlexGridLib.MSFlexGrid grdJour 
         Height          =   2535
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   4471
         _Version        =   393216
         Cols            =   3
         WordWrap        =   -1  'True
         SelectionMode   =   1
         AllowUserResizing=   3
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Journal Types"
      Height          =   1815
      Left            =   120
      TabIndex        =   21
      Top             =   4200
      Width           =   5055
      Begin VB.ListBox lstJTypes 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   840
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   4815
      End
      Begin VB.CommandButton btnjtype 
         Caption         =   "Add"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   23
         Top             =   1320
         Width           =   735
      End
      Begin VB.CommandButton btnjtype 
         Caption         =   "Delete"
         Height          =   375
         Index           =   1
         Left            =   2160
         TabIndex        =   24
         Top             =   1320
         Width           =   735
      End
      Begin VB.CommandButton btnjtype 
         Caption         =   "Modify"
         Height          =   375
         Index           =   2
         Left            =   3720
         TabIndex        =   25
         Top             =   1320
         Width           =   735
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   5
      Left            =   8520
      TabIndex        =   31
      Top             =   240
      Width           =   1455
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   4335
   End
   Begin VB.Label lbl 
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save Journal"
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save Journal &Type"
         Enabled         =   0   'False
         Index           =   1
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
      Caption         =   "&Journal"
      Index           =   1
      Begin VB.Menu jnlmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu jnlmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu jnlmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Journal &Type"
      Index           =   2
      Begin VB.Menu jtypmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu jtypmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu jtypmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmJrnl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' KT 02052017 APP-4737 - Create ODY Journal Code Fields
' KT 31082017 APP-5001 - Braintree: Manage Journal Setup for Credit Card & Non Credit Cards

Dim j As String
Dim jType As String
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' APP-4737 Start
Private Type SelectedJournalDataType
    b As String ' Brand
    m As String ' Customer market
    c As String ' Currency
End Type




Private Sub LoadJournalTypes()
Dim txtSQL$

    If cmbComp.ListIndex > -1 Then
        lstJTypes.clear
        txtItem(2).Text = ""
        txtItem(3).Text = ""
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "' ORDER BY journal_type"
        Call LoadBox(lstJTypes, txtSQL, 0)
        If lstJTypes.ListCount > 0 Then
            btnjtype(1).enabled = prvDelete
            btnjtype(2).enabled = prvModify
        End If
    End If
    
End Sub

Private Sub loadJournals()
Dim txtSQL$
Dim rcds&

    If cmbComp.ListIndex > -1 Then
        txtItem(0).Text = ""
        txtItem(1).Text = ""
        txtSQL$ = "SELECT 0, journal_code, description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " ORDER BY journal_code"
        rcds& = LoadGrid(grdJour, txtSQL, "Journal" & vbTab & "Description")
        If rcds& > 0 Then
            btnjnl(1).enabled = prvDelete
            btnjnl(2).enabled = prvModify
        End If
        Call grdJour_RowColChange
    End If
    
End Sub
Private Sub btnjnl_Click(Index As Integer)
    jnlmnu_Click (Index)
End Sub
Private Sub btnjtype_Click(Index As Integer)
    jtypmnu_Click (Index)
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub

Private Sub chkCCSurchage_Click()

    If chkCCSurchage.Value = 1 Then
        txtCCSurchargeAmount.enabled = True
    Else
        txtCCSurchargeAmount.enabled = False
         txtCCSurchargeAmount.Text = 0
    End If
    
End Sub

Private Sub cmbAcct_LostFocus()
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        cmbAcct.SetFocus
        SendKeys "{DOWN}"
    End If
End Sub
Private Sub cmbCat_Click()
    If cmbCat.ListIndex = 0 Then    'Receivables
        chkOpen.enabled = True
    ElseIf cmbCat.ListIndex = 3 Then
        chkOpen.Value = 0
        chkOpen.enabled = False
    ElseIf cmbCat.ListIndex = 1 Then
        chkOpen.Value = 2
    Else
        chkOpen.Value = 0
        chkOpen.enabled = False
    End If
    
    If cmbCat.ListIndex = 2 Then    'General Journal
        optDC(0).enabled = False
        optDC(1).enabled = False
    Else
        optDC(0).enabled = True
        optDC(1).enabled = True
    End If
    
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$
    txtSQL$ = "SELECT 0, account_number + ' - ' + description FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND active = 1"
    Call LoadBox(cmbAcct, txtSQL, -1)
    loadJournals
    LoadJournalTypes
End Sub


Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim jType As String
Dim cat As String
Dim ACCT As String
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
Dim verisign_cc As Integer
' APP-4737 Start
Dim ix      As Integer
Dim iCount  As Integer
Dim i   As Integer
Dim x As Integer
Dim Y As Integer
Dim z As Integer
' APP-4737 End

Dim Output(1 To 500) As SelectedJournalDataType

    Select Case Index
    Case 0:         'Save Journal
        gDB.BeginTrans
        If optDC(0).Value = True Then
            jType = "D"
        ElseIf optDC(1).Value = True Then
            jType = "C"
        End If
        
        If cmbCat.ListIndex = 0 Then
            cat = "R"
        ElseIf cmbCat.ListIndex = 1 Then
            cat = "P"
        ElseIf cmbCat.ListIndex = 2 Then
            cat = "G"
        ElseIf cmbCat.ListIndex = 3 Then
            cat = "D"
        End If
        
        If gMODIFY Then
            txtSQL$ = "UPDATE journal SET account_number = '" & Trim(Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "', description = '" & txtItem(1).Text & "', debit_credit = '" & jType & "', type = '" & cat & "', open_sw = '" & chkOpen.Value & "', Sage_Debtors = '" & chkSageDebtors.Value & "' WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "'"
            Debug.Print txtSQL$
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Else
            If cmbAcct.ListIndex > -1 Then
                ACCT = Trim(Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1))
            Else
                ACCT = ""
            End If
            txtSQL$ = "INSERT INTO journal (company_code, journal_code, description, account_number, debit_credit, type, open_sw, Sage_Debtors) VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & txtItem(0).Text & "', '" & Trim(txtItem(1).Text) & "', '" & ACCT & "', '" & jType & "', '" & cat & "', '" & chkOpen.Value & "', '" & chkSageDebtors.Value & "')"
            Debug.Print txtSQL$
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        gDB.CommitTrans
        gMODIFY = False
        loadJournals
        btnsel(0).enabled = False
       
    Case 1:         'Save Journal Type
        If Len(txtItem(0).Text) < 1 Or cmbAcct.ListIndex = -1 Then
            Call MsgBox("You must select a journal.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Len(txtItem(2).Text) < 1 Then
            Call MsgBox("You must enter a Journal Type.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If chkCredit.Value = vbChecked Then
            verisign_cc = 1
        Else
            verisign_cc = 0
        End If
        
        ' APP-4737 Start
        ' Either one or all Currencies is valid
        iCount = 0
        For ix = 1 To lstCurr.ListCount - 1
            If lstCurr.Selected(ix) = True Then iCount = iCount + 1
        Next ix
        If iCount = 0 Then
            Call MsgBox("You must select at least One Currency", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            If iCount > 1 And lstCurr.Selected(0) = False Then
               Call MsgBox("You are only allowed to select One OR All currencies", vbOKOnly, GetAppTitle)
               Exit Sub
            End If
        End If
         ' At least One brand must be selected
        iCount = 0
        For ix = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(ix) = True Then iCount = iCount + 1
        Next ix
        If iCount = 0 Then
            Call MsgBox("You must select at least One Brand", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
         ' At least One Customer Market must be selected
        iCount = 0
        For ix = 1 To lstCustMarket.ListCount - 1
            If lstCustMarket.Selected(ix) = True Then iCount = iCount + 1
        Next ix
        If iCount = 0 Then
            Call MsgBox("You must select at least One Customer Market", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ' APP-4737 End
  
        gDB.BeginTrans
        
        If gMODIFY Then
            txtSQL$ = "UPDATE journal_type SET journal_type = '" & Trim(txtItem(2).Text) & "', description = '" & Trim(txtItem(3).Text) & "', Verisign_cc = " & verisign_cc & " , CCSurcharge = " & chkCCSurchage.Value & " , CCSurchargeAmount = " & Val(txtCCSurchargeAmount.Text) & " WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left(txtItem(0).Text, 6) & "' AND journal_type = '" & Left(lstJTypes.Text, InStr(lstJTypes.Text, "-") - 1) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Else
            txtSQL$ = "INSERT INTO journal_type (company_code, journal_code, journal_type, description, Verisign_cc, CCSurcharge, CCSurchargeAmount) VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Trim(txtItem(0).Text) & "', '" & Trim(txtItem(2).Text) & "', '" & Trim(txtItem(3).Text) & "', " & verisign_cc & ", " & chkCCSurchage.Value & ", " & Val(txtCCSurchargeAmount.Text) & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        
        ' APP-4737 Start
         ' Build up the Brand, Customer Market and Currency details to write out to the PAY_dept_acct_payment_brandMarket table
         i = 1
         For x = 1 To lstBrand.ListCount - 1
             lstBrand.ListIndex = x
             If lstBrand.Selected(x) = True Then ' Brand selected
                 For Y = 1 To lstCustMarket.ListCount - 1
                     lstCustMarket.ListIndex = Y
                     If lstCustMarket.Selected(Y) = True Then ' Customer market selected
                         ' Are we for all Currencies or just one
                         'lstCurr.ListIndex = 0
                         If lstCurr.Selected(0) = True Then
                             Output(i).b = lstBrand.ItemData(lstBrand.ListIndex)
                             Output(i).m = lstCustMarket.ItemData(lstCustMarket.ListIndex)
                             Output(i).c = ""
                             i = i + 1
                         Else
                             For z = 1 To lstCurr.ListCount - 1
                                 lstCurr.ListIndex = z
                                 If lstCurr.Selected(lstCurr.ListIndex) = True Then
                                     Output(i).b = lstBrand.ItemData(lstBrand.ListIndex)
                                     Output(i).m = lstCustMarket.ItemData(lstCustMarket.ListIndex)
                                     Output(i).c = Trim(lstCurr.Text)
                                     i = i + 1
                                     Exit For
                                 End If
                             Next z
                         End If
                     End If
                 Next Y
             End If
         Next x
         
         ' Delete all the existing Journal code and Journal type entries the user is working with and create new ones
         txtSQL$ = "Delete PAY_dept_acct_payment_brandMarket where Journal = '" & Trim(txtItem(0).Text) & "' and JournalType = '" & Trim(txtItem(2).Text) & "';"
          ' Create the SQL to execute
         For x = 1 To UBound(Output)
             If Trim(Output(x).b) <> "" Then
                 txtSQL$ = txtSQL$ & "Insert into PAY_dept_acct_payment_brandMarket (Journal, JournalType, Brand, Customer_market, Currency) values ('" & Trim(txtItem(0).Text) & "', '" & Trim(txtItem(2).Text) & "', "
                 txtSQL$ = txtSQL$ & Output(x).b & ", " & Output(x).m & ", '" & Output(x).c & "');"
             End If
         Next x
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        ' APP-4737 End
        
        gDB.CommitTrans
        gMODIFY = False
        LoadJournalTypes
        btnsel(1).enabled = False
    Case 3:         'Print
        frmTxt = ""
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Journals"
        rptName = gRPTDIR & "journal.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 5:         'Close
        gMODIFY = False
        Unload Me
    End Select
        
End Sub

' APP-4737 End
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(1).enabled = prvModify
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvModify
    Me.btnjnl(0).enabled = prvModify
    Me.btnjnl(2).enabled = prvModify
    Me.btnjnl(1).enabled = prvDelete
    Me.btnjtype(0).enabled = prvModify
    Me.btnjtype(2).enabled = prvModify
    Me.btnjtype(1).enabled = prvDelete
    Me.jnlmnu(0).enabled = prvModify
    Me.jnlmnu(2).enabled = prvModify
    Me.jnlmnu(1).enabled = prvDelete
    Me.jtypmnu(0).enabled = prvModify
    Me.jtypmnu(2).enabled = prvModify
    Me.jtypmnu(1).enabled = prvDelete

End Sub
Private Sub Form_Load()
Dim txtSQL$
        
    grdJour.ColWidth(0) = 0
    grdJour.ColWidth(1) = 1200
    grdJour.ColWidth(2) = 3350
       
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, -1)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    cmbCat.AddItem "Receivable"
    cmbCat.AddItem "Payable"
    cmbCat.AddItem "General Journal"
    cmbCat.AddItem "Disbursement"
    cmbCat.ListIndex = 0
    
    loadJournals
    btnsel(0).enabled = False
    btnsel(1).enabled = False
    chkOpen.Value = 0
    
    ' 4737 Start - Create ODY Journal Code Fields
    txtSQL$ = "select id, description from lookup where type = 'BRAND TYPE' and id > 0 ORDER BY description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, "[All]")
     txtSQL$ = "select id, description from lookup where type = 'CUSTOMER MARKET' and id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustMarket, txtSQL$, 0, "[All]")
    txtSQL$ = "select distinct 0, SageCode from curr ORDER BY SageCode"
    Call LoadBox_wText(lstCurr, txtSQL$, 0, "[All]")

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdJour_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub grdJour_RowColChange()
Dim txtSQL$
Dim i&
    If grdJour.row < 1 Then Exit Sub
        
    'LoadAcct
    txtSQL = "SELECT journal_code, description, acc_no, debit_credit, type, open_sw, Sage_Debtors FROM journal_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        For i& = 0 To 1
            txtItem(i&).Text = RECSET(0).fields(i&).Value
        Next i&
        If Not vb6IsNull(RECSET(0)("acc_no")) Then
            Call ChooseText_wDash(cmbAcct, Trim(Left(RECSET(0)("acc_no"), InStr(RECSET(0)("acc_no"), "-") - 1)))
        Else
            cmbAcct.ListIndex = -1
        End If
        If RECSET(0)("debit_credit") = "D" Then
            optDC(0).Value = True
        ElseIf RECSET(0)("debit_credit") = "C" Then
            optDC(1).Value = True
        End If
        
        If cmbCat.ListIndex > -1 Then
            Select Case RECSET(0)("type")
            Case "R":
                cmbCat.ListIndex = 0
            Case "P":
                cmbCat.ListIndex = 1
            Case "G":
                cmbCat.ListIndex = 2
            Case "D":
                cmbCat.ListIndex = 3
            End Select
        End If
        
        If RECSET(0).fields(5).Value = "1" Then
            If cmbCat.ListIndex = 3 Then
               chkOpen.Value = 0
            Else
               chkOpen.Value = 2
            End If
        Else
            If cmbCat.ListIndex = 1 Then
                chkOpen.Value = 2
            Else
                chkOpen.Value = 0
            End If
        End If
        
        If Not IsNull(RECSET(0)("Sage_Debtors")) Then
            chkSageDebtors.Value = RECSET(0)("Sage_Debtors")
        Else
            chkSageDebtors.Value = 0
        End If
        
    End If
    gMODIFY = False
    btnsel(0).enabled = False
    LoadJournalTypes
    
End Sub
Private Sub jnlmnu_Click(Index As Integer)
Dim txtSQL$
Dim i&

    Select Case Index
    Case 0:     'Add Journal
        gMODIFY = False
        For i& = 0 To 3
            txtItem(i&).Text = ""
        Next i&
        optDC(0).Value = True
        btnsel(0).enabled = True
        cmbAcct.ListIndex = -1
        lstJTypes.clear
        txtItem(0).enabled = True
        txtItem(0).SetFocus
        cmbCat.ListIndex = 0
        chkOpen.Value = 1
        chkSageDebtors = 0
    Case 1:     'Delete Journal
        If Len(txtItem(0).Text) < 1 Then Exit Sub
        
        If grdJour.row < 1 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete Journal " & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & " ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        txtSQL = "DELETE FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        Else
            Call MsgBox("Your data was successfully DELETED.", vbOKOnly, GetAppTitle)
        End If
        loadJournals

    Case 2:     'Modify Journal
        gMODIFY = True
        btnsel(0).enabled = True
        txtItem(0).enabled = False
        txtItem(1).SetFocus
    End Select
    
End Sub
Private Sub jtypmnu_Click(Index As Integer)
Dim txtSQL$
Dim i&

    Select Case Index
    Case 0:     'Add Journal Type
        gMODIFY = False
        For i& = 2 To 3
            txtItem(i&).Text = ""
        Next i&
        btnsel(1).enabled = True
        txtItem(2).SetFocus
    Case 1:     'Delete
        If lstJTypes.ListIndex > -1 Then
            If MsgBox("Are you sure you want to Delete this Journal Type?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            gDB.BeginTrans
            txtSQL = "DELETE FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "' AND journal_type = '" & Left(lstJTypes.Text, InStr(lstJTypes.Text, "-") - 1) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            Else
                gDB.CommitTrans
                Call MsgBox("Your data was successfully deleted.", vbOKOnly, GetAppTitle)
            End If
            LoadJournalTypes
        End If
    Case 2:     'Modify
        lstJTypes_Click
        gMODIFY = True
        btnsel(1).enabled = True
        txtItem(2).SetFocus
    End Select
    
End Sub

Private Sub lstBrand_Click()
' APP-4737 Start
Dim x As Integer

    If lstBrand.ListIndex = 0 Then
        For x = 1 To lstBrand.ListCount
            lstBrand.Selected(x - 1) = lstBrand.Selected(0)
        Next x
        lstBrand.ListIndex = 0
    End If
' APP-4737 End
End Sub

Private Sub lstCurr_Click()
' APP-4737 Start
Dim x As Integer

    If lstCurr.ListIndex = 0 Then
        For x = 1 To lstCurr.ListCount
            lstCurr.Selected(x - 1) = lstCurr.Selected(0)
        Next x
        lstCurr.ListIndex = 0
    End If
' APP-4737 End
End Sub

Private Sub lstCustMarket_Click()
' APP-4737 Start
Dim x As Integer

    If lstCustMarket.ListIndex = 0 Then
        For x = 1 To lstCustMarket.ListCount
            lstCustMarket.Selected(x - 1) = lstCustMarket.Selected(0)
        Next x
        lstCustMarket.ListIndex = 0
    End If
' APP-4737 End
End Sub

Private Sub lstJTypes_Click()
Dim txtSQL$
Dim i&
Dim x
Dim SelectedValue As Boolean

    lstBrand.Visible = False
    
    If lstJTypes.ListIndex > -1 Then
        txtSQL = "SELECT journal_type, description, Verisign_cc, CCSurcharge, CCSurchargeAmount FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & txtItem(0).Text & "' AND journal_type = '" & Left(lstJTypes.Text, InStr(1, lstJTypes.List(lstJTypes.ListIndex), "-") - 1) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i& = 0 To 1
                txtItem(i& + 2).Text = RECSET(0).fields(i&).Value
            Next i&
            chkCredit.Value = RECSET(0)("verisign_cc")
            If Not IsNull(RECSET(0)("CCSurcharge")) Then
                chkCCSurchage.Value = RECSET(0)("CCSurcharge")
            Else
                chkCCSurchage.Value = 0
            End If
            If Not IsNull(RECSET(0)("CCSurchargeAmount")) Then
                txtCCSurchargeAmount.Text = RECSET(0)("CCSurchargeAmount")
            Else
                txtCCSurchargeAmount.Text = 0
            End If
            Call chkCCSurchage_Click
        End If
        ' APP-4737 Start
        For x = 1 To lstBrand.ListCount
            lstBrand.Selected(x - 1) = False
        Next x
        txtSQL = "SELECT Brand, Customer_market, Currency from PAY_dept_acct_payment_brandMarket where Journal = '" & txtItem(0).Text & "' and JournalType = '" & Left(lstJTypes.Text, InStr(1, lstJTypes.List(lstJTypes.ListIndex), "-") - 1) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("Brand") = 0 Then
                ' All brands selected
                For x = 1 To lstBrand.ListCount
                    lstBrand.Selected(x - 1) = True
                Next x
            Else
                ' Build up selected Brands
                For i& = 1 To RECSET(0).RecordCount
                    For x = 1 To lstBrand.ListCount - 1
                        lstBrand.ListIndex = x
                        If lstBrand.ItemData(lstBrand.ListIndex) = RECSET(0)("Brand") Then lstBrand.Selected(lstBrand.ListIndex) = True
                    Next x
                    RECSET(0).MoveNext
                Next i&
            End If
        End If
        lstBrand.ListIndex = 1
        lstBrand.Visible = True
        
        ' Load / Set Customer Markets
        lstCustMarket.Visible = False
        For x = 1 To lstCustMarket.ListCount
            lstCustMarket.Selected(x - 1) = False
        Next x
        If RECSET(0).RecordCount > 0 Then
            RECSET(0).MoveFirst
            If RECSET(0)("Customer_market") = 0 Then
                ' All Customer Markets selected
                For x = 1 To lstCustMarket.ListCount
                    lstCustMarket.Selected(x - 1) = True
                Next x
            Else
                ' Build up selected Customer Markets
                For i& = 1 To RECSET(0).RecordCount
                    For x = 1 To lstCustMarket.ListCount - 1
                        lstCustMarket.ListIndex = x
                        If lstCustMarket.ItemData(lstCustMarket.ListIndex) = RECSET(0)("Customer_market") Then lstCustMarket.Selected(lstCustMarket.ListIndex) = True
                    Next x
                    RECSET(0).MoveNext
                Next i&
            End If
        End If
        lstCustMarket.ListIndex = 1
        lstCustMarket.Visible = True
        ' Load / Set Currencys
        lstCurr.Visible = False
        For x = 1 To lstCurr.ListCount
            lstCurr.Selected(x - 1) = False
        Next x
        If RECSET(0).RecordCount > 0 Then
            RECSET(0).MoveFirst
            If RECSET(0)("Currency") = "" Then
                ' All Currency's selected
                For x = 1 To lstCustMarket.ListCount
                    lstCurr.Selected(x - 1) = True
                Next x
            Else
                ' Build up selected Currency
                For i& = 1 To RECSET(0).RecordCount
                    For x = 1 To lstCurr.ListCount - 1
                        lstCurr.ListIndex = x
                        If Trim(lstCurr.Text) = Trim(RECSET(0)("Currency")) Then lstCurr.Selected(lstCurr.ListIndex) = True
                    Next x
                    RECSET(0).MoveNext
                Next i&
            End If
        End If
        lstCurr.ListIndex = 1
        lstCurr.Visible = True
        ' APP-4737 End
        gMODIFY = False
        btnsel(1).enabled = False
    End If
    
End Sub

Private Sub txtCCSurchargeAmount_KeyPress(KeyAscii As Integer)

    ' Only allow 0 thru 9, ".", DEL and Backspace. This value is a % formatted as 99.99
    
    Select Case KeyAscii
        
        Case 48 To 57
        Case 8, 46, 127
        Case Else
            KeyAscii = 0
    End Select
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 0 Or Index = 2 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub

