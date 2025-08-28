VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmWebPayment 
   Caption         =   "Web Payment Types"
   ClientHeight    =   7350
   ClientLeft      =   2430
   ClientTop       =   915
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   6675
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Enabled         =   0   'False
      Height          =   375
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6840
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Enabled         =   0   'False
      Height          =   375
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   6360
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   35
      TabIndex        =   11
      Top             =   6960
      Width           =   4905
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   840
      TabIndex        =   10
      Top             =   6360
      Width           =   828
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Add..."
      Height          =   375
      Index           =   0
      Left            =   480
      TabIndex        =   5
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Delete..."
      Height          =   375
      Index           =   2
      Left            =   4080
      TabIndex        =   4
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Modify..."
      Height          =   375
      Index           =   1
      Left            =   2280
      TabIndex        =   3
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   5400
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   4215
   End
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdWebPay 
      Height          =   4335
      Left            =   120
      TabIndex        =   6
      Top             =   1320
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   7646
      _Version        =   393216
      FocusRect       =   2
      HighLight       =   2
      SelectionMode   =   1
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6720
      Y1              =   6240
      Y2              =   6240
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&ID:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   15
      Top             =   6360
      Width           =   375
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Description :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   14
      Top             =   6720
      Width           =   975
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office"
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   9
      Top             =   480
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "Payment Types :"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   855
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Add..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify..."
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Delete..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmWebPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim clp$
Dim txtSQL$
Dim mode As String
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnCan_Click()
    btnsel(0).enabled = True
    btnsel(1).enabled = True
    btnsel(2).enabled = True
    txtItem(0).enabled = False
    txtItem(1).enabled = False
    btnOK.enabled = False
    btnCan.enabled = False
    txtItem(0).Text = ""
    txtItem(1).Text = ""
End Sub
Private Sub btnClose_Click()
    Call flemnu_Click(2)
End Sub
Private Sub btnOK_Click()
    If Len(Trim$(txtItem(1).Text)) <= 0 Then
        Call MsgBox("A description must be entered.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If mode = "A" Then
        txtSQL$ = "INSERT INTO web_payment_types (company_code, office_id, web_pay_type, web_pay_desc) VALUES(" & cmbCompany.ItemData(cmbCompany.ListIndex) & ", " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & Val(txtItem(0).Text) & ", '" & Trim$(txtItem(1).Text) & "')"
    Else
        txtSQL$ = "UPDATE web_payment_types SET web_pay_desc = '" & Trim$(txtItem(1).Text) & "' WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND web_pay_type = " & Val(txtItem(0).Text)
    End If
    gDB.BeginTrans
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        MsgBox "Cannot be saved!"
        Exit Sub
    End If
    gDB.CommitTrans
    
    btnsel(0).enabled = True
    btnsel(1).enabled = True
    btnsel(2).enabled = True
    txtItem(0).enabled = False
    txtItem(1).enabled = False
    btnOK.enabled = False
    btnCan.enabled = False
    txtItem(0).Text = ""
    txtItem(1).Text = ""
    
    Call cmbOffice_Click
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub cmbCompany_Click()
    txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
End Sub
Private Sub cmbOffice_Click()
Dim i As Integer, j As Integer
Dim maxID&
Dim rcds&
Dim txtSQL$
    
    'clear grid
    grdWebPay.clear
    grdWebPay.Row = 0
    grdWebPay.rowsel = grdWebPay.Rows - 1
    grdWebPay.col = 0
    grdWebPay.ColSel = grdWebPay.Cols - 1

    grdWebPay.clip = clp$

    txtSQL$ = "SELECT web_pay_type, web_pay_desc FROM web_payment_types WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY web_pay_desc"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'resize grid rows
        If rcds& > grdWebPay.Rows - 1 Then  'accnt for titles
            grdWebPay.Rows = rcds& + 1
        End If
        
        'load grid, the first value is an ID and entered into the grid array
        i = 0
        Do Until RECSET(0).EOF
            'enter value into correct row
            i = i + 1
            grdWebPay.Row = i
            For j = 0 To 1
                grdWebPay.col = j
                If Not vb6IsNull(RECSET(0).Fields(j).Value) Then
                    grdWebPay.Text = RECSET(0).Fields(j).Value
                End If
            Next j
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdWebPay.TopRow = 1

    'make first data cell the active cell
    grdWebPay.Row = 1
    grdWebPay.col = 1

    Exit Sub

End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row

        txtSQL$ = "SELECT MAX(web_pay_type) FROM web_payment_types WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                txtItem(0).Text = Trim$(Str(RECSET(0).Fields(0).Value + 1))
            Else
                txtItem(0).Text = "1"
            End If
        Else
            txtItem(0).Text = "1"
        End If
        txtItem(1).Text = ""
          
        mode = "A"
        btnsel(0).enabled = False
        btnsel(1).enabled = False
        btnsel(2).enabled = False
        txtItem(0).enabled = False
        txtItem(1).enabled = True
        btnOK.enabled = True
        btnCan.enabled = True
          
    Case 1:   'gMODIFY row
        
        grdWebPay.Row = grdWebPay.rowsel
        grdWebPay.col = 1
        If Len(Trim$(grdWebPay.Text)) < 1 Then Exit Sub
               
        For i = 0 To 1
            grdWebPay.col = i
            txtItem(i).Text = grdWebPay.Text
        Next i
        
        mode = "M"
        btnsel(0).enabled = False
        btnsel(1).enabled = False
        btnsel(2).enabled = False
        txtItem(0).enabled = False
        txtItem(1).enabled = True
        btnOK.enabled = True
        btnCan.enabled = True
    
    Case 2:   'delete row
        mode = "D"
        grdWebPay.Row = grdWebPay.rowsel
        grdWebPay.col = 0
        If Len(Trim$(grdWebPay.Text)) < 1 Then Exit Sub
        
        If MsgBox("Are you absolutely sure you DELETE this payment type?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        txtSQL$ = "DELETE FROM web_payment_types WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND web_pay_type = " & grdWebPay.Text
        txtSQL$ = txtSQL$ & "; DELETE FROM dept_acct_payment WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND payment_method = " & grdWebPay.Text
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        Call cmbOffice_Click
        
    End Select

End Sub
Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

Select Case Index
Case 0: 'print
    rptTitle = "List of Web Payment Types"
    rptName = gRPTDIR & "web_pay_list.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
Case 2: 'close
    Unload Me
End Select

End Sub
Private Sub Form_Activate()
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(2).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnOK.enabled = prvModify
    
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdWebPay.Cols = 2
    grdWebPay.Row = 0
    
    'first column
    grdWebPay.ColWidth(0) = 500
    grdWebPay.col = 0
    grdWebPay.Text = "Id"
    
    'second column
    grdWebPay.ColWidth(1) = 2800
    grdWebPay.col = 1
    grdWebPay.Text = "Description"

    clp$ = "Id" & vbTab & "Description"
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
            
    txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
    
End Sub
