VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmDept 
   Caption         =   "Operating Department"
   ClientHeight    =   4560
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   5970
   LinkTopic       =   "Form1"
   ScaleHeight     =   4560
   ScaleWidth      =   5970
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   240
      Width           =   2775
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   720
      Width           =   2775
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   4680
      TabIndex        =   4
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Modify..."
      Height          =   375
      Index           =   2
      Left            =   4800
      TabIndex        =   3
      Top             =   3960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Delete..."
      Height          =   375
      Index           =   1
      Left            =   3360
      TabIndex        =   2
      Top             =   3960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Add..."
      Height          =   375
      Index           =   0
      Left            =   1920
      TabIndex        =   1
      Top             =   3960
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdDept 
      Height          =   2415
      Left            =   240
      TabIndex        =   0
      Top             =   1320
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   4260
      _Version        =   393216
      HighLight       =   2
      SelectionMode   =   1
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6240
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Accounting Company:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   9
      Top             =   300
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Departments:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   7
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Operating Company:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   5
      Top             =   720
      Width           =   1455
   End
   Begin VB.Menu mnu 
      Caption         =   "File"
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
      Caption         =   "Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Add..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "Delete..."
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmDept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$


Private Sub btnClose_Click()
    Call flemnu_Click(2)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub cmbCompany_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT office_id, office_name FROM office, company WHERE office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
End Sub
Private Sub cmbOffice_Click()
Dim i As Integer
Dim j As Integer
Dim maxID&
Dim rcds&
Dim txtSQL$
    
    'clear grid
    grdDept.clear
    grdDept.Row = 0
    grdDept.rowsel = grdDept.Rows - 1
    grdDept.col = 0
    grdDept.ColSel = grdDept.Cols - 1

    grdDept.clip = clp$

    txtSQL$ = "select department_id, department from department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " order by department"
    'execute, then check if records exist
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'resize grid rows
        If rcds& > grdDept.Rows - 1 Then  'accnt for titles
            grdDept.Rows = rcds& + 1
        End If
        
        'load grid, the first value is an ID and entered into the grid array
        i = 0
        Do Until RECSET(0).EOF
            'enter value into correct row
            i = i + 1
            grdDept.Row = i
            For j = 0 To 1
                grdDept.col = j
                If Not vb6IsNull(RECSET(0).Fields(j).Value) Then
                    grdDept.Text = RECSET(0).Fields(j).Value
                End If
            Next j
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdDept.TopRow = 1

    'make first data cell the active cell
    grdDept.Row = 1
    grdDept.col = 1

    Exit Sub

End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddDept
        frmAddDept.Caption = "Add " & frmAddDept.Caption

        txtSQL$ = "select max(department_id) from department"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            
            If Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                frmAddDept!txtItem(0).Text = Trim$(Str(RECSET(0).Fields(0).Value + 1))
            Else
                frmAddDept!txtItem(0).Text = "1"
            End If
        End If
       
        gCHANGE = False
        Call ChooseItem(frmAddDept.cmbCompany, Val(cmbCompany.ItemData(cmbCompany.ListIndex)))
        Call ChooseItem(frmAddDept.cmbOffice, Val(cmbOffice.ItemData(cmbOffice.ListIndex)))
        frmAddDept!txtItem(0).enabled = False
        frmAddDept!cmbCompany.enabled = False
        frmAddDept!cmbOffice.enabled = False
        frmAddDept.Show vbModal  'modal
        If gCHANGE Then Call cmbOffice_Click

    Case 1:   'delete row
        grdDept.Row = grdDept.rowsel
        grdDept.col = 0
        If Len(Trim$(grdDept.Text)) < 1 Then Exit Sub
        
        If MsgBox("It is highly recommended that you Do Not delete this Department. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        txtSQL$ = "DELETE FROM department WHERE office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND department_id = " & grdDept.Text
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        For i = 0 To 1
            grdDept.col = i
            grdDept.Text = ""
        Next i
        
    Case 2:   'gMODIFY row
        grdDept.Row = grdDept.rowsel
        grdDept.col = 1
        If Len(Trim$(grdDept.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddDept
        frmAddDept.Caption = "Modify " & frmAddDept.Caption
        
        For i = 0 To 1
            grdDept.col = i
            frmAddDept.txtItem(i).Text = grdDept.Text
        Next i
        Call ChooseItem(frmAddDept.cmbCompany, Val(cmbCompany.ItemData(cmbCompany.ListIndex)))
        Call ChooseItem(frmAddDept.cmbOffice, Val(cmbOffice.ItemData(cmbOffice.ListIndex)))

'        frmAddDept!cmbCompany.ItemData(frmAddDept.cmbCompany.ListIndex) = cmbCompany.ItemData(cmbCompany.ListIndex)
'        frmAddDept!cmbOffice.ItemData(frmAddDept!cmbOffice.ListIndex) = cmbOffice.ItemData(cmbOffice.ListIndex)
        frmAddDept!txtItem(0).enabled = False
        frmAddDept!cmbCompany.enabled = False
        frmAddDept!cmbOffice.enabled = False
        frmAddDept.Show vbModal  'modal
    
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
            rptTitle = "List of Operating Departments"
            rptName = gRPTDIR & "department.rpt"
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
    
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnsel(2).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify

End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
   
    'initialize grid
    grdDept.Cols = 2
    grdDept.Row = 0
    
    'first column
    grdDept.ColWidth(0) = 500
    grdDept.col = 0
    grdDept.Text = "Id"
    
    'second column
    grdDept.ColWidth(1) = 2800
    grdDept.col = 1
    grdDept.Text = "Description"

    clp$ = "Id" & vbTab & "Description"
    
    txtSQL$ = "select company_code, company_name from company ORDER BY company_name"
    Call LoadBox(cmbCompany, txtSQL$, 0)
            
    txtSQL$ = "select office_id, office_name from office, company where office.company_code = company.company_code AND office.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " order by office_name"
    Call LoadBox(cmbOffice, txtSQL$, 0)
    
End Sub
Private Sub grdDept_DblClick()
    Call optmnu_Click(2)
End Sub


