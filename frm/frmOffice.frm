VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmOffice 
   Caption         =   "Offices"
   ClientHeight    =   4875
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   ScaleHeight     =   4875
   ScaleWidth      =   5940
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbCompany 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   360
      Width           =   2655
   End
   Begin MSFlexGridLib.MSFlexGrid grdOffice 
      Height          =   3015
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   5318
      _Version        =   393216
      FocusRect       =   2
      HighLight       =   2
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Modify..."
      Height          =   375
      Index           =   2
      Left            =   4800
      TabIndex        =   4
      Top             =   4320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Delete..."
      Height          =   375
      Index           =   1
      Left            =   3480
      TabIndex        =   3
      Top             =   4320
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Add..."
      Height          =   375
      Index           =   0
      Left            =   2160
      TabIndex        =   2
      Top             =   4320
      Width           =   975
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   4560
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   7
      Top             =   360
      Width           =   975
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   5760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   0
      X2              =   5160
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Caption         =   "List of Offices:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   1335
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
      Index           =   2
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
Attribute VB_Name = "frmOffice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub
Private Sub cmbCompany_Click()
    Call LoadOffice
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim rptName As String, rptTitle As String
Dim sort() As String, param() As String
Dim subfrmTxt() As String

Select Case Index
Case 0: 'print
    frmTxt = ""
    frmGrpTxt = ""
    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    rptName = gRPTDIR & "office.rpt"
    rptTitle = "List of Operating Companies/Offices"
    Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subfrmTxt())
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

    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox(cmbCompany, txtSQL, 0)
    Call LoadOffice

End Sub
Private Sub grdOffice_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub
Private Sub LoadOffice()
Dim txtSQL$
    
    'Set column widths
    grdOffice.Cols = 3
    grdOffice.ColWidth(0) = 0         'Nothing
    grdOffice.ColWidth(1) = 400       'Office ID
    grdOffice.ColWidth(2) = 3000      'Operating Company/Office Name
    
    'Load operating company/office names
    txtSQL$ = "SELECT 0, office_id, office_name FROM office WHERE office.company_code  = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " ORDER BY office_id"
    Call CLEARGrid(grdOffice, "Id" & vbTab & "Operating Company")
    Call LoadGrid(grdOffice, txtSQL$, "Id" & vbTab & "Operating Company")

    'display first row
    grdOffice.TopRow = 1

    'make first data cell the active cell
    grdOffice.Row = 1
    grdOffice.col = 1

End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim office_no As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddOffice
        frmAddOffice.Caption = "Add " & frmAddOffice.Caption

        txtSQL$ = "SELECT MAX(office_id) FROM office"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                frmAddOffice!txtItem(0).Text = Trim$(Str(RECSET(0).Fields(0).Value + 1))
            Else
                frmAddOffice!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        Call ChooseItem(frmAddOffice!cmbCompany, cmbCompany.ItemData(cmbCompany.ListIndex))
        frmAddOffice!cmbCompany.enabled = False
        frmAddOffice!txtItem(0).enabled = False
        frmAddOffice.Show vbModal  'modal
        If gCHANGE Then Call LoadOffice

    Case 1:   'delete row
        grdOffice.Row = grdOffice.rowsel
        grdOffice.col = 2
        If Len(Trim$(grdOffice.Text)) < 1 Then Exit Sub
        
        If MsgBox("Deleting this operating company will ALSO DELETE ALL DEPARTMENTS associated with it. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        grdOffice.col = 1
        
        'Delete the operating company/office
        'NOTE: The file "Office" contains a trigger which also
        'deletes records in the files "Departments" and "office_bank_accounts"
        txtSQL$ = "DELETE FROM office WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & grdOffice.TextMatrix(grdOffice.Row, 1)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
    Case 2:   'gMODIFY row
        grdOffice.Row = grdOffice.rowsel
        grdOffice.col = 1
        If Len(Trim$(grdOffice.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddOffice
        frmAddOffice.Caption = "Modify " & frmAddOffice.Caption
        
        'Set office details
        grdOffice.col = 1
        frmAddOffice.txtItem(0).Text = grdOffice.Text
        grdOffice.col = 2
        frmAddOffice.txtItem(1).Text = grdOffice.Text
        Call ChooseItem(frmAddOffice.cmbCompany, cmbCompany.ItemData(cmbCompany.ListIndex))
        frmAddOffice!cmbCompany.enabled = False
        frmAddOffice!txtItem(0).enabled = False
        
        txtSQL$ = "SELECT * FROM office WHERE company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND office_id = " & Val(frmAddOffice!txtItem(0).Text)
        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
            frmAddOffice!txtItem(2).Text = RECSET(0)("address1")
            frmAddOffice!txtItem(3).Text = RECSET(0)("address2")
            frmAddOffice!txtItem(4).Text = RECSET(0)("address3")
            frmAddOffice!txtItem(5).Text = RECSET(0)("city")
            frmAddOffice!txtItem(6).Text = RECSET(0)("zip")
            frmAddOffice!txtItem(7).Text = RECSET(0)("abn_vat")
            Call ChooseItem(frmAddOffice!cmbCountry, RECSET(0)("country_id"))
            Call ChooseItem(frmAddOffice!cmbState, RECSET(0)("state_id"))
            frmAddOffice!txtItem(14).Text = RECSET(0)("post_address1")
            frmAddOffice!txtItem(15).Text = RECSET(0)("post_address2")
            frmAddOffice!txtItem(16).Text = RECSET(0)("post_address3")
            frmAddOffice!txtItem(17).Text = RECSET(0)("phone")
            frmAddOffice!txtItem(18).Text = RECSET(0)("fax")
            frmAddOffice!txtItem(13).Text = RECSET(0)("bank_name")
            frmAddOffice!txtItem(8).Text = RECSET(0)("bank_address1")
            frmAddOffice!txtItem(9).Text = RECSET(0)("bank_address2")
            frmAddOffice!txtItem(10).Text = RECSET(0)("bank_address3")
            frmAddOffice!txtItem(11).Text = RECSET(0)("bank_city")
            frmAddOffice!txtItem(12).Text = RECSET(0)("bank_zip")
            frmAddOffice!txtItem(19).Text = RECSET(0)("fax_address")
            Call ChooseItem(frmAddOffice!cmbBankCountry, RECSET(0)("bank_country_id"))
            Call ChooseItem(frmAddOffice!cmbBankState, RECSET(0)("bank_state_id"))
        End If
        
        frmAddOffice.Show vbModal  'modal
    
    End Select
    Call LoadOffice

End Sub
