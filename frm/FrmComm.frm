VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmComm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Commissions"
   ClientHeight    =   7230
   ClientLeft      =   510
   ClientTop       =   1125
   ClientWidth     =   10935
   ClipControls    =   0   'False
   ForeColor       =   &H00000000&
   Icon            =   "FrmComm.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7230
   ScaleWidth      =   10935
   ShowInTaskbar   =   0   'False
   Tag             =   "Company"
   Begin VB.CheckBox chkShowAll 
      Caption         =   "Show past date commissions"
      Height          =   255
      Left            =   7920
      TabIndex        =   4
      Top             =   1200
      Width           =   2415
   End
   Begin VB.ListBox lstCommission 
      Height          =   1425
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   7575
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   0
      Left            =   9480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6840
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdEdit 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   2040
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   8281
      _Version        =   393216
      Rows            =   3
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      Index           =   1
      X1              =   0
      X2              =   10800
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10800
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl1 
      Caption         =   "Commission Types :"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1575
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save As..."
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   1
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add "
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete "
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmComm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading             As Boolean
Dim textLoading         As Integer
Dim sKey                As String
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (1)
End Sub

Private Sub chkShowAll_Click()
    Call lstCommission_Click
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim Comm As Integer
Dim txtSQL$
Dim commName$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:   'Save as
        If MsgBox("This will save the currently selected commission type to a new commission type.  Do you wish to Continue ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        With cib
            .BoxCaption = "Save Commission Type As"
            .BoxPromptText = "Enter a New Commission Type Name:"
            .BoxDataType = ibxText
            .InputBoxValue "", commName$, m
        End With
        If m = vbCancel Then Exit Sub
        If Trim$(commName$) <> "" Then
            commName$ = FixQuote(Trim$(commName$))
            Comm = 1
            txtSQL$ = "SELECT MAX(id) FROM lookup WHERE type = 'COMMISSION TYPE'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Comm = RECSET(0).fields(0) + 1
            End If
    
            gDB.BeginTrans
            
            txtSQL$ = "INSERT INTO lookup (type, id, description, no_modify_sw) VALUES ('COMMISSION TYPE', " & Comm & ", '" & commName$ & "', 1)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            txtSQL$ = "INSERT INTO commission (commission_code, company_code, customer_market, customer_type, brand_id, pckg_type, tour_market_id, tour_classification_id, service_type, misc_type, contract_id, book_begin_date, book_end_date, depart_begin_date, depart_end_date, sales_source, commission) SELECT " & Comm & ", company_code, customer_market, customer_type, brand_id, pckg_type, tour_market_id, tour_classification_id, service_type, misc_type, contract_id, book_begin_date, book_end_date, depart_begin_date, depart_end_date, sales_source, commission FROM commission WHERE commission_code = " & lstCommission.ItemData(lstCommission.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            gDB.CommitTrans
            Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)
            Call LoadCommissions
        End If
    Case 1:   'cancel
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
    
    Me.flemnu(0).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    'Me.btnsel(0).enabled = prvModify
    
End Sub
Private Sub Form_Load()
   
    Loading = True
    
    'position form
    Call PlaceForm(Me)
    
    'setup grid
    grdEdit.Cols = 28
    grdEdit.ColWidth(0) = 0     'Commission Code (Hidden)
    grdEdit.ColWidth(1) = 0     'Company Code   (Hidden)
    grdEdit.ColWidth(2) = 1500  'Company Name
    grdEdit.ColAlignment(2) = flexAlignLeftCenter
    grdEdit.ColWidth(3) = 0     'Sales Source Code (Hidden)
    grdEdit.ColWidth(4) = 1500  'Sales Source Description
    grdEdit.ColAlignment(4) = flexAlignLeftCenter
    grdEdit.ColWidth(5) = 700   'Commission Rate
    grdEdit.ColAlignment(5) = flexAlignLeftCenter
    grdEdit.ColWidth(6) = 0     'Brand Code   (Hidden)
    grdEdit.ColWidth(7) = 1500  'Brand Description
    grdEdit.ColAlignment(7) = flexAlignLeftCenter
    grdEdit.ColWidth(8) = 0     'Package Type Code   (Hidden)
    grdEdit.ColWidth(9) = 1500  'Package Type Description
    grdEdit.ColAlignment(9) = flexAlignLeftCenter
    grdEdit.ColWidth(10) = 0     'Tour Market Code   (Hidden)
    grdEdit.ColWidth(11) = 1500  'Tour Market Description
    grdEdit.ColAlignment(11) = flexAlignLeftCenter
    grdEdit.ColWidth(12) = 0    'Tour Classification Code   (Hidden)
    grdEdit.ColWidth(13) = 1500 'Tour Classification Description
    grdEdit.ColAlignment(13) = flexAlignLeftCenter
    grdEdit.ColWidth(14) = 0    'Contract Type Code   (Hidden)
    grdEdit.ColWidth(15) = 1500 'Contract Type Description
    grdEdit.ColAlignment(15) = flexAlignLeftCenter
    grdEdit.ColWidth(16) = 0    'Misc Type Code   (Hidden)
    grdEdit.ColWidth(17) = 1500 'Misc Type Description
    grdEdit.ColAlignment(17) = flexAlignLeftCenter
    grdEdit.ColWidth(18) = 0    'Contract#   (Hidden)
    grdEdit.ColWidth(19) = 1500 'Contract Name
    grdEdit.ColAlignment(19) = flexAlignLeftCenter
    grdEdit.ColWidth(20) = 0    'Customer Market Code   (Hidden)
    grdEdit.ColWidth(21) = 1500 'Customer Market Description
    grdEdit.ColAlignment(21) = flexAlignLeftCenter
    grdEdit.ColWidth(22) = 0    'Customer Type Code   (Hidden)
    grdEdit.ColWidth(23) = 1500 'Customer Type Description
    grdEdit.ColAlignment(23) = flexAlignLeftCenter
    grdEdit.ColWidth(24) = 1000 'Booking Begin Date
    grdEdit.ColAlignment(24) = flexAlignLeftCenter
    grdEdit.ColWidth(25) = 1000 'Booking End Date
    grdEdit.ColAlignment(25) = flexAlignLeftCenter
    grdEdit.ColWidth(26) = 1000 'Departure Begin Date
    grdEdit.ColAlignment(26) = flexAlignLeftCenter
    grdEdit.ColWidth(27) = 1000 'Departure End Date
    grdEdit.ColAlignment(27) = flexAlignLeftCenter

    Call LoadCommissions

    Loading = False
    
End Sub
Private Sub grdEdit_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub

Private Sub lstCommission_Click()
Dim txtSQL$

    'Load Grid with commission rates
    If lstCommission.ListIndex > -1 Then
        txtSQL$ = "SELECT commission_code, company_code, company_name, sales_source, sales_source_desc, comm, brand_id, brand_desc, pckg_type, pckg_type_desc, tour_market_id, tour_market_desc, tour_classification_id, tour_classification_desc, service_type, service_desc, misc_type, misc_desc, contract_id, isnull('(' + convert(varchar(6), contract_id) + ') ' + contract_name, '') as contract_name, customer_market, cust_market_desc, customer_type, customer_desc, book_begin_date, book_end_date, depart_begin_date, depart_end_date FROM commission_view WHERE commission_code = " & lstCommission.ItemData(lstCommission.ListIndex)
        If chkShowAll.Value = vbUnchecked Then
            txtSQL$ = txtSQL$ & " AND (book_end_date > getdate() AND depart_end_date > getdate())"
        End If
        txtSQL$ = txtSQL$ & " ORDER BY tour_classification_id desc,tour_market_id desc,pckg_type desc, brand_id desc, misc_type desc, service_type desc, contract_id desc, customer_type desc, customer_market desc, sales_source desc, company_code desc, comm asc"
        Call CLEARGrid(grdEdit, "Company Code" & vbTab & "Company" & vbTab & "Sales Source Code" & vbTab & "Sales Source" & vbTab & "Rate %" & vbTab & "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Contract Type Code" & vbTab & "Contract Type" & vbTab & "Misc Type Code" & vbTab & "Misc Type" & vbTab & "Cont#" & vbTab & "Contract" & vbTab & "Cust. Market Code" & vbTab & "Cust. Market" & vbTab & "Cust Type Code" & vbTab & "Cust Type" & vbTab & "Book. Begin" & vbTab & "Book. End" & vbTab & "Depart. Begin" & vbTab & "Depart. End")
        Call LoadGrid(grdEdit, txtSQL, "Company Code" & vbTab & "Company" & vbTab & "Sales Source Code" & vbTab & "Sales Source" & vbTab & "Rate %" & vbTab & "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Contract Type Code" & vbTab & "Contract Type" & vbTab & "Misc Type Code" & vbTab & "Misc Type" & vbTab & "Cont#" & vbTab & "Contract" & vbTab & "Cust. Market Code" & vbTab & "Cust. Market" & vbTab & "Cust Type Code" & vbTab & "Cust Type" & vbTab & "Book. Begin" & vbTab & "Book. End" & vbTab & "Depart. Begin" & vbTab & "Depart. End")
    End If
End Sub

Private Sub optmnu_Click(Index As Integer)

Dim iCom As Integer
Dim iSaleType As Integer
Dim iCompanyCode As Integer
Dim iCustMarket As Integer
Dim iCustType As Integer
Dim iBrandType As Integer
Dim iPkType As Integer
Dim iTourMarketType As Integer
Dim iTourClassType As Integer
Dim iContractType As Integer
Dim iMiscType As Integer
Dim dBookBD As Date
Dim dBookED As Date
Dim dDepBD As Date
Dim dDepED As Date
Dim txtSQL$

    Select Case Index
    Case 0:     'Add
        LoadVBForm frmAddComm
        frmAddComm.cmbComType.Tag = lstCommission.ItemData(lstCommission.ListIndex)
        frmAddComm.Tag = "A"
        frmAddComm.Show vbModal
        
    Case 1:     'delete
        If grdEdit.TextMatrix(grdEdit.row, 1) = "" Then Exit Sub
        
        If grdEdit.row > 0 Then
            If MsgBox("Are you sure you want to delete the highlighted commission entry?", vbYesNo, GetAppTitle) = vbYes Then
                txtSQL$ = "DELETE FROM commission WHERE commission_code = " & lstCommission.ItemData(lstCommission.ListIndex) & ""
                txtSQL$ = txtSQL$ & " AND company_code = " & grdEdit.TextMatrix(grdEdit.row, 1) & " AND customer_market = " & grdEdit.TextMatrix(grdEdit.row, 20) & " AND customer_type = " & grdEdit.TextMatrix(grdEdit.row, 22) & ""
                txtSQL$ = txtSQL$ & " AND brand_id = " & grdEdit.TextMatrix(grdEdit.row, 6) & " AND pckg_type = " & grdEdit.TextMatrix(grdEdit.row, 8) & " AND tour_market_id = " & grdEdit.TextMatrix(grdEdit.row, 10) & " AND tour_classification_id = " & grdEdit.TextMatrix(grdEdit.row, 12) & ""
                txtSQL$ = txtSQL$ & " AND service_type = " & grdEdit.TextMatrix(grdEdit.row, 14) & " AND misc_type = " & grdEdit.TextMatrix(grdEdit.row, 16) & " AND contract_id = " & grdEdit.TextMatrix(grdEdit.row, 18) & ""
                txtSQL$ = txtSQL$ & " AND book_begin_date = '" & grdEdit.TextMatrix(grdEdit.row, 24) & "' AND book_end_date = '" & grdEdit.TextMatrix(grdEdit.row, 25) & "'"
                txtSQL$ = txtSQL$ & " AND depart_begin_date = '" & grdEdit.TextMatrix(grdEdit.row, 26) & "' AND depart_end_date = '" & grdEdit.TextMatrix(grdEdit.row, 27) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                    MsgBox "You data are successfully saved", vbOKOnly, GetAppTitle
                End If
            End If
        End If
        
    Case 2: 'modify
        If grdEdit.TextMatrix(grdEdit.row, 1) = "" Then Exit Sub
        
        LoadVBForm frmAddComm
        frmAddComm.Tag = "M"
        frmAddComm.cmbComType.Tag = lstCommission.ItemData(lstCommission.ListIndex)
        frmAddComm.cmbComp.Tag = grdEdit.TextMatrix(grdEdit.row, 1)
        frmAddComm.cmbSalesSource.Tag = grdEdit.TextMatrix(grdEdit.row, 3)
        frmAddComm.txt.Tag = grdEdit.TextMatrix(grdEdit.row, 5)
        frmAddComm.cmbBrandType.Tag = grdEdit.TextMatrix(grdEdit.row, 6)
        frmAddComm.CmbPackType.Tag = grdEdit.TextMatrix(grdEdit.row, 8)
        frmAddComm.cmbTourMarket.Tag = grdEdit.TextMatrix(grdEdit.row, 10)
        frmAddComm.cmbTourClass.Tag = grdEdit.TextMatrix(grdEdit.row, 12)
        frmAddComm.cmbContract.Tag = grdEdit.TextMatrix(grdEdit.row, 14)
        frmAddComm.cmbMiscType.Tag = grdEdit.TextMatrix(grdEdit.row, 16)
        frmAddComm.cmdContract.Tag = grdEdit.TextMatrix(grdEdit.row, 18)
        frmAddComm.txtContract.Tag = grdEdit.TextMatrix(grdEdit.row, 18)
        If CLng(grdEdit.TextMatrix(grdEdit.row, 18)) > 0 Then
            'frmAddComm.txtContract.Text = "(" & Trim(grdEdit.TextMatrix(grdEdit.Row, 18)) & ") " & grdEdit.TextMatrix(grdEdit.Row, 19)
            frmAddComm.txtContract.Text = grdEdit.TextMatrix(grdEdit.row, 19)
        Else
            frmAddComm.txtContract.Text = ""
        End If
        frmAddComm.cmbCustMarket.Tag = grdEdit.TextMatrix(grdEdit.row, 20)
        frmAddComm.cmbCustType.Tag = grdEdit.TextMatrix(grdEdit.row, 22)
        frmAddComm.dtpick(0).Tag = grdEdit.TextMatrix(grdEdit.row, 24)
        frmAddComm.dtpick(1).Tag = grdEdit.TextMatrix(grdEdit.row, 25)
        frmAddComm.dtpick(2).Tag = grdEdit.TextMatrix(grdEdit.row, 26)
        frmAddComm.dtpick(3).Tag = grdEdit.TextMatrix(grdEdit.row, 27)
        frmAddComm.Show vbModal
    End Select

    Call lstCommission_Click

End Sub
Private Sub loadCommCode()
End Sub
Private Sub LoadCommissions()
Dim txtSQL$
    'Load all commission types
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'COMMISSION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(lstCommission, txtSQL, 0)
End Sub
