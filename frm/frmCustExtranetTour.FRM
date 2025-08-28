VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmCustExtranetTour 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Customer Extranet Tour Setup"
   ClientHeight    =   7230
   ClientLeft      =   510
   ClientTop       =   1125
   ClientWidth     =   10935
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   ForeColor       =   &H00000000&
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdEdit 
      Height          =   4695
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   8281
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   0
      Left            =   9480
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6840
      Width           =   1215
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
      Caption         =   "Customer Currencies/Extranet Contact Details:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4215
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
Attribute VB_Name = "frmCustExtranetTour"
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
Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim Comm As Integer
Dim txtSQL$
Dim custID As Long
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:   'Save as
    
        'Ensure a default ALL rule is setup
        'txtSQL$ = "SELECT isnull(count(*), 0) as cnt FROM dbo.cust_tour_currency (nolock) WHERE customer_id = " & Me.lbl1.Tag
        'txtSQL$ = txtSQL$ & " AND brand_id = 0 AND pckg_type = 0 AND tour_market_id = 0 AND tour_classification_id = 0"
        'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '    If CInt(RECSET(0)("cnt")) <= 0 Then
        '        MsgBox "A default rule for ALL brands, package types, tour markets and tour classes MUST be created.", vbOKOnly, GetAppTitle
        '        Exit Sub
        '    End If
        'End If
        
        If MsgBox("This will save the currently selected customer to a new customer.  Do you wish to Continue ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        With cib
            .BoxCaption = "Save Customer Extranet Tour Details  As"
            .BoxPromptText = "Enter a New Customer ID:"
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", custID, m
        End With
        If m = vbCancel Then Exit Sub

        gDB.BeginTrans
        txtSQL$ = "INSERT INTO cust_tour_currency (customer_id, brand_id, pckg_type, tour_market_id, tour_classification_id) SELECT " & Me.lbl1.Tag & ", brand_id, pckg_type, tour_market_id, tour_classification_id, book_begin_date, book_end_date, depart_begin_date, depart_end_date FROM cust_tour_currency WHERE customer_id = " & lbl1.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        gDB.CommitTrans
        
        Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)

    Case 1:   'cancel
    
        'Ensure a default ALL rule is setup
        'txtSQL$ = "SELECT isnull(count(*), 0) as cnt FROM dbo.cust_tour_currency (nolock) WHERE customer_id = " & Me.lbl1.Tag
        'txtSQL$ = txtSQL$ & " AND brand_id = 0 AND pckg_type = 0 AND tour_market_id = 0 AND tour_classification_id = 0"
        'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '    If CInt(RECSET(0)("cnt")) <= 0 Then
        '        MsgBox "A default rule for ALL brands, package types, tour markets and tour classes MUST be created.", vbOKOnly, GetAppTitle
        '        Exit Sub
        '    End If
        'End If
    
        Unload Me

    End Select


End Sub

Private Sub Form_Activate()
Dim txtSQL$

    On Error Resume Next
'    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
'    If Not prvRead Then
'        Unload Me
'        Exit Sub
'    End If
    
'    Me.optmnu(0).enabled = prvModify
'    Me.optmnu(1).enabled = prvDelete
'    Me.optmnu(2).enabled = prvModify
'    Me.btnsel(0).enabled = prvModify
    
    txtSQL$ = "SELECT 0, brand_id, brand_desc, pckg_type, pckg_type_desc, tour_market_id, tour_market_desc, tour_classification_id, tour_classification_desc, "
    txtSQL$ = txtSQL$ & "sale_curr, office_id, office_name, department_id, department FROM cust_tour_currency_view "
    txtSQL$ = txtSQL$ & "Where customer_id = " & Me.lbl1.Tag
    txtSQL$ = txtSQL$ & " ORDER BY tour_classification_id desc,tour_market_id desc,pckg_type desc, brand_id desc"
    Call CLEARHGrid(grdEdit, "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Currency" & vbTab & "Office Code" & vbTab & "Office" & vbTab & "Dept Code" & vbTab & "Department")
    Call LoadHGrid(grdEdit, txtSQL, "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Currency" & vbTab & "Office Code" & vbTab & "Office" & vbTab & "Dept Code" & vbTab & "Department")

End Sub
Private Sub Form_Load()
   
    Loading = True
    
    'position form
    Call PlaceForm(Me)
    
    'setup grid
    grdEdit.Cols = 14
    grdEdit.ColWidth(0) = 0     'Brand Code   (Hidden)
    grdEdit.ColWidth(1) = 0     'Brand Code   (Hidden)
    grdEdit.ColWidth(2) = 1500  'Brand Description
    grdEdit.ColWidth(3) = 0     'Package Type Code   (Hidden)
    grdEdit.ColWidth(4) = 1500  'Package Type Description
    grdEdit.ColWidth(5) = 0     'Tour Market Code   (Hidden)
    grdEdit.ColWidth(6) = 1500  'Tour Market Description
    grdEdit.ColWidth(7) = 0    'Tour Classification Code   (Hidden)
    grdEdit.ColWidth(8) = 1500 'Tour Classification Description
    grdEdit.ColWidth(9) = 1000 'Sale Currency
    grdEdit.ColWidth(10) = 0 'Office ID
    grdEdit.ColWidth(11) = 1500 'Office
    grdEdit.ColWidth(12) = 0 'Department ID
    grdEdit.ColWidth(13) = 1500 'Department

    Loading = False
    
End Sub
Private Sub grdEdit_Click()
    
    grdEdit.row = grdEdit.rowsel
    
    'highlight row
    grdEdit.col = grdEdit.Cols - 1
    grdEdit.ColSel = 1
End Sub

Private Sub grdEdit_DblClick()
    'If prvModify Then
    Call optmnu_Click(2)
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
        LoadVBForm frmAddCustExtTourDet
        frmAddCustExtTourDet.txtItem.Tag = Me.lbl1.Tag
        frmAddCustExtTourDet.Tag = "A"
        frmAddCustExtTourDet.Show vbModal
        
    Case 1:     'delete
        If grdEdit.TextMatrix(grdEdit.row, 1) = "" Then Exit Sub
        
        If grdEdit.row > 0 Then
            If MsgBox("Are you sure you want to delete the highlighted entry?", vbYesNo, GetAppTitle) = vbYes Then
                txtSQL$ = "DELETE FROM cust_tour_currency WHERE customer_id = " & Me.lbl1.Tag
                txtSQL$ = txtSQL$ & " AND brand_id = " & grdEdit.TextMatrix(grdEdit.row, 1) & " AND pckg_type = " & grdEdit.TextMatrix(grdEdit.row, 3) & " AND tour_market_id = " & grdEdit.TextMatrix(grdEdit.row, 5) & " AND tour_classification_id = " & grdEdit.TextMatrix(grdEdit.row, 7)
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                    MsgBox "You data are successfully saved", vbOKOnly, GetAppTitle
                End If
            End If
        End If
        
    Case 2: 'modify
        If grdEdit.TextMatrix(grdEdit.row, 1) = "" Then Exit Sub
        
        LoadVBForm frmAddCustExtTourDet
        frmAddCustExtTourDet.Tag = "M"
        frmAddCustExtTourDet.txtItem.Tag = Me.lbl1.Tag
        frmAddCustExtTourDet.cmbBrand.Tag = grdEdit.TextMatrix(grdEdit.row, 1)
        frmAddCustExtTourDet.cmbPckgType.Tag = grdEdit.TextMatrix(grdEdit.row, 3)
        frmAddCustExtTourDet.cmbTourMkt.Tag = grdEdit.TextMatrix(grdEdit.row, 5)
        frmAddCustExtTourDet.cmbTourClass.Tag = grdEdit.TextMatrix(grdEdit.row, 7)
        frmAddCustExtTourDet.cmbOffice.Tag = grdEdit.TextMatrix(grdEdit.row, 10)
        frmAddCustExtTourDet.cmbDept.Tag = grdEdit.TextMatrix(grdEdit.row, 12)
        frmAddCustExtTourDet.cmbCurr.Tag = grdEdit.TextMatrix(grdEdit.row, 9)
        
        frmAddCustExtTourDet.Show vbModal
    End Select
    
    txtSQL$ = "SELECT 0, brand_id, brand_desc, pckg_type, pckg_type_desc, tour_market_id, tour_market_desc, tour_classification_id, tour_classification_desc, "
    txtSQL$ = txtSQL$ & "sale_curr, office_id, office_name, department_id, department FROM cust_tour_currency_view "
    txtSQL$ = txtSQL$ & "Where customer_id = " & Me.lbl1.Tag
    txtSQL$ = txtSQL$ & " ORDER BY tour_classification_id desc,tour_market_id desc,pckg_type desc, brand_id desc"

    Call CLEARHGrid(grdEdit, "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Currency" & vbTab & "Office Code" & vbTab & "Office" & vbTab & "Dept Code" & vbTab & "Department")
    Call LoadHGrid(grdEdit, txtSQL, "Brand Code" & vbTab & "Brand" & vbTab & "Pckg Type Code" & vbTab & "Pckg Type" & vbTab & "Tour Market Code" & vbTab & "Tour Market" & vbTab & "Tour Class Code" & vbTab & "Tour Class" & vbTab & "Currency" & vbTab & "Office Code" & vbTab & "Office" & vbTab & "Dept Code" & vbTab & "Department")

End Sub

