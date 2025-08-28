VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCreditCards 
   Caption         =   "Credit Cards View"
   ClientHeight    =   9555
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13830
   LinkTopic       =   "Form1"
   ScaleHeight     =   9555
   ScaleWidth      =   13830
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Filters"
      Height          =   2535
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   13575
      Begin VB.ComboBox cmbAccounts 
         Height          =   315
         Left            =   120
         TabIndex        =   25
         Top             =   2040
         Width           =   6855
      End
      Begin VB.CommandButton cmdImport 
         Caption         =   "Import"
         Enabled         =   0   'False
         Height          =   495
         Left            =   11400
         TabIndex        =   24
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdExport 
         Caption         =   "Export"
         Height          =   495
         Left            =   10320
         TabIndex        =   23
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "Exit"
         Height          =   495
         Left            =   12480
         TabIndex        =   22
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdAddNew 
         Caption         =   "Add New"
         Height          =   495
         Left            =   9240
         TabIndex        =   21
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "Refresh Grid"
         Height          =   495
         Left            =   8160
         TabIndex        =   20
         Top             =   1920
         Width           =   975
      End
      Begin VB.ComboBox cmbJournalType 
         Height          =   315
         Left            =   7080
         TabIndex        =   18
         Top             =   1320
         Width           =   4935
      End
      Begin VB.ComboBox cmbJournalCode 
         Height          =   315
         Left            =   7080
         TabIndex        =   16
         Top             =   600
         Width           =   4935
      End
      Begin VB.ComboBox cmbCardType 
         Height          =   315
         Left            =   5400
         TabIndex        =   14
         Top             =   1320
         Width           =   1575
      End
      Begin VB.ComboBox cmbCardBrand 
         Height          =   315
         Left            =   5400
         TabIndex        =   12
         Top             =   600
         Width           =   1575
      End
      Begin VB.ComboBox cmbCurrency 
         Height          =   315
         Left            =   3120
         TabIndex        =   10
         Top             =   1320
         Width           =   1215
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Left            =   3120
         TabIndex        =   8
         Top             =   600
         Width           =   2175
      End
      Begin VB.ComboBox cmbCustomerMarket 
         Height          =   315
         Left            =   120
         TabIndex        =   6
         Top             =   1320
         Width           =   2895
      End
      Begin VB.ComboBox cmbBrand 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   2895
      End
      Begin VB.CommandButton cmdClearFilter 
         Caption         =   "Clear Filters"
         Height          =   495
         Left            =   7080
         TabIndex        =   2
         Top             =   1920
         Width           =   975
      End
      Begin MSComDlg.CommonDialog CMD1 
         Left            =   9840
         Top             =   240
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label Label9 
         Caption         =   "Account No"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label8 
         Caption         =   "Journal Type"
         Height          =   255
         Left            =   7080
         TabIndex        =   17
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Journal Code"
         Height          =   255
         Left            =   7080
         TabIndex        =   15
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label6 
         Caption         =   "Card Type"
         Height          =   255
         Left            =   5400
         TabIndex        =   13
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Card Brand"
         Height          =   255
         Left            =   5400
         TabIndex        =   11
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Currency"
         Height          =   255
         Left            =   3120
         TabIndex        =   9
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Office"
         Height          =   255
         Left            =   3120
         TabIndex        =   7
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Customer Market"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Brand"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   495
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdCreditCardView 
      Height          =   6615
      Left            =   240
      TabIndex        =   0
      Top             =   2760
      Width           =   13575
      _ExtentX        =   23945
      _ExtentY        =   11668
      _Version        =   393216
      Cols            =   10
      FixedCols       =   0
   End
End
Attribute VB_Name = "frmCreditCards"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
' APP-5001 KT 31/8/2017 - Braintree: Manage Journal Setup for Credit Card & Non Credit Cards
Dim ArgumentsArray(10)   As String



Private Sub cmbJournalCode_Click()

    LoadJournalTypes
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub cmdAddnew_Click()

    frmCreditCard.Tag = 0 ' New record
    frmCreditCard.Show vbModal
    cmdRefresh_Click
    
End Sub

Private Sub cmdClearFilter_Click()

    cmbBrand.ListIndex = 0
    cmbCustomerMarket.ListIndex = 0
    cmbOffice.ListIndex = 0
    cmbCurrency.ListIndex = 0
    cmbCardBrand.ListIndex = 0
    cmbCardType.ListIndex = 0
    cmbJournalCode.ListIndex = 0
    cmbJournalType.ListIndex = 0
    cmbAccounts.ListIndex = 0
    
End Sub

Private Sub cmdExit_Click()

    Unload Me
    
End Sub

Private Sub cmdExport_Click()

Dim rcds    As Integer
Dim txtSQL  As String

    'Build SQL command
    txtSQL = "select brand_id,customer_market,office_id, case currency when '' then 'All' else currency end as currency, cardbrand,cardtype,journal_code, journal_type, account_number from pay_CardPaymentJournals order by brand_id,customer_market,office_id,currency,cardbrand,cardtype,journal_code, journal_type"
               
    SetMousePointer vb6Hourglass
    
    'Execute the SQL process
    rcds = ATTEMPT(0, QUERY, txtSQL, True)
    If rcds > 0 Then
        'Display the results in Excel
        Call ExportToExcel(RECSET(0))
    Else
        SetMousePointer vb6Default
        Call MsgBox("No records found. Process Completed.", vbExclamation, GetAppTitle)
    End If
    
    SetMousePointer vb6Default
        
End Sub

Private Sub cmdImport_Click()

Dim txtSQL$
Dim fmtObj As Object
Dim i As Integer

    On Error GoTo imptError

 
    CMD1.fileName = ""
    CMD1.DialogTitle = "Import"
    CMD1.InitDir = "C:\"
    CMD1.Filter = "*.*"
    CMD1.ShowOpen
    If Len(CMD1.fileName) < 1 Then
        Call MsgBox("No file selected", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
 
    If MsgBox("You have selected the file " & Trim(CMD1.fileName) & " to upload, are you sure you want to proceed?", vbOKCancel, GetAppTitle) <> vbOK Then
        Exit Sub
    End If
    
    Set fmtObj = CreateObject("excel.application")
    fmtObj.Workbooks.Open (Trim$(CMD1.fileName))
     
    gDB.BeginTrans
    
'    'Delete existing records for contract
    txtSQL$ = "delete from  Pay_CardPaymentJournals"
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        fmtObj.Close
        Set fmtObj = Nothing
        Exit Sub
    End If
    
    i = 2
    Do Until Len(Trim$(fmtObj.Worksheets.application.Cells(i, 1).Value)) = 0
        txtSQL$ = "INSERT INTO Pay_CardPaymentJournals (Brand_id,Customer_market,Office_id, Currency, CardBrand, CardType,Payment_method, Journal_Code, Journal_Type,Account_Number) values ("
        txtSQL$ = txtSQL$ & Trim$(fmtObj.Worksheets.application.Cells(i, 1).Value) & ", "
        txtSQL$ = txtSQL$ & Trim$(fmtObj.Worksheets.application.Cells(i, 2).Value) & ", "
        txtSQL$ = txtSQL$ & Trim$(fmtObj.Worksheets.application.Cells(i, 3).Value) & ", "
        txtSQL$ = txtSQL$ & "'" & IIf(Trim$(fmtObj.Worksheets.application.Cells(i, 4).Value) = "All", "", Trim$(fmtObj.Worksheets.application.Cells(i, 4).Value)) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim$(fmtObj.Worksheets.application.Cells(i, 5).Value) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim$(fmtObj.Worksheets.application.Cells(i, 6).Value) & "', "
        txtSQL$ = txtSQL$ & i + 10000 & ", "
        txtSQL$ = txtSQL$ & "'" & Trim$(fmtObj.Worksheets.application.Cells(i, 7).Value) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim$(fmtObj.Worksheets.application.Cells(i, 8).Value) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim$(fmtObj.Worksheets.application.Cells(i, 9).Value) & "') "
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            fmtObj.Close
            Set fmtObj = Nothing
            Call MsgBox("Error writing Credit Cards", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        i = i + 1
    Loop

    gDB.CommitTrans
    cmdRefresh_Click
    Call MsgBox("Credit Card information has been loaded", vbOKOnly, GetAppTitle)
    
imptError:
    fmtObj.application.Quit
    Set fmtObj = Nothing
    
End Sub

Private Sub cmdRefresh_Click()

Dim txtSQL$
Dim i   As Integer
Dim iJC As Integer
Dim iJT As Integer
Dim iB  As Integer
Dim iCM As Integer
Dim iO  As Integer
Dim ic  As Integer
Dim iA  As Integer

    ClearCreditCardGrid
    
    txtSQL$ = "select * from pay_cardpaymentjournals WHERE "
    If cmbBrand.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Brand_id = " & cmbBrand.ItemData(cmbBrand.ListIndex) & " and "
    If cmbCustomerMarket.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Customer_market = " & cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) & " and "
    If cmbOffice.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " and "
    If cmbCurrency.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Currency = '" & Trim(cmbCurrency.Text) & "' and "
        
    If cmbCardBrand.ListIndex <> 0 Then
        Select Case cmbCardBrand.ListIndex
            Case 1
                txtSQL$ = txtSQL$ & " CardBrand = 'american-express' and "
            Case 2
                txtSQL$ = txtSQL$ & " CardBrand = 'diners-club' and "
            Case 3
                txtSQL$ = txtSQL$ & " CardBrand = 'master-card' and "
            Case 4
                txtSQL$ = txtSQL$ & " CardBrand = 'paypal' and "
            Case 5
                txtSQL$ = txtSQL$ & " CardBrand = 'visa' and "
        End Select
    End If
    If cmbCardType.ListIndex <> 0 Then
        Select Case cmbCardType.ListIndex
            Case 1
                txtSQL$ = txtSQL$ & " CardType = 'credit' and "
            Case 2
                txtSQL$ = txtSQL$ & " CardType = 'debit' and "
            Case 3
                txtSQL$ = txtSQL$ & " CardType = 'paypal' and "
        End Select
    End If
    
    If cmbJournalCode.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Journal_Code = '" & mId(cmbJournalCode.Text, 1, InStr(1, cmbJournalCode.Text, "-") - 2) & "' and "

    If cmbJournalType.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Journal_Type = '" & mId(cmbJournalType.Text, 1, InStr(1, cmbJournalType.Text, "-") - 2) & "' and "
    
    If cmbAccounts.ListIndex <> 0 Then txtSQL$ = txtSQL$ & " Account_Number = '" & mId(cmbAccounts.Text, 1, InStr(1, cmbAccounts.Text, "-") - 2) & "' and "
   
    txtSQL$ = mId(txtSQL$, 1, Len(txtSQL$) - 4)

    'company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & grdJour.TextArray(grdJour.row * grdJour.Cols + 1) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        iJC = cmbJournalCode.ListIndex
        iJT = cmbJournalType.ListIndex
        iB = cmbBrand.ListIndex
        iCM = cmbCustomerMarket.ListIndex
        iO = cmbOffice.ListIndex
        ic = cmbCurrency.ListIndex
        iA = cmbAccounts.ListIndex
        
        grdCreditCardView.Rows = RECSET(0).RecordCount + 1
        i = 1
        Do Until RECSET(0).EOF
            grdCreditCardView.TextMatrix(i, 0) = i
            Call ChooseItem(cmbBrand, RECSET(0)("Brand_ID"))
            grdCreditCardView.TextMatrix(i, 1) = cmbBrand.Text
            Call ChooseItem(cmbCustomerMarket, RECSET(0)("Customer_Market"))
            grdCreditCardView.TextMatrix(i, 2) = cmbCustomerMarket.Text
            Call ChooseItem(cmbOffice, RECSET(0)("Office_ID"))
            grdCreditCardView.TextMatrix(i, 3) = cmbOffice.Text
            Call ChooseText(cmbCurrency, RECSET(0)("Currency"))
            grdCreditCardView.TextMatrix(i, 4) = cmbCurrency.Text
            grdCreditCardView.TextMatrix(i, 5) = RECSET(0)("cardbrand")
            grdCreditCardView.TextMatrix(i, 6) = RECSET(0)("cardtype")
            Call ChooseText_wDash(cmbJournalCode, RECSET(0)("Journal_Code"))
            grdCreditCardView.TextMatrix(i, 7) = cmbJournalCode.Text
            Call ChooseText_wDash(cmbJournalType, RECSET(0)("Journal_Type"))
            grdCreditCardView.TextMatrix(i, 8) = cmbJournalType.Text
            Call ChooseText_wDash(cmbAccounts, RECSET(0)("Account_Number"))
            grdCreditCardView.TextMatrix(i, 9) = cmbAccounts.Text
            grdCreditCardView.TextMatrix(i, 10) = RECSET(0)("Payment_method")
            i = i + 1
            RECSET(0).MoveNext
        Loop
        cmbJournalCode.ListIndex = iJC
        cmbJournalType.ListIndex = iJT
        cmbBrand.ListIndex = iB
        cmbCustomerMarket.ListIndex = iCM
        cmbOffice.ListIndex = iO
        cmbCurrency.ListIndex = ic
        cmbAccounts.ListIndex = iA
    End If



End Sub



Private Sub Form_Load()

Dim txtSQL$

    ClearCreditCardGrid
    
    ' Load filter values
    txtSQL$ = "select id, description from lookup where type = 'BRAND TYPE' and id <> 0 order by description"
    Call LoadBox_wText(cmbBrand, txtSQL$, 0, "[All]")
    txtSQL$ = "select id, description from lookup where type = 'CUSTOMER MARKET' and id <> 0 order by description"
    Call LoadBox_wText(cmbCustomerMarket, txtSQL$, 0, "[All]")
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[All]")
    txtSQL$ = "select distinct 0, SageCode from curr ORDER BY SageCode"
    Call LoadBox_wText(cmbCurrency, txtSQL$, 0, "[All]")
    
    cmbCardBrand.AddItem "All"
    cmbCardBrand.AddItem "American Express"
    cmbCardBrand.AddItem "Diners Club"
    cmbCardBrand.AddItem "Mastercard"
    cmbCardBrand.AddItem "Paypal"
    cmbCardBrand.AddItem "Visa"
    cmbCardBrand.ListIndex = 0
    
    cmbCardType.AddItem "All"
    cmbCardType.AddItem "Credit"
    cmbCardType.AddItem "Debit"
    cmbCardType.AddItem "Paypal"
    cmbCardType.ListIndex = 0
    
    LoadJournalCodes
    LoadJournalTypes
    LoadAccountNumbers
    
    cmdImport.enabled = False
    txtSQL$ = "select secure_code from users where usr_id = '" & Trim(secLogonName) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("secure_code") = "ISYS" Then
            cmdImport.enabled = True
        End If
    End If
    
    Call InitForm(Me)
End Sub
Private Sub LoadJournalCodes()

    txtSQL$ = "select distinct 0, Journal_code + ' - ' + Description as Field from Journal where Sage_Debtors = 1 ORDER BY Field"
    Call LoadBox_wText(cmbJournalCode, txtSQL$, 0, "[All]")
    
End Sub
Private Sub LoadJournalTypes()

    If cmbJournalCode.ListIndex = 0 Then
        txtSQL$ = "select distinct 0, Journal_type + ' - ' + Description as Field from Journal_type ORDER BY Field"
        Call LoadBox_wText(cmbJournalType, txtSQL$, 0, "[All]")
    Else
        txtSQL$ = "select distinct 0, Journal_type + ' - ' + Description as Field from Journal_type where Journal_Code = '" & mId(cmbJournalCode.Text, 1, InStr(1, cmbJournalCode.Text, "-") - 2) & "' ORDER BY Field"
        Call LoadBox(cmbJournalType, txtSQL$, 0)
    End If
    
End Sub
Private Sub LoadAccountNumbers()

    'txtSQL$ = "select distinct 0, gl.account_Number + ' - ' + gl.description + ' (' + gl.glcompanyid + ' / ' + gl.NaturalAccountNo + ')' as Field from gl gl join journal j on gl.account_number = j.account_number and gl.glcompanyid not like 'xx%' ORDER BY Field"
    txtSQL$ = "select distinct 0, gl.account_Number + ' - ' + gl.description + ' (' + gl.glcompanyid + ' / ' + gl.NaturalAccountNo + ')' as Field from gl gl  where gl.glcompanyid not like 'xx%' ORDER BY Field"
    Call LoadBox_wText(cmbAccounts, txtSQL$, 0, "[All]")
    
End Sub
Private Sub ClearCreditCardGrid()

    i = grdCreditCardView.Rows
    Do Until i = 2
        grdCreditCardView.RemoveItem (i)
        i = grdCreditCardView.Rows
    Loop
    
    grdCreditCardView.clear
    grdCreditCardView.Cols = 11
    grdCreditCardView.FixedCols = 0
    grdCreditCardView.row = 0
    grdCreditCardView.ColWidth(0) = 0
    grdCreditCardView.Text = "Do Not Use" ' Used to store the grid position eg 1, 2, 3 etc
    grdCreditCardView.col = 1
    grdCreditCardView.ColWidth(1) = 1500
    grdCreditCardView.Text = "Brand"
    grdCreditCardView.col = 2
    grdCreditCardView.ColWidth(2) = 1500
    grdCreditCardView.Text = "Customer Market"
    grdCreditCardView.col = 3
    grdCreditCardView.ColWidth(3) = 1500
    grdCreditCardView.Text = "Office"
    grdCreditCardView.col = 4
    grdCreditCardView.ColWidth(4) = 800
    grdCreditCardView.Text = "Currency"
    grdCreditCardView.col = 5
    grdCreditCardView.ColWidth(5) = 1500
    grdCreditCardView.Text = "Card Brand"
    grdCreditCardView.col = 6
    grdCreditCardView.ColWidth(6) = 1000
    grdCreditCardView.Text = "Card Type"
    grdCreditCardView.col = 7
    grdCreditCardView.ColWidth(7) = 3500
    grdCreditCardView.Text = "Journal Code"
    grdCreditCardView.col = 8
    grdCreditCardView.ColWidth(8) = 3500
    grdCreditCardView.Text = "Journal Type"
    grdCreditCardView.col = 9
    grdCreditCardView.ColAlignment(9) = 0
    grdCreditCardView.ColWidth(9) = 6000
    grdCreditCardView.Text = "Account No"
    grdCreditCardView.col = 10
    grdCreditCardView.ColWidth(10) = 0
    grdCreditCardView.Text = "Payment Method" ' Used to delete record
End Sub
Private Sub grdCreditCardView_Click()

Dim i   As Integer

    LoadVBForm frmCreditCard
    frmCreditCard.Tag = grdCreditCardView.row & ","
    For i = 1 To 10
        frmCreditCard.Tag = frmCreditCard.Tag & grdCreditCardView.TextMatrix(grdCreditCardView.row, i) & ","
    Next i
    frmCreditCard.Show vbModal
    cmdRefresh_Click
    
End Sub




