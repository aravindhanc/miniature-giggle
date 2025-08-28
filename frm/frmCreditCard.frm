VERSION 5.00
Begin VB.Form frmCreditCard 
   Caption         =   "Add / Modify - Credit Card"
   ClientHeight    =   2880
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   12510
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   12255
      Begin VB.ComboBox cmbAccounts 
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   2160
         Width           =   6855
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   10800
         TabIndex        =   19
         Top             =   2160
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   9480
         TabIndex        =   18
         Top             =   2160
         Width           =   1215
      End
      Begin VB.ComboBox cmbJournalType 
         Height          =   315
         Left            =   7080
         TabIndex        =   16
         Top             =   1320
         Width           =   4935
      End
      Begin VB.ComboBox cmbJournalCode 
         Height          =   315
         Left            =   7080
         TabIndex        =   14
         Top             =   600
         Width           =   4935
      End
      Begin VB.ComboBox cmbCardType 
         Height          =   315
         Left            =   5400
         TabIndex        =   12
         Top             =   1320
         Width           =   1575
      End
      Begin VB.ComboBox cmbCardBrand 
         Height          =   315
         Left            =   5400
         TabIndex        =   10
         Top             =   600
         Width           =   1575
      End
      Begin VB.ComboBox cmbCurrency 
         Height          =   315
         Left            =   3120
         TabIndex        =   8
         Top             =   1320
         Width           =   1215
      End
      Begin VB.ComboBox cmbOffice 
         Height          =   315
         Left            =   3120
         TabIndex        =   6
         Top             =   600
         Width           =   2175
      End
      Begin VB.ComboBox cmbCustomerMarket 
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   1320
         Width           =   2895
      End
      Begin VB.ComboBox cmbBrand 
         Height          =   315
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label Label9 
         Caption         =   "Account No"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label8 
         Caption         =   "Journal Type"
         Height          =   255
         Left            =   7080
         TabIndex        =   15
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Journal Code"
         Height          =   255
         Left            =   7080
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label6 
         Caption         =   "Card Type"
         Height          =   255
         Left            =   5400
         TabIndex        =   11
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Card Brand"
         Height          =   255
         Left            =   5400
         TabIndex        =   9
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Currency"
         Height          =   255
         Left            =   3120
         TabIndex        =   7
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Office"
         Height          =   255
         Left            =   3120
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Customer Market"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Brand"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   495
      End
   End
End
Attribute VB_Name = "frmCreditCard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' APP-5001 KT 31/8/2017 - Braintree: Manage Journal Setup for Credit Card & Non Credit Cards
Dim IRow    As Integer
Dim ArgsArray() As String


Private Sub cmbJournalCode_Click()

    LoadJournalTypes
    
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdSave_Click()

    ' For existing record IRow <> 0
        ' 1) Delete the existing record
        ' 2) Add the new record
    ' For New record IRow = 0
        ' 1) Check if record already exists
        ' 2) Add the new record
        
Dim txtSQL$
Dim iPayment_method     As Integer

    gDB.BeginTrans
        
    If IRow <> 0 Then ' Existing record
        txtSQL$ = "Delete pay_cardpaymentjournals WHERE Payment_Method = " & ArgsArray(10)
           
        ' 1) Delete the existing record
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Could not Modify/Delete the existing record", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    End If

    ' Does the record already exist
    txtSQL$ = "Select * from pay_cardpaymentjournals where "
    txtSQL$ = txtSQL$ & "Brand_id = " & cmbBrand.ItemData(cmbBrand.ListIndex) & " and "
    txtSQL$ = txtSQL$ & "Customer_market = " & cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) & " and "
    txtSQL$ = txtSQL$ & "Office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " and "
    If Trim(cmbCurrency.Text) = "[All]" Then
        txtSQL$ = txtSQL$ & "Currency = '' and"
    Else
        txtSQL$ = txtSQL$ & "Currency = '" & Trim(cmbCurrency.Text) & "' and"
    End If
    If cmbCardType.ListIndex <> -1 Then
        Select Case cmbCardType.ListIndex
            Case 0
                txtSQL$ = txtSQL$ & " CardType = 'credit' and"
            Case 1
                txtSQL$ = txtSQL$ & " CardType = 'debit' and"
            Case 2
                txtSQL$ = txtSQL$ & " CardType = 'paypal' and"
        End Select
    End If
    If cmbCardBrand.ListIndex <> -1 Then
        Select Case cmbCardBrand.ListIndex
            Case 0
                txtSQL$ = txtSQL$ & " CardBrand = 'american-express'"
            Case 1
                txtSQL$ = txtSQL$ & " CardBrand = 'diners-club'"
            Case 2
                txtSQL$ = txtSQL$ & " CardBrand = 'master-card'"
            Case 3
                txtSQL$ = txtSQL$ & " CardBrand = 'paypal'"
            Case 4
                txtSQL$ = txtSQL$ & " CardBrand = 'visa'"
        End Select
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        gDB.RollbackTrans
        Call MsgBox("The record you are trying to add already exists in another combination, record not added", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    If cmbJournalCode.ListIndex = 0 Then
        gDB.RollbackTrans
        Call MsgBox("You must select a Journal Code", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If cmbJournalType.ListIndex = 0 Then
        gDB.RollbackTrans
        Call MsgBox("You must select a Journal Type", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    If cmbAccounts.ListIndex = 0 Then
        gDB.RollbackTrans
        Call MsgBox("You must select a Account Number", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    ' Add the new record
    ' Get the next payment method ID, its just an incremental number one greater than the heighest one
    txtSQL$ = "select max(payment_method) as Payment_Method from pay_cardpaymentjournals"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        iPayment_method = RECSET(0)("payment_method") + 1
    End If
    
    ' 2) Add the new record record
    txtSQL$ = "Insert into pay_cardpaymentjournals (Brand_id,Customer_market,Office_id,Currency,cardtype,cardbrand,Payment_method,Journal_code,Journal_type,Account_number) values ("
    txtSQL$ = txtSQL$ & cmbBrand.ItemData(cmbBrand.ListIndex) & ", "
    txtSQL$ = txtSQL$ & cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) & ", "
    txtSQL$ = txtSQL$ & cmbOffice.ItemData(cmbOffice.ListIndex) & ", "
    If Trim(cmbCurrency.Text) = "[All]" Then
        txtSQL$ = txtSQL$ & "'',"
    Else
        txtSQL$ = txtSQL$ & "'" & Trim(cmbCurrency.Text) & "',"
    End If

    If cmbCardType.ListIndex <> -1 Then
        Select Case cmbCardType.ListIndex
            Case 0
                txtSQL$ = txtSQL$ & " 'credit',"
            Case 1
                txtSQL$ = txtSQL$ & " 'debit',"
            Case 2
                txtSQL$ = txtSQL$ & " 'paypal',"
        End Select
    End If
    If cmbCardBrand.ListIndex <> -1 Then
        Select Case cmbCardBrand.ListIndex
            Case 0
                txtSQL$ = txtSQL$ & "'american-express',"
            Case 1
                txtSQL$ = txtSQL$ & "'diners-club',"
            Case 2
                txtSQL$ = txtSQL$ & "'master-card',"
            Case 3
                txtSQL$ = txtSQL$ & "'paypal',"
            Case 4
                txtSQL$ = txtSQL$ & "'visa',"
        End Select
    End If
    txtSQL$ = txtSQL$ & iPayment_method & ", "
    txtSQL$ = txtSQL$ & "'" & mId(cmbJournalCode.Text, 1, InStr(1, cmbJournalCode.Text, "-") - 2) & "', "
    txtSQL$ = txtSQL$ & "'" & mId(cmbJournalType.Text, 1, InStr(1, cmbJournalType.Text, "-") - 2) & "',  "
    txtSQL$ = txtSQL$ & "'" & mId(cmbAccounts.Text, 1, InStr(1, cmbAccounts.Text, "-") - 2) & "')"
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    
    gDB.CommitTrans

    Unload Me
    
End Sub



Private Sub Form_Activate()

Dim sCardBrand  As String

    ArgsArray = Split(Me.Tag, ",")
    IRow = Val(ArgsArray(0))
    If IRow <> 0 Then ' Existing record, set combo boxes
        Call ChooseText(cmbBrand, ArgsArray(1))
        Call ChooseText(cmbCustomerMarket, ArgsArray(2))
        Call ChooseText(cmbOffice, ArgsArray(3))
        Call ChooseText(cmbCurrency, ArgsArray(4))
        
        Select Case ArgsArray(5)
            Case "american-express"
                sCardBrand = "American Express"
            Case "diners-club"
                sCardBrand = "Diners Club"
            Case "master-card"
                sCardBrand = "Mastercard"
            Case "paypal"
                sCardBrand = "paypal"
            Case "visa"
                sCardBrand = "visa"
        End Select
        Call ChooseText(cmbCardBrand, sCardBrand)
    
        Call ChooseText(cmbCardType, ArgsArray(6))
        Call ChooseText(cmbJournalCode, ArgsArray(7))
        Call ChooseText(cmbJournalType, ArgsArray(8))
        Call ChooseText(cmbAccounts, ArgsArray(9))
    End If
    
End Sub

Private Sub Form_Load()

Dim txtSQL$

    ' Load combo boxes
    txtSQL$ = "select id, description from lookup where type = 'BRAND TYPE' and id <> 0 order by description"
    Call LoadBox_wText(cmbBrand, txtSQL$, 0, "[All]")
    txtSQL$ = "select id, description from lookup where type = 'CUSTOMER MARKET' and id <> 0 order by description"
    Call LoadBox_wText(cmbCustomerMarket, txtSQL$, 0, "[All]")
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[All]")
    txtSQL$ = "select distinct 0, SageCode from curr ORDER BY SageCode"
    Call LoadBox_wText(cmbCurrency, txtSQL$, 0, "[All]")
    
    cmbCardBrand.AddItem "American Express"
    cmbCardBrand.AddItem "Diners Club"
    cmbCardBrand.AddItem "Mastercard"
    cmbCardBrand.AddItem "Paypal"
    cmbCardBrand.AddItem "Visa"
    cmbCardBrand.ListIndex = 0
    
    cmbCardType.AddItem "Credit"
    cmbCardType.AddItem "Debit"
    cmbCardType.AddItem "Paypal"
    cmbCardType.ListIndex = 0
    
    LoadJournalCodes
    LoadJournalTypes
    LoadAccountNumbers

End Sub

Private Sub LoadJournalCodes()

    txtSQL$ = "select distinct 0, Journal_code + ' - ' + Description as Field from Journal where Sage_Debtors = 1 ORDER BY Field"
    Call LoadBox_wText(cmbJournalCode, txtSQL$, 0, "None")
    
End Sub
Private Sub LoadJournalTypes()

    If cmbJournalCode.ListIndex = 0 Then
        txtSQL$ = "select distinct 0, Journal_type + ' - ' + Description as Field from Journal_type ORDER BY Field"
        Call LoadBox_wText(cmbJournalType, txtSQL$, 0, "None")
    Else
        txtSQL$ = "select distinct 0, Journal_type + ' - ' + Description as Field from Journal_type where Journal_Code = '" & mId(cmbJournalCode.Text, 1, InStr(1, cmbJournalCode.Text, "-") - 2) & "' ORDER BY Field"
        Call LoadBox_wText(cmbJournalType, txtSQL$, 0, "None")
    End If
    
End Sub
Private Sub LoadAccountNumbers()

    txtSQL$ = "select distinct 0, gl.account_Number + ' - ' + gl.description + ' (' + gl.glcompanyid + ' / ' + gl.NaturalAccountNo + ')' as Field from gl gl  where gl.glcompanyid not like 'xx%' ORDER BY Field"
    Call LoadBox_wText(cmbAccounts, txtSQL$, 0, "None")
    
End Sub
