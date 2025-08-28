VERSION 5.00
Begin VB.Form frmInvoicePaymentOptions 
   Caption         =   "Payment Options Maintenance"
   ClientHeight    =   6780
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14415
   LinkTopic       =   "Form8"
   ScaleHeight     =   6780
   ScaleWidth      =   14415
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtConfigName 
      Height          =   285
      Left            =   1320
      TabIndex        =   27
      Top             =   240
      Width           =   5295
   End
   Begin VB.ListBox lstCurrency 
      Height          =   2085
      Left            =   12360
      Style           =   1  'Checkbox
      TabIndex        =   16
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstDepartment 
      Height          =   2085
      Left            =   10320
      Style           =   1  'Checkbox
      TabIndex        =   14
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstOffice 
      Height          =   2085
      Left            =   8280
      Style           =   1  'Checkbox
      TabIndex        =   12
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   2085
      Left            =   6240
      Style           =   1  'Checkbox
      TabIndex        =   10
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstCustomerCode 
      Height          =   2085
      Left            =   4200
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstTourClass 
      Height          =   2085
      Left            =   2160
      Style           =   1  'Checkbox
      TabIndex        =   6
      Top             =   4560
      Width           =   2000
   End
   Begin VB.ListBox lstBrand 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   4560
      Width           =   2000
   End
   Begin VB.Frame Frame1 
      Caption         =   "Content"
      Height          =   3495
      Index           =   2
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   14175
      Begin VB.TextBox txtAltOptions 
         Height          =   2775
         Left            =   10680
         MultiLine       =   -1  'True
         TabIndex        =   25
         Top             =   600
         Width           =   3318
      End
      Begin VB.TextBox txtCheque 
         Height          =   2775
         Left            =   7200
         MultiLine       =   -1  'True
         TabIndex        =   24
         Top             =   600
         Width           =   3318
      End
      Begin VB.TextBox txtPhoneCC 
         Height          =   2775
         Left            =   3720
         MultiLine       =   -1  'True
         TabIndex        =   23
         Top             =   600
         Width           =   3318
      End
      Begin VB.TextBox txtEFT 
         Height          =   2775
         Left            =   240
         MultiLine       =   -1  'True
         TabIndex        =   22
         Top             =   600
         Width           =   3318
      End
      Begin VB.Label Label13 
         Caption         =   "Alt Options:"
         Height          =   255
         Left            =   10680
         TabIndex        =   21
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Cheque:"
         Height          =   255
         Left            =   7200
         TabIndex        =   20
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Phone Credit Card:"
         Height          =   255
         Left            =   3720
         TabIndex        =   19
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "EFT:"
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   435
      Left            =   13320
      TabIndex        =   2
      Top             =   240
      Width           =   900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   435
      Left            =   11400
      TabIndex        =   1
      Top             =   240
      Width           =   900
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   435
      Left            =   12360
      TabIndex        =   0
      Top             =   240
      Width           =   900
   End
   Begin VB.Label lblNewConfigName 
      Caption         =   "Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   26
      Top             =   240
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Currency Code"
      Height          =   375
      Left            =   12360
      TabIndex        =   17
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Department"
      Height          =   255
      Index           =   1
      Left            =   10320
      TabIndex        =   15
      Top             =   4320
      Width           =   975
   End
   Begin VB.Label Label9 
      Caption         =   "Office"
      Height          =   255
      Left            =   8280
      TabIndex        =   13
      Top             =   4320
      Width           =   1815
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Market"
      Height          =   255
      Index           =   0
      Left            =   6240
      TabIndex        =   11
      Top             =   4320
      Width           =   1935
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Type"
      Height          =   255
      Index           =   2
      Left            =   4200
      TabIndex        =   9
      Top             =   4320
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "Tour Classification"
      Height          =   255
      Left            =   2160
      TabIndex        =   7
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Label Label8 
      Caption         =   "Brand"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   4320
      Width           =   1575
   End
End
Attribute VB_Name = "frmInvoicePaymentOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Kevin Thomas - 13/2/2018
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
Dim gSection_id As Integer
Dim gConfig_id  As Integer
Dim sBrands         As String
Dim sTourClass      As String
Dim sCustMarkets    As String
Dim sOffices        As String
Dim sDepartments    As String
Dim sCurrencies     As String
Dim sCustomerCode   As String
Dim bSelectionFailed    As Boolean
Dim bLoading As Boolean
Dim bNewConfig As Boolean

' Listbox tool tip code
Private Type POINTAPI
    x As Long
    Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hwnd As Long, lpPoint As POINTAPI) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lparam As Long) As Long

Private Const LB_ITEMFROMPOINT = &H1A9



Private Sub cmdCancel_Click()

    Unload Me
    
End Sub


Private Sub cmdDelete_Click()

    Dim iAnswer As Integer
      
    iAnswer = MsgBox("Are you sure you want to delete this Payment Options configuration", vbYesNo, "Delete Payment Options Configuration")
    
    If iAnswer = 6 Then
        txtSQL$ = "DELETE FROM inv_pay_option_detail where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
            MsgBox "Payment Options could not be deleted - " & Err.Description, vbCritical
        Else
            MsgBox "Payment Options deleted"
        End If
    End If
    Unload Me
    
    
End Sub

Private Sub cmdSave_Click()


Dim sConfigNameToUse As String
     
    If bNewConfig = True Then   ' New config
        txtSQL$ = "select max(config_id) as NextID from inv_config"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If vb6IsNull(RECSET(0)("NextID")) Then
                gConfig_id = 1
            Else
                gConfig_id = RECSET(0)("NextID") + 1
            End If
        End If
    End If
    sConfigNameToUse = FixQuote(txtConfigName.Text)
    
    If Trim(sConfigNameToUse) = "" Then
        MsgBox "You must enter a Config name", vbCritical
        Exit Sub
    End If
    
    bSelectionFailed = False
    
    Call GetSelectedItems
    
    On Error GoTo DuplicateError
    
    If Not bSelectionFailed Then
        gDB.BeginTrans
        ' Check if the updated config will cause duplicates
        txtSQL$ = "exec dbo.SP_INVOICE_Check_Insert_explode "
        txtSQL$ = txtSQL$ & gSection_id & ", "
        txtSQL$ = txtSQL$ & gConfig_id & ", "
        txtSQL$ = txtSQL$ & "'" & Trim(FixQuote(sConfigNameToUse)) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sBrands) & "', "
        txtSQL$ = txtSQL$ & "'0'," ' Package type
        txtSQL$ = txtSQL$ & "'0', " ' Tour market
        txtSQL$ = txtSQL$ & "'" & Trim(sTourClass) & "', " ' Tour classification
        txtSQL$ = txtSQL$ & "'" & Trim(sCustomerCode) & "', " ' Customer code
        txtSQL$ = txtSQL$ & "'" & Trim(sCustMarkets) & "', "
        txtSQL$ = txtSQL$ & "'0', " ' Agency chain code
        txtSQL$ = txtSQL$ & "'0', " ' Agency code
        txtSQL$ = txtSQL$ & "'" & Trim(sOffices) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sDepartments) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sCurrencies) & "' ,"
        txtSQL$ = txtSQL$ & "'0',0"
        If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
            'MsgBox "Update process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
            'gDB.RollbackTrans
        Else
            ' Determine if we are a new record or updating a record
            txtSQL$ = "Select config_id from inv_config where config_id = " & gConfig_id & " and section_id = " & gSection_id
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'If cboConfigName.ListIndex <> 0 Then ' existing record, not a new record
                ' Config already exists
                txtSQL$ = "Update inv_pay_option_detail set EFT_content = '" & FixQuote(txtEFT.Text) & "', PhoneCC_content = '" & FixQuote(txtPhoneCC.Text) & "',"
                txtSQL$ = txtSQL$ & "Cheque_content = '" & FixQuote(txtCheque.Text) & "', "
                txtSQL$ = txtSQL$ & "ALTOptions_content = '" & FixQuote(txtAltOptions.Text) & "', last_modified = '" & Now & "', modified_by = '" & gUSRID & "' "
                txtSQL$ = txtSQL$ & "where section_id = " & gSection_id & " and config_id = " & gConfig_id & ";"
                txtSQL$ = txtSQL$ & "update inv_config set config_name = '" & Trim(sConfigNameToUse) & "', "
                txtSQL$ = txtSQL$ & "Brand_id = '" & Trim(sBrands) & "', "
                txtSQL$ = txtSQL$ & "Tour_Classification_id = '" & Trim(sTourClass) & "', "
                txtSQL$ = txtSQL$ & "Customer_code = '" & Trim(sCustomerCode) & "', "
                txtSQL$ = txtSQL$ & "market_code = '" & Trim(sCustMarkets) & "', "
                txtSQL$ = txtSQL$ & "office_id = '" & Trim(sOffices) & "', "
                txtSQL$ = txtSQL$ & "department_id = '" & Trim(sDepartments) & "', "
                txtSQL$ = txtSQL$ & "currency_code = '" & Trim(sCurrencies) & "', "
                txtSQL$ = txtSQL$ & "last_modified = '" & Now & "', "
                txtSQL$ = txtSQL$ & "modified_by = '" & gUSRID & "', AbtaAtol = 0 "
                txtSQL$ = txtSQL$ & " where section_id = " & gSection_id & " and config_id = " & gConfig_id
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Updated", vbExclamation, "Update Payment Options Configuration"
                    'Unload Me
                Else
                    gDB.RollbackTrans
                    MsgBox "Configuration Failed Updated", vbExclamation, "Update Payment Options Configuration"
                End If
            Else
                txtSQL$ = "Insert into inv_config (section_id, config_id, config_name,brand_id,pckg_type,tour_market_id,tour_classification_id,customer_code,market_code,agency_chain_code,agency_code,office_id,department_id,currency_code,affiliate_id,last_modified,modified_by, AbtaAtol) values ("
                txtSQL$ = txtSQL$ & "5," & gConfig_id & ",'" & Trim(sConfigNameToUse) & "','" & Trim(sBrands) & "','0',"
                txtSQL$ = txtSQL$ & "'0','" & Trim(sTourClass) & "','" & Trim(sCustomerCode) & "','" & Trim(sCustMarkets) & "','0','0','"
                txtSQL$ = txtSQL$ & Trim(sOffices) & "','" & Trim(sDepartments) & "','" & Trim(sCurrencies) & "','0','" & Now & "','" & gUSRID & "',0);"
                txtSQL$ = txtSQL$ & "Insert into inv_pay_option_detail (section_id, config_id, EFT_Content, PhoneCC_content,Cheque_content,ALTOptions_content,last_modified,modified_by) values ("
                txtSQL$ = txtSQL$ & "5," & gConfig_id & ",'" & FixQuote(txtEFT.Text) & "','" & FixQuote(txtPhoneCC.Text) & "','" & FixQuote(txtCheque.Text) & "','" & FixQuote(txtAltOptions.Text) & "','" & Now & "','" & gUSRID & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Added", vbExclamation, "Add Payment Options Configuration"
                    'Unload Me
                Else
                    MsgBox "Configuration ADD Failed (" & Err.Description & ")", vbExclamation, "Add Payment Options Configuration"
                    gDB.RollbackTrans
                End If
            End If
            ' Explode the updated configuration into inv_config_explode so that all users can access the updated data
            txtSQL$ = "exec dbo.SP_INVOICE_explode "
            If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
                MsgBox "Explode process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
            Else
                bNewConfig = False
                Me.Tag = gConfig_id & "," & gSection_id
            End If
        End If
    End If
    Exit Sub
    
DuplicateError:

    MsgBox "Update process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
    gDB.RollbackTrans
    
    ' Explode the updated configuration into inv_config_explode so that all users can access the updated data
    txtSQL$ = "exec dbo.SP_INVOICE_explode "
    If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
        MsgBox "Explode process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
    Else
        bNewConfig = False
        Me.Tag = gConfig_id & "," & gSection_id
    End If
End Sub

Private Sub Form_Activate()

Dim i As Integer

    bLoading = True
    bNewConfig = True
    
    If Trim(Me.Tag) <> "" Then ' existing record, not a new record
        bNewConfig = False
        gSection_id = mId(Me.Tag, 1, InStr(1, Me.Tag, ",") - 1)
        gConfig_id = mId(Me.Tag, InStr(1, Me.Tag, ",") + 1, Len(Me.Tag) - InStr(1, Me.Tag, ","))
'        ' Get the config name
        txtSQL$ = "Select Config_name from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtConfigName = RECSET(0)("Config_name")
        End If
        'txtConfigName.enabled = False
        'lblNewConfigName.enabled = False
         ' Get the config to Load up the list boxes with the current settings
        txtSQL$ = "Select * from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'txtConfigName = RECSET(0)("Config_name")
            If RECSET(0)("Brand_id") <> "0" Then
                lstBrand.Selected(0) = False
                sArray = Split(RECSET(0)("Brand_id"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstBrand.ListCount - 1
                        If Trim(lstBrand.ItemData(x)) = Trim(sArray(i)) Then
                            lstBrand.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstBrand)
            
            If RECSET(0)("Tour_classification_id") <> "0" Then
                lstTourClass.Selected(0) = False
                sArray = Split(RECSET(0)("Tour_classification_id"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstTourClass.ListCount - 1
                        If Trim(lstTourClass.ItemData(x)) = Trim(sArray(i)) Then
                            lstTourClass.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstTourClass)
            
            If RECSET(0)("customer_code") <> "0" Then
                lstCustomerCode.Selected(0) = False
                sArray = Split(RECSET(0)("customer_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstCustomerCode.ListCount - 1
                        If Trim(lstCustomerCode.ItemData(x)) = Trim(sArray(i)) Then
                            lstCustomerCode.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstCustomerCode)
            
            If RECSET(0)("market_code") <> "0" Then
                lstCustMarket.Selected(0) = False
                sArray = Split(RECSET(0)("market_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstCustMarket.ListCount - 1
                        If Trim(lstCustMarket.ItemData(x)) = Trim(sArray(i)) Then
                            lstCustMarket.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstCustMarket)
            
            If RECSET(0)("office_id") <> "0" Then
                lstOffice.Selected(0) = False
                sArray = Split(RECSET(0)("office_id"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstOffice.ListCount - 1
                        If Trim(lstOffice.ItemData(x)) = Trim(sArray(i)) Then
                            lstOffice.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstOffice)
            
            If RECSET(0)("department_id") <> "0" Then
                lstDepartment.Selected(0) = False
                sArray = Split(RECSET(0)("department_id"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstDepartment.ListCount - 1
                        If Trim(lstDepartment.ItemData(x)) = Trim(sArray(i)) Then
                            lstDepartment.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstDepartment)
            
            If RECSET(0)("currency_code") <> "0" Then
                lstCurrency.Selected(0) = False
                sArray = Split(RECSET(0)("currency_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstCurrency.ListCount - 1
                        lstCurrency.ListIndex = x
                        If Trim(lstCurrency.Text) = Trim(sArray(i)) Then
                            lstCurrency.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
        End If
        ' Load up the detailed information
        txtSQL$ = "Select * from inv_pay_option_detail where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtEFT.Text = RECSET(0)("EFT_Content")
            txtPhoneCC.Text = RECSET(0)("PhoneCC_Content")
            txtCheque.Text = RECSET(0)("Cheque_Content")
            txtAltOptions = RECSET(0)("AltOptions_Content")
        End If
        
        'txtConfigName_LostFocus
        cmdSave.enabled = True
        cmdDelete.enabled = True
    Else
        gSection_id = 5
        cmdDelete.enabled = False
        bNewConfig = True
    End If

    bLoading = False
End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    
    
    ' Load up the list boxes
     
    txtSQL$ = "select id, description from lookup where (id not in (0,13) and programmer_comments = '') and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)
    lstBrand.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(lstTourClass, txtSQL$, 0, vALL)
    lstTourClass.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER' order by description"
    Call LoadBox_wText(lstCustomerCode, txtSQL$, 0, vALL)
    lstCustomerCode.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(lstCustMarket, txtSQL$, 0, vALL)
    lstCustMarket.Selected(0) = True
    
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True
    
    txtSQL$ = "select d.department_id, o.office_name + ' - ' + d.department from department d join office o on d.office_id = o.office_id order by o.office_name, d.department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
    lstDepartment.Selected(0) = True
    
    txtSQL$ = "select distinct 0,currency_code from curr order by currency_code"
    Call LoadBox_wText(lstCurrency, txtSQL$, 0, vALL)
    lstCurrency.Selected(0) = True
    
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    frmInvoiceConfiguration.cmdApplyFilter_Click
    
End Sub

Private Sub lstBrand_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstBrand.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstBrand.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstBrand.ToolTipText = lstBrand.List(iIndex)
    End If
End Sub

Private Sub lstCurrency_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstCurrency.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstCurrency.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstCurrency.ToolTipText = lstCurrency.List(iIndex)
    End If
End Sub

Private Sub lstCustMarket_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstCustMarket.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstCustMarket.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstCustMarket.ToolTipText = lstCustMarket.List(iIndex)
    End If
End Sub

Private Sub lstCustomerCode_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstCustomerCode.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstCustomerCode.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstCustomerCode.ToolTipText = lstCustomerCode.List(iIndex)
    End If
End Sub

Private Sub lstDepartment_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstDepartment.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstDepartment.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstDepartment.ToolTipText = lstDepartment.List(iIndex)
    End If
End Sub

Private Sub lstOffice_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstOffice.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstOffice.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstOffice.ToolTipText = lstOffice.List(iIndex)
    End If
End Sub

Private Sub lstTourClass_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstTourClass.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstTourClass.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex 'And &H200
        'set the Lists ToolTipText
        lstTourClass.ToolTipText = lstTourClass.List(iIndex)
    End If
End Sub

Private Sub txtConfigName_LostFocus()

    If bNewConfig = True Then
        ' Check if the config name already exists
        If Trim(UCase(txtConfigName)) <> "" Then
            txtSQL$ = "select config_name, config_id from inv_config where config_name = '" & FixQuote(Trim(UCase(txtConfigName.Text))) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                ' It does already exist, change mode to Update instead of new
                bNewConfig = False
                gConfig_id = RECSET(0)("Config_ID")
            End If
        End If
    End If
    
End Sub
Private Sub lstDepartment_Click()

    'Select/Deselect appropriate Departments within the list
    If lstDepartment.ListIndex = 0 Then
        If lstDepartment.Selected(0) = True Then
            For i = 1 To lstDepartment.ListCount - 1
                lstDepartment.Selected(i) = False
            Next i
            lstDepartment.ListIndex = 0
        End If
    Else
        If lstDepartment.Selected(lstDepartment.ListIndex) = True Then lstDepartment.Selected(0) = False
    End If
    
    Call CheckDependencies(lstDepartment)
End Sub
Private Sub lstDepartment_LostFocus()

    sDepartments = "0,"
    If Not lstDepartment.Selected(0) Then
        sDepartments = ""
        For i = 1 To lstDepartment.ListCount - 1
            If lstDepartment.Selected(i) = True Then sDepartments = sDepartments & lstDepartment.ItemData(i) & ","
        Next i
    End If
    If Len(sDepartments) = 0 Then
        MsgBox "You must select at least ONE or ALL Departments", vbCritical, "Departments"
        bSelectionFailed = True
    End If
    If Len(sDepartments) > 1 Then sDepartments = mId(sDepartments, 1, Len(sDepartments) - 1)
    
End Sub

Private Sub lstOffice_Click()

    'Select/Deselect appropriate Offices within the list
    If lstOffice.ListIndex = 0 Then
        If lstOffice.Selected(0) = True Then
            For i = 1 To lstOffice.ListCount - 1
                lstOffice.Selected(i) = False
            Next i
            lstOffice.ListIndex = 0
        End If
    Else
        If lstOffice.Selected(lstOffice.ListIndex) = True Then lstOffice.Selected(0) = False
    End If
    
    Call CheckDependencies(lstOffice)
End Sub
Private Sub lstOffice_LostFocus()

    sOffices = "0,"
    If Not lstOffice.Selected(0) Then
        sOffices = ""
        For i = 1 To lstOffice.ListCount - 1
            If lstOffice.Selected(i) = True Then sOffices = sOffices & lstOffice.ItemData(i) & ","
        Next i
    End If
    If Len(sOffices) = 0 Then
        MsgBox "You must select at least ONE or ALL Offices", vbCritical, "Offices"
        bSelectionFailed = True
    End If
    If Len(sOffices) > 1 Then sOffices = mId(sOffices, 1, Len(sOffices) - 1)

End Sub

Private Sub lstCustMarket_Click()
    
    'Select/Deselect appropriate Customer Markets within the list
    If lstCustMarket.ListIndex = 0 Then
        If lstCustMarket.Selected(0) = True Then
            For i = 1 To lstCustMarket.ListCount - 1
                lstCustMarket.Selected(i) = False
            Next i
            lstCustMarket.ListIndex = 0
        End If
    Else
        If lstCustMarket.Selected(lstCustMarket.ListIndex) = True Then lstCustMarket.Selected(0) = False
    End If
    
    Call CheckDependencies(lstCustMarket)
End Sub
Private Sub lstCustMarket_LostFocus()

    sCustMarkets = "0,"
    If Not lstCustMarket.Selected(0) Then
    sCustMarkets = ""
        For i = 1 To lstCustMarket.ListCount - 1
            If lstCustMarket.Selected(i) = True Then sCustMarkets = sCustMarkets & lstCustMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sCustMarkets) = 0 Then
        MsgBox "You must select at least ONE or ALL Customer Markets", vbCritical, "Customer Markets"
        bSelectionFailed = True
    End If
    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)

End Sub

Private Sub lstTourClass_Click()
    
    'Select/Deselect appropriate Tour Classifications Types within the list
    If lstTourClass.ListIndex = 0 Then
        If lstTourClass.Selected(0) = True Then
            For i = 1 To lstTourClass.ListCount - 1
                lstTourClass.Selected(i) = False
            Next i
            lstTourClass.ListIndex = 0
        End If
    Else
        If lstTourClass.Selected(lstTourClass.ListIndex) = True Then lstTourClass.Selected(0) = False
    End If
    
    Call CheckDependencies(lstTourClass)
End Sub
Private Sub lstTourClass_LostFocus()

    sTourClass = "0,"
    If Not lstTourClass.Selected(0) Then
    sTourClass = ""
        For i = 1 To lstTourClass.ListCount - 1
            If lstTourClass.Selected(i) = True Then sTourClass = sTourClass & lstTourClass.ItemData(i) & ","
        Next i
    End If
    If Len(sTourClass) = 0 Then
        MsgBox "You must select at least ONE or ALL Tour Classifications", vbCritical, "Tour Classifications"
        bSelectionFailed = True
    End If
    If Len(sTourClass) > 1 Then sTourClass = mId(sTourClass, 1, Len(sTourClass) - 1)

End Sub

Private Sub lstBrand_Click()
    
    'Select/Deselect appropriate Brands within the list
    If lstBrand.ListIndex = 0 Then
        If lstBrand.Selected(0) = True Then
            For i = 1 To lstBrand.ListCount - 1
                lstBrand.Selected(i) = False
            Next i
        lstBrand.ListIndex = 0
        End If
    Else
        If lstBrand.Selected(lstBrand.ListIndex) = True Then lstBrand.Selected(0) = False
    End If
     
    Call CheckDependencies(lstBrand)
End Sub
Private Sub lstBrand_LostFocus()

    sBrands = "0,"
    If Not lstBrand.Selected(0) Then
        sBrands = ""
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then sBrands = sBrands & lstBrand.ItemData(i) & ","
        Next i
    End If
    If Len(sBrands) = 0 Then
        MsgBox "You must select at least ONE or ALL Brands", vbCritical, "Brands"
        bSelectionFailed = True
    End If
    If Len(sBrands) > 1 Then sBrands = mId(sBrands, 1, Len(sBrands) - 1)

End Sub

Private Sub lstCurrency_Click()

    'Select/Deselect appropriate Currencies within the list
    If lstCurrency.ListIndex = 0 Then
        If lstCurrency.Selected(0) = True Then
            For i = 1 To lstCurrency.ListCount - 1
                lstCurrency.Selected(i) = False
            Next i
            lstCurrency.ListIndex = 0
        End If
    Else
        If lstCurrency.Selected(lstCurrency.ListIndex) = True Then lstCurrency.Selected(0) = False
    End If
End Sub
Private Sub lstCurrency_LostFocus()


    sCurrencies = "0,"
    If Not lstCurrency.Selected(0) Then
        sCurrencies = ""
        For i = 1 To lstCurrency.ListCount - 1
            If lstCurrency.Selected(i) = True Then
                lstCurrency.ListIndex = i
                sCurrencies = sCurrencies & lstCurrency.Text & ","
            End If
        Next i
    End If
    If Len(sCurrencies) = 0 Then
        MsgBox "You must select at least ONE or ALL Currencies", vbCritical, "Currencies"
        bSelectionFailed = True
    End If
    If Len(sCurrencies) > 1 Then sCurrencies = mId(sCurrencies, 1, Len(sCurrencies) - 1)

End Sub

Private Sub lstCustomerCode_Click()
    
'    'Select/Deselect appropriate Customer Markets within the list
    If lstCustomerCode.ListIndex = 0 Then
        If lstCustomerCode.Selected(0) = True Then
            For i = 1 To lstCustomerCode.ListCount - 1
                lstCustomerCode.Selected(i) = False
            Next i
            lstCustomerCode.ListIndex = 0
        End If
    Else
        If lstCustomerCode.Selected(lstCustomerCode.ListIndex) = True Then lstCustomerCode.Selected(0) = False
    End If
    
    Call CheckDependencies(lstCustomerCode)
    
End Sub
Private Sub lstCustomerCode_LostFocus()

    sCustomerCode = "0,"
    If Not lstCustomerCode.Selected(0) Then
        sCustomerCode = ""
        For i = 1 To lstCustomerCode.ListCount - 1
            If lstCustomerCode.Selected(i) = True Then sCustomerCode = sCustomerCode & lstCustomerCode.ItemData(i) & ","
        Next i
    End If
    If Len(sCustomerCode) = 0 Then
        MsgBox "You must select at least ONE or ALL Customer Types", vbCritical, "Offices"
        bSelectionFailed = True
    End If
    If Len(sCustomerCode) > 1 Then sCustomerCode = mId(sCustomerCode, 1, Len(sCustomerCode) - 1)
    
    'Call SelectListItems(lstCustomerCode, sCustomerCode)
    
End Sub

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox
    
    If Not bLoading Then
        Select Case lstParent.Name
        
'        Case "lstBrand":
'            Set lstDependant = lstTourMarket
'            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                " ORDER BY TourMarket"
                
        Case "lstCustomerCode":
            Set lstDependant = lstCustMarket
            txtSQL$ = "SELECT DISTINCT market_code, CustomerMarket FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND market_code <> 0" & _
                BuildDependencyQuery(lstCustomerCode, "customer_code") & _
                " ORDER BY CustomerMarket"
                
'        Case "lstTourMarket":
'            Set lstDependant = lstPackageType
'            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
'                " ORDER BY PackageType"

        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"

        End Select
        
        If Not lstDependant Is Nothing Then
            Call LoadBox_wText(lstDependant, txtSQL$, 0, vALL)
            lstDependant.Selected(0) = True
            lstDependant.Refresh
            Call CheckDependencies(lstDependant)
        End If
    End If
End Sub


Private Function BuildDependencyQuery(lstParent As ListBox, strFieldName As String) As String
Dim strValues As String

    BuildDependencyQuery = ""
    strValues = GetListItems(lstParent)
    If Len(strValues) = 0 Then
        BuildDependencyQuery = " AND " & strFieldName & " IN ('')"
    ElseIf strValues <> "0" Then
        BuildDependencyQuery = " AND " & strFieldName & " IN (" & strValues & ")"
    End If
End Function

Private Sub SelectListItems(lstValues As ListBox, strItems As String)

    Dim i As Integer, j As Integer
    Dim aryItems() As String
    If Len(strItems) > 0 And lstValues.ListCount > 0 Then
        If strItems = "0" Then
            lstValues.Selected(0) = True
        Else
            Loading = True
            lstValues.Selected(0) = False
            aryItems = Split(strItems, ",")
            For i = 1 To lstValues.ListCount - 1
                lstValues.Selected(i) = False
                For j = 0 To UBound(aryItems)
                    If lstValues.ItemData(i) = Val(aryItems(j)) Then
                        lstValues.Selected(i) = True
                        Exit For
                    End If
                Next j
            Next i
            Loading = False
        End If
    End If
    Call CheckDependencies(lstValues)
    
End Sub
Private Function GetListItems(lstValues As ListBox) As String
    '*********************************************************
    'Author:    Paul Heasley 17.08.2006
    'Purpose:   Converts the selected values ItemData property
    '           in a ListBox into a comma delimited string.
    '           Assumes that the first value(0) in the ListBox
    '           is an 'ALL' value
    'Inputs:    lstValues: The ListBox control
    'Returns:   Comma delimited string of ListBox values.
    '*********************************************************
    Dim strReturn As String
    Dim i As Integer

    strReturn = ""
    If lstValues.ListCount > 0 Then
        If lstValues.Selected(0) Then
            strReturn = "0"
        Else
            For i = 1 To lstValues.ListCount - 1
                If lstValues.Selected(i) Then
                    strReturn = strReturn & lstValues.ItemData(i) & ","
                End If
            Next i
            If Len(strReturn) > 0 Then
                strReturn = Left(strReturn, Len(strReturn) - 1)
            Else
                strReturn = "0"
            End If
        End If
    End If
    
    GetListItems = strReturn
End Function

Private Sub GetSelectedItems()

    sCustMarkets = "0,"
    If Not lstCustMarket.Selected(0) Then
        sCustMarkets = ""
        For i = 1 To lstCustMarket.ListCount - 1
            If lstCustMarket.Selected(i) = True Then sCustMarkets = sCustMarkets & lstCustMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)
    
    sCurrencies = "0,"
    If Not lstCurrency.Selected(0) Then
        sCurrencies = ""
        For i = 1 To lstCurrency.ListCount - 1
            If lstCurrency.Selected(i) = True Then
                lstCurrency.ListIndex = i
                sCurrencies = sCurrencies & lstCurrency.Text & ","
            End If
        Next i
    End If
    If Len(sCurrencies) > 1 Then sCurrencies = mId(sCurrencies, 1, Len(sCurrencies) - 1)
    
    sDepartments = "0,"
    If Not lstDepartment.Selected(0) Then
        sDepartments = ""
        For i = 1 To lstDepartment.ListCount - 1
            If lstDepartment.Selected(i) = True Then sDepartments = sDepartments & lstDepartment.ItemData(i) & ","
        Next i
    End If
    If Len(sDepartments) > 1 Then sDepartments = mId(sDepartments, 1, Len(sDepartments) - 1)
    
     sOffices = "0,"
    If Not lstOffice.Selected(0) Then
        sOffices = ""
        For i = 1 To lstOffice.ListCount - 1
            If lstOffice.Selected(i) = True Then sOffices = sOffices & lstOffice.ItemData(i) & ","
        Next i
    End If
    If Len(sOffices) > 1 Then sOffices = mId(sOffices, 1, Len(sOffices) - 1)
    
    sBrands = "0,"
    If Not lstBrand.Selected(0) Then
        sBrands = ""
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then sBrands = sBrands & lstBrand.ItemData(i) & ","
        Next i
    End If
    If Len(sBrands) > 1 Then sBrands = mId(sBrands, 1, Len(sBrands) - 1)
    
    sCustomerCode = "0,"
    If Not lstCustomerCode.Selected(0) Then
        sCustomerCode = ""
        For i = 1 To lstCustomerCode.ListCount - 1
            If lstCustomerCode.Selected(i) = True Then sCustomerCode = sCustomerCode & lstCustomerCode.ItemData(i) & ","
        Next i
    End If
    If Len(sCustomerCode) > 1 Then sCustomerCode = mId(sCustomerCode, 1, Len(sCustomerCode) - 1)

    sTourClass = "0,"
    If Not lstTourClass.Selected(0) Then
    sTourClass = ""
        For i = 1 To lstTourClass.ListCount - 1
            If lstTourClass.Selected(i) = True Then sTourClass = sTourClass & lstTourClass.ItemData(i) & ","
        Next i
    End If
    If Len(sTourClass) > 1 Then sTourClass = mId(sTourClass, 1, Len(sTourClass) - 1)
End Sub
