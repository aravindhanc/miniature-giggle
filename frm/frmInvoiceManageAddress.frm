VERSION 5.00
Begin VB.Form frmInvoiceManageAddress 
   Caption         =   "Address Maintenance"
   ClientHeight    =   8775
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8685
   LinkTopic       =   "Form8"
   ScaleHeight     =   8775
   ScaleWidth      =   8685
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstCurrency 
      Height          =   2085
      Left            =   5800
      Style           =   1  'Checkbox
      TabIndex        =   27
      Top             =   6600
      Width           =   2800
   End
   Begin VB.TextBox txtConfigName 
      Height          =   315
      Left            =   1440
      TabIndex        =   25
      Top             =   240
      Width           =   4095
   End
   Begin VB.TextBox txtCompanyInfo 
      Height          =   1215
      Left            =   1440
      TabIndex        =   24
      Top             =   2640
      Width           =   7095
   End
   Begin VB.ComboBox cboPhoneConfig 
      Height          =   315
      Left            =   1440
      TabIndex        =   22
      Top             =   2160
      Width           =   4095
   End
   Begin VB.ListBox lstAffiliate 
      Height          =   2085
      Left            =   2940
      Style           =   1  'Checkbox
      TabIndex        =   21
      Top             =   6600
      Width           =   2800
   End
   Begin VB.ListBox lstBrand 
      Height          =   2085
      Left            =   100
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   4200
      Width           =   2800
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   2085
      Left            =   2940
      Style           =   1  'Checkbox
      TabIndex        =   14
      Top             =   4200
      Width           =   2800
   End
   Begin VB.ListBox lstOffice 
      Height          =   2085
      Left            =   5800
      Style           =   1  'Checkbox
      TabIndex        =   13
      Top             =   4200
      Width           =   2800
   End
   Begin VB.ListBox lstDepartment 
      Height          =   2085
      Left            =   100
      Style           =   1  'Checkbox
      TabIndex        =   12
      Top             =   6600
      Width           =   2800
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   435
      Left            =   6720
      TabIndex        =   6
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   435
      Left            =   5760
      TabIndex        =   5
      Top             =   120
      Width           =   900
   End
   Begin VB.TextBox txtGstAtas 
      Height          =   285
      Left            =   1440
      TabIndex        =   4
      Top             =   1800
      Width           =   2415
   End
   Begin VB.TextBox txtAbnVat 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Top             =   1440
      Width           =   2415
   End
   Begin VB.TextBox txtWebsite 
      Height          =   285
      Left            =   1440
      TabIndex        =   2
      Top             =   1080
      Width           =   4095
   End
   Begin VB.TextBox txtEmail 
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Top             =   720
      Width           =   4095
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   435
      Left            =   7680
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
   Begin VB.Label Label6 
      Caption         =   "Currency Code"
      Height          =   375
      Left            =   5800
      TabIndex        =   28
      Top             =   6360
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   " Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   26
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "Phone:"
      Height          =   255
      Left            =   600
      TabIndex        =   23
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Affiliate"
      Height          =   255
      Index           =   0
      Left            =   2940
      TabIndex        =   20
      Top             =   6360
      Width           =   975
   End
   Begin VB.Label Label12 
      Caption         =   "Brand"
      Height          =   255
      Left            =   100
      TabIndex        =   19
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Market"
      Height          =   255
      Index           =   0
      Left            =   2940
      TabIndex        =   18
      Top             =   3960
      Width           =   1935
   End
   Begin VB.Label Label3 
      Caption         =   "Office"
      Height          =   255
      Left            =   5800
      TabIndex        =   17
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Department"
      Height          =   255
      Index           =   1
      Left            =   100
      TabIndex        =   16
      Top             =   6360
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Company Info:"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2640
      Width           =   1095
   End
   Begin VB.Label Label11 
      Caption         =   "GST / ATAS:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   10
      Top             =   1800
      Width           =   1095
   End
   Begin VB.Label Label10 
      Caption         =   "ABN / VAT:"
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label9 
      Caption         =   "Website URL:"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Label Label8 
      Caption         =   "EMail:"
      Height          =   255
      Left            =   840
      TabIndex        =   7
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "frmInvoiceManageAddress"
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
Dim gPhoneConfig    As Integer
Dim bLoading As Boolean
Dim sBrands         As String
Dim sCustMarkets    As String
Dim sOffices        As String
Dim sDepartments    As String
Dim sCurrencies     As String
Dim bSelectionFailed    As Boolean
Dim sAffiliates     As String
Dim bNewConfig      As Boolean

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

Private Sub cmdPhoneAdd_Click()

    frmInvoiceManageAddressPhone.Show 1
    
End Sub

Private Sub cmdPhoneModify_Click()

    'frmModifyPhone.Show 1
    
End Sub

Private Sub cmdPhoneDelete_Click()

    Dim iAnswer As Integer
    
    
    iAnswer = MsgBox("Are you sure you want to delete this phone number?", vbYesNo, "Delete Phone Number")
    
End Sub

Private Sub cmdDelete_Click()

    Dim iAnswer As Integer
      
    iAnswer = MsgBox("Are you sure you want to delete this Address configuration", vbYesNo, "Delete Address Configuration")
    
    If iAnswer = 6 Then
        txtSQL$ = "DELETE FROM inv_address_detail where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        ' Unlink are phone number attached to this address
        txtSQL$ = txtSQL$ & "Update inv_phone_detail set add_config_id = 0 where add_config_id = " & gConfig_id
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
            MsgBox "Address Configuration could not be deleted - " & Err.Description, vbCritical
        Else
            MsgBox "Address Configuration deleted"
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
    

    Call GetSelectedItems
    
    bSelectionFailed = False

    
    If Not bSelectionFailed Then
        gDB.BeginTrans
        ' Check if the updated config will cause duplicates
        txtSQL$ = "exec dbo.SP_INVOICE_Check_Insert_explode "
        txtSQL$ = txtSQL$ & gSection_id & ", "
        txtSQL$ = txtSQL$ & gConfig_id & ", "
        txtSQL$ = txtSQL$ & "'" & Trim(sConfigNameToUse) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sBrands) & "', "
        txtSQL$ = txtSQL$ & "'0'," ' Package type
        txtSQL$ = txtSQL$ & "'0', " ' Tour market
        txtSQL$ = txtSQL$ & "'0', " ' Tour classification
        txtSQL$ = txtSQL$ & "'0', " ' Customer code
        txtSQL$ = txtSQL$ & "'" & Trim(sCustMarkets) & "', "
        txtSQL$ = txtSQL$ & "'0', " ' Agency chain code
        txtSQL$ = txtSQL$ & "'0', " ' Agency code
        txtSQL$ = txtSQL$ & "'" & Trim(sOffices) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sDepartments) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sCurrencies) & "' ,"
        txtSQL$ = txtSQL$ & "'" & Trim(sAffiliates) & "',0"
        If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
            MsgBox "Update process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
            gDB.RollbackTrans
        Else
            ' Determine if we are a new record or updating a record
            txtSQL$ = "Select config_id from inv_config where config_id = " & gConfig_id & " and section_id = " & gSection_id
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'If cboConfigName.ListIndex <> 0 Then ' existing record, not a new record
                ' Config already exists
                txtSQL$ = "Update inv_address_detail set " 'set post_address_1 = '" & Trim(txtAddress1.Text) & "', post_address_2 = '" & Trim(txtAddress2.Text) & "', post_address_3 = '" & Trim(txtAddress3.Text) & "',"
                txtSQL$ = txtSQL$ & "e_mail = '" & FixQuote(Trim(txtEmail)) & "', website_URL = '" & FixQuote(Trim(txtWebsite.Text)) & "'," & "ABN_VAT = '" & FixQuote(Trim(txtAbnVat.Text)) & "',"
                txtSQL$ = txtSQL$ & "GST_ATAS = '" & FixQuote(Trim(txtGstAtas.Text)) & "'," & "Company_Info = '" & FixQuote(Trim(txtCompanyInfo.Text)) & "',"
                txtSQL$ = txtSQL$ & "Last_Modified = '" & Now & "'," & "modified_by = '" & gUSRID & "' "
                txtSQL$ = txtSQL$ & " where section_id = " & gSection_id & " and config_id = " & gConfig_id & ";"
                txtSQL$ = txtSQL$ & "update inv_config set config_name = '" & Trim(sConfigNameToUse) & "', "
                txtSQL$ = txtSQL$ & "Brand_id = '" & Trim(sBrands) & "', "
                txtSQL$ = txtSQL$ & "market_code = '" & Trim(sCustMarkets) & "', "
                txtSQL$ = txtSQL$ & "office_id = '" & Trim(sOffices) & "', "
                txtSQL$ = txtSQL$ & "department_id = '" & Trim(sDepartments) & "', "
                txtSQL$ = txtSQL$ & "currency_code = '" & Trim(sCurrencies) & "', "
                txtSQL$ = txtSQL$ & "last_modified = '" & Now & "', "
                txtSQL$ = txtSQL$ & "modified_by = '" & gUSRID & "', "
                txtSQL$ = txtSQL$ & "affiliate_id = '" & Trim(sAffiliates) & "' where section_id = " & gSection_id & " and config_id = " & gConfig_id

                ' Do we have a phone number to attach
                ' Clear out any existing and then write the new number, could be the same number
                If gPhoneConfig > 0 Then
                    ' Clear the phone number
                    txtSQL$ = txtSQL$ & "; update inv_phone_detail set add_section_id = 2, add_config_id = 0"
                    txtSQL$ = txtSQL$ & " where section_id = 3 and config_id = " & gPhoneConfig
                End If
                If cboPhoneConfig.ListIndex > 0 Then
                    txtSQL$ = txtSQL$ & "; update inv_phone_detail set add_section_id = 2, add_config_id = " & gConfig_id
                    txtSQL$ = txtSQL$ & " where section_id = 3 and config_id = " & cboPhoneConfig.ItemData(cboPhoneConfig.ListIndex)
                End If
                
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Updated", vbExclamation, "Update Address Configuration"
                    Unload Me
                Else
                    gDB.RollbackTrans
                    MsgBox "Configuration Failed Updated", vbExclamation, "Update Address Configuration"
                End If
            Else
                ' New config
                txtSQL$ = "Insert into inv_config (section_id, config_id, config_name,brand_id,pckg_type,tour_market_id,tour_classification_id,customer_code,market_code,agency_chain_code,agency_code,office_id,department_id,currency_code,affiliate_id,last_modified,modified_by,AbtaAtol) values ("
                txtSQL$ = txtSQL$ & "2," & gConfig_id & ",'" & Trim(sConfigNameToUse) & "','" & Trim(sBrands) & "','0',"
                txtSQL$ = txtSQL$ & "'0','0','0','" & Trim(sCustMarkets) & "','0','0','"
                txtSQL$ = txtSQL$ & Trim(sOffices) & "','" & Trim(sDepartments) & "','" & Trim(sCurrencies) & "','" & Trim(sAffiliates) & "','" & Now & "','" & gUSRID & "',0);"
                txtSQL$ = txtSQL$ & "Insert into inv_address_detail (section_id, config_id,e_mail,website_URL,ABN_VAT,GST_ATAS,company_info,last_modified,modified_by) values ("
                txtSQL$ = txtSQL$ & "2," & gConfig_id & ",'" & FixQuote(Trim(txtEmail)) & "','"
                txtSQL$ = txtSQL$ & FixQuote(Trim(txtWebsite.Text)) & "','" & FixQuote(Trim(txtAbnVat.Text)) & "', '" & FixQuote(Trim(txtGstAtas.Text)) & "','"
                txtSQL$ = txtSQL$ & FixQuote(Trim(txtCompanyInfo.Text)) & "','" & Now & "','" & gUSRID & "')"
                ' Do we have a phone number to attach
                If cboPhoneConfig.ListIndex > -1 Then
                    txtSQL$ = txtSQL$ & "; update inv_phone_detail set add_section_id = " & gSection_id & ", add_config_id = " & gConfig_id
                    txtSQL$ = txtSQL$ & " where section_id = 3 and config_id = " & cboPhoneConfig.ItemData(cboPhoneConfig.ListIndex)
                End If
        
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Added", vbExclamation, "Add Address Configuration"
                    'Unload Me
                Else
                    MsgBox "Configuration ADD Failed (" & Err.Description & ")", vbExclamation, "Add Address Configuration"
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
        ' Get the address details
        txtSQL$ = "Select * from inv_address_detail where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("e_mail") <> vbNull Then
                txtEmail.Text = RECSET(0)("e_mail")
            Else
                txtEmail.Text = " "
            End If
            If RECSET(0)("website_URL") <> vbNull Then
                txtWebsite.Text = RECSET(0)("website_URL")
            Else
                txtWebsite.Text = " "
            End If
            If RECSET(0)("ABN_VAT") <> vbNull Then
                txtAbnVat.Text = RECSET(0)("ABN_VAT")
            Else
                txtAbnVat.Text = " "
            End If
    
            If RECSET(0)("GST_ATAS") <> vbNull Then
                txtGstAtas.Text = RECSET(0)("GST_ATAS")
            Else
                txtGstAtas.Text = " "
            End If
        
            If RECSET(0)("Company_info") <> vbNull Then
                txtCompanyInfo.Text = RECSET(0)("Company_info")
            Else
                txtCompanyInfo.Text = " "
            End If
            
            ' Set the combo to the selected phone number
            txtSQL$ = "select config_id as Phone_config_id from inv_phone_detail where section_id = 3 and add_config_id = " & gConfig_id
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                bFound = False
                For i = 0 To cboPhoneConfig.ListCount - 1
                    cboPhoneConfig.ListIndex = i
                    If cboPhoneConfig.ItemData(i) = RECSET(0)("Phone_config_id") Then
                        gPhoneConfig = RECSET(0)("Phone_config_id")
                        bFound = True
                        Exit For
                    End If
                Next i
            End If
            If bFound = False Then
                cboPhoneConfig.ListIndex = -1
                gPhoneConfig = 0
            End If
             ' Load up the list boxes with the current settings
            txtSQL$ = "Select * from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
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
                
                If RECSET(0)("affiliate_id") <> "0" Then
                    lstAffiliate.Selected(0) = False
                    For x = 1 To lstAffiliate.ListCount - 1
                        If Trim(lstAffiliate.ItemData(x)) = Trim(RECSET(0)("affiliate_id")) Then
                            lstAffiliate.Selected(x) = True
                            Exit For
                        End If
                    Next x
                End If
            End If
            cmdSave.enabled = True
            cmdDelete.enabled = True
        End If
    Else
        gSection_id = 2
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
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(lstCustMarket, txtSQL$, 0, vALL)
    lstCustMarket.Selected(0) = True
    
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True
    
    txtSQL$ = "select d.department_id, o.office_name + ' - ' + d.department from department d join office o on d.office_id = o.office_id order by o.office_name, d.department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
    lstDepartment.Selected(0) = True
    
    txtSQL$ = "select affiliateid, affiliatename from affiliate where status = 1 order by affiliatename"
    Call LoadBox_wText(lstAffiliate, txtSQL$, 0, "[None]")
    lstAffiliate.Selected(0) = True
    
    txtSQL$ = "select distinct 0,currency_code from curr order by currency_code"
    Call LoadBox_wText(lstCurrency, txtSQL$, 0, vALL)
    lstCurrency.Selected(0) = True
    
    ' Load up all the config phone numbers
    txtSQL$ = "select ipd.config_id, ic.config_name, ipd.phone_number from inv_phone_detail ipd join inv_config ic on ipd.config_id = ic.config_id and ic.section_id = 3  order by ic.config_name"
    'txtSQL$ = "select ipd.config_id,  ipd.phone_number from inv_phone_detail ipd order by ipd.phone_number"
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        cboPhoneConfig.AddItem " "
        cboPhoneConfig.ItemData(cboPhoneConfig.NewIndex) = 0
        RECSET(0).MoveFirst
        Do Until RECSET(0).EOF
            cboPhoneConfig.AddItem Trim(RECSET(0)("config_name")) & " - " & Trim(RECSET(0)("phone_number"))
            cboPhoneConfig.ItemData(cboPhoneConfig.NewIndex) = CInt(RECSET(0)("config_id"))
            RECSET(0).MoveNext
        Loop
    End If
End Sub


Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    frmInvoiceConfiguration.cmdApplyFilter_Click
    
End Sub

Private Sub lstAffiliate_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstAffiliate.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstAffiliate.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstAffiliate.ToolTipText = lstAffiliate.List(iIndex)
    End If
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
    MsgBox "You must select at least ONE or ALL Customer Codes", vbCritical, "Customer Codes"
        bSelectionFailed = True
    End If
    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)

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
Private Sub lstAffiliate_Click()

    'Select/Deselect appropriate Affiliates within the list
    If lstAffiliate.ListIndex = 0 Then
        If lstAffiliate.Selected(0) = True Then
            For i = 1 To lstAffiliate.ListCount - 1
                lstAffiliate.Selected(i) = False
            Next i
            lstAffiliate.ListIndex = 0
        End If
    Else
        If lstAffiliate.Selected(lstAffiliate.ListIndex) = True Then lstAffiliate.Selected(0) = False
    End If
End Sub
Private Sub lstAffiliate_LostFocus()

    Dim iAnswer As Integer

    sAffiliates = "0,"
    If Not lstAffiliate.Selected(0) Then
        sAffiliates = ""
        For i = 1 To lstAffiliate.ListCount - 1
            If lstAffiliate.Selected(i) = True Then sAffiliates = sAffiliates & lstAffiliate.ItemData(i) & ","
        Next i
    End If
    If Len(sAffiliates) > 1 Then sAffiliates = mId(sAffiliates, 1, Len(sAffiliates) - 1)
    If InStr(1, sAffiliates, ",") > 0 Then
        iAnswer = MsgBox("Only one or No Affiliates can be selected", vbCritical, "Affiliates")
        bSelectionFailed = True
    End If
    
End Sub

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox
    
    If Not Loading Then
        Select Case lstParent.Name
        
'        Case "lstBrand":
'            Set lstDependant = lstTourMarket
'            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                " ORDER BY TourMarket"

'        Case "lstCustMarket":
'            Set lstDependant = lstAgencyChain
'            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
'                BuildDependencyQuery(lstCustMarket, "market_code") & _
'                " ORDER BY RetailChain"
                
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
    
    'Call SelectListItems(lstCurrency, sCurrencies)
    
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
    
    sAffiliates = "0,"
    If Not lstAffiliate.Selected(0) Then
        sAffiliates = ""
        For i = 1 To lstAffiliate.ListCount - 1
            If lstAffiliate.Selected(i) = True Then sAffiliates = sAffiliates & lstAffiliate.ItemData(i) & ","
        Next i
    End If
    If Len(sAffiliates) > 1 Then sAffiliates = mId(sAffiliates, 1, Len(sAffiliates) - 1)
    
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
End Sub

