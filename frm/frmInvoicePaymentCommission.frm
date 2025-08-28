VERSION 5.00
Begin VB.Form frmInvoicePaymentCommission 
   Caption         =   "Payment Commission Maintenance"
   ClientHeight    =   6690
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11550
   LinkTopic       =   "Form8"
   ScaleHeight     =   6690
   ScaleWidth      =   11550
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtConfigName 
      Height          =   285
      Left            =   1320
      TabIndex        =   12
      Top             =   240
      Width           =   4815
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   2085
      Left            =   2160
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   4440
      Width           =   2000
   End
   Begin VB.ListBox lstCustType 
      Height          =   2085
      Left            =   4200
      Style           =   1  'Checkbox
      TabIndex        =   6
      Top             =   4440
      Width           =   2000
   End
   Begin VB.ListBox lstOffice 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   4440
      Width           =   2000
   End
   Begin VB.Frame Frame1 
      Caption         =   "Content"
      Height          =   3495
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   11295
      Begin VB.TextBox txtContent 
         Height          =   3135
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   10
         Top             =   240
         Width           =   11055
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   10440
      TabIndex        =   2
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   8520
      TabIndex        =   1
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   495
      Left            =   9480
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
   Begin VB.Label lblNewConfigName 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   240
      Width           =   975
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Market"
      Height          =   255
      Index           =   0
      Left            =   2160
      TabIndex        =   9
      Top             =   4200
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "Customer Type"
      Height          =   255
      Left            =   4200
      TabIndex        =   7
      Top             =   4200
      Width           =   1335
   End
   Begin VB.Label Label8 
      Caption         =   "Office"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   4200
      Width           =   1575
   End
End
Attribute VB_Name = "frmInvoicePaymentCommission"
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
Dim iNextConfigID   As Integer
Dim bLoading As Boolean
Dim sBrands         As String
Dim sTourClass      As String
Dim sCustMarkets    As String
Dim sOffices        As String
Dim sDepartments    As String
Dim sCurrencies     As String
Dim sCustomerCode   As String
Dim bNewConfig      As Boolean

' Listbox tool tip code
Private Type POINTAPI
    x As Long
    Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long

Private Const LB_ITEMFROMPOINT = &H1A9

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdDelete_Click()

    Dim iAnswer As Integer
      
    iAnswer = MsgBox("Are you sure you want to delete this Payment Commission configuration", vbYesNo, "Payment Commission Configuration")
    
    If iAnswer = 6 Then
        txtSQL$ = "DELETE FROM inv_pay_comm_detail where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
            MsgBox "Payment Commission could not be deleted - " & Err.Description, vbCritical
        Else
            MsgBox "Payment Commission deleted"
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
    
    lstCustType_LostFocus
    lstCustMarket_LostFocus
    lstoffice_LostFocus
 
    gDB.BeginTrans
    ' Check if the updated config will cause duplicates
    txtSQL$ = "exec dbo.SP_INVOICE_Check_Insert_explode "
    txtSQL$ = txtSQL$ & gSection_id & ", "
    txtSQL$ = txtSQL$ & gConfig_id & ", "
    txtSQL$ = txtSQL$ & "'" & Trim(sConfigNameToUse) & "', "
    txtSQL$ = txtSQL$ & "'0', "
    txtSQL$ = txtSQL$ & "'0'," ' Package type
    txtSQL$ = txtSQL$ & "'0', " ' Tour market
    txtSQL$ = txtSQL$ & "'0', " ' Tour classification
    txtSQL$ = txtSQL$ & "'" & Trim(sCustomerCode) & "', " ' Customer code
    txtSQL$ = txtSQL$ & "'" & Trim(sCustMarkets) & "', "
    txtSQL$ = txtSQL$ & "'0', " ' Agency chain code
    txtSQL$ = txtSQL$ & "'0', " ' Agency code
    txtSQL$ = txtSQL$ & "'" & Trim(sOffices) & "', " ' Office
    txtSQL$ = txtSQL$ & "'0', "
    txtSQL$ = txtSQL$ & "'0', "
    txtSQL$ = txtSQL$ & "'0'"
    If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
        MsgBox "Update process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
        gDB.RollbackTrans
    Else
        ' Determine if we are a new record or updating a record
        txtSQL$ = "Select config_id from inv_config where config_id = " & gConfig_id & " and section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'If cboConfigName.ListIndex <> 0 Then ' existing record, not a new record
            ' Config already exists
            txtSQL$ = "update inv_config set config_name = '" & Trim(sConfigNameToUse) & "', "
            txtSQL$ = txtSQL$ & "Brand_id = '0', "
            txtSQL$ = txtSQL$ & "Tour_Classification_id = '0', "
            txtSQL$ = txtSQL$ & "Customer_code = '" & Trim(sCustomerCode) & "', "
            txtSQL$ = txtSQL$ & "market_code = '" & Trim(sCustMarkets) & "', "
            txtSQL$ = txtSQL$ & "office_id = '" & Trim(sOffices) & "', "
            txtSQL$ = txtSQL$ & "department_id = '0', "
            txtSQL$ = txtSQL$ & "currency_code = '0', "
            txtSQL$ = txtSQL$ & "last_modified = '" & Now & "', "
            txtSQL$ = txtSQL$ & "modified_by = '" & gUSRID & "' "
            txtSQL$ = txtSQL$ & " where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
            txtSQL$ = txtSQL$ & "Update inv_pay_comm_detail set content = '" & FixQuote(txtContent.Text) & "', last_modified = '" & Now & "', modified_by = '" & gUSRID & "' "
            txtSQL$ = txtSQL$ & "where section_id = " & gSection_id & " and config_id = " & gConfig_id
            If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                gDB.CommitTrans
                MsgBox "Configuration Successfully Updated", vbExclamation, "Update Payment Commission Configuration"
                'Unload Me
            Else
                gDB.RollbackTrans
                MsgBox "Configuration Failed Updated", vbExclamation, "Update Payment Commission Configuration"
            End If
        Else
            ' New config
            txtSQL$ = "Insert into inv_config (section_id, config_id, config_name,brand_id,pckg_type,tour_market_id,tour_classification_id,customer_code,market_code,agency_chain_code,agency_code,office_id,department_id,currency_code,affiliate_id,last_modified,modified_by) values ("
            txtSQL$ = txtSQL$ & "6," & gConfig_id & ",'" & Trim(sConfigNameToUse) & "','0','0',"
            txtSQL$ = txtSQL$ & "'0','0','" & Trim(sCustomerCode) & "','" & Trim(sCustMarkets) & "','0','0','" & Trim(sOffices) & "','0','0','0','" & Now & "','" & gUSRID & "');"
            txtSQL$ = txtSQL$ & "Insert into inv_pay_comm_detail (section_id, config_id, content,last_modified,modified_by) values ("
            txtSQL$ = txtSQL$ & "6," & gConfig_id & ",'" & FixQuote(txtContent.Text) & "','" & Now & "','" & gUSRID & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                gDB.CommitTrans
                MsgBox "Configuration Successfully Added", vbExclamation, "Add Payment Commission Configuration"
                'Unload Me
            Else
                MsgBox "Configuration ADD Failed (" & Err.Description & ")", vbExclamation, "Add Payment Commission Configuration"
                gDB.RollbackTrans
            End If
        End If
        ' Explode the updated configuration into inv_config_explode so that all users can access the updated data
        txtSQL$ = "exec dbo.SP_INVOICE_explode "
        If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
            MsgBox "Explode process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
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
        ' Get the content
        txtSQL$ = "select * from inv_pay_comm_detail where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtContent.Text = RECSET(0)("Content")
        Else
            txtContent.Text = ""
        End If
        ' Set the config list boxes
        txtSQL$ = "Select * from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'txtConfigName = RECSET(0)("Config_name")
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
        
            If RECSET(0)("Customer_code") <> "0" Then
                lstCustType.Selected(0) = False
                sArray = Split(RECSET(0)("Customer_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstCustType.ListCount - 1
                        If Trim(lstCustType.ItemData(x)) = Trim(sArray(i)) Then
                            lstCustType.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
              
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
        End If
    Else
        gSection_id = 6
        bNewConfig = True
    End If
    
    bLoading = False
End Sub

Private Sub Form_Load()

    Call InitForm(Me)

    ' Load up the list boxes
     
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER' order by description"
    Call LoadBox_wText(lstCustType, txtSQL$, 0, vALL)
    lstCustType.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(lstCustMarket, txtSQL$, 0, vALL)
    lstCustMarket.Selected(0) = True
    
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    frmInvoiceConfiguration.cmdApplyFilter_Click
    
End Sub

Private Sub lstCustMarket_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstCustMarket.hWnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstCustMarket.hWnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstCustMarket.ToolTipText = lstCustMarket.List(iIndex)
    End If
End Sub

Private Sub lstCustType_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstCustType.hWnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstCustType.hWnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstCustType.ToolTipText = lstCustType.List(iIndex)
    End If
End Sub

Private Sub lstOffice_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstOffice.hWnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstOffice.hWnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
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

Private Sub lstoffice_Click()
    
    'Select/Deselect appropriate Brands within the list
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
     
End Sub
Private Sub lstoffice_LostFocus()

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

   ' Call SelectListItems(lstOffice, sOffices)
    
'    sOffices = ""
'    For i = 1 To lstOffice.ListCount - 1
'        If lstOffice.Selected(i) = True Or lstOffice.Selected(0) = True Then sOffices = sOffices & lstOffice.ItemData(i) & ","
'    Next i
'    If Len(sOffices) = 0 Then
'        MsgBox "You must select at least ONE or ALL Offices", vbCritical, "Offices"
'        bSelectionFailed = True
'    End If
'    If Len(sOffices) > 1 Then sOffices = mId(sOffices, 1, Len(sOffices) - 1)
'
'    'Call SelectListItems(lstOffice, sOffices)
'
'    sOffices = GetListItems(lstOffice)
End Sub

Private Sub lstCustType_Click()
    
    'Select/Deselect appropriate  Types within the list
    If lstCustType.ListIndex = 0 Then
        If lstCustType.Selected(0) = True Then
            For i = 1 To lstCustType.ListCount - 1
                lstCustType.Selected(i) = False
            Next i
            lstCustType.ListIndex = 0
        End If
    Else
        If lstCustType.Selected(lstCustType.ListIndex) = True Then lstCustType.Selected(0) = False
    End If
End Sub
Private Sub lstCustType_LostFocus()

    sCustomerCode = "0,"
    If Not lstCustType.Selected(0) Then
    sCustomerCode = ""
        For i = 1 To lstCustType.ListCount - 1
            If lstCustType.Selected(i) = True Then sCustomerCode = sCustomerCode & lstCustType.ItemData(i) & ","
        Next i
    End If
    If Len(sCustomerCode) = 0 Then
        MsgBox "You must select at least ONE or ALL Customer Types", vbCritical, "Customer Types"
        bSelectionFailed = True
    End If
    If Len(sCustomerCode) > 1 Then sCustomerCode = mId(sCustomerCode, 1, Len(sCustomerCode) - 1)

    'Call SelectListItems(lstCustType, sCustomerCode)
    
'    sCustomerCode = ""
'    For i = 1 To lstCustType.ListCount - 1
'        If lstCustType.Selected(i) = True Or lstCustType.Selected(0) = True Then sCustomerCode = sCustomerCode & lstCustType.ItemData(i) & ","
'    Next i
'    If Len(sCustomerCode) = 0 Then
'        MsgBox "You must select at least ONE or ALL Customer Types", vbCritical, "Customer Types"
'        bSelectionFailed = True
'    End If
'    If Len(sCustomerCode) > 1 Then sCustomerCode = mId(sCustomerCode, 1, Len(sCustomerCode) - 1)
'
'    'Call SelectListItems(lstCustType, sCustomerCode)
'
'    sCustomerCode = GetListItems(lstCustType)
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

    'Call SelectListItems(lstCustMarket, sCustMarkets)
    
'    sCustMarkets = ""
'    For i = 1 To lstCustMarket.ListCount - 1
'        If lstCustMarket.Selected(i) = True Or lstCustMarket.Selected(0) = True Then sCustMarkets = sCustMarkets & lstCustMarket.ItemData(i) & ","
'    Next i
'    If Len(sCustMarkets) = 0 Then
'        MsgBox "You must select at least ONE or ALL Customer Codes", vbCritical, "Customer Codes"
'        bSelectionFailed = True
'    End If
'    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)
'
'    'Call SelectListItems(lstCustMarket, sCustMarkets)
'
'    sCustMarkets = GetListItems(lstCustMarket)
End Sub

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
    'Call CheckDependencies(lstValues)
    
End Sub

