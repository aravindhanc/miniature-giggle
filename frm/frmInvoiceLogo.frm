VERSION 5.00
Begin VB.Form frmInvoiceLogo 
   Caption         =   "Logo "
   ClientHeight    =   10845
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   15645
   LinkTopic       =   "Form8"
   ScaleHeight     =   10845
   ScaleWidth      =   15645
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkAtolLogo 
      Alignment       =   1  'Right Justify
      Caption         =   "ABTA/ATOL logo"
      Enabled         =   0   'False
      Height          =   255
      Left            =   180
      TabIndex        =   33
      Top             =   1200
      Width           =   1695
   End
   Begin VB.PictureBox pbxShown 
      AutoRedraw      =   -1  'True
      Height          =   4455
      Left            =   120
      ScaleHeight     =   4395
      ScaleWidth      =   15435
      TabIndex        =   32
      Top             =   6360
      Width           =   15495
   End
   Begin VB.PictureBox pbxHidden 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   975
      Left            =   8400
      ScaleHeight     =   915
      ScaleWidth      =   915
      TabIndex        =   31
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ListBox lstAffiliate 
      Height          =   2085
      Left            =   12600
      Style           =   1  'Checkbox
      TabIndex        =   28
      Top             =   4200
      Width           =   3000
   End
   Begin VB.ListBox lstAgencyType 
      Height          =   2085
      Left            =   9480
      Style           =   1  'Checkbox
      TabIndex        =   26
      Top             =   4200
      Width           =   3000
   End
   Begin VB.ListBox lstAgencyChain 
      Height          =   2085
      Left            =   6360
      Style           =   1  'Checkbox
      TabIndex        =   24
      Top             =   4200
      Width           =   3000
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   2085
      Left            =   3240
      Style           =   1  'Checkbox
      TabIndex        =   22
      Top             =   4200
      Width           =   3000
   End
   Begin VB.ListBox lstDepartment 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   20
      Top             =   4200
      Width           =   3000
   End
   Begin VB.ListBox lstOffice 
      Height          =   2085
      Left            =   12600
      Style           =   1  'Checkbox
      TabIndex        =   18
      Top             =   1800
      Width           =   3000
   End
   Begin VB.ListBox lstTourClass 
      Height          =   2085
      Left            =   9480
      Style           =   1  'Checkbox
      TabIndex        =   16
      Top             =   1800
      Width           =   3000
   End
   Begin VB.ListBox lstPackageType 
      Height          =   2085
      Left            =   6360
      Style           =   1  'Checkbox
      TabIndex        =   14
      Top             =   1800
      Width           =   3000
   End
   Begin VB.ListBox lstTourMarket 
      Height          =   2085
      Left            =   3240
      Style           =   1  'Checkbox
      TabIndex        =   12
      Top             =   1800
      Width           =   3000
   End
   Begin VB.ListBox lstBrand 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   10
      Top             =   1800
      Width           =   3000
   End
   Begin VB.TextBox txtConfigName 
      Height          =   315
      Left            =   1680
      TabIndex        =   6
      Top             =   240
      Width           =   3855
   End
   Begin VB.CommandButton cmdManageLogo 
      Caption         =   "Manage Logo"
      Height          =   495
      Left            =   11640
      TabIndex        =   5
      Top             =   240
      Width           =   1020
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   14640
      TabIndex        =   4
      Top             =   240
      Width           =   900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   12720
      TabIndex        =   3
      Top             =   240
      Width           =   900
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   495
      Left            =   13680
      TabIndex        =   2
      Top             =   240
      Width           =   900
   End
   Begin VB.ComboBox cboLogoName 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Top             =   780
      Width           =   3855
   End
   Begin VB.Image Image1 
      Height          =   1695
      Left            =   6600
      Top             =   120
      Width           =   2775
   End
   Begin VB.Label lblNewConfigName 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Name:"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Affiliate"
      Height          =   255
      Index           =   1
      Left            =   12600
      TabIndex        =   29
      Top             =   3960
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "Agency Type"
      Height          =   255
      Left            =   9480
      TabIndex        =   27
      Top             =   3960
      Width           =   2055
   End
   Begin VB.Label Label6 
      Caption         =   "Agency Chain"
      Height          =   255
      Left            =   6360
      TabIndex        =   25
      Top             =   3960
      Width           =   2175
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Market"
      Height          =   255
      Index           =   0
      Left            =   3240
      TabIndex        =   23
      Top             =   3960
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Department"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   3960
      Width           =   975
   End
   Begin VB.Label Label9 
      Caption         =   "Office"
      Height          =   255
      Left            =   12600
      TabIndex        =   19
      Top             =   1560
      Width           =   1815
   End
   Begin VB.Label Label5 
      Caption         =   "Tour Classification"
      Height          =   255
      Left            =   9480
      TabIndex        =   17
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Package Type"
      Height          =   255
      Left            =   6360
      TabIndex        =   15
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "Tour Market"
      Height          =   255
      Left            =   3240
      TabIndex        =   13
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label8 
      Caption         =   "Brand"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label lblLogoID 
      Height          =   255
      Left            =   5760
      TabIndex        =   9
      Top             =   840
      Width           =   735
   End
   Begin VB.Label lblInvalidPicture 
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   6840
      TabIndex        =   8
      Top             =   840
      Width           =   8295
   End
   Begin VB.Label lblConfigName 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label22 
      Alignment       =   1  'Right Justify
      Caption         =   " Logo Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   780
      Width           =   1215
   End
End
Attribute VB_Name = "frmInvoiceLogo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Kevin Thomas - 13/2/2018
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Const MAX_PATH = 260

Private Declare Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" _
    (ByVal lpszPath As String, ByVal lpPrefixString As String, _
     ByVal wUnique As Long, ByVal lpTempFileName As String) As Long

Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" _
    (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long


'===============================================

Dim gSection_id As Integer
Dim gConfig_id  As Integer
Dim bLoading    As Boolean
Dim iNextConfigID       As Integer
Dim bSelectionFailed    As Boolean
Dim sBrands         As String
Dim sPackageTypes   As String
Dim sTourMarkets    As String
Dim sTourClass      As String
Dim sCustMarkets    As String
Dim sAgencyChains   As String
Dim sAgencyTypes    As String
Dim sOffices        As String
Dim sDepartments    As String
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




Public Sub ExtractLogo(Logo_id As Integer)

'Dim adoRST As ADODB.Recordset, strSql$
'Dim bytes() As Byte
Dim file_name As String
Dim file_num As Integer

On Error GoTo ErrHandler

    lblInvalidPicture.Visible = False
    txtSQL$ = "SELECT logo_preview, DATALENGTH(logo_preview) as IMAGE_SIZE, AbtaAtol FROM inv_logo WHERE logo_ID = " & Logo_id
    ''txtSQL$ = "SELECT logo, DATALENGTH(logo) as IMAGE_SIZE FROM logosinvoice WHERE logo_ID = " & Logo_id
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("AbtaAtol") = True Then
            chkAtolLogo.Value = 1
        Else
            chkAtolLogo.Value = 0
        End If

        ' Get a temporary file name.
        file_name = TemporaryFileName()
        
        Set strStream = New ADODB.Stream
        strStream.Type = adTypeBinary
        strStream.Open
        
        strStream.Write RECSET(0)("logo_preview").Value
        
        strStream.SaveToFile file_name, adSaveCreateOverWrite
        strStream.Close

        
        pbxHidden.AutoSize = True
        pbxHidden.Picture = LoadPicture(file_name)
        If pbxHidden.width > 6000 Then
            pbxShown.PaintPicture pbxHidden.Picture, 0, 0, pbxShown.ScaleWidth, pbxShown.ScaleHeight, 0, 0, pbxHidden.ScaleWidth, pbxHidden.ScaleHeight, vbSrcCopy
        Else
            pbxShown.Picture = LoadPicture(file_name)
        End If
        Kill (file_name)
        'cmdDelete.enabled = True
        
    Else
        lblInvalidPicture.Caption = "Invalid picture image"
        Set pbxHidden.Picture = Nothing
        Set pbxShown.Picture = Nothing
        cmdDelete.enabled = False
    End If
    Exit Sub

ErrHandler:
'-----------

    'Resume Next
    Set pbxHidden.Picture = Nothing
    Set pbxShown.Picture = Nothing
    lblInvalidPicture.Caption = Err.Description
    lblInvalidPicture.Visible = True
    Kill (file_name)
    Exit Sub

End Sub

Public Function TemporaryFileName() As String
'==============================================
Dim temp_path As String
Dim temp_file As String
Dim Length As Long

    ' Get the temporary file path.
    temp_path = Space$(MAX_PATH)
    Length = GetTempPath(MAX_PATH, temp_path)
    temp_path = Left$(temp_path, Length)

    ' Get the file name.
    temp_file = Space$(MAX_PATH)
    GetTempFileName temp_path, "per", 0, temp_file
    TemporaryFileName = Left$(temp_file, InStr(temp_file, Chr$(0)) - 1)

End Function



Private Sub cboLogoName_Click()

    If Not bLoading Then
        If cboLogoName.ListIndex > -1 Then
            lblLogoID = "ID = " & CStr(cboLogoName.ItemData(cboLogoName.ListIndex))
            ExtractLogo cboLogoName.ItemData(cboLogoName.ListIndex)
        End If
    End If
    
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdDelete_Click()

    Dim iAnswer As Integer
      
    iAnswer = MsgBox("Are you sure you want to delete this Logo configuration", vbYesNo, "Delete Logo Configuration")
    
    If iAnswer = 6 Then
        txtSQL$ = "DELETE FROM inv_logo_detail where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            MsgBox "Logo Configuration could not be deleted - " & Err.Description, vbCritical
        Else
            MsgBox "Logo Configuration deleted"
        End If
    End If
    Unload Me
    
End Sub

Private Sub cmdManageLogo_Click()

    frmInvoiceLogoSearch.Tag = cboLogoName.Text & "," & CStr(cboLogoName.ItemData(cboLogoName.ListIndex))
    frmInvoiceLogoSearch.Show 1
    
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
        txtSQL$ = txtSQL$ & "'" & Trim(sPackageTypes) & "'," ' Package type
        txtSQL$ = txtSQL$ & "'" & Trim(sTourMarkets) & "', " ' Tour market
        txtSQL$ = txtSQL$ & "'" & Trim(sTourClass) & "', " ' Tour classification
        txtSQL$ = txtSQL$ & "'0', " ' Customer code
        txtSQL$ = txtSQL$ & "'" & Trim(sCustMarkets) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sAgencyChains) & "', " ' Agency chain code
        txtSQL$ = txtSQL$ & "'" & Trim(sAgencyTypes) & "', " ' Agency code
        txtSQL$ = txtSQL$ & "'" & Trim(sOffices) & "', "
        txtSQL$ = txtSQL$ & "'" & Trim(sDepartments) & "', "
        txtSQL$ = txtSQL$ & "'0' ,"
        txtSQL$ = txtSQL$ & "'" & Trim(sAffiliates) & "', "
        If chkAtolLogo.Value = 1 Then
            txtSQL$ = txtSQL$ & " 1"
        Else
            txtSQL$ = txtSQL$ & " 0"
        End If
        If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
            MsgBox "Update process failed!" & vbCrLf & "Duplicates would have been created" & vbCrLf & Err.Description, vbOKOnly, GetAppTitle
            gDB.RollbackTrans
        Else
            ' Determine if we are a new record or updating a record
            txtSQL$ = "Select config_id from inv_config where config_id = " & gConfig_id & " and section_id = " & gSection_id
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            'If cboConfigName.ListIndex <> 0 Then ' existing record, not a new record
                ' Update the existing Config and Logo tables
                txtSQL$ = "update inv_config set config_name = '" & Trim(sConfigNameToUse) & "', "
                txtSQL$ = txtSQL$ & "Brand_id = '" & Trim(sBrands) & "', "
                txtSQL$ = txtSQL$ & "pckg_type = '" & Trim(sPackageTypes) & "', "
                txtSQL$ = txtSQL$ & "tour_market_id = '" & Trim(sTourMarkets) & "', "
                txtSQL$ = txtSQL$ & "tour_classification_id = '" & Trim(sTourClass) & "', "
                txtSQL$ = txtSQL$ & "market_code = '" & Trim(sCustMarkets) & "', "
                txtSQL$ = txtSQL$ & "agency_chain_code = '" & Trim(sAgencyChains) & "', "
                txtSQL$ = txtSQL$ & "agency_code = '" & Trim(sAgencyTypes) & "', "
                txtSQL$ = txtSQL$ & "office_id = '" & Trim(sOffices) & "', "
                txtSQL$ = txtSQL$ & "department_id = '" & Trim(sDepartments) & "', "
                txtSQL$ = txtSQL$ & "last_modified = '" & Now & "', "
                txtSQL$ = txtSQL$ & "modified_by = '" & gUSRID & "', "
                txtSQL$ = txtSQL$ & "affiliate_id = '" & Trim(sAffiliates) & "', AbtaAtol = "
                If chkAtolLogo.Value = 1 Then
                    txtSQL$ = txtSQL$ & " 1 "
                Else
                    txtSQL$ = txtSQL$ & " 0 "
                End If
                txtSQL$ = txtSQL$ & " where section_id = " & gSection_id & " and config_id = " & gConfig_id
                txtSQL$ = txtSQL$ & "; Update inv_logo_detail set logo_id = " & cboLogoName.ItemData(cboLogoName.ListIndex) & " where "
                txtSQL$ = txtSQL$ & "section_id = " & gSection_id & " and config_id = " & gConfig_id
        
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Updated", vbExclamation, "Update Logo Configuration"
                    'Unload Me
                Else
                    MsgBox "Configuration Updated Failed (" & Err.Description & ")", vbExclamation, "Update Logo Configuration"
                    gDB.RollbackTrans
                End If
            Else
                txtSQL$ = "Insert into inv_config (section_id, config_id, config_name,brand_id,pckg_type,tour_market_id,tour_classification_id,customer_code,market_code,agency_chain_code,agency_code,office_id,department_id,currency_code,affiliate_id,last_modified,modified_by, AbtaAtol) values ("
                txtSQL$ = txtSQL$ & "1," & gConfig_id & ",'" & Trim(sConfigNameToUse) & "','" & Trim(sBrands) & "','" & Trim(sPackageTypes) & "','"
                txtSQL$ = txtSQL$ & Trim(sTourMarkets) & "','" & Trim(sTourClass) & "','0','" & Trim(sCustMarkets) & "','" & Trim(sAgencyChains) & "','"
                txtSQL$ = txtSQL$ & Trim(sAgencyTypes) & "','" & Trim(sOffices) & "','0','" & Trim(sDepartments) & "','" & Trim(sAffiliates) & "','" & Now & "','" & gUSRID & "', "
                If chkAtolLogo.Value = 1 Then
                    txtSQL$ = txtSQL$ & " 1 "
                Else
                    txtSQL$ = txtSQL$ & " 0 "
                End If
                txtSQL$ = txtSQL$ & ");"
                txtSQL$ = txtSQL$ & "Insert into inv_logo_detail (section_id, config_id, logo_id,last_modified,modified_by) values (1,"
                txtSQL$ = txtSQL$ & gConfig_id & "," & cboLogoName.ItemData(cboLogoName.ListIndex) & ",'" & Now & "','" & gUSRID & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
                    gDB.CommitTrans
                    MsgBox "Configuration Successfully Added", vbExclamation, "Add Logo Configuration"
                    'Unload Me
                Else
                    MsgBox "Configuration ADD Failed (" & Err.Description & ")", vbExclamation, "Add Logo Configuration"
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

Dim i           As Integer
Dim x           As Integer
Dim sArray()    As String


    bLoading = True
    bNewConfig = True
    
    ' Load the logo's
    
    txtSQL$ = "select * from inv_logo"
    'txtSQL$ = "select logo_id, description,logo from logosinvoice"
    Call LoadBox(cboLogoName, txtSQL$, 0)
    
    If Trim(Me.Tag) <> "" Then ' existing record, not a new record
        bNewConfig = False
        gSection_id = mId(Me.Tag, 1, InStr(1, Me.Tag, ",") - 1)
        gConfig_id = mId(Me.Tag, InStr(1, Me.Tag, ",") + 1, Len(Me.Tag) - InStr(1, Me.Tag, ","))

        txtSQL$ = "Select Config_name from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtConfigName = RECSET(0)("Config_name")
        End If
        ' Set the correct logo
        txtSQL$ = "select ld.Logo_id, l.logo, l.AbtaAtol from inv_logo_detail ld  join inv_logo l on ld.logo_id = l.logo_id where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i = 0 To cboLogoName.ListCount - 1
                cboLogoName.ListIndex = i
                If RECSET(0)("logo_id") = cboLogoName.ItemData(i) Then
                    lblLogoID = "ID = " & RECSET(0)("Logo_id")
                    If RECSET(0)("AbtaAtol") = True Then
                        chkAtolLogo.Value = 1
                    Else
                        chkAtolLogo.Value = 0
                    End If
                    ExtractLogo RECSET(0)("Logo_id")
                    Exit For
                End If
            Next i
        Else
            lblInvalidPicture = "There is no Logo assigned to the combination"
            lblInvalidPicture.Visible = True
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
            
            If RECSET(0)("Tour_Market_id") <> "0" Then
                lstTourMarket.Selected(0) = False
                sArray = Split(RECSET(0)("Tour_Market_id"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstTourMarket.ListCount - 1
                        If Trim(lstTourMarket.ItemData(x)) = Trim(sArray(i)) Then
                            lstTourMarket.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstTourMarket)
            
            If RECSET(0)("pckg_type") <> "0" Then
                lstPackageType.Selected(0) = False
                sArray = Split(RECSET(0)("pckg_type"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstPackageType.ListCount - 1
                        If Trim(lstPackageType.ItemData(x)) = Trim(sArray(i)) Then
                            lstPackageType.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstPackageType)
            
            If RECSET(0)("tour_classification_id") <> "0" Then
                lstTourClass.Selected(0) = False
                sArray = Split(RECSET(0)("tour_classification_id"), ",")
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
            
            If RECSET(0)("agency_chain_code") <> "0" Then
                lstAgencyChain.Selected(0) = False
                sArray = Split(RECSET(0)("agency_chain_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstAgencyChain.ListCount - 1
                        If Trim(lstAgencyChain.ItemData(x)) = Trim(sArray(i)) Then
                            lstAgencyChain.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstAgencyChain)
            
            If RECSET(0)("agency_code") <> "0" Then
                lstAgencyType.Selected(0) = False
                sArray = Split(RECSET(0)("agency_code"), ",")
                For i = 0 To UBound(sArray)
                    For x = 1 To lstAgencyType.ListCount - 1
                        If Trim(lstAgencyType.ItemData(x)) = Trim(sArray(i)) Then
                            lstAgencyType.Selected(x) = True
                            Exit For
                        End If
                    Next x
                Next i
            End If
            Call CheckDependencies(lstAgencyType)
            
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
    Else
        gSection_id = 1
        bNewConfig = True
        gConfig_id = 0
        cmdDelete.enabled = False
    End If

    bLoading = False
    cboLogoName_Click
    
    Me.Refresh
    
End Sub


Private Sub Form_Load()

    Call InitForm(Me)
   
    ' Load up the list boxes
    
    txtSQL$ = "select id, description from lookup where (id not in (0,13) and programmer_comments = '') and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(lstBrand, txtSQL$, 0, vALL)
    lstBrand.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(lstPackageType, txtSQL$, 0, vALL)
    lstPackageType.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(lstTourMarket, txtSQL$, 0, vALL)
    lstTourMarket.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(lstTourClass, txtSQL$, 0, vALL)
    lstTourClass.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(lstCustMarket, txtSQL$, 0, vALL)
    lstCustMarket.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'AGENCY CHAIN' order by description"
    Call LoadBox_wText(lstAgencyChain, txtSQL$, 0, vALL)
    lstAgencyChain.Selected(0) = True
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'AGENT TYPE' order by description"
    Call LoadBox_wText(lstAgencyType, txtSQL$, 0, vALL)
    lstAgencyType.Selected(0) = True
    
    txtSQL$ = "select office_id, office_name from office order by office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True
    
    txtSQL$ = "select d.department_id, o.office_name + ' - ' + d.department from department d join office o on d.office_id = o.office_id order by o.office_name, d.department"
    Call LoadBox_wText(lstDepartment, txtSQL$, 0, vALL)
    lstDepartment.Selected(0) = True
    
    txtSQL$ = "select affiliateid, affiliatename from affiliate where status = 1 order by affiliatename"
    Call LoadBox_wText(lstAffiliate, txtSQL$, 0, "[None]")
    lstAffiliate.Selected(0) = True

    'cboLogoName_Click
    
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    frmInvoiceConfiguration.cmdApplyFilter_Click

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

Private Sub lstAgencyChain_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstAgencyChain.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstAgencyChain.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstAgencyChain.ToolTipText = lstAgencyChain.List(iIndex)
    End If
End Sub

Private Sub lstAgencyType_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstAgencyType.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstAgencyType.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstAgencyType.ToolTipText = lstAgencyType.List(iIndex)
    End If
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

Private Sub lstAgencyType_Click()
      
    'Select/Deselect appropriate Agency Type within the list
    If lstAgencyType.ListIndex = 0 Then
        If lstAgencyType.Selected(0) = True Then
            For i = 1 To lstAgencyType.ListCount - 1
                lstAgencyType.Selected(i) = False
            Next i
            lstAgencyType.ListIndex = 0
        End If
    Else
        If lstAgencyType.Selected(lstAgencyType.ListIndex) = True Then lstAgencyType.Selected(0) = False
    End If
    
    Call CheckDependencies(lstAgencyType)
End Sub
Private Sub lstAgencyType_LostFocus()

    sAgencyTypes = "0,"
    If Not lstAgencyType.Selected(0) Then
        sAgencyTypes = ""
        For i = 1 To lstAgencyType.ListCount - 1
            If lstAgencyType.Selected(i) = True Then sAgencyTypes = sAgencyTypes & lstAgencyType.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyTypes) = 0 Then
        MsgBox "You must select at least ONE or ALL Agency Types", vbCritical, "Agency Types"
        bSelectionFailed = True
    End If
    If Len(sAgencyTypes) > 1 Then sAgencyTypes = mId(sAgencyTypes, 1, Len(sAgencyTypes) - 1)

End Sub

Private Sub lstAgencyChain_Click()
    
    'Select/Deselect appropriate Agency Chains within the list
    If lstAgencyChain.ListIndex = 0 Then
        If lstAgencyChain.Selected(0) = True Then
            For i = 1 To lstAgencyChain.ListCount - 1
                lstAgencyChain.Selected(i) = False
            Next i
            lstAgencyChain.ListIndex = 0
        End If
    Else
        If lstAgencyChain.Selected(lstAgencyChain.ListIndex) = True Then lstAgencyChain.Selected(0) = False
    End If
    
    Call CheckDependencies(lstAgencyChain)
End Sub
Private Sub lstAgencyChain_LostFocus()

    sAgencyChains = "0,"
    If Not lstAgencyChain.Selected(0) Then
        sAgencyChains = ""
        For i = 1 To lstAgencyChain.ListCount - 1
            If lstAgencyChain.Selected(i) = True Then sAgencyChains = sAgencyChains & lstAgencyChain.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyChains) = 0 Then
        MsgBox "You must select at least ONE or ALL Agency Chains", vbCritical, "Agency Chains"
        bSelectionFailed = True
    End If
    If Len(sAgencyChains) > 1 Then sAgencyChains = mId(sAgencyChains, 1, Len(sAgencyChains) - 1)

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

Private Sub lstPackageType_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstPackageType.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstPackageType.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstPackageType.ToolTipText = lstPackageType.List(iIndex)
    End If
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

Private Sub lstTourMarket_Click()
       
    'Select/Deselect appropriate Tour Market Types within the list
    If lstTourMarket.ListIndex = 0 Then
        If lstTourMarket.Selected(0) = True Then
            For i = 1 To lstTourMarket.ListCount - 1
                lstTourMarket.Selected(i) = False
            Next i
        lstTourMarket.ListIndex = 0
        End If
    Else
        If lstTourMarket.Selected(lstTourMarket.ListIndex) = True Then lstTourMarket.Selected(0) = False
    End If
     
    Call CheckDependencies(lstTourMarket)
End Sub
Private Sub lstTourMarket_LostFocus()

    sTourMarkets = "0,"
    If Not lstTourMarket.Selected(0) Then
        sTourMarkets = ""
        For i = 1 To lstTourMarket.ListCount - 1
            If lstTourMarket.Selected(i) = True Then sTourMarkets = sTourMarkets & lstTourMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sTourMarkets) = 0 Then
        MsgBox "You must select at least ONE or ALL Tour Markets", vbCritical, "Tour Markets"
        bSelectionFailed = True
    End If
    If Len(sTourMarkets) > 1 Then sTourMarkets = mId(sTourMarkets, 1, Len(sTourMarkets) - 1)
    
End Sub

Private Sub lstPackageType_Click()
    
    'Select/Deselect appropriate Package Types within the list
    If lstPackageType.ListIndex = 0 Then
        If lstPackageType.Selected(0) = True Then
            For i = 1 To lstPackageType.ListCount - 1
                lstPackageType.Selected(i) = False
            Next i
        lstPackageType.ListIndex = 0
        End If
    Else
        If lstPackageType.Selected(lstPackageType.ListIndex) = True Then lstPackageType.Selected(0) = False
    End If
     
    Call CheckDependencies(lstPackageType)
End Sub
Private Sub lstPackageType_LostFocus()

    sPackageTypes = "0,"
    If Not lstPackageType.Selected(0) Then
        sPackageTypes = ""
        For i = 1 To lstPackageType.ListCount - 1
            If lstPackageType.Selected(i) = True Then sPackageTypes = sPackageTypes & lstPackageType.ItemData(i) & ","
        Next i
    End If
    If Len(sPackageTypes) = 0 Then
        MsgBox "You must select at least ONE or ALL Package Types", vbCritical, "Package Types"
        bSelectionFailed = True
    End If
    If Len(sPackageTypes) > 1 Then sPackageTypes = mId(sPackageTypes, 1, Len(sPackageTypes) - 1)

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



Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox
    
    If Not Loading Then
        Select Case lstParent.Name

        Case "lstBrand":
            Set lstDependant = lstTourMarket
            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                " ORDER BY TourMarket"
                
        Case "lstTourMarket":
            Set lstDependant = lstPackageType
            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                " ORDER BY PackageType"

        Case "lstPackageType":
            Set lstDependant = lstTourClass
            txtSQL$ = "SELECT DISTINCT tour_classification_id, TourClass FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_classification_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
                BuildDependencyQuery(lstPackageType, "pckg_type") & _
                " ORDER BY TourClass"

        Case "lstCustMarket":
            Set lstDependant = lstAgencyChain
            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
                BuildDependencyQuery(lstCustMarket, "market_code") & _
                " ORDER BY RetailChain"
        
        Case "lstAgencyChain":
            Set lstDependant = lstAgencyType
            txtSQL$ = "SELECT DISTINCT agency_code, AgencyType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_code <> 0" & _
                BuildDependencyQuery(lstCustMarket, "market_code") & _
                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
                " ORDER BY AgencyType"
        
'        Case "lstAgencyType":
'            Set lstDependant = lstAgencyType
'            txtSQL$ = "SELECT DISTINCT agency_subtype_code, AgencySubType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_subtype_code <> 0" & _
'                BuildDependencyQuery(lstCustMarket, "market_code") & _
'                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
'                BuildDependencyQuery(lstAgencyType, "agency_code") & _
'                " ORDER BY AgencySubType"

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

Private Sub lstTourMarket_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    On Error Resume Next
    
    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstTourMarket.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstTourMarket.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstTourMarket.ToolTipText = lstTourMarket.List(iIndex)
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

Private Sub GetSelectedItems()

    sCustMarkets = "0,"
    If Not lstCustMarket.Selected(0) Then
        sCustMarkets = ""
        For i = 1 To lstCustMarket.ListCount - 1
            If lstCustMarket.Selected(i) = True Then sCustMarkets = sCustMarkets & lstCustMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)
    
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
    
    sAgencyChains = "0,"
    If Not lstAgencyChain.Selected(0) Then
        sAgencyChains = ""
        For i = 1 To lstAgencyChain.ListCount - 1
            If lstAgencyChain.Selected(i) = True Then sAgencyChains = sAgencyChains & lstAgencyChain.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyChains) > 1 Then sAgencyChains = mId(sAgencyChains, 1, Len(sAgencyChains) - 1)

    sAgencyTypes = "0,"
    If Not lstAgencyType.Selected(0) Then
        sAgencyTypes = ""
        For i = 1 To lstAgencyType.ListCount - 1
            If lstAgencyType.Selected(i) = True Then sAgencyTypes = sAgencyTypes & lstAgencyType.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyTypes) > 1 Then sAgencyTypes = mId(sAgencyTypes, 1, Len(sAgencyTypes) - 1)
    
    sBrands = "0,"
    If Not lstBrand.Selected(0) Then
        sBrands = ""
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then sBrands = sBrands & lstBrand.ItemData(i) & ","
        Next i
    End If
    If Len(sBrands) > 1 Then sBrands = mId(sBrands, 1, Len(sBrands) - 1)

    sPackageTypes = "0,"
    If Not lstPackageType.Selected(0) Then
        sPackageTypes = ""
        For i = 1 To lstPackageType.ListCount - 1
            If lstPackageType.Selected(i) = True Then sPackageTypes = sPackageTypes & lstPackageType.ItemData(i) & ","
        Next i
    End If
    If Len(sPackageTypes) > 1 Then sPackageTypes = mId(sPackageTypes, 1, Len(sPackageTypes) - 1)
    
    sTourClass = "0,"
    If Not lstTourClass.Selected(0) Then
    sTourClass = ""
        For i = 1 To lstTourClass.ListCount - 1
            If lstTourClass.Selected(i) = True Then sTourClass = sTourClass & lstTourClass.ItemData(i) & ","
        Next i
    End If
    If Len(sTourClass) > 1 Then sTourClass = mId(sTourClass, 1, Len(sTourClass) - 1)
    sTourMarkets = "0,"
    If Not lstTourMarket.Selected(0) Then
        sTourMarkets = ""
        For i = 1 To lstTourMarket.ListCount - 1
            If lstTourMarket.Selected(i) = True Then sTourMarkets = sTourMarkets & lstTourMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sTourMarkets) > 1 Then sTourMarkets = mId(sTourMarkets, 1, Len(sTourMarkets) - 1)
End Sub

