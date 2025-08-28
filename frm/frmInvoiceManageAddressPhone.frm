VERSION 5.00
Begin VB.Form frmInvoiceManageAddressPhone 
   Caption         =   "Manage Phone"
   ClientHeight    =   1845
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6405
   LinkTopic       =   "Form3"
   ScaleHeight     =   1845
   ScaleWidth      =   6405
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   495
      Left            =   4440
      TabIndex        =   5
      Top             =   1200
      Width           =   900
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   5400
      TabIndex        =   4
      Top             =   1200
      Width           =   900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   3480
      TabIndex        =   3
      Top             =   1200
      Width           =   900
   End
   Begin VB.TextBox txtPhone 
      Height          =   315
      Left            =   1800
      TabIndex        =   2
      Top             =   720
      Width           =   4455
   End
   Begin VB.TextBox txtConfigName 
      Height          =   315
      Left            =   1800
      TabIndex        =   7
      Top             =   240
      Width           =   4455
   End
   Begin VB.Label lblNewConfigName 
      Alignment       =   1  'Right Justify
      Caption         =   " Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Phone Number"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label lblConfigName 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmInvoiceManageAddressPhone"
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
Dim bLoading    As Boolean
Dim iPhoneConfigID  As Integer
Dim bNewConfig      As Boolean





Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdDelete_Click()

    Dim iAnswer As Integer
      
    iAnswer = MsgBox("Are you sure you want to delete this phone number?", vbYesNo, "Delete Phone Number")
    
    If iAnswer = 6 Then
        txtSQL$ = "DELETE FROM inv_phone_detail where section_id = " & gSection_id & " and config_id = " & gConfig_id & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
            MsgBox "Phone number could not be deleted - " & Err.Description, vbCritical
        Else
            MsgBox "Phone number deleted"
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
    

    gDB.BeginTrans
    ' Determine if we are a new record or updating a record
    txtSQL$ = "Select config_id from inv_config where config_id = " & gConfig_id & " and section_id = " & gSection_id
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
    'If cboConfigName.ListIndex <> 0 Then ' existing record, not a new record
    ' Update the existing Config and Phone tables
        txtSQL$ = "update inv_config set config_name = '" & Trim(sConfigNameToUse) & "', "
        txtSQL$ = txtSQL$ & "Brand_id = '0', "
        txtSQL$ = txtSQL$ & "pckg_type = '0', "
        txtSQL$ = txtSQL$ & "tour_market_id = '0', "
        txtSQL$ = txtSQL$ & "tour_classification_id = '0', "
        txtSQL$ = txtSQL$ & "market_code = '0', "
        txtSQL$ = txtSQL$ & "agency_chain_code = '0', "
        txtSQL$ = txtSQL$ & "agency_code = '0', "
        txtSQL$ = txtSQL$ & "office_id = '0', "
        txtSQL$ = txtSQL$ & "department_id = '0', "
        txtSQL$ = txtSQL$ & "last_modified = '" & Now & "', "
        txtSQL$ = txtSQL$ & "modified_by = '" & gUSRID & "', "
        txtSQL$ = txtSQL$ & "affiliate_id = '0', AbtaAtol = 0 where section_id = " & gSection_id & " and config_id = " & gConfig_id
        txtSQL$ = txtSQL$ & "; Update inv_phone_detail set phone_number = '" & FixQuote(Trim(txtPhone.Text)) & "' where "
        txtSQL$ = txtSQL$ & "section_id = " & gSection_id & " and config_id = " & gConfig_id

        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            gDB.CommitTrans
            MsgBox "Configuration Successfully Updated", vbExclamation, "Update Phone Configuration"
            'Unload Me
        Else
            MsgBox "Configuration Updated Failed (" & Err.Description & ")", vbExclamation, "Update Phone Configuration"
            gDB.RollbackTrans
        End If
    Else
        txtSQL$ = "Insert into inv_config (section_id, config_id, config_name,brand_id,pckg_type,tour_market_id,tour_classification_id,customer_code,market_code,agency_chain_code,agency_code,office_id,department_id,currency_code,affiliate_id,last_modified,modified_by, AbtaAtol) values ("
        txtSQL$ = txtSQL$ & gSection_id & "," & gConfig_id & ",'" & Trim(sConfigNameToUse) & "','0','0',"
        txtSQL$ = txtSQL$ & "'0','0','0','0','0',"
        txtSQL$ = txtSQL$ & "'0','0','0','0','0','" & Now & "','" & gUSRID & "',0);"
        txtSQL$ = txtSQL$ & "Insert into inv_phone_detail (section_id, config_id, phone_number,add_section_id,add_config_id,last_modified,modified_by) values (3,"
        txtSQL$ = txtSQL$ & gConfig_id & ",'" & FixQuote(Trim(txtPhone.Text)) & "',2,0,'" & Now & "','" & gUSRID & "')"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            gDB.CommitTrans
            MsgBox "Configuration Successfully Added", vbExclamation, "Add Phone Configuration"
            'Unload Me
        Else
            MsgBox "Configuration ADD Failed (" & Err.Description & ")", vbExclamation, "Add Phone Configuration"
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
    
    
End Sub

Private Sub Form_Activate()

    bLoading = True
    bNewConfig = True
    
    If Trim(Me.Tag) <> "" Then ' existing record, not a new record
        bNewConfig = False
        gSection_id = mId(Me.Tag, 1, InStr(1, Me.Tag, ",") - 1)
        gConfig_id = mId(Me.Tag, InStr(1, Me.Tag, ",") + 1, Len(Me.Tag) - InStr(1, Me.Tag, ","))

        txtSQL$ = "Select Config_name from inv_config where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtConfigName = RECSET(0)("Config_name")
        End If
        txtSQL$ = "Select * from inv_phone_detail where config_id = " & gConfig_id & " And section_id = " & gSection_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtPhone.Text = RECSET(0)("phone_number")
        End If
    Else
        gSection_id = 3
        cmdDelete.enabled = False
        bNewConfig = True
    End If

    txtPhone.SetFocus
    bLoading = False
End Sub

Private Sub Form_Load()

   Call InitForm(Me)
   
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    frmInvoiceConfiguration.cmdApplyFilter_Click
    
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
