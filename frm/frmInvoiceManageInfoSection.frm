VERSION 5.00
Begin VB.Form frmInvoiceManageInfoSection 
   Caption         =   "Manage Info Section"
   ClientHeight    =   2565
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7110
   LinkTopic       =   "Form1"
   ScaleHeight     =   2565
   ScaleWidth      =   7110
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Left            =   4440
      TabIndex        =   8
      Top             =   1920
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   5760
      TabIndex        =   7
      Top             =   1920
      Width           =   1200
   End
   Begin VB.TextBox txtOrder 
      Height          =   285
      Left            =   3960
      TabIndex        =   5
      Top             =   1200
      Width           =   495
   End
   Begin VB.Frame Frame2 
      Caption         =   "Section Type"
      Height          =   735
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   2895
      Begin VB.OptionButton optSectionType 
         Caption         =   "Text"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optSectionType 
         Caption         =   "Stored Procedure"
         Height          =   375
         Index           =   1
         Left            =   1080
         TabIndex        =   3
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.ComboBox cboInfoSectionName 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Top             =   360
      Width           =   4815
   End
   Begin VB.Label Label15 
      Caption         =   "Order:"
      Height          =   255
      Index           =   1
      Left            =   3240
      TabIndex        =   6
      Top             =   1230
      Width           =   495
   End
   Begin VB.Label Label14 
      Caption         =   "Info Section Name:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
End
Attribute VB_Name = "frmInvoiceManageInfoSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bNewConfig      As Boolean

Private Sub cboInfoSectionName_click()

    ' Set the form related information depending on the option selected in the info section combo box
    If cboInfoSectionName.ListIndex > -1 Then
        txtSQL$ = "select * from inv_info_section where info_section_id = " & cboInfoSectionName.ItemData(cboInfoSectionName.ListIndex) & "; "
        txtSQL$ = txtSQL$ & "Delete from inv_config where section_id = " & gSection_id & " and config_id = " & gConfig_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtOrder = RECSET(0)("Order")
            If RECSET(0)("section_type") = 0 Then
               optSectionType(0) = False
               optSectionType(1) = True
            Else
               optSectionType(0) = True
               optSectionType(1) = False
            End If
        End If
    End If

End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdSave_Click()

    ' Does the order number already exist
    txtSQL$ = "select section_name, [order] from inv_info_section where [order] = " & CInt(txtOrder.Text) & " and info_section_id <> " & cboInfoSectionName.ItemData(cboInfoSectionName.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        MsgBox "Order number already exists for section - " & RECSET(0)("section_name"), vbCritical
        Exit Sub
    End If
    ' Update the section
    txtSQL$ = "Update inv_info_section set [order] = " & CInt(txtOrder.Text) & ", section_type = "
    If optSectionType(0) = True Then
        txtSQL$ = txtSQL$ & "1 "
    Else
        txtSQL$ = txtSQL$ & "0 "
    End If
    txtSQL$ = txtSQL$ & " where info_section_id = " & cboInfoSectionName.ItemData(cboInfoSectionName.ListIndex)
    If ATTEMPT(1, TRANSACTION, txtSQL, False) < 0 Then
        MsgBox "Update failed", vbCritical
    Else
        MsgBox "update successful", vbCritical
    End If
    

End Sub

Private Sub Form_Load()

    txtSQL$ = "Select info_section_id, section_name from inv_info_section order by section_name"
    Call LoadBox(cboInfoSectionName, txtSQL$, 0)
    
    cboInfoSectionName_click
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
End Sub
