VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmInvoiceConfiguration 
   Caption         =   "Invoice Configuration"
   ClientHeight    =   7470
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   14220
   LinkTopic       =   "Form1"
   ScaleHeight     =   7470
   ScaleWidth      =   14220
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstCustomerCode 
      Height          =   2085
      Left            =   5400
      Style           =   1  'Checkbox
      TabIndex        =   26
      Top             =   360
      Width           =   2475
   End
   Begin MSFlexGridLib.MSFlexGrid grdSections 
      Height          =   6975
      Left            =   8040
      TabIndex        =   25
      Top             =   360
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   12303
      _Version        =   393216
      FixedCols       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin VB.ListBox lstAffiliate 
      Height          =   2085
      Left            =   4080
      Style           =   1  'Checkbox
      TabIndex        =   23
      Top             =   5160
      Width           =   3850
   End
   Begin VB.CommandButton cmdApplyFilter 
      Caption         =   "Apply Filters"
      Height          =   375
      Left            =   12800
      TabIndex        =   22
      Top             =   0
      Width           =   1335
   End
   Begin VB.ListBox lstCurrency 
      Height          =   2085
      Left            =   5400
      Style           =   1  'Checkbox
      TabIndex        =   21
      Top             =   2760
      Width           =   2475
   End
   Begin VB.ListBox lstDepartment 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   20
      Top             =   5160
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.ListBox lstSection 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   360
      Width           =   2595
   End
   Begin VB.ListBox lstBrand 
      Height          =   2085
      Left            =   2760
      Style           =   1  'Checkbox
      TabIndex        =   7
      Top             =   360
      Width           =   2535
   End
   Begin VB.ListBox lstPackageType 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   6
      Top             =   5160
      Visible         =   0   'False
      Width           =   2000
   End
   Begin VB.ListBox lstTourMarket 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   5
      Top             =   5160
      Visible         =   0   'False
      Width           =   2000
   End
   Begin VB.ListBox lstTourClass 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   5160
      Width           =   3850
   End
   Begin VB.ListBox lstCustMarket 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   2760
      Width           =   2595
   End
   Begin VB.ListBox lstAgencyChain 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   5160
      Visible         =   0   'False
      Width           =   2000
   End
   Begin VB.ListBox lstAgencyType 
      Height          =   2085
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   5160
      Visible         =   0   'False
      Width           =   2000
   End
   Begin VB.ListBox lstOffice 
      Height          =   2085
      Left            =   2760
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   2760
      Width           =   2595
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Type"
      Height          =   255
      Index           =   2
      Left            =   5400
      TabIndex        =   27
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label11 
      Caption         =   "Section"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label Label11 
      Caption         =   "Customer Market"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   2520
      Width           =   1935
   End
   Begin VB.Label Label10 
      Caption         =   "Currency Code"
      Height          =   375
      Left            =   5400
      TabIndex        =   18
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Affiliate"
      Height          =   255
      Index           =   1
      Left            =   4080
      TabIndex        =   17
      Top             =   4920
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Department"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   16
      Top             =   4920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Package Type"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   4920
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "Tour Market"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   4920
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Tour Classification"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   4920
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Agency Chain"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   4920
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label Label7 
      Caption         =   "Agency Type"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   4920
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label8 
      Caption         =   "Brand"
      Height          =   255
      Left            =   2760
      TabIndex        =   10
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label9 
      Caption         =   "Office"
      Height          =   255
      Left            =   2760
      TabIndex        =   9
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Menu mnuAddSection 
      Caption         =   "Add Section"
      Begin VB.Menu mnuSections 
         Caption         =   "Address"
         Index           =   0
      End
      Begin VB.Menu mnuSections 
         Caption         =   "Important Information"
         Index           =   1
      End
      Begin VB.Menu mnuSections 
         Caption         =   "Logo"
         Index           =   2
      End
      Begin VB.Menu mnuSections 
         Caption         =   "Recipient Tax Statement"
         Index           =   3
      End
      Begin VB.Menu mnuSections 
         Caption         =   "Payment Option"
         Index           =   4
      End
      Begin VB.Menu mnuSections 
         Caption         =   "Phone"
         Index           =   5
      End
   End
End
Attribute VB_Name = "frmInvoiceConfiguration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Kevin Thomas - 13/2/2018
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Dim i As Integer
Dim sSections       As String
Dim sBrands         As String
Dim sPackageTypes   As String
Dim sTourMarkets    As String
Dim sTourClass      As String
Dim sCustMarkets    As String
Dim sAgencyChains   As String
Dim sAgencyTypes    As String
Dim sOffices        As String
Dim sDepartments    As String
Dim sCurrencies     As String
Dim sAffiliates     As String
Dim sCustomerCode   As String

' Listbox tool tip code
Private Type POINTAPI
    x As Long
    Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hwnd As Long, lpPoint As POINTAPI) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lparam As Long) As Long

Private Const LB_ITEMFROMPOINT = &H1A9

Public Sub cmdApplyFilter_Click()
    
    Dim i   As Integer
    
    grdSections.Rows = 2
    
    For i = grdSections.Rows To 3 Step -1
        If i > 1 Then
            grdSections.row = i - 1
            grdSections.RemoveItem (i - 1)
        End If
        grdSections.TextMatrix(grdSections.Rows - 1, 0) = ""
        grdSections.TextMatrix(grdSections.Rows - 1, 1) = ""
    Next i
    
    lstSection_LostFocus
    lstBrand_LostFocus
    'lstPackageType_LostFocus
    'lstTourMarket_LostFocus
    lstTourClass_LostFocus
    lstCustMarket_LostFocus
    'lstAgencyChain_LostFocus
    'lstAgencyType_LostFocus
    lstOffice_LostFocus
    'lstDepartment_LostFocus
    lstCurrency_LostFocus
    lstCustomerCode_LostFocus
    lstAffiliate_LostFocus
    ' IR-254 - UI Run Time Error when searching
    If InStr(1, sAffiliates, ",") = 0 Then
        ' None or only one affiliate has been selected so we can retrive the sections, an error will occur
        txtSQL$ = "SP_INVOICE_retrieve_sections"
        Set cmd = SetSQLStoredProc(txtSQL$, gDB, _
            "@Sections", sSections, _
            "@Brands", sBrands, _
            "@PackageTypes", sPackageTypes, _
            "@TourMarkets", sTourMarkets, _
            "@TourClass", sTourClass, _
            "@CustCode", sCustomerCode, _
            "@CustMarkets", sCustMarkets, _
            "@AgencyChains", sAgencyChains, _
            "@AgencyCodes", sAgencyTypes, _
            "@Offices", sOffices, _
            "@Departments", sDepartments, _
            "@Currencies", sCurrencies, _
            "@Affiliates", sAffiliates)
        cmd.CommandTimeout = 120
        
        Set RECSET(0) = cmd.Execute
        With RECSET(0)
            If Not .EOF Then
                .MoveFirst
                Do Until .EOF
                    grdSections.TextMatrix(grdSections.Rows - 1, 0) = RECSET(0)("Config_name")
                    If RECSET(0)("Section_id") = 4 Then
                         grdSections.TextMatrix(grdSections.Rows - 1, 1) = RECSET(0)("Section_name") & "/" & RECSET(0)("Info_name")
                    Else
                         grdSections.TextMatrix(grdSections.Rows - 1, 1) = RECSET(0)("Section_name")
                    End If
                    grdSections.TextMatrix(grdSections.Rows - 1, 2) = RECSET(0)("Section_id")
                    grdSections.TextMatrix(grdSections.Rows - 1, 3) = RECSET(0)("Config_id")
                    grdSections.TextMatrix(grdSections.Rows - 1, 4) = RECSET(0)("Info_id")
                    grdSections.TextMatrix(grdSections.Rows - 1, 5) = RECSET(0)("Info_name")
                    grdSections.AddItem ""
                    .MoveNext
                Loop
            End If
        
        End With
            
        grdSections.Refresh
    End If
    

End Sub



Private Sub Form_Load()

    Call InitForm(Me)

    Dim sOffice As String
    
    grdSections.Cols = 6
    grdSections.FixedCols = 0
    grdSections.row = 0
    grdSections.col = 0
    grdSections.ColWidth(0) = 2800
    grdSections.Text = "Configuration Name"
    grdSections.col = 1
    grdSections.ColWidth(1) = 3000
    grdSections.Text = "Section Name"
    grdSections.col = 2
    grdSections.ColWidth(2) = 0 ' Hidden Section_id
    grdSections.col = 3
    grdSections.ColWidth(3) = 0 ' Hidden Config_id
    grdSections.col = 4
    grdSections.ColWidth(4) = 0 ' Hidden Info Section_id
    grdSections.col = 5
    grdSections.ColWidth(5) = 0 ' Hidden Info Config_id
    ' Load up the list boxes
    
    txtSQL$ = "SELECT section_id, section_name FROM inv_section ORDER BY section_name"
    Call LoadBox_wText(lstSection, txtSQL$, 0, vALL)
    lstSection.Selected(0) = True
    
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
    
    txtSQL$ = "select id, description from lookup where id <> 0 and type = 'CUSTOMER' order by description"
    Call LoadBox_wText(lstCustomerCode, txtSQL$, 0, vALL)
    lstCustomerCode.Selected(0) = True
    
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
    
    txtSQL$ = "select distinct 0,currency_code from curr order by currency_code"
    Call LoadBox_wText(lstCurrency, txtSQL$, 0, vALL)
    lstCurrency.Selected(0) = True
    
    txtSQL$ = "select affiliateid, affiliatename from affiliate where status = 1 order by affiliatename"
    Call LoadBox_wText(lstAffiliate, txtSQL$, 0, "[None]")
    lstAffiliate.Selected(0) = True
    
    ' Set default values for hidden list boxes, remove if they are displayed again
    sAgencyChains = "0"
    sAgencyTypes = "0"
    sDepartments = "0"
    sPackageTypes = "0"
    sTourMarkets = "0"

    cmdApplyFilter_Click
    
    
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub



Private Sub grdSections_DblClick()

    ' Determine what section to display
        
    Select Case grdSections.TextMatrix(grdSections.row, 2) ' Section ID
        Case 1  ' Logo
            frmInvoiceLogo.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3)
            frmInvoiceLogo.Show 1
        Case 2  ' Address
            frmInvoiceManageAddress.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3)
            frmInvoiceManageAddress.Show 1
        Case 3  ' Phone
            frmInvoiceManageAddressPhone.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3)
            frmInvoiceManageAddressPhone.Show 1
        Case 4  ' Info
            frmInvoiceManageImportantInfo.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3) & "," & grdSections.TextMatrix(grdSections.row, 4)
            frmInvoiceManageImportantInfo.Show 1
        Case 5  ' PaymentOption
            frmInvoicePaymentOptions.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3)
            frmInvoicePaymentOptions.Show 1
        Case 6  ' PaymentComm
            frmInvoiceRecipientTaxStatement.Tag = grdSections.TextMatrix(grdSections.row, 2) & "," & grdSections.TextMatrix(grdSections.row, 3)
            frmInvoiceRecipientTaxStatement.Show 1
        Case 7  ' GeneralInfo
    End Select
    
    cmdApplyFilter_Click
    grdSections.Refresh
End Sub



Private Sub grdSections_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

        grdSections.ToolTipText = grdSections.TextMatrix(grdSections.MouseRow, grdSections.MouseCol)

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
    End If
    
End Sub

Private Sub lstAffiliate_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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
            If lstCurrency.Selected(i) = True Then sCurrencies = sCurrencies & lstCurrency.ItemData(i) & ","
        Next i
    End If
    If Len(sCurrencies) = 0 Then MsgBox "You must select at least ONE or ALL Currencies", vbCritical, "Currencies"
    
    If Len(sCurrencies) > 1 Then sCurrencies = mId(sCurrencies, 1, Len(sCurrencies) - 1)
End Sub

Private Sub lstCurrency_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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
End Sub
Private Sub lstDepartment_LostFocus()

    sDepartments = "0,"
    If Not lstDepartment.Selected(0) Then
        sDepartments = ""
        For i = 1 To lstDepartment.ListCount - 1
            If lstDepartment.Selected(i) = True Then sDepartments = sDepartments & lstDepartment.ItemData(i) & ","
        Next i
    End If
    If Len(sDepartments) = 0 Then MsgBox "You must select at least ONE or ALL Departments", vbCritical, "Departments"
    If Len(sDepartments) > 1 Then sDepartments = mId(sDepartments, 1, Len(sDepartments) - 1)
End Sub

Private Sub lstDepartment_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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
End Sub
Private Sub lstOffice_LostFocus()

    sOffices = "0,"
    If Not lstOffice.Selected(0) Then
        sOffices = ""
        For i = 1 To lstOffice.ListCount - 1
            If lstOffice.Selected(i) = True Then sOffices = sOffices & lstOffice.ItemData(i) & ","
        Next i
    End If
    If Len(sOffices) = 0 Then MsgBox "You must select at least ONE or ALL Offices", vbCritical, "Offices"
    If Len(sOffices) > 1 Then sOffices = mId(sOffices, 1, Len(sOffices) - 1)
    
    Call SelectListItems(lstOffice, sOffices)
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
End Sub
Private Sub lstAgencyType_LostFocus()

    sAgencyTypes = "0,"
    If Not lstAgencyType.Selected(0) Then
        sAgencyTypes = ""
        For i = 1 To lstAgencyType.ListCount - 1
            If lstAgencyType.Selected(i) = True Then sAgencyTypes = sAgencyTypes & lstAgencyType.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyTypes) = 0 Then MsgBox "You must select at least ONE or ALL Agency Types", vbCritical, "Agency Types"
    If Len(sAgencyTypes) > 1 Then sAgencyTypes = mId(sAgencyTypes, 1, Len(sAgencyTypes) - 1)

    Call SelectListItems(lstAgencyType, sAgencyTypes)
    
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
End Sub
Private Sub lstAgencyChain_LostFocus()

    sAgencyChains = "0,"
    If Not lstAgencyChain.Selected(0) Then
        sAgencyChains = ""
        For i = 1 To lstAgencyChain.ListCount - 1
            If lstAgencyChain.Selected(i) = True Then sAgencyChains = sAgencyChains & lstAgencyChain.ItemData(i) & ","
        Next i
    End If
    If Len(sAgencyChains) = 0 Then MsgBox "You must select at least ONE or ALL Agency Chains", vbCritical, "Agency Chains"
    If Len(sAgencyChains) > 1 Then sAgencyChains = mId(sAgencyChains, 1, Len(sAgencyChains) - 1)

    Call SelectListItems(lstAgencyChain, sAgencyChains)
    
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
    If Len(sCustMarkets) = 0 Then MsgBox "You must select at least ONE or ALL Customer Codes", vbCritical, "Customer Codes"
    If Len(sCustMarkets) > 1 Then sCustMarkets = mId(sCustMarkets, 1, Len(sCustMarkets) - 1)

    Call SelectListItems(lstCustMarket, sCustMarkets)
        
End Sub

Private Sub lstOffice_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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

Private Sub lstSection_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    Dim tPOINT As POINTAPI
    Dim iIndex As Long

    'get the Mouse Cursor Position
    Call GetCursorPos(tPOINT)
    'Convert the Coords to be Relative to the Listbox
    Call ScreenToClient(lstSection.hwnd, tPOINT)
    'Find which Item the Mouse is Over
    iIndex = SendMessage(lstSection.hwnd, LB_ITEMFROMPOINT, 0&, ByVal ((tPOINT.x And &HFF) Or (&H10000 * (tPOINT.Y And &HFF))))
    If iIndex >= 0 Then
        'Extract the List Index
        iIndex = iIndex And &HFF
        'set the Lists ToolTipText
        lstSection.ToolTipText = lstSection.List(iIndex)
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
End Sub
Private Sub lstTourClass_LostFocus()

    sTourClass = "0,"
    If Not lstTourClass.Selected(0) Then
    sTourClass = ""
        For i = 1 To lstTourClass.ListCount - 1
            If lstTourClass.Selected(i) = True Then sTourClass = sTourClass & lstTourClass.ItemData(i) & ","
        Next i
    End If
    If Len(sTourClass) = 0 Then MsgBox "You must select at least ONE or ALL Tour Classifications", vbCritical, "Tour Classifications"
    If Len(sTourClass) > 1 Then sTourClass = mId(sTourClass, 1, Len(sTourClass) - 1)
End Sub

Private Sub lstTourClass_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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
     
End Sub
Private Sub lstTourMarket_LostFocus()

    sTourMarkets = "0,"
    If Not lstTourMarket.Selected(0) Then
        sTourMarkets = ""
        For i = 1 To lstTourMarket.ListCount - 1
            If lstTourMarket.Selected(i) = True Then sTourMarkets = sTourMarkets & lstTourMarket.ItemData(i) & ","
        Next i
    End If
    If Len(sTourMarkets) = 0 Then MsgBox "You must select at least ONE or ALL Tour Markets", vbCritical, "Tour Markets"
    If Len(sTourMarkets) > 1 Then sTourMarkets = mId(sTourMarkets, 1, Len(sTourMarkets) - 1)

    Call SelectListItems(lstTourMarket, sTourMarkets)
    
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
     
End Sub
Private Sub lstPackageType_LostFocus()

    sPackageTypes = "0,"
    If Not lstPackageType.Selected(0) Then
        sPackageTypes = ""
        For i = 1 To lstPackageType.ListCount - 1
            If lstPackageType.Selected(i) = True Then sPackageTypes = sPackageTypes & lstPackageType.ItemData(i) & ","
        Next i
    End If
    If Len(sPackageTypes) = 0 Then MsgBox "You must select at least ONE or ALL Package Types", vbCritical, "Package Types"
    If Len(sPackageTypes) > 1 Then sPackageTypes = mId(sPackageTypes, 1, Len(sPackageTypes) - 1)

    Call SelectListItems(lstPackageType, sPackageTypes)
    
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
     
End Sub
Private Sub lstBrand_LostFocus()

    sBrands = "0,"
    If Not lstBrand.Selected(0) Then
        sBrands = ""
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then sBrands = sBrands & lstBrand.ItemData(i) & ","
        Next i
    End If
    If Len(sBrands) = 0 Then MsgBox "You must select at least ONE or ALL Brands", vbCritical, "Brands"
    If Len(sBrands) > 1 Then sBrands = mId(sBrands, 1, Len(sBrands) - 1)
    
    Call SelectListItems(lstBrand, sBrands)
    
End Sub

Private Sub lstSection_Click()
      
    'Select/Deselect appropriate sections within the list
    If lstSection.ListIndex = 0 Then
        If lstSection.Selected(0) = True Then
            For i = 1 To lstSection.ListCount - 1
                lstSection.Selected(i) = False
            Next i
        lstSection.ListIndex = 0
        End If
    Else
        If lstSection.Selected(lstSection.ListIndex) = True Then lstSection.Selected(0) = False
    End If
   
End Sub

Private Sub lstSection_LostFocus()

    sSections = "0,"
    If Not lstSection.Selected(0) Then
        sSections = ""
        For i = 1 To lstSection.ListCount - 1
            If lstSection.Selected(i) = True Then sSections = sSections & lstSection.ItemData(i) & ","
        Next i
    End If
    If Len(sSections) = 0 Then MsgBox "You must select at least ONE or ALL Sections", vbCritical, "Sections"
    If Len(sSections) > 1 Then sSections = mId(sSections, 1, Len(sSections) - 1)
End Sub
Private Sub lstCustomerCode_Click()
    
    'Select/Deselect appropriate Customer Markets within the list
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
End Sub
Private Sub lstCustomerCode_LostFocus()

    sCustomerCode = "0,"
    If Not lstCustomerCode.Selected(0) Then
        sCustomerCode = ""
        For i = 1 To lstCustomerCode.ListCount - 1
            If lstCustomerCode.Selected(i) = True Then sCustomerCode = sCustomerCode & lstCustomerCode.ItemData(i) & ","
        Next i
    End If
    If Len(sCustomerCode) = 0 Then MsgBox "You must select at least ONE or ALL Customer Codes", vbCritical, "Customer Codes"
    If Len(sCustomerCode) > 1 Then sCustomerCode = mId(sCustomerCode, 1, Len(sCustomerCode) - 1)
End Sub

Private Sub mnuAdd_Click()

End Sub

Private Sub lstTourMarket_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Dim tPOINT As POINTAPI
    Dim iIndex As Long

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

Private Sub mnuSections_Click(Index As Integer)

    If Index = 0 Then frmInvoiceManageAddress.Show 1
    If Index = 1 Then frmInvoiceManageImportantInfo.Show 1
    If Index = 2 Then frmInvoiceLogo.Show 1
    If Index = 3 Then frmInvoiceRecipientTaxStatement.Show 1
    If Index = 4 Then frmInvoicePaymentOptions.Show 1
    If Index = 5 Then frmInvoiceManageAddressPhone.Show 1
    
    cmdApplyFilter_Click
    grdSections.Refresh
    
End Sub

Private Sub CheckDependencies(lstParent As ListBox)
Dim txtSQL$
Dim strValues As String
Dim lstDependant As ListBox
    
    If Not Loading Then
        Select Case lstParent.Name

        Case "lstCustMarket":
            'Set lstDependant = lstAgencyChain
            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
                BuildDependencyQuery(lstCustomerCode, "customer_code") & _
                BuildDependencyQuery(lstCustMarket, "market_code") & _
                " ORDER BY RetailChain"

        Case "lstBrand":
            'Set lstDependant = lstTourMarket
            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
                BuildDependencyQuery(lstBrand, "brand_id") & _
                " ORDER BY TourMarket"

        Case "lstOffice":
            Set lstDependant = lstDepartment
            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
            If Len(txtSQL$) > 0 Then
                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
            End If
            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
                txtSQL$ & " ORDER BY office_name, department"


'        Case "lstTourMarket":
'            Set lstDependant = lstPackageType
'            txtSQL$ = "SELECT DISTINCT pckg_type, PackageType FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND pckg_type <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
'                " ORDER BY PackageType"

'        Case "lstPackageType":
'            Set lstDependant = lstTourClass
'            txtSQL$ = "SELECT DISTINCT tour_classification_id, TourClass FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_classification_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                BuildDependencyQuery(lstTourMarket, "tour_market_id") & _
'                BuildDependencyQuery(lstPackageType, "pckg_type") & _
'                " ORDER BY TourClass"

'        Case "lstCustMarket":
'            Set lstDependant = lstAgencyChain
'            txtSQL$ = "SELECT DISTINCT agency_chain_code, RetailChain FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_chain_code <> 0" & _
'                BuildDependencyQuery(lstCustomerCode, "customer_code") & _
'                BuildDependencyQuery(lstCustMarket, "market_code") & _
'                " ORDER BY RetailChain"
        
'        Case "lstAgencyChain":
'            Set lstDependant = lstAgencyType
'            txtSQL$ = "SELECT DISTINCT agency_code, AgencyType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_code <> 0" & _
'                BuildDependencyQuery(lstCustomerCode, "customer_code") & _
'                BuildDependencyQuery(lstCustMarket, "market_code") & _
'                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
'                " ORDER BY AgencyType"
        
'        Case "lstAgencyType":
'            Set lstDependant = lstAgencyType
'            txtSQL$ = "SELECT DISTINCT agency_subtype_code, AgencySubType FROM dbo.vw_CustomerGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND agency_subtype_code <> 0" & _
'                BuildDependencyQuery(lstCustomerCode, "customer_code") & _
'                BuildDependencyQuery(lstCustMarket, "market_code") & _
'                BuildDependencyQuery(lstAgencyChain, "agency_chain_code") & _
'                BuildDependencyQuery(lstAgencyType, "agency_code") & _
'                " ORDER BY AgencySubType"

'        Case "lstBrand":
'            Set lstDependant = lstTourMarket
'            txtSQL$ = "SELECT DISTINCT tour_market_id, TourMarket FROM dbo.vw_ProductGroupings WHERE usr_uid = '" & secLogonUsrUID & "' AND tour_market_id <> 0" & _
'                BuildDependencyQuery(lstBrand, "brand_id") & _
'                " ORDER BY TourMarket"

'        Case "lstOffice":
'            Set lstDependant = lstDepartment
'            txtSQL$ = BuildDependencyQuery(lstOffice, "department.office_id")
'            If Len(txtSQL$) > 0 Then
'                txtSQL$ = " WHERE" & mId(txtSQL$, 5)
'            End If
'            txtSQL$ = "SELECT department_id, office_name + ' - ' + department FROM dbo.department LEFT JOIN dbo.office ON department.office_id = office.office_id" & _
'                txtSQL$ & " ORDER BY office_name, department"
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
