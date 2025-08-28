VERSION 5.00
Begin VB.Form frmAddAffiliate 
   Caption         =   "Affiliate"
   ClientHeight    =   9000
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   ScaleHeight     =   9000
   ScaleWidth      =   9195
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbCommissionType 
      Height          =   315
      Left            =   5280
      TabIndex        =   37
      Top             =   1080
      Width           =   2415
   End
   Begin VB.ListBox lstCustomerMarket 
      Height          =   735
      Left            =   1320
      Style           =   1  'Checkbox
      TabIndex        =   35
      Top             =   1080
      Width           =   2535
   End
   Begin VB.ComboBox cmbPaymentType 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   33
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   3
      Left            =   7800
      TabIndex        =   31
      Top             =   8160
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   6000
      TabIndex        =   30
      Top             =   8160
      Width           =   1215
   End
   Begin VB.Frame fme 
      Caption         =   "Comments"
      Height          =   1815
      Index           =   2
      Left            =   120
      TabIndex        =   29
      Top             =   6120
      Width           =   8895
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Index           =   10
         Left            =   360
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   14
         Top             =   360
         Width           =   7365
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Address Details"
      Height          =   2415
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   3600
      Width           =   8895
      Begin VB.ComboBox cmbState 
         Height          =   315
         Left            =   5520
         TabIndex        =   13
         Top             =   1800
         Width           =   2220
      End
      Begin VB.ComboBox cmbCountry 
         Height          =   315
         Left            =   1560
         TabIndex        =   12
         Top             =   1800
         Width           =   2775
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   9
         Left            =   6240
         MaxLength       =   50
         TabIndex        =   11
         Top             =   1440
         Width           =   1485
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   8
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   10
         Top             =   1440
         Width           =   3285
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   5
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   7
         Top             =   360
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   6
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   8
         Top             =   720
         Width           =   6165
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   7
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   9
         Top             =   1080
         Width           =   6165
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "State:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   4440
         TabIndex        =   28
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Country:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   27
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ZIP/Postcode:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   4800
         TabIndex        =   26
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "City:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   25
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   24
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   23
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   22
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   5280
      MaxLength       =   50
      TabIndex        =   1
      Top             =   720
      Width           =   1125
   End
   Begin VB.CheckBox chkAffiliateNoRequired 
      Caption         =   "Affiliate Number Required"
      Height          =   255
      Left            =   6600
      TabIndex        =   2
      Top             =   360
      Width           =   2130
   End
   Begin VB.CheckBox chkStatus 
      Caption         =   "Is Active?"
      Height          =   255
      Left            =   5280
      TabIndex        =   3
      Top             =   360
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   0
      Top             =   360
      Width           =   3405
   End
   Begin VB.Frame fme 
      Caption         =   "Contact Details"
      Height          =   1335
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   2160
      Width           =   8895
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   3
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   5
         Top             =   720
         Width           =   3405
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   4
         Left            =   6000
         MaxLength       =   50
         TabIndex        =   6
         Top             =   720
         Width           =   1725
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   2
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   4
         Top             =   360
         Width           =   6165
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Name:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Email:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   19
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Phone:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   5160
         TabIndex        =   18
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Commission Type:"
      Height          =   255
      Left            =   3840
      TabIndex        =   36
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Cust Market:"
      Height          =   255
      Left            =   240
      TabIndex        =   34
      Top             =   1080
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Payment Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   12
      Left            =   -360
      TabIndex        =   32
      Top             =   720
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Commission Rate:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   3600
      TabIndex        =   16
      Top             =   720
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Affiliate Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   -120
      TabIndex        =   15
      Top             =   360
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   11520
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As ..."
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmAddAffiliate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ****************************************************************
' dc-mod APP-3160   2015-09-18  Affiliate Maintenace Page not saving the correct Payment Type
' kt-mod APP-4610   2017-02-20  Odyssey Admin - Affiliate Customer Market
' kt-mod APP-4574   2017-03-03  UK Office to use Affiliate process, several changes required
' ****************************************************************

Dim Loading As Boolean
Dim txtSQL$
Dim cmbCountryLoad As Boolean
Dim cmbStateLoad As Boolean
Dim lstCustomerMarketLoad As Boolean ' APP-4610
Dim market_code As Integer ' APP-4610

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    If Index = 0 Then
        gSAVEAS = False
    End If
    Call flemnu_Click(Index)
End Sub

Private Sub chkAffiliateNoRequired_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub chkStatus_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbCountry_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbCountry_KeyPress(KeyAscii As Integer)
    If Not Loading Then
        If KeyAscii = 13 Then
            If cmbCountry.ListIndex >= 0 Then Exit Sub
            If Len(Trim(cmbCountry.Text)) <= 0 Then Exit Sub
            txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbCountry.Text)) & "%' ORDER by RTRIM(country_name)"
            Call LoadBox(cmbCountry, txtSQL$, 0)
            cmbState.ListIndex = -1
            cmbState.Text = ""
        End If
    End If
End Sub

Private Sub cmbCountry_LostFocus()
    If Not Loading Then
        
        If cmbCountry.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbCountry.Text)) <= 0 Then Exit Sub
        
        txtSQL$ = "SELECT DISTINCT country_id, RTRIM(country_name) FROM dbo.country (nolock) WHERE country_name like '" & Trim(FixQuote(cmbCountry.Text)) & "%' ORDER by RTRIM(country_name)"
        Call LoadBox(cmbCountry, txtSQL$, 0)
        
        If cmbCountry.ListCount > 0 Then Load_cmbState

'        cmbState.ListIndex = -1
'        cmbState.Text = ""
    End If
End Sub
' APP-4574 Start
'Private Sub cmbCustomerMarket_Change()
'
'    flemnu(0).enabled = True
'    btnsel(0).enabled = True
'End Sub


Private Sub lstCustomerMarket_Click()


Dim i As Integer

    If lstCustomerMarket.ListIndex = 0 Then
        For i = 1 To lstCustomerMarket.ListCount - 1
            If lstCustomerMarket.Selected(0) = True Then
                lstCustomerMarket.Selected(i) = True
            Else
                lstCustomerMarket.Selected(i) = False
            End If
        Next i
    End If
    
    btnsel(0).enabled = True
    
End Sub
' APP-4574 End
    
' APP-4610 Start
'Private Sub cmbCustomerMarket_DropDown()
'Dim prevCustomerMarket As Integer
'    If cmbCustomerMarketLoad = False Then
'        'Save value of previous entry
'        prevCustomerMarket = 0
'        If cmbCustomerMarket.ListIndex > -1 Then
'            If cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) > 0 Then
'                prevCustomerMarket = cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex)
'            End If
'        End If
'        cmbCustomerMarketLoad = True
'        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER MARKET' order by description"
'        Call LoadBox(cmbCustomerMarket, txtSQL$, 0)
'        'Reset to previous selection
'        Call ChooseItem(cmbCustomerMarket, prevCustomerMarket)
'    End If
'End Sub
' APP-4574
'Private Sub lstCustomerMarket_KeyDown(KeyCode As Integer, Shift As Integer)
'Dim prevCustomerMarket As Integer
'    If lstCustomerMarketLoad = False Then
'        'Save value of previous entry
'        prevCustomerMarket = 0
'        If cmbCustomerMarket.ListIndex > -1 Then
'            If cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex) > 0 Then
'                prevCustomerMarket = cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex)
'            End If
'        End If
'        lstCustomerMarketLoad = True
'        txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'CUSTOMER MARKET' order by description"
'        Call LoadBox_wText(cmbCustomerMarket, txtSQL$, 0, " ")
'        'Reset to previous selection
'        Call ChooseItem(cmbCustomerMarket, prevCustomerMarket)
'    End If
'End Sub
' APP-4574 End
Private Sub cmbPaymentType_Click()
    If cmbPaymentType.ItemData(cmbPaymentType.ListIndex) = 0 Then
        txtItem(1).enabled = True
    Else
        txtItem(1).enabled = False
    End If
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbState_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbState_KeyDown(KeyCode As Integer, Shift As Integer)
        If Trim(cmbCountry.Text) = "UNITED KINGDOM" And KeyCode = 46 Then cmbState.clear
        btnsel(0).enabled = True
End Sub

Private Sub cmbState_KeyPress(KeyAscii As Integer)
        If Loading Then Exit Sub
        btnsel(0).enabled = True
        If Trim(cmbCountry.Text) = "UNITED KINGDOM" Then cmbState.clear
        If cmbCountry.ListIndex < 0 Then Exit Sub
        If KeyAscii = 13 Then
            If cmbState.ListIndex >= 0 Then Exit Sub
            If Len(Trim(cmbState.Text)) <= 0 Then Exit Sub
            txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbState.Text)) & "%' ORDER BY state_name"
            Call LoadBox(cmbState, txtSQL$, 0)
        End If

End Sub

Private Sub cmbState_LostFocus()
    If Not Loading Then
        If cmbCountry.ListIndex < 0 Then Exit Sub
        If cmbState.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbState.Text)) <= 0 Then Exit Sub
        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & " AND state_name LIKE '" & Trim(FixQuote(cmbState.Text)) & "%' ORDER BY state_name"
        Call LoadBox(cmbState, txtSQL$, 0)
    End If
End Sub

Private Sub Load_cmbState()

        txtSQL$ = "SELECT state_id, state_name FROM dbo.state (nolock) WHERE country_id = " & cmbCountry.ItemData(cmbCountry.ListIndex) & "  ORDER BY state_name"
        Call LoadBox(cmbState, txtSQL$, 0)

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim rcom$
Dim rval&

Dim affiliate_id As Long
Dim state_id As Integer
Dim country_id As Integer
Dim payment_type As Integer
Dim Commission_Type As Integer ' APP-4574
Dim affiliateNoRequired As Integer
Dim isActive As Integer

Dim rc As Long
Dim sMessage As String

Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim iCM     As Integer

    gCHANGE = False
    
    Select Case Index
    Case 0:  'save
        
        'Validate name is entered
        If Len(Trim(txtItem(0).Text)) <= 0 Then
            MsgBox "Enter a NAME before Saving.", vbExclamation, GetAppTitle
            txtItem(0).SetFocus
            Exit Sub
        End If
        
        ' APP-4610 Start
        'Validate customer market is entered
        iCM = 0
        For i = 1 To lstCustomerMarket.ListCount - 1
            If lstCustomerMarket.Selected(i) = True Then
                iCM = 1
                Exit For
            End If
        Next i
        If iCM = 0 Then
            MsgBox "Select a Customer Market before Saving.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        'Save customer market code
'        If cmbCustomerMarket.ListIndex > -1 Then
'            market_code = Format(cmbCustomerMarket.ItemData(cmbCustomerMarket.ListIndex))
'        Else
'            market_code = Format(0)
'        End If
        ' APP-4610 End
        
        'Validate commission rate is entered
        'If Trim(txtItem(1)) = "" Then
        '    MsgBox "Enter a COMMISSION RATE before saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If
        
        'Validate contact name is entered
        'If Trim(txtItem(2)) = "" Then
        '    MsgBox "Enter a CONTACT NAME before saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If
        
        ' Validate Contact email address
        If Len(Trim$(txtItem(3))) > 0 Then
            If ValidateEmailAddress(txtItem(3), sMessage) = False Then
                Call MsgBox("Contact Email Address Error - " & sMessage, vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        'Validate phone number is entered
        'If Trim(txtItem(4)) = "" Then
        '   MsgBox "Enter a PHONE NUMBER before saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If

        'Validate location address is entered
        'If Trim(txtItem(5).Text) = "" And Trim(txtItem(6).Text) = "" Then
        '    MsgBox "Enter a LOCATION ADDRESS before Saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If
        
        'Validate location city is entered
        'If Trim(txtItem(8).Text) = "" Then
        '    MsgBox "Enter a LOCATION CITY before Saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If
        
        'Validate location state is entered
        'If cmbState.ListCount > 0 Then
        '    If Trim(cmbState.Text) = "" Then
        '        MsgBox "A valid LOCATION STATE must be selected before Saving.", vbExclamation, GetAppTitle
        '        Exit Sub
        '    End If
        'End If

        'Validate country is entered
        'If cmbCountry.ListIndex < 0 Then
        '    MsgBox "Enter a LOCATION COUNTRY before saving.", vbExclamation, GetAppTitle
        '    Exit Sub
        'End If
        
        ' Save Affiliate number required
        If chkAffiliateNoRequired.Value = 1 Then
            affiliateNoRequired = 1
        Else
            affiliateNoRequired = 0
        End If
        
        ' Save Status
        If chkStatus.Value = 1 Then
            isActive = 1
        Else
            isActive = 0
        End If
        
        'Save location state
        If cmbState.ListIndex > -1 Then
            state_id = Format(cmbState.ItemData(cmbState.ListIndex))
        Else
            state_id = Format(0)
        End If
        
        'Save location country
        If cmbCountry.ListIndex > -1 Then
            country_id = Format(cmbCountry.ItemData(cmbCountry.ListIndex))
        Else
            country_id = Format(0)
        End If
        
        'Save payment type
        If cmbPaymentType.ListIndex > -1 Then
            payment_type = Format(cmbPaymentType.ItemData(cmbPaymentType.ListIndex))
        Else
            payment_type = Format(0)
        End If
        ' APP-4574 Start
        'Save Affiliate type
        If cmbCommissionType.ListIndex > -1 Then
            Commission_Type = Format(cmbCommissionType.ItemData(cmbCommissionType.ListIndex))
        Else
            Commission_Type = Format(0)
        End If
        ' Remove all the existing customer markets and then write out the current ones selected
        If Trim(Me.Tag) <> "" Then
            txtSQL$ = "Delete AffiliateMarkets where AffiliateID = " & Me.Tag
            For i = 1 To lstCustomerMarket.ListCount - 1
                If lstCustomerMarket.Selected(i) = True Then txtSQL$ = txtSQL$ & "; Insert into AffiliateMarkets (AffiliateID, MarketCode) values (" & Me.Tag & "," & lstCustomerMarket.ItemData(i) & ")"
            Next i
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
                'Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            End If
        End If
        ' APP-4574 End
        
        'Update current customer
        If gMODIFY Then
            '***build transaction
            txtSQL$ = "UPDATE dbo.affiliate SET [AffiliateName] = '" & FixQuote(Trim(txtItem(0).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Street1] = '" & FixQuote(Trim(txtItem(5).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Street2] = '" & FixQuote(Trim(txtItem(6).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Street3] = '" & FixQuote(Trim(txtItem(7).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Suburb] = '" & FixQuote(Trim(txtItem(8).Text)) & "', "
            txtSQL$ = txtSQL$ & "[StateId] = " & state_id & ", "
            txtSQL$ = txtSQL$ & "[Postcode] = '" & FixQuote(Trim(txtItem(9).Text)) & "', "
            txtSQL$ = txtSQL$ & "[CountryId] = " & country_id & ", "
            txtSQL$ = txtSQL$ & "[EmailAddress] = '" & FixQuote(Trim(txtItem(3).Text)) & "', "
            txtSQL$ = txtSQL$ & "[ContactName] = '" & FixQuote(Trim(txtItem(2).Text)) & "', "
            txtSQL$ = txtSQL$ & "[ContactPhone] = '" & FixQuote(Trim(txtItem(4).Text)) & "', "
            txtSQL$ = txtSQL$ & "[AffiliateNumberRequired] = " & affiliateNoRequired & ", "
            txtSQL$ = txtSQL$ & "[AffiliateCommissionRate] = '" & FixQuote(Trim(txtItem(1).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Comments] = '" & FixQuote(Trim(txtItem(10).Text)) & "', "
            txtSQL$ = txtSQL$ & "[Status] = " & isActive & ", "
            txtSQL$ = txtSQL$ & "[PaymentType] = " & payment_type & ", "
            txtSQL$ = txtSQL$ & "[ModifiedBy] = '" & FixQuote(gUSRID) & "', "
            txtSQL$ = txtSQL$ & "[ModifiedDate] = GETDATE(), "
            txtSQL$ = txtSQL$ & "[customer_market] = " & market_code & ", "
            txtSQL$ = txtSQL$ & "[CommissionType] = " & Commission_Type
            txtSQL$ = txtSQL$ & " WHERE [AffiliateId] = " & Me.Tag
        Else    'Add new customer to database
            'Retrieve next available customer#
            rval& = GetId("AFFILIATE")
            If rval& Then
                Me.Tag = rval&
                affiliate_id = Me.Tag
                
                txtSQL$ = "INSERT INTO [dbo].[Affiliate] ([AffiliateId],[AffiliateName],[Street1],[Street2],[Street3],[Suburb],[StateId],[Postcode],[CountryId],[EmailAddress], "
                txtSQL$ = txtSQL$ & "[ContactName],[ContactPhone],[AffiliateNumberRequired],[AffiliateCommissionRate],[Comments],[Status],[PaymentType],[CreatedBy],[CreatedDate],[ModifiedBy],[ModifiedDate], [customer_market], [CommissionType]) "
                txtSQL$ = txtSQL$ & "VALUES (" & affiliate_id & ", "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(0).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(5).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(6).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(7).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(8).Text)) & "', "
                txtSQL$ = txtSQL$ & "" & state_id & ", "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(9).Text)) & "', "
                txtSQL$ = txtSQL$ & "" & country_id & ", "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(3).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(2).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(4).Text)) & "', "
                txtSQL$ = txtSQL$ & "" & affiliateNoRequired & ", "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(1).Text)) & "', "
                txtSQL$ = txtSQL$ & "'" & FixQuote(Trim(txtItem(10).Text)) & "', "
                txtSQL$ = txtSQL$ & "" & isActive & ", "
                txtSQL$ = txtSQL$ & "" & payment_type & ", "
                txtSQL$ = txtSQL$ & "'" & FixQuote(gUSRID) & "', "
                txtSQL$ = txtSQL$ & "GETDATE(), "
                txtSQL$ = txtSQL$ & "'" & FixQuote(gUSRID) & "', "
                txtSQL$ = txtSQL$ & "GETDATE(), "
                ' APP-4574 Start
                txtSQL$ = txtSQL$ & market_code & ", "
                txtSQL$ = txtSQL$ & Commission_Type
                txtSQL$ = txtSQL$ & " ); "
                For i = 1 To lstCustomerMarket.ListCount - 1
                    If lstCustomerMarket.Selected(i) = True Then txtSQL$ = txtSQL$ & "; Insert into AffiliateMarkets (AffiliateID, MarketCode) values (" & affiliate_id & "," & lstCustomerMarket.ItemData(i) & ")"
                Next i
                ' APP-4574 End
            Else
                Call MsgBox("Unable to assign an ID.  Your data has NOT been Saved.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
       
        'execute transaction
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
            'Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            gCHANGE = True
        End If
                
        If gCHANGE = True Then
            sMessage = "Your data has been successfully Saved."
        Else
            sMessage = "ERROR:  Your data has not saved successfully."
        End If
        Call MsgBox(sMessage, vbExclamation, GetAppTitle)

    Case 1:   'save as
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Name:"
            .BoxDataType = ibxText
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If rcom$ <> "" Then
                'set field value
                txtItem(0).Text = rcom$
                gMODIFY = False
                gSAVEAS = True
                Call flemnu_Click(0)   'save option
            End If
        End If
    End Select
    Me.Hide
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim rcds&

    If Loading Then
        ' APP-4574 Start
        If Trim(Me.Tag) <> "" Then
            ' Set what Customer Markets have already been selected
            txtSQL$ = "SELECT MarketCode FROM AffiliateMarkets WHERE AffiliateID = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do Until RECSET(0).EOF = True
                    For i = 0 To lstCustomerMarket.ListCount - 1
                        'lstCustomerMarket.ListIndex = i
                        If lstCustomerMarket.ItemData(i) = RECSET(0)("MarketCode") Then
                            lstCustomerMarket.Selected(i) = True
                        End If
                    Next i
                    RECSET(0).MoveNext
                Loop
            End If
        End If
        ' APP-4574 End
        If gMODIFY Then
            flemnu(1).enabled = True
            'NB - If a new field is inserted into this statement it must go into the correct position in the list
            'ie. textbox with index 10 must be the 10th field in the select statement
            'Also, text box entries are placed first within the statement (before 'payment' in this case)
            txtSQL = "select [AffiliateName],[AffiliateCommissionRate],[ContactName],[EmailAddress],[ContactPhone],[Street1],[Street2], "
            txtSQL = txtSQL & "[Street3],[Suburb],[Postcode],[Comments],[CountryId],[Country],[StateId],[State],[AffiliateNumberRequired],[Status],[PaymentType],[customer_market],[customer_market_desc], [CommissionType]" ' APP-4610, ' APP-4574
            txtSQL = txtSQL & " from [dbo].[affiliate_view] (nolock) where affiliateid = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'Store original customer name
                txtItem(0).Tag = FixQuote(Trim(RECSET(0)("AffiliateName")))
                For i = 0 To 10
                    If i <> 19 Then
                        If vb6IsNull(RECSET(0).fields(i).Value) Then
                            txtItem(i).Text = ""
                        Else
                            txtItem(i).Text = RECSET(0).fields(i).Value
                        End If
                    End If
                Next i
                
                If Not vb6IsNull(RECSET(0)("CountryId")) And RECSET(0)("CountryId") <> 0 Then
                    cmbCountry.AddItem RECSET(0)("Country")
                    cmbCountry.ItemData(cmbCountry.NewIndex) = RECSET(0)("CountryId")
                    cmbCountry.ListIndex = cmbCountry.NewIndex
                    'Call ChooseItem(cmbLocCountry, RECSET(0)("country_id"))
                End If
                If Not vb6IsNull(RECSET(0)("StateId")) And RECSET(0)("StateId") <> 0 Then
                    cmbState.AddItem RECSET(0)("State")
                    cmbState.ItemData(cmbState.NewIndex) = RECSET(0)("StateId")
                    cmbState.ListIndex = cmbState.NewIndex
                    'Call ChooseItem(cmbLocstate, RECSET(0)("state_id"))
                End If
                If vb6IsNull(RECSET(0)("AffiliateNumberRequired")) Then
                    chkAffiliateNoRequired.Value = 0
                Else
                    chkAffiliateNoRequired.Value = RECSET(0)("AffiliateNumberRequired")
                End If
                If vb6IsNull(RECSET(0)("Status")) Then
                    chkStatus.Value = 0
                Else
                    chkStatus.Value = RECSET(0)("Status")
                End If
                ' APP-3160
                If Not vb6IsNull(RECSET(0)("PaymentType")) Then ' And RECSET(0)("PaymentType") <> 0 Then
                    'cmbPaymentType.ListIndex = RECSET(0)("PaymentType")
                    Call ChooseItem(cmbPaymentType, RECSET(0)("PaymentType"))
                End If
                ' END
'                ' APP-4610 Start
'                If Not vb6IsNull(RECSET(0)("customer_market")) And RECSET(0)("customer_market") <> 0 Then
'                    cmbCustomerMarket.AddItem RECSET(0)("customer_market_desc")
'                    cmbCustomerMarket.ItemData(cmbCustomerMarket.NewIndex) = RECSET(0)("customer_market")
'                    cmbCustomerMarket.ListIndex = cmbCustomerMarket.NewIndex
'                End If
'                ' APP-4610 End
                ' APP-4574 Start
                If Not vb6IsNull(RECSET(0)("CommissionType")) Then ' And RECSET(0)("CommissionType") <> 0 Then
                    'cmbPaymentType.ListIndex = RECSET(0)("PaymentType")
                    Call ChooseItem(cmbCommissionType, RECSET(0)("CommissionType"))
                End If
                ' APP-4574 End
           End If
        Else
                txtItem(1).Text = 0
        End If

        Loading = False     'form is loaded and now ready to display
    End If

End Sub

Private Sub Form_Load()
Dim i As Integer
       
    Loading = True

    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
    btnsel(0).enabled = False
    
    'setup tab strip control
    'fme(1).enabled = True
    'fme(1).Visible = True
    'For i = 2 To tabStrip.tabs.count
    '    fme(i).enabled = False
    '    fme(i).Visible = False
    'Next i
    'fme(1).ZOrder 0
    
    'Hide sales rep areas
    'lbl(33).Visible = False
    'lstAreas.Visible = False
    
    cmbCountryLoad = False
    cmbStateLoad = False
    
    'optPay(0).Value = True
    'txtItem(19).enabled = False
    'chk(0).enabled = False
    'txtItem(21).enabled = False
    'txtItem(22).enabled = False
    'txtItem(23).enabled = False

    'lblWebLogin.Caption = ""
    
    cmbPaymentType.clear
    txtSQL$ = "SELECT id, description from " & _
        "dbo.lookup where type = 'AFFILIATE PAYMENT TYPE' " & _
        "order by description"
    Call LoadBox(cmbPaymentType, txtSQL$, 0)

    ' APP-4574 Start
    'Load all Customer Markets
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER MARKET' AND id > 0 ORDER BY description"
    Call LoadBox_wText(lstCustomerMarket, txtSQL$, 0, vALL)

    lstCustomerMarketLoad = False ' APP-4610
    
    cmbCommissionType.clear
    txtSQL$ = "SELECT id, description from " & _
        "dbo.lookup where type = 'COMMISSION TYPE' " & _
        " and id = 0 or description like 'AFF %' order by description"
    Call LoadBox(cmbCommissionType, txtSQL$, 0)
    ' APP-4574 End
     
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub ldrmnu_click(Index As Integer)
Dim i As Integer
Dim rc As Integer
Dim rcds&

    If Val(Me.Tag) <= 0 Then
        Call MsgBox("Customer must be saved first!", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If Index = 0 Then
    
    End If
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    ' Feature #1620 KT - No longer validating phone numbers because of SalesForce, comment out code
'    Select Case Index
'        '12 - 1st Phone
'        '13 - 2nd Phone
'        '14 - Fax Number
'        '15 - Home Phone
'        '26 - Account Phone
'        '27 - Account Fax
'        Case 12, 13, 14, 15, 26, 27
'            'Allow these keys...
'            'KeyAscii Values :
'            '8 - Backspace
'            '9 - Tab
'            '32 - Space
'            '43 - Plus Sign
'            '48...57 - Numerics(0...9)
'            If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 32 Or KeyAscii = 43 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
'                KeyAscii = KeyAscii
'            Else
'                KeyAscii = 0
'            End If
'        Case 5, 6, 10, 11
'            KeyAscii = cv.UCaseAscii(KeyAscii)
'    End Select
End Sub

' dc-mod #1649
Private Function ValidateEmailAddress(sEmailAddress As String, sError As String) As Boolean

    ' Feature #1620 KT
    ' Validation rules for Email Address

    'Include one and only one ‘@’ character
    'There must be a minimum 1 character in front of the ‘@’
    'There must be a minimum 1 fullstop after the ‘@’
    'There must be a minimum 1 character between the’@’ and the fullstop.
    'No spaces, commas, semicolons, or colons should be allowed

    Dim i       As Integer
    Dim iCount  As Integer
    Dim iCount1 As Integer
    
    ValidateEmailAddress = True
    sError = ""
    
    iCount = 0
    iCount1 = 0
    
    For i = 1 To Len(sEmailAddress)
        If mId(sEmailAddress, i, 1) = "@" Then iCount = iCount + 1
        If iCount > 1 Then
            sError = "More than one @ in address"
            Exit For
        End If
    Next
    
    If iCount = 0 Then
        sError = "Must contain at least one @ sign"
    Else
        'There must be a minimum 1 character in front of the ‘@’
        iCount = InStr(1, sEmailAddress, "@")
        If iCount < 2 Then
            sError = "There must be a minimum 1 character in front of the @ sign"
        End If
        
        'There must be a minimum 1 fullstop after the ‘@’
        If InStr(iCount, sEmailAddress, ".") = 0 Then
            sError = "There must be a minimum 1 fullstop after the @ sign"
        End If
        
        'There must be a minimum 1 character between the’@’ and the fullstop.
         For i = iCount To Len(sEmailAddress)
            If mId(sEmailAddress, i, 1) = "." Then
                If iCount1 = 1 Then
                    sError = "There must be a minimum 1 character between the @ sign and the fullstop"
                    Exit For
                End If
            End If
            iCount1 = iCount1 + 1
        Next
        
        'No spaces, commas, semicolons, or colons should be allowed
        If InStr(Trim(sEmailAddress), " ") > 0 Then
            sError = "Contains spaces"
        End If
    
       If InStr(sEmailAddress, ",") > 0 Then
           sError = "Contains comma"
       End If

        If InStr(sEmailAddress, ":") > 0 Then
            sError = "Contains colon"
        End If
    
        If InStr(sEmailAddress, ";") > 0 Then
            sError = "Contains semicolon"
        End If
    End If
    
    If Not VerifyEmail(sEmailAddress) Then
        sError = "Contains invalid format"
    End If
    
    If Trim(sError) <> "" Then ValidateEmailAddress = False

End Function

Public Function VerifyEmail(email As String) As Boolean
    Dim objRE
    Set objRE = New RegExp
    
    With objRE
        .Pattern = "^[a-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[a-z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$"
        .IgnoreCase = True
        .Global = True
    End With
    
    VerifyEmail = objRE.Test(email)
End Function
' end

