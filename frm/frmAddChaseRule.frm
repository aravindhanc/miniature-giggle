VERSION 5.00
Begin VB.Form frmAddChaseRule 
   Caption         =   "Add Chase Rule"
   ClientHeight    =   5970
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   6375
   LinkTopic       =   "Form1"
   ScaleHeight     =   5970
   ScaleWidth      =   6375
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   1680
      TabIndex        =   24
      Top             =   4920
      Width           =   615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1680
      TabIndex        =   23
      Top             =   4560
      Width           =   615
   End
   Begin VB.ComboBox cmbAgChain 
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Text            =   "cmbAgChain"
      Top             =   1200
      Width           =   2775
   End
   Begin VB.CommandButton btnSelPckg 
      Caption         =   "Select Package"
      Height          =   375
      Left            =   4680
      TabIndex        =   8
      Top             =   2760
      Width           =   1455
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Text            =   "cmbComp"
      Top             =   120
      Width           =   2775
   End
   Begin VB.CheckBox chk 
      Caption         =   "Oversold Only"
      Height          =   255
      Index           =   0
      Left            =   1680
      TabIndex        =   10
      Top             =   4200
      Width           =   2535
   End
   Begin VB.CheckBox chk 
      Caption         =   "Customer on Credit"
      Height          =   255
      Index           =   1
      Left            =   1680
      TabIndex        =   9
      Top             =   3840
      Width           =   2415
   End
   Begin VB.ComboBox cmbPckg 
      Height          =   315
      Left            =   1680
      TabIndex        =   13
      Text            =   "cmbPckg"
      Top             =   3120
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.ComboBox cmbCustType 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Text            =   "cmbCustType"
      Top             =   840
      Width           =   2775
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Cancel"
      Height          =   435
      Index           =   2
      Left            =   3120
      TabIndex        =   12
      Top             =   5400
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   435
      Index           =   0
      Left            =   1800
      TabIndex        =   11
      Top             =   5400
      Width           =   1095
   End
   Begin VB.ComboBox cmbTourClass 
      Height          =   315
      Left            =   1680
      TabIndex        =   7
      Text            =   "cmbTourClass"
      Top             =   2760
      Width           =   2775
   End
   Begin VB.ComboBox cmbBrand 
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Text            =   "cmbBrand"
      Top             =   1680
      Width           =   2775
   End
   Begin VB.ComboBox cmbTourMarket 
      Height          =   315
      Left            =   1680
      TabIndex        =   6
      Text            =   "cmbTourMarket"
      Top             =   2400
      Width           =   2775
   End
   Begin VB.ComboBox cmbPckgType 
      Height          =   315
      Left            =   1680
      TabIndex        =   5
      Text            =   "cmbPckgType"
      Top             =   2040
      Width           =   2775
   End
   Begin VB.ComboBox cmbCustMkt 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Text            =   "cmbCustMkt"
      Top             =   480
      Width           =   2775
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Cancel Cutoff:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   4920
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Email Cutoff:"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   4560
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Agency Chain:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   22
      Top             =   1230
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Package:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   21
      Top             =   3150
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Type:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   20
      Top             =   870
      Width           =   1455
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6360
      Y1              =   5280
      Y2              =   5280
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   6360
      Y1              =   5265
      Y2              =   5265
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   150
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Class:"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   18
      Top             =   2790
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Market:"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   17
      Top             =   2430
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Package Type:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   16
      Top             =   2070
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Brand:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   15
      Top             =   1710
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Market:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   14
      Top             =   510
      Width           =   1455
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddChaseRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean

Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub btnSelPckg_Click()

    Call load_packages

End Sub

Private Sub chk_Click(Index As Integer)

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbAgChain_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbBrand_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbComp_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub


Private Sub cmbCustMkt_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbCustType_Click()

    If Loading Then Exit Sub
    
    If cmbCustType.ItemData(cmbCustType.ListIndex) = 1 Then
        cmbAgChain.enabled = False
    Else
        cmbAgChain.enabled = True
    End If
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub


Private Sub cmbPckg_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbPckgType_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbTourClass_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbTourMarket_Click()
    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim txtType$
Dim custMarket As Integer
Dim agChain As Integer
Dim custType As Integer
Dim brand As Integer
Dim pckgType As Integer
Dim tourMarket As Integer
Dim tourClass As Integer
Dim pckg As Long
Dim oversold
Dim onCredit
Dim invalid As Boolean

    Select Case Index
    Case 0:     'save
        For i = 0 To 1
            If Not IsNumeric(txtItem(i)) Or Val(txtItem(i)) < 0 Then
                Call MsgBox("A number >= 0 must be entered in this field.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
        
        'Validate package is within the specified criteria
                
        custMarket = cmbCustMkt.ItemData(cmbCustMkt.ListIndex)
        custType = cmbCustType.ItemData(cmbCustType.ListIndex)
        agChain = cmbAgChain.ItemData(cmbAgChain.ListIndex)
        brand = cmbBrand.ItemData(cmbBrand.ListIndex)
        pckgType = cmbPckgType.ItemData(cmbPckgType.ListIndex)
        tourMarket = cmbTourMarket.ItemData(cmbTourMarket.ListIndex)
        tourClass = cmbTourClass.ItemData(cmbTourClass.ListIndex)
        If cmbPckg.ListIndex < 0 Then
            pckg = 0
        Else
            pckg = cmbPckg.ItemData(cmbPckg.ListIndex)
        End If
        
        If chk(0).Value = vbChecked Then
            oversold = 1
        Else
            oversold = 0
        End If
        If chk(1).Value = vbChecked Then
            onCredit = 1
        Else
            onCredit = 0
        End If
        
        'Validate package is within the specified criteria
        If pckg > 0 Then
            txtSQL = "SELECT package_id FROM package_header WHERE package_id = " & pckg
            If brand > 0 Then
                txtSQL = txtSQL & " AND brand_id = " & brand
            End If
            If pckgType > 0 Then
                txtSQL = txtSQL & " AND pckg_type = " & pckgType
            End If
            If tourMarket > 0 Then
                txtSQL = txtSQL & " AND tour_market_id = " & tourMarket
            End If
            If tourClass > 0 Then
                txtSQL = txtSQL & " AND tour_classification_id = " & tourClass
            End If
            invalid = True
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                If Not IsNull(RECSET(0)("package_id")) Then
                    invalid = False
                End If
            End If
            If invalid Then
                Call MsgBox("Package is not within the Package criteria selected above.  Please choose another package", vbOKOnly, "Error")
                cmbBrand.SetFocus
                Exit Sub
            End If
        End If
        
        If gMODIFY Then
            txtSQL$ = "UPDATE chase_rule SET rule_type = '" & Me.Tag & "', company = " & cmbComp.ItemData(cmbComp.ListIndex) & ", customer_market = " & custMarket & ", agency_chain = " & agChain & ", customer_type = " & custType & ", brand_id = " & brand & ", pckg_type = " & pckgType & ", tour_market_id = " & tourMarket & ", tour_classification_id = " & tourClass & " , package_id = " & pckg & ",oversold = " & oversold & ", on_credit = " & onCredit & ", email_cutoff = " & Val(txtItem(0).Text) & ", cancel_cutoff = " & Val(txtItem(1).Text) & ""
            txtSQL$ = txtSQL$ & " WHERE rule_type = '" & Me.Tag & "' AND company = " & cmbComp.Tag & " AND customer_market = " & cmbCustMkt.Tag & " AND agency_chain = " & cmbAgChain.Tag & " AND customer_type = " & cmbCustType.Tag & " AND brand_id = " & cmbBrand.Tag & " AND pckg_type = " & cmbPckgType.Tag & " AND tour_market_id = " & cmbTourMarket.Tag & " AND tour_classification_id = " & cmbTourClass.Tag & "  AND package_id = " & cmbPckg.Tag & " "
        Else
            txtSQL$ = "SELECT * FROM chase_rule WHERE company = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND customer_market = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & " AND agency_chain = " & agChain & " AND customer_type = " & custType & " AND brand_id = " & brand & " AND pckg_type = " & pckgType & " AND tour_market_id = " & tourMarket & " AND tour_classification_id = " & tourClass
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Call MsgBox("The rule you are creating already exists.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "INSERT INTO chase_rule (rule_type, company, customer_market, agency_chain, customer_type, brand_id, pckg_type, tour_market_id, tour_classification_id, package_id, oversold, on_credit, email_cutoff, cancel_cutoff)"
            txtSQL$ = txtSQL$ & " VALUES ('" & Me.Tag & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", " & custMarket & "," & agChain & " , " & custType & ", " & brand & ", " & pckgType & ", " & tourMarket & ", " & tourClass & "," & pckg & ", " & oversold & "," & onCredit & ", " & Val(txtItem(0).Text) & ", " & Val(txtItem(1).Text) & ")"
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        gCHANGE = True
    
    Case 2:     'cancel
    
    End Select
    Unload Me

End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Loading Then
        If gMODIFY Then
            Call ChooseItem(cmbComp, Val(cmbComp.Tag))
            Call ChooseItem(cmbCustMkt, Val(cmbCustMkt.Tag))
            Call ChooseItem(cmbCustType, Val(cmbCustType.Tag))
            Call ChooseItem(cmbAgChain, Val(cmbAgChain.Tag))
            Call ChooseItem(cmbBrand, Val(cmbBrand.Tag))
            Call ChooseItem(cmbPckgType, Val(cmbPckgType.Tag))
            Call ChooseItem(cmbTourMarket, Val(cmbTourMarket.Tag))
            Call ChooseItem(cmbTourClass, Val(cmbTourClass.Tag))
            Call load_packages
            Call ChooseItem(cmbPckg, Val(cmbPckg.Tag))
            If Val(chk(0).Tag) = 0 Then
                chk(0).Value = vbUnchecked
            Else
                chk(0).Value = vbChecked
            End If
            If Val(chk(1).Tag) = 0 Then
                chk(1).Value = vbUnchecked
            Else
                chk(1).Value = vbChecked
            End If
            txtItem(0).Text = Val(txtItem(0).Tag)
            txtItem(1).Text = Val(txtItem(1).Tag)
        End If
    End If
    btnSel(0).enabled = False
    flemnu(0).enabled = False
    Loading = False
End Sub

Private Sub Form_Load()
Dim txtSQL$
   
    gCHANGE = False
    Loading = True
    'load companies
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox_wText(cmbComp, txtSQL$, 0, vALL)
   
    'load customer markets
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER MARKET' order by description"
    Call LoadBox_wText(cmbCustMkt, txtSQL$, 0, vALL)
    
    'load customer types
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'CUSTOMER' order by description"
    Call LoadBox_wText(cmbCustType, txtSQL$, 0, vALL)
   
    'load agency chains
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'AGENCY CHAIN' order by description"
    Call LoadBox_wText(cmbAgChain, txtSQL$, 0, vALL)
    
    'load brands
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(cmbBrand, txtSQL, 0, "[All] - Excludes Daytours")
    
    'load product types
    txtSQL$ = "select id, description from lookup where id > 1 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(cmbPckgType, txtSQL, 0, vALL)
    
    'load tour markets
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(cmbTourMarket, txtSQL, 0, vALL)
    
    'load tour classification
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(cmbTourClass, txtSQL, 0, vALL)
    
    chk(0).Value = vbUnchecked
    chk(1).Value = vbUnchecked
    txtItem(0).Text = 0
    txtItem(1).Text = 0
    
End Sub


Private Sub txtitem_Change(Index As Integer)

    btnSel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index).Text)
    
End Sub

Private Sub load_packages()
Dim txtSQL As String
Dim txtSQL2 As String

    txtSQL = "SELECT package_id, pckg_description FROM package_header"
    If cmbBrand.ItemData(cmbBrand.ListIndex) > 0 Then
        txtSQL2 = txtSQL2 & " AND brand_id = " & cmbBrand.ItemData(cmbBrand.ListIndex)
    End If
    If cmbPckgType.ItemData(cmbPckgType.ListIndex) > 0 Then
        txtSQL2 = txtSQL2 & " AND pckg_type = " & cmbPckgType.ItemData(cmbPckgType.ListIndex)
    End If
    If cmbTourMarket.ItemData(cmbTourMarket.ListIndex) > 0 Then
        txtSQL2 = txtSQL2 & " AND tour_market_id = " & cmbTourMarket.ItemData(cmbTourMarket.ListIndex)
    End If
    If cmbTourClass.ItemData(cmbTourClass.ListIndex) > 0 Then
        txtSQL2 = txtSQL2 & " AND tour_classification_id = " & cmbTourClass.ItemData(cmbTourClass.ListIndex)
    End If
    If Len(txtSQL2) > 0 Then
        txtSQL2 = Right(txtSQL2, Len(txtSQL2) - 4)
        txtSQL = txtSQL & " WHERE" & txtSQL2
    End If
    Call LoadBox_wText(cmbPckg, txtSQL, 0, vALL)
    If cmbPckg.ListCount > 1 Then
        cmbPckg.Visible = True
        lbl(8).Visible = True
    End If
'    If Not found Then
'        Call MsgBox("No packages were found within the Package criteria selected above.  Please choose another package", vbOKOnly, "Error")
'        cmbBrand.SetFocus
'        Exit Sub
'    End If
End Sub
