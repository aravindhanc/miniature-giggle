VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddPromotionOld 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Promotion"
   ClientHeight    =   4695
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   7845
   Icon            =   "frmAddPromotionOld.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   7845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7845
      TabIndex        =   0
      Top             =   4080
      Width           =   7845
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5040
         TabIndex        =   40
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   6480
         TabIndex        =   41
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.TextBox txtDays 
      Height          =   285
      Left            =   3840
      TabIndex        =   22
      Top             =   3360
      Width           =   495
   End
   Begin VB.ComboBox cmbTourLength 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   20
      Top             =   3360
      Width           =   1695
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   18
      Top             =   3000
      Width           =   2775
   End
   Begin VB.CheckBox chkDeposit 
      Caption         =   "Require Deposit?"
      Height          =   255
      Left            =   4800
      TabIndex        =   39
      Top             =   3720
      Width           =   1575
   End
   Begin VB.CheckBox chkCombine 
      Caption         =   "Combine with other Promotions?"
      Height          =   255
      Left            =   4800
      TabIndex        =   38
      Top             =   3480
      Width           =   2655
   End
   Begin VB.TextBox txtPromoRate 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "AAAAAAAAAAAAAAAAAAAA"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   5520
      MaxLength       =   20
      TabIndex        =   37
      Top             =   3120
      Width           =   1935
   End
   Begin VB.ComboBox cmbPromoAction 
      Height          =   315
      Left            =   5520
      Style           =   2  'Dropdown List
      TabIndex        =   35
      Top             =   2760
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "Promotion Details"
      Height          =   1575
      Left            =   4680
      TabIndex        =   33
      Top             =   2520
      Width           =   2895
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Action:"
         Height          =   375
         Left            =   120
         TabIndex        =   34
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Rate:"
         Height          =   375
         Left            =   240
         TabIndex        =   36
         Top             =   600
         Width           =   375
      End
   End
   Begin VB.ComboBox cmbPromoType 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   480
      Width           =   2775
   End
   Begin VB.TextBox salesCodeText 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "AAAAAAAAAAAAAAAAAAAA"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1560
      MaxLength       =   20
      TabIndex        =   2
      Top             =   120
      Width           =   2775
   End
   Begin VB.TextBox descriptionText 
      Height          =   285
      Left            =   1560
      MaxLength       =   50
      TabIndex        =   6
      Top             =   840
      Width           =   2775
   End
   Begin VB.Frame fra 
      Caption         =   "&Departure:"
      Height          =   1095
      Index           =   1
      Left            =   4680
      TabIndex        =   28
      Top             =   1320
      Width           =   2895
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   32
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   22872067
         CurrentDate     =   37139
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   30
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   22872067
         CurrentDate     =   37139
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Begin Date: "
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   29
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date: "
         Height          =   255
         Index           =   13
         Left            =   360
         TabIndex        =   31
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Reservation:"
      Height          =   1095
      Index           =   0
      Left            =   4680
      TabIndex        =   23
      Top             =   120
      Width           =   2895
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   1200
         TabIndex        =   25
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   22872067
         CurrentDate     =   37139
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   1200
         TabIndex        =   27
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   22872067
         CurrentDate     =   37139
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date: "
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   26
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Begin Date: "
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbPackType 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   2640
      Width           =   2775
   End
   Begin VB.ComboBox cmbSrv 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2280
      Width           =   2775
   End
   Begin VB.ComboBox cmbMarket 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1920
      Width           =   2775
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1560
      Width           =   2775
   End
   Begin VB.ComboBox cmbSale 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1200
      Width           =   2775
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Days:"
      Height          =   255
      Left            =   2760
      TabIndex        =   21
      Top             =   3360
      Width           =   975
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Length:"
      Height          =   255
      Left            =   480
      TabIndex        =   19
      Top             =   3360
      Width           =   975
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency:"
      Height          =   255
      Left            =   360
      TabIndex        =   17
      Top             =   3000
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion Type:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion &Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "&Description:"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   840
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Package T&ype : "
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   15
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ser&vice: "
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   13
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Market: "
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   11
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compan&y: "
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   9
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sale &Type: "
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   7
      Top             =   1200
      Width           =   1095
   End
End
Attribute VB_Name = "frmAddPromotionOld"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Const vAll = "[All]"

Private Sub btnsel_Click(Index As Integer)
Dim iComp, iMarket, iSrv, iContract, iPack, iPackType As Integer
Dim result As VbMsgBoxResult

    Select Case Index
    Case 0: 'save
        If dtPick(0).Value > dtPick(1).Value Then
            MsgBox "Please check Reservation date range", vbOKOnly, "Warning"
            dtPick(0).SetFocus
            Exit Sub
        End If
        If dtPick(2).Value > dtPick(3).Value Then
            MsgBox "Please check Departure date range", vbOKOnly, "Warning"
            dtPick(2).SetFocus
            Exit Sub
        End If
        If Trim(cmbComp.text) = vAll Then
            iComp = 0
        Else
            iComp = cmbComp.ItemData(cmbComp.ListIndex)
        End If
        
        If Trim(cmbMarket.text) = vAll Then
            iMarket = 0
        Else
            iMarket = cmbMarket.ItemData(cmbMarket.ListIndex)
        End If
      
        If Trim(CmbPackType.text) = vAll Then
            iPackType = 0
        Else
            iPackType = CmbPackType.ItemData(CmbPackType.ListIndex)
        End If
        
        'RJC - added validation checks
        If cmbTourLength.ListIndex < 0 Then
            MsgBox "Please select Tour Length", vbOKOnly, "Warning"
            cmbTourLength.SetFocus
            Exit Sub
        End If
        If cmbPromoAction.ListIndex < 0 Then
            MsgBox "Please select Promotion Action", vbOKOnly, "Warning"
            cmbPromoAction.SetFocus
            Exit Sub
        End If

        ' THESE SQL STATMENTS NEED TO BE ALTERED TO INSERT AND UPDATE
        ' THE PROMOTION TABLE. THEY ALSO NEED TO BE USING THE NEW FIELDS
        ' THAT WERE ADDED TO THIS FORM. NEW FIELDS WERE ADDED
        ' sale_code/description/company_code/market_code/customer_id/pckg_type/supplier_type/create_start_date/create_end_date/dep_start_date/dep_end_date/no_pax/tour_length/promo_action/promo_rate/promo_type sales_type

        If Not gMODIFY Then
        
            txtSQL$ = "INSERT INTO promotion(sale_code, description, company_code, market_code, pckg_type, supplier_type, create_start_date, create_end_date, dep_start_date, dep_end_date, deposit, curr, combine, tour_length, promo_action, promo_rate, promo_type, sales_type)"
            txtSQL$ = txtSQL$ & " VALUES ("
            txtSQL$ = txtSQL$ & "'" & salesCodeText.text & "', " 'sale_code
            txtSQL$ = txtSQL$ & "'" & descriptionText.text & "', " ' description
            txtSQL$ = txtSQL$ & iComp & ", " 'company_code
            txtSQL$ = txtSQL$ & iMarket & ", " 'market_code
            txtSQL$ = txtSQL$ & iPackType & ", " 'pckg_type
            txtSQL$ = txtSQL$ & cmbSrv.ItemData(cmbSrv.ListIndex) & ", " 'supplier_type
            txtSQL$ = txtSQL$ & "'" & Format(dtPick(0).Value, gDateFmt) & "', " ' create_start_date
            txtSQL$ = txtSQL$ & "'" & Format(dtPick(1).Value, gDateFmt) & "', " ' ' create_end_date
            txtSQL$ = txtSQL$ & "'" & Format(dtPick(2).Value, gDateFmt) & "', " 'dep_start_date
            txtSQL$ = txtSQL$ & "'" & Format(dtPick(3).Value, gDateFmt) & "', " ' dep_end_Date
            txtSQL$ = txtSQL$ & chkDeposit.Value & ", " ' deposit
            txtSQL$ = txtSQL$ & "'" & Trim(Split(cmbCurr.text, "-")(0)) & "', "  ' curr
            txtSQL$ = txtSQL$ & chkCombine.Value & ", " ' combine
            txtSQL$ = txtSQL$ & "'" & Trim(Split(cmbTourLength.text, "-")(0)) & ":" & Trim(txtDays.text) & "', "  ' tour_length
            txtSQL$ = txtSQL$ & cmbPromoAction.ItemData(cmbPromoAction.ListIndex) & ", " 'promo_action
            txtSQL$ = txtSQL$ & "'" & txtPromoRate.text & "', " 'promo_rate
            txtSQL$ = txtSQL$ & cmbPromoType.ItemData(cmbPromoType.ListIndex) & ", " 'promo_type
            txtSQL$ = txtSQL$ & cmbSale.ItemData(cmbSale.ListIndex) & ")" ' sales_type
        
        ElseIf gMODIFY Then
            result = MsgBox("This will overwrite [" & salesCodeText.text & "]! Proceed?", vbYesNo, "Update Promotion")
            
            If result = vbYes Then
                 txtSQL$ = "UPDATE promotion SET "
                 txtSQL$ = txtSQL$ & "sale_code ='" & salesCodeText.text & "', "
                 txtSQL$ = txtSQL$ & "description ='" & descriptionText.text & "', "
                 txtSQL$ = txtSQL$ & "company_code =" & iComp & ", "
                 txtSQL$ = txtSQL$ & "market_code =" & iMarket & ", "
                 txtSQL$ = txtSQL$ & "pckg_type =" & iPackType & ", "
                 txtSQL$ = txtSQL$ & "supplier_type =" & cmbSrv.ItemData(cmbSrv.ListIndex) & ", "
                 txtSQL$ = txtSQL$ & "create_start_date ='" & Format(dtPick(0).Value, gDateFmt) & "', "
                 txtSQL$ = txtSQL$ & " create_end_date ='" & Format(dtPick(1).Value, gDateFmt) & "', "
                 txtSQL$ = txtSQL$ & "dep_start_date ='" & Format(dtPick(2).Value, gDateFmt) & "', "
                 txtSQL$ = txtSQL$ & "dep_end_date ='" & Format(dtPick(3).Value, gDateFmt) & "', "
                 txtSQL$ = txtSQL$ & "promo_action =" & cmbPromoAction.ItemData(cmbPromoAction.ListIndex) & ", "
                 txtSQL$ = txtSQL$ & "promo_rate ='" & txtPromoRate.text & "', "
                 txtSQL$ = txtSQL$ & "promo_type =" & cmbPromoType.ItemData(cmbPromoType.ListIndex) & ", "
                 txtSQL$ = txtSQL$ & "sales_type =" & cmbSale.ItemData(cmbSale.ListIndex) & " WHERE sale_code ='" & salesCodeText.text & "'"
            Else
                Exit Sub
            End If
        End If
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            If Not gMODIFY Then
                MsgBox "You data has been successfully saved", vbOKOnly, "Success"
                gCHANGE = True
                Me.Hide
            ElseIf gMODIFY Then
                MsgBox "You data has been successfully Updated", vbOKOnly, "Success"
                gCHANGE = True
                Me.Hide
            End If
            
        End If
    
    Case 1: 'cancel
        Unload Me
    End Select
    
        
End Sub



Private Sub Form_Activate()
    
    Call loadPromoForm
  
    If gMODIFY Then
        Call modPromo
    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()
    Dim txtSQL$
    
    Loading = True
    'position form
    Call PositionForm(Me, Screen.ActiveForm, 500, 500)
        
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    
End Sub

Private Sub salesCodeText_KeyPress(KeyAscii As Integer)
   
    'This block will only allow letters/numbers and will capatalize letters
    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Then
        If KeyAscii > 90 Then
            KeyAscii = KeyAscii - 32
        End If
    Else
        If Not KeyAscii = 8 And Not KeyAscii = 13 Then
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub loadPromoForm()
Dim txtSQL$

    'Load the Promotion types
    cmbPromoType.clear
    txtSQL$ = "SELECT id, description from lookup where type = 'PROMOTION TYPE' AND id > 0"
    Call LoadBox(cmbPromoType, txtSQL$, 0)
    
     'Load Promotion Action
    Call cmbPromoAction.AddItem("$ - Dollar Amount", 0)
    cmbPromoAction.ItemData(cmbPromoAction.NewIndex) = 1
    Call cmbPromoAction.AddItem("% - Percent", 1)
    cmbPromoAction.ItemData(cmbPromoAction.NewIndex) = 2
    Call cmbPromoAction.AddItem("Avg - Average", 2)
    cmbPromoAction.ItemData(cmbPromoAction.NewIndex) = 3
    
    'Load TouR length
    Call cmbTourLength.AddItem("TD-Tour Days", 0)
    cmbTourLength.ItemData(cmbTourLength.NewIndex) = 1
    Call cmbTourLength.AddItem("DP-Days prior to departure.", 1)
    cmbTourLength.ItemData(cmbTourLength.NewIndex) = 2
    
    
    txtSQL$ = "SELECT DISTINCT 0, base_currency + ' - ' + description, base_currency FROM curr WHERE base_currency = currency_code AND currency_type = 2 ORDER BY base_currency"
    Call LoadBox(cmbCurr, txtSQL$, 0)
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'SALES TYPE' AND id > 0"
    Call LoadBox(cmbSale, txtSQL$, 0)
    
    
    cmbSrv.AddItem "Package"
    cmbSrv.ItemData(cmbSrv.NewIndex) = 0
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'CONTRACT TYPE' ORDER BY id"
    Call LoadBox(cmbSrv, txtSQL$, 0)

    cmbComp.AddItem vAll
    cmbComp.ItemData(cmbComp.NewIndex) = 0
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox(cmbComp, txtSQL$, 0)
   
    
    cmbMarket.AddItem vAll
    cmbMarket.ItemData(cmbMarket.NewIndex) = 0
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 AND type = 'MARKETING CODE' ORDER BY id"
    Call LoadBox(cmbMarket, txtSQL$, 0)
    
    CmbPackType.AddItem vAll
    CmbPackType.ItemData(CmbPackType.NewIndex) = 0
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 And type = 'PACKAGE TYPE' ORDER BY id"
    Call LoadBox(CmbPackType, txtSQL$, 0)
  
    If Not gMODIFY Then ' must set dates from calling form
        For i = 0 To 3
            dtPick(i).Value = Now
        Next i
    End If

End Sub

Private Sub modPromo()

' Code here will be activated when a promotion comes in for
' modifications.
    salesCodeText.Enabled = False
    txtSQL$ = "SELECT sale_code, description, company_code, market_code, pckg_type, supplier_type, create_start_date, create_end_date, dep_start_date, dep_end_date, deposit, curr, combine, tour_length, promo_action, promo_rate, promo_type, sales_type FROM promotion WHERE sale_code ='" & salesCodeText.text & "'"
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        'Set the form values for the promotion requiring modifications.
        Call ChooseItem(cmbPromoType, RECSET(0)("promo_type"))
        descriptionText.text = RECSET(0)("description")
        Call ChooseItem(cmbSale, RECSET(0)("sales_type"))
        Call ChooseItem(cmbComp, RECSET(0)("company_code"))
        Call ChooseItem(cmbMarket, RECSET(0)("market_code"))
        Call ChooseItem(cmbSrv, RECSET(0)("supplier_type"))
        Call ChooseItem(CmbPackType, RECSET(0)("pckg_type"))
        dtPick(0).Value = RECSET(0)("create_start_date")
        dtPick(1).Value = RECSET(0)("create_end_date")
        dtPick(2).Value = RECSET(0)("dep_start_date")
        dtPick(3).Value = RECSET(0)("dep_end_date")
        
        Select Case Int(RECSET(0)("promo_action")):
            
            Case 1:
                Call ChooseText(cmbPromoAction, "$ - Dollar Amount")
            Case 2:
                Call ChooseText(cmbPromoAction, "% - Percent")
            Case 3:
                Call ChooseText(cmbPromoAction, "Avg - Average")
            
        End Select
        
        txtPromoRate.text = RECSET(0)("promo_rate")
        Call ChooseText_wDash(cmbCurr, RECSET(0)("curr"))
        Call ChooseText_wDash(cmbTourLength, Trim(Split(RECSET(0)("tour_length"), ":")(0)))
        txtDays.text = Trim(Split(RECSET(0)("tour_length"), ":")(1))
        chkDeposit.Value = RECSET(0)("deposit")
        chkCombine.Value = RECSET(0)("combine")
        RECSET(0).Close
    End If


End Sub

