VERSION 5.00
Begin VB.Form frmAddOptRule 
   Caption         =   "Add Option Rule"
   ClientHeight    =   4905
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   6375
   LinkTopic       =   "Form1"
   ScaleHeight     =   4905
   ScaleWidth      =   6375
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   3
      Left            =   4320
      TabIndex        =   20
      Top             =   3000
      Width           =   735
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1680
      TabIndex        =   18
      Top             =   3000
      Width           =   735
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Cancel"
      Height          =   435
      Index           =   2
      Left            =   3360
      TabIndex        =   17
      Top             =   4320
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Save"
      Height          =   435
      Index           =   0
      Left            =   1680
      TabIndex        =   16
      Top             =   4320
      Width           =   1095
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1680
      TabIndex        =   14
      Text            =   "cmbComp"
      Top             =   480
      Width           =   2775
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   2
      Left            =   1680
      TabIndex        =   6
      Top             =   3720
      Width           =   735
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   1
      Left            =   1680
      TabIndex        =   5
      Top             =   3360
      Width           =   735
   End
   Begin VB.ComboBox cmbTourClass 
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Text            =   "cmbTourClass"
      Top             =   2400
      Width           =   2775
   End
   Begin VB.ComboBox cmbBrand 
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Text            =   "cmbBrand"
      Top             =   1320
      Width           =   2775
   End
   Begin VB.ComboBox cmbTourMarket 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Text            =   "cmbTourMarket"
      Top             =   2040
      Width           =   2775
   End
   Begin VB.ComboBox cmbPckgType 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Text            =   "cmbPckgType"
      Top             =   1680
      Width           =   2775
   End
   Begin VB.ComboBox cmbCustMkt 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Text            =   "cmbCustMkt"
      Top             =   840
      Width           =   2775
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Email cutoff:"
      Height          =   255
      Index           =   9
      Left            =   3120
      TabIndex        =   21
      Top             =   3015
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Prior Cutoff:"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   19
      Top             =   3015
      Width           =   1455
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6360
      Y1              =   4165
      Y2              =   4165
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   6360
      Y1              =   4150
      Y2              =   4150
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Company:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   15
      Top             =   510
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Seats Cutoff:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   13
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Hold Days:"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   12
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Class:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   11
      Top             =   2430
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Market:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   10
      Top             =   2070
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Package Type:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   9
      Top             =   1710
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Brand:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   8
      Top             =   1350
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Customer Market:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   870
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
Attribute VB_Name = "frmAddOptRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbAction_Click()
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
       
End Sub

Private Sub cmbBrand_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbComp_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbMkt_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbCustMkt_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbPckgType_Click()

    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbTourClass_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub cmbTourMarket_Click()
    If Loading Then Exit Sub
    
    btnsel(0).enabled = True
    flemnu(0).enabled = True

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim txtType$
Dim brand As Integer
Dim pckgType As Integer
Dim tourMarket As Integer
Dim tourClass As Integer

    Select Case Index
    Case 0:     'save
        For i = 0 To 2
            If Not IsNumeric(txtItem(i)) Or Val(txtItem(i)) < 0 Then
                Call MsgBox("A number >= 0 must be entered in this field.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
                
        brand = cmbBrand.ItemData(cmbBrand.ListIndex)
        pckgType = cmbPckgType.ItemData(cmbPckgType.ListIndex)
        tourMarket = cmbTourMarket.ItemData(cmbTourMarket.ListIndex)
        tourClass = cmbTourClass.ItemData(cmbTourClass.ListIndex)
        
        If gMODIFY Then
            txtSQL$ = "UPDATE option_rule SET company = " & cmbComp.ItemData(cmbComp.ListIndex) & ", cust_market_id = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & ", brand_id = " & brand & ", pckg_type = " & pckgType & ", tour_market_id = " & tourMarket & ", tour_classification_id = " & tourClass & " , prior_cutoff = " & Val(txtItem(0).Text) & ", hold_days = " & Val(txtItem(1).Text) & ", seats_cutoff = " & Val(txtItem(2).Text) & ", email_cutoff = " & Val(txtItem(3).Text)
            txtSQL$ = txtSQL$ & " WHERE company = " & cmbComp.Tag & " AND cust_market_id = " & cmbCustMkt.Tag & " AND brand_id = " & cmbBrand.Tag & " AND pckg_type = " & cmbPckgType.Tag & " AND tour_market_id = " & cmbTourMarket.Tag & " AND tour_classification_id = " & cmbTourClass.Tag & " "
        Else
            txtSQL$ = "SELECT * FROM option_rule WHERE company = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND cust_market_id = " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & " AND brand_id = " & brand & " AND pckg_type = " & pckgType & " AND tour_market_id = " & tourMarket & " AND tour_classification_id = " & tourClass
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Call MsgBox("The rule you are creating already exists.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "INSERT INTO option_rule (company, cust_market_id, brand_id, pckg_type, tour_market_id, tour_classification_id, prior_cutoff, hold_days, seats_cutoff, email_cutoff)"
            txtSQL$ = txtSQL$ & " VALUES (" & cmbComp.ItemData(cmbComp.ListIndex) & ", " & cmbCustMkt.ItemData(cmbCustMkt.ListIndex) & ", " & brand & ", " & pckgType & ", " & tourMarket & ", " & tourClass & ",  " & Val(txtItem(0).Text) & ", " & Val(txtItem(1).Text) & ",  " & Val(txtItem(2).Text) & ",  " & Val(txtItem(3).Text) & ")"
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
        Loading = False
        If gMODIFY Then
            Call ChooseItem(cmbComp, Val(cmbComp.Tag))
            Call ChooseItem(cmbCustMkt, Val(cmbCustMkt.Tag))
            Call ChooseItem(cmbBrand, Val(cmbBrand.Tag))
            Call ChooseItem(cmbPckgType, Val(cmbPckgType.Tag))
            Call ChooseItem(cmbTourMarket, Val(cmbTourMarket.Tag))
            Call ChooseItem(cmbTourClass, Val(cmbTourClass.Tag))
            txtItem(0).Text = Val(txtItem(0).Tag)
            txtItem(1).Text = Val(txtItem(1).Tag)
            txtItem(2).Text = Val(txtItem(2).Tag)
            txtItem(3).Text = Val(txtItem(3).Tag)
        End If
    End If
    btnsel(0).enabled = False
    flemnu(0).enabled = False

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
    
    'load brands
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(cmbBrand, txtSQL, 0, vALL)
    
    'load product types
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(cmbPckgType, txtSQL, 0, vALL)
    
    'load tour markets
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(cmbTourMarket, txtSQL, 0, vALL)
    
    'load tour classification
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(cmbTourClass, txtSQL, 0, vALL)
    
    txtItem(0).Text = 0
    txtItem(1).Text = 0
    txtItem(2).Text = 0
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index).Text)
    
End Sub


