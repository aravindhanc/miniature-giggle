VERSION 5.00
Begin VB.Form frmGLClassification 
   Caption         =   "General Ledger Classification"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6030
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   6030
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "General Ledger Code"
      Height          =   1815
      Left            =   120
      TabIndex        =   9
      Top             =   3360
      Width           =   5775
      Begin VB.CommandButton cmdExit 
         Caption         =   "Exit"
         Height          =   375
         Left            =   2880
         TabIndex        =   16
         Top             =   1320
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   1680
         TabIndex        =   14
         Top             =   1320
         Width           =   1095
      End
      Begin VB.TextBox txtDescription 
         Height          =   375
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   11
         Top             =   840
         Width           =   3735
      End
      Begin VB.TextBox txtCode 
         Height          =   375
         Left            =   1680
         MaxLength       =   10
         TabIndex        =   10
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "Description:"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Code:"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Grouping"
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   5775
      Begin VB.ComboBox cboTourClassification 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1800
         Width           =   3735
      End
      Begin VB.ComboBox cboTourMarket 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1320
         Width           =   3735
      End
      Begin VB.ComboBox cboPackageType 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   840
         Width           =   3735
      End
      Begin VB.ComboBox cboBrand 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   3735
      End
      Begin VB.Label lblDoesNotExist 
         Caption         =   "The combination above does not have a General Ledger code, please add one below"
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   1680
         TabIndex        =   15
         Top             =   2280
         Width           =   3735
      End
      Begin VB.Label Label4 
         Caption         =   "Tour Classification:"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Tour Market:"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Package Type:"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Brand Type:"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmGLClassification"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Dim txtSQL  As String



Private Sub cboBrand_Click()

    Call CheckGLClassification
    
End Sub

Private Sub cboPackageType_Click()

    Call CheckGLClassification
    
End Sub

Private Sub cboTourClassification_Click()

    Call CheckGLClassification
    
End Sub

Private Sub cboTourMarket_Click()

    Call CheckGLClassification
    
End Sub

Private Sub cmdAdd_Click()

    If Trim$(txtCode.Text) = "" Then
        MsgBox "You must enter a Code to identify the General Ledger", vbCritical, "General Ledger Code"
        txtCode.SetFocus
        Exit Sub
    End If
    
    If Trim$(txtDescription.Text) = "" Then
        MsgBox "You must enter a Description to identify the General Ledger", vbCritical, "General Ledger Description"
        txtDescription.SetFocus
        Exit Sub
    End If
    
    txtSQL = "Insert into GLCodeClassification (Products, Description, Brand, Packagetype, Tourmarket, TourClass) values ("
    txtSQL = txtSQL & "'" & Trim$(FixQuote(txtCode.Text)) & "', "
    txtSQL = txtSQL & "'" & Trim$(FixQuote(txtDescription.Text)) & "', "
    txtSQL = txtSQL & cboBrand.ItemData(cboBrand.ListIndex) & ", "
    txtSQL = txtSQL & cboPackageType.ItemData(cboPackageType.ListIndex) & ", "
    txtSQL = txtSQL & cboTourMarket.ItemData(cboTourMarket.ListIndex) & ", "
    txtSQL = txtSQL & cboTourClassification.ItemData(cboTourClassification.ListIndex) & ") "
    If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
        MsgBox "Error writing new record", vbCritical, "Error"
    Else
        cmdAdd.enabled = False
        txtCode.enabled = False
        txtDescription.enabled = False
        lblDoesNotExist.Visible = False
    End If
    
End Sub



Private Sub cmdExit_Click()

    Unload Me
    
End Sub

Private Sub Form_Load()

    lblDoesNotExist.Visible = False
    cmdAdd.enabled = False
    cmdExit.enabled = True
    txtCode.enabled = False
    txtDescription.enabled = False
    
    Call LoadClisificationCodes

End Sub

Private Sub LoadClisificationCodes()

    ' Load the Brands
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cboBrand, txtSQL, 0)
    
    ' Load package types
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'PACKAGE TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cboPackageType, txtSQL, 0)

    ' Load Tour market
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR MARKET TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cboTourMarket, txtSQL, 0)

    ' Load Tour classification
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'TOUR CLASSIFICATION TYPE' AND id > 0 ORDER BY description"
    Call LoadBox(cboTourClassification, txtSQL, 0)

End Sub

Private Sub CheckGLClassification()

    If cboBrand.ListIndex > -1 And cboPackageType.ListIndex > -1 And cboTourMarket.ListIndex > -1 And cboTourClassification.ListIndex > -1 Then
        txtCode.Text = ""
        txtDescription.Text = ""
        ' Does the combination exist
        txtSQL = "SELECT Products, description FROM dbo.GLCodeClassification (nolock) WHERE brand = " & cboBrand.ItemData(cboBrand.ListIndex)
        txtSQL = txtSQL & " and Packagetype = " & cboPackageType.ItemData(cboPackageType.ListIndex)
        txtSQL = txtSQL & " and TourMarket = " & cboTourMarket.ItemData(cboTourMarket.ListIndex)
        txtSQL = txtSQL & " and TourClass = " & cboTourClassification.ItemData(cboTourClassification.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            lblDoesNotExist.Visible = False
            txtCode.enabled = False
            txtDescription.enabled = False
            cmdAdd.enabled = False
            txtCode.Text = RECSET(0)("Products")
            txtDescription.Text = RECSET(0)("Description")
        Else
            lblDoesNotExist.Visible = True
            txtCode.enabled = True
            txtDescription.enabled = True
            cmdAdd.enabled = True
        End If
    End If
    
End Sub
