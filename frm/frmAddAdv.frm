VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddAdv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add/Modify How Did You Hear About Us"
   ClientHeight    =   7290
   ClientLeft      =   1215
   ClientTop       =   2685
   ClientWidth     =   14415
   Icon            =   "FrmAddAdv.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7290
   ScaleWidth      =   14415
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox TxtEndDate 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   19
      Top             =   5400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox TxtStartDate 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   18
      Top             =   5040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox ComboFirstTier 
      Height          =   315
      Left            =   2640
      TabIndex        =   17
      Top             =   720
      Width           =   3015
   End
   Begin VB.TextBox TxtBrandIds 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   16
      Top             =   4680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Frame Frame1 
      Caption         =   "Customer Market :"
      Height          =   3975
      Index           =   0
      Left            =   1920
      TabIndex        =   14
      Top             =   2280
      Width           =   5175
      Begin VB.ListBox LstCustomerMarket 
         Height          =   3660
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   15
         Top             =   240
         Width           =   4935
      End
   End
   Begin VB.TextBox txtAdvId 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   2640
      TabIndex        =   12
      Top             =   240
      Width           =   615
   End
   Begin VB.TextBox txtFirstTierId 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   11
      Top             =   4320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Frame Frame1 
      Caption         =   "Brands :"
      Height          =   3975
      Index           =   2
      Left            =   7560
      TabIndex        =   9
      Top             =   2280
      Width           =   5175
      Begin VB.ListBox lstBrand 
         Height          =   3660
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   240
         Width           =   4815
      End
   End
   Begin VB.TextBox txtAdvertisement 
      Height          =   285
      Left            =   2640
      MaxLength       =   80
      TabIndex        =   0
      Top             =   1200
      Width           =   6015
   End
   Begin VB.CommandButton cmdclose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   13200
      TabIndex        =   5
      Top             =   6120
      Width           =   1095
   End
   Begin VB.CommandButton cmdSav 
      Caption         =   "&Save"
      Height          =   375
      Left            =   13200
      TabIndex        =   4
      Top             =   5520
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   0
      Left            =   2640
      TabIndex        =   1
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   285933571
      CurrentDate     =   37175
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   1
      Left            =   5160
      TabIndex        =   2
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   285933571
      CurrentDate     =   37175
   End
   Begin VB.Label Label1 
      Caption         =   "Advertisement Id:"
      Height          =   255
      Left            =   1080
      TabIndex        =   20
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackColor       =   &H0000FFFF&
      Caption         =   "NOTE : A restriction of 80chars for the description needs to be enforced due to limitations in the Salesforce system"
      Height          =   1095
      Left            =   240
      TabIndex        =   13
      Top             =   2400
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "Tier 1:"
      Height          =   255
      Left            =   1680
      TabIndex        =   10
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Start Date:"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   8
      Top             =   1710
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "End Date:"
      Height          =   255
      Index           =   1
      Left            =   4200
      TabIndex        =   7
      Top             =   1710
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "How Did You Hear About Us :"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   1200
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddAdv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdsav_Click()
Dim txtSQL$
Dim chkSelected As Boolean
Dim i As Integer
Dim brands As String
Dim advertisement_id As String
Dim rcds&

    If (DTPick(0).Value > DTPick(1).Value) Then
            Call MsgBox("Start Date cannot be after End Date.", vbInformation, GetAppTitle)
            Exit Sub
    End If
        
    If Len(Trim$(txtAdvertisement)) <= 0 Then MsgBox " Enter Advertisement before Saving.", vbInformation, GetAppTitle: Exit Sub
   
    If lstBrand.ListCount > 0 Then
        If lstBrand.selCount <= 0 Then
            Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If

    If lstCustomerMarket.ListCount > 0 Then
        If lstCustomerMarket.selCount <= 0 Then
            Call MsgBox("Select a customer market(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    'Determine brand selection criteria
    brands = ""
    If lstBrand.Selected(0) = False Then    'only include selected brands
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then
                If Len(brands) = 0 Then
                    brands = lstBrand.ItemData(i)
                Else
                    brands = brands & "," & lstBrand.ItemData(i)    'Must be saved with no blank spaces
                End If
            End If
        Next i
    End If

    If Len(txtAdvId.Text) > 0 Then '==== UPDATE
    
        advertisement_id = Val(txtAdvId.Text)
        
        txtSQL = "UPDATE advertisement "
        txtSQL = txtSQL & "SET description = '" & Trim$(FixQuote(txtAdvertisement.Text)) & "',"
        txtSQL = txtSQL & " parent_advertisement_id = '" & Me.ComboFirstTier.ItemData(ComboFirstTier.ListIndex) & "',"
        txtSQL = txtSQL & " start_date = '" & Format(DTPick(0).Value, gDateFmt) & "',"
        txtSQL = txtSQL & " end_date = '" & Format(DTPick(1).Value, gDateFmt) & "',"
        txtSQL = txtSQL & " brand_id = '" & brands & "'"
        txtSQL = txtSQL & " WHERE advertisement_id = " & advertisement_id
        If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
            MsgBox "Data was not saved!", vbCritical, GetAppTitle
            Exit Sub
        End If

    Else    '==== INSERT
    
        '==== advertisement insert, and get new advert id for any customerMarket inserts
        txtSQL = "EXEC usp_insert_advertisement '" & Trim$(FixQuote(txtAdvertisement.Text)) & "', '" & Format(DTPick(0).Value, gDateFmt) & "', '" & Format(DTPick(1).Value, gDateFmt) & "', '" & brands & "', " & CInt(ComboFirstTier.ItemData(ComboFirstTier.ListIndex)) 'Val(txtFirstTierId.Text)
        rcds& = ATTEMPT(0, QUERY, txtSQL, True)
                
        If rcds& > 0 Then
            RECSET(0).MoveFirst
            advertisement_id = RECSET(0).fields(0).Value
        Else
            MsgBox "Data was not saved!", vbCritical, GetAppTitle
            Exit Sub
        End If
         
    End If
    
    '== INSERT OR UPDATE
    
    '==== delete existing customer market_advertisement combinations
    txtSQL = "DELETE FROM advertisement_customerMarket WHERE advertisement_id = " & Val(txtAdvId.Text)
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                MsgBox "Delete advertisement_customerMarket failed", vbCritical, GetAppTitle
                Exit Sub
            End If
            
    '==== save each customer market_advertisement combination
    For i = 1 To lstCustomerMarket.ListCount - 1
        If lstCustomerMarket.Selected(i) = True Then

            '==== insert_advertisement customer_market(customer_market_id, description, start_date, end_date, brand_id, parent_advertisement_id)
            txtSQL = "INSERT INTO advertisement_customerMarket(advertisement_id, customer_market_id)Values(" & advertisement_id & "," & lstCustomerMarket.ItemData(i) & ")"

            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                MsgBox "Insert advertisement_customerMarket failed", vbCritical, GetAppTitle
                Exit Sub
            End If
        End If
    Next i
    
    gCHANGE = True
    gFirstTierIndex = Me.ComboFirstTier.ListIndex
    
    Unload Me
      
    'reload parents grid
    'frmAdvertise.Hide
    'frmAdvertise.Show
    'frmAdvertise.grdAdv.clear
    'frmAdvertise.ComboFirstTier_Click
    'frmAdvertise.grdAdv.Refresh
    'DoEvents
    'frmAdvertise.resetgrdAdv
    
   
End Sub
Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL As String
Dim rcds&
    
    
    'called after all inits are done from some external calling form
    If gMODIFY = False Then
        DTPick(0).Value = Format(Now, gDateFmt)
        DTPick(1).Value = Format("31 Dec 2050", gDateFmt)
    Else
        If Len(TxtStartDate.Text) = 0 Then
            Unload Me
            Exit Sub
        End If
        '=== get start and end dates
        DTPick(0).Value = Format(TxtStartDate.Text, gDateFmt)
        DTPick(1).Value = Format(TxtEndDate.Text, gDateFmt)
    End If
     
    '==== set all
    txtSQL = "SELECT customer_market_id " & _
             "FROM dbo.advertisement_customermarket " & _
             "WHERE advertisement_id = " & Val(txtAdvId.Text)
    
    rcds& = ATTEMPT(0, QUERY, txtSQL, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        Do Until RECSET(0).EOF
        
            For i = 1 To lstCustomerMarket.ListCount - 1
                If (lstCustomerMarket.ItemData(i) = RECSET(0).fields(0).Value) Then
                    lstCustomerMarket.Selected(i) = True
                End If
            Next i
         
            RECSET(0).MoveNext
        
        Loop
    End If
    
    
        'set combo box selected value
    If gFirstTierIndex = -1 Then
        Call ChooseItem(Me.ComboFirstTier, CInt(txtFirstTierId.Text)) ' gFirstTierIndex
    Else
        Me.ComboFirstTier.ListIndex = gFirstTierIndex
    End If
     
End Sub
Private Sub Form_Load()
Dim txtSQL As String
Dim i As Integer
Dim x As Integer
Dim brand_split() As String

    gCHANGE = False
    
    '=== load up listbox of brands
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'BRAND TYPE' AND id > 0 order by description"
    Call LoadBox_wText(lstBrand, txtSQL, 0, vALL)
    
    '=== load up listbox of customer markets
    txtSQL = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CUSTOMER MARKET' AND id > 0 order by description"
    Call LoadBox_wText(lstCustomerMarket, txtSQL, 0, vALL)
    
    
    'Load company combo box
    txtSQL$ = "SELECT advertisement.advertisement_id, description " & _
    "FROM dbo.advertisement " & _
    "WHERE parent_advertisement_id =0 " & _
    "ORDER BY description"
    Call LoadBox(Me.ComboFirstTier, txtSQL$, 0)
    
    lstBrand.Selected(0) = True
    lstCustomerMarket.Selected(0) = True

    
End Sub


Private Sub lstBrand_Click()
Dim i As Integer
    
    'Select/Deselect appropriate companies within the list
    If lstBrand.ListIndex = 0 Then
        For i = 1 To lstBrand.ListCount - 1
            lstBrand.Selected(i) = False
        Next i
    Else
        lstBrand.Selected(0) = False
    End If
End Sub

Private Sub lstCustomerMarket_Click()
Dim i As Integer
    
    'Select/Deselect appropriate customer markets within the list
    If lstCustomerMarket.ListIndex = 0 Then
        For i = 1 To lstCustomerMarket.ListCount - 1
            lstCustomerMarket.Selected(i) = False
        Next i
    Else
        lstCustomerMarket.Selected(0) = False
    End If
End Sub

