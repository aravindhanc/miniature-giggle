VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAPRefComm 
   Caption         =   "Select & Process Reservations for Refunds/Commissions"
   ClientHeight    =   8715
   ClientLeft      =   315
   ClientTop       =   1155
   ClientWidth     =   12285
   LinkTopic       =   "Form1"
   ScaleHeight     =   8715
   ScaleWidth      =   12285
   Begin VB.Frame frme 
      Caption         =   "Search Criteria For Reservations with a NEGATIVE balance :"
      Height          =   3375
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Width           =   10575
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Default         =   -1  'True
         Height          =   375
         Index           =   2
         Left            =   9240
         TabIndex        =   10
         Top             =   2880
         Width           =   1215
      End
      Begin VB.ComboBox cmbCurr 
         Height          =   315
         Left            =   7560
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2895
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "F&ind (max 500)"
         Height          =   375
         Index           =   0
         Left            =   7800
         TabIndex        =   9
         Top             =   2880
         Width           =   1215
      End
      Begin VB.CommandButton cmdCust 
         Caption         =   "..."
         Height          =   255
         Left            =   5880
         TabIndex        =   0
         Top             =   240
         Width           =   435
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   8280
         TabIndex        =   7
         Top             =   1200
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   76873729
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   8280
         TabIndex        =   8
         Top             =   1560
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   76873729
         CurrentDate     =   36804
      End
      Begin VB.Frame fme 
         Height          =   2175
         Index           =   1
         Left            =   480
         TabIndex        =   34
         Top             =   960
         Width           =   6495
         Begin VB.ListBox lstBrand 
            Height          =   1860
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   3
            Top             =   240
            Width           =   6255
         End
      End
      Begin VB.Frame fme 
         Height          =   2175
         Index           =   4
         Left            =   480
         TabIndex        =   37
         Top             =   960
         Width           =   6495
         Begin VB.ListBox lstTourClassification 
            Height          =   1860
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   6
            Top             =   240
            Width           =   6255
         End
      End
      Begin VB.Frame fme 
         Height          =   2175
         Index           =   3
         Left            =   480
         TabIndex        =   36
         Top             =   960
         Width           =   6495
         Begin VB.ListBox lstTourMarket 
            Height          =   1860
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   5
            Top             =   240
            Width           =   6255
         End
      End
      Begin VB.Frame fme 
         Height          =   2175
         Index           =   2
         Left            =   480
         TabIndex        =   35
         Top             =   960
         Width           =   6495
         Begin VB.ListBox lstPackageType 
            Height          =   1860
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   4
            Top             =   240
            Width           =   6255
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   2655
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   4683
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   4
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Brand"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Product Type"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Tour Market"
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Tour Classification"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   7680
         TabIndex        =   33
         Top             =   1223
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   7920
         TabIndex        =   24
         Top             =   1583
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Departure Date Range:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   7920
         TabIndex        =   23
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Currency:"
         Height          =   255
         Index           =   12
         Left            =   6600
         TabIndex        =   22
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Customer:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   21
         Top             =   270
         Width           =   735
      End
      Begin VB.Label lblCust 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   255
         Left            =   1080
         TabIndex        =   20
         Top             =   240
         Width           =   4695
      End
   End
   Begin VB.Frame frme 
      Height          =   4935
      Index           =   1
      Left            =   120
      TabIndex        =   17
      Top             =   3600
      Width           =   12015
      Begin VB.TextBox txtNote 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   5280
         MaxLength       =   1000
         TabIndex        =   40
         Top             =   720
         Width           =   2145
      End
      Begin VB.TextBox txtAmt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   2640
         MaxLength       =   16
         TabIndex        =   38
         Top             =   720
         Width           =   1065
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   6720
         TabIndex        =   15
         Tag             =   "account_number"
         Text            =   "cmbAcct"
         Top             =   3840
         Width           =   4215
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   3840
         Width           =   4575
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   4200
         Width           =   4575
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Process"
         Height          =   375
         Index           =   1
         Left            =   10320
         TabIndex        =   16
         Top             =   4440
         Width           =   1215
      End
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   3360
         Width           =   1095
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   2895
         Left            =   120
         TabIndex        =   11
         Top             =   480
         Width           =   11775
         _ExtentX        =   20770
         _ExtentY        =   5106
         _Version        =   393216
         Cols            =   8
         AllowUserResizing=   1
      End
      Begin VB.Label lblJourAcctDesc 
         Caption         =   "Account Desc"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2280
         TabIndex        =   39
         Top             =   4680
         Width           =   2640
      End
      Begin VB.Label lblAccDrCr 
         Caption         =   "Debit/Credit"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   6240
         TabIndex        =   32
         Top             =   4320
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblJourAcctDrCr 
         Caption         =   "Debit/Credit"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   4560
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Credit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   11
         Left            =   7050
         TabIndex        =   30
         Top             =   3600
         Width           =   405
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Debit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   10
         Left            =   2400
         TabIndex        =   29
         Top             =   3600
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Account:"
         Height          =   255
         Index           =   9
         Left            =   5880
         TabIndex        =   28
         Top             =   3840
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   480
         TabIndex        =   27
         Top             =   3840
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Journal &Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   0
         TabIndex        =   26
         Top             =   4200
         Width           =   1095
      End
      Begin VB.Label lblJourAcct 
         Caption         =   "Account Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1200
         TabIndex        =   25
         Top             =   4680
         Width           =   960
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to select a booking for payables."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   4575
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort By"
      Index           =   1
      Begin VB.Menu srtmnu 
         Caption         =   "&Customer"
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "&Reservation#"
         Checked         =   -1  'True
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "&Start Date"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAPRefComm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub chk_Click()
    Dim i As Integer
    If chk.Value = 1 Then
        'Select all rows
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else
        'Deselect all rows
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = ""
        Next i
    End If

End Sub


Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    
    i = Trim$(cmbAcct.Text)
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl WHERE company_code = " & gCoID & " AND account_number LIKE '" & FixQuote(i) & "%' AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
   
End Sub

Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmbAcct_LostFocus
    End If
End Sub

Private Sub cmbAcct_LostFocus()
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        Call ChooseText_wDash(cmbAcct, Trim$(cmbAcct.Text))
        cmbAcct.SetFocus
    End If
End Sub

Private Sub cmbJour_Click()
Dim txtSQL As String

If Loading Then Exit Sub

    'Load journal type
    If cmbJour.ListIndex > -1 Then
        txtSQL = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & gCoID & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
        txtSQL = "SELECT journal.account_number, gl.description, journal.debit_credit FROM journal, gl WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & gCoID & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Not RECSET(0).EOF Then
                lblJourAcct.Caption = RECSET(0)("account_number")
                lblJourAcctDesc.Caption = RECSET(0)("description")
                lblJourAcctDrCr.Caption = RECSET(0)("debit_credit")
            End If
        End If
    End If
End Sub

Private Sub cmdCust_Click()
Dim txtSQL$

    'Display customer selection screen
    lblCust.Caption = ""
    LoadVBForm frmFindRef
    frmFindRef.optRef(0).Value = True
    frmFindRef.optRef(1).enabled = False
    gCHANGE = False
    frmFindRef.Show vbModal
    If gCHANGE = True Then
        If Val(frmFindRef.Tag) > 0 Then
            If frmFindRef.chkThird.Value = False Then
                lblCust.Caption = Trim$(frmFindRef.txtItem(0).Text)
                lblCust.Tag = "(" & Val(frmFindRef.Tag) & ")"
            Else
                lblCust.Caption = Trim$(frmFindRef.txtItem(0).Text)
                lblCust.Tag = Val(frmFindRef.Tag)
            End If
        End If
       Unload frmFindRef
       Set frmFindRef = Nothing
    End If

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim recSelected As Boolean

    Select Case Index
    Case 0:     'Find reservations
        If lstBrand.ListCount > 0 Then
            If lstBrand.selCount <= 0 Then
                Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstPackageType.ListCount > 0 Then
            If lstPackageType.selCount <= 0 Then
                Call MsgBox("Select a product type(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstTourMarket.ListCount > 0 Then
            If lstTourMarket.selCount <= 0 Then
                Call MsgBox("Select a tour market(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        If lstTourClassification.ListCount > 0 Then
            If lstTourClassification.selCount <= 0 Then
                Call MsgBox("Select a tour class(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
    
        If CDate(dtPick(0).Value) > CDate(dtPick(1).Value) Then
            MsgBox "Please check the dates", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        Call FindReservations
        
    Case 1:     'Process Reservations
        
        'Determine if there are records selected
        recSelected = False
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                recSelected = True
                Exit For
            End If
        Next i

        If recSelected = True Then
            Call ProcessReservations
        Else
            MsgBox "No Reservations were selected!", vbExclamation, GetAppTitle
        End If
    
    Case 2:     'Cancel
        Unload Me
    
    End Select
    
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
            
    'Load combo boxes
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type='BRAND TYPE' AND id > 0 "
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type='PACKAGE TYPE' AND id > 0 "
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type='TOUR MARKET TYPE' AND id > 0 "
    txtSQL$ = txtSQL$ & "; SELECT id, description FROM lookup WHERE type='TOUR CLASSIFICATION TYPE' AND id > 0 "
    txtSQL$ = txtSQL$ & "; SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & gCoID & " AND type = 'P' ORDER by journal_code"
    txtSQL$ = txtSQL$ & "; SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & gCoID & " AND active = 1 ORDER BY acc_no"
    
    'Load currency combo box
    Call LoadBox(cmbCurr, txtSQL, 0)
    If gAPCurr = "" Then
        Call ChooseText_wDash(cmbCurr, gCurr)
    Else
        Call ChooseText_wDash(cmbCurr, gAPCurr)
    End If
    
    'Load brand combo box
    Call LoadBox_wText2(lstBrand, RECSET(4).NextRecordset, 0, vALL)
    'Load product type combo box
    Call LoadBox_wText2(lstPackageType, RECSET(4).NextRecordset, 0, vALL)
    'Load tour market combo box
    Call LoadBox_wText2(lstTourMarket, RECSET(4).NextRecordset, 0, vALL)
    'Load tour region combo box
    Call LoadBox_wText2(lstTourClassification, RECSET(4).NextRecordset, 0, vALL)
    'Load Journal combo box
    Call LoadBox2(cmbJour, RECSET(4).NextRecordset, 0)
    If Len(Trim$(gAPJour)) > 0 Then
        Call ChooseText_wDash(cmbJour, gAPJour)
    End If
    'Load Account combo box
    Call LoadBox2(cmbAcct, RECSET(4).NextRecordset, 0)
    If Len(gAPPayment) > 0 Then
        Call ChooseText_wDash(cmbAcct, gAPPayment)
    End If
    
    lstBrand.Selected(0) = True
    lstPackageType.Selected(0) = True
    lstTourMarket.Selected(0) = True
    lstTourClassification.Selected(0) = True
    
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Format(Now, gDateFmt)
        
    lblJourAcct.Caption = ""
    lblJourAcctDesc.Caption = ""
    lblJourAcctDrCr.Caption = ""
    
    fme(1).ZOrder 0
    txtAmt.Visible = False
    txtNote.Visible = False
    
    Loading = False
        
    Call InitForm(Me)
    
End Sub
Private Sub ProcessReservations()
Dim txtSQL$
Dim jType As String
Dim i As Integer
Dim rcds&
Dim DrDescription As String
Dim CrDescription As String
Dim transNumber() As Long
Dim base_amt As String
Dim foreign_amt As String
Dim address1 As String
Dim address2 As String
Dim address3 As String
Dim address4 As String

    'Validate Balance
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            If Not IsNumeric(grd.TextMatrix(i, 3)) Or Val(grd.TextMatrix(i, 3)) = 0 Then
                MsgBox "Please enter a valid amount.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
    Next i

    If cmbJour.ListIndex < 0 Then
        MsgBox "Journal must be selected!", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    If cmbJType.ListIndex < 0 Then
        MsgBox "Journal Type must be selected!", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    If cmbAcct.ListIndex < 0 Then
        MsgBox "Account must be selected!", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    If MsgBox("Are you sure you want to process the selected Reservations", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
    'Save journal type
    If cmbJType.ListIndex < 0 Then
        jType = ""
    Else
        jType = Trim$(Left$(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
    End If
    
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            ReDim Preserve transNumber(i)
            'Get next available transaction number
            transNumber(i) = CDbl(GetId("TRANSACTION"))
            If transNumber(i) <= 0 Then
                MsgBox "Error Generating Transaction Numbers.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
    Next i
    
    gDB.BeginTrans
    'Loop through selected grid rows
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            
            'Retrieve address details of customer
            txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4, third_party_id FROM customer_view WHERE customer_id = " & grd.TextMatrix(i, 7)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'Use address of third party(bill to address)
                If RECSET(0)("third_party_id") > 0 Then
                    txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4 FROM customer_view WHERE customer_id = " & RECSET(0)("third_party_id")
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        address1 = RECSET(0)("post_address_1")
                        address2 = RECSET(0)("post_address_2")
                        address3 = RECSET(0)("post_address_3")
                        address4 = RECSET(0)("post_address_4")
                    End If
                Else    'location address
                    address1 = RECSET(0)("post_address_1")
                    address2 = RECSET(0)("post_address_2")
                    address3 = RECSET(0)("post_address_3")
                    address4 = RECSET(0)("post_address_4")
                End If
            End If
            
            'Set Description
            DrDescription = "Res# " & Trim$(CStr(grd.TextMatrix(i, 2))) & " - Ref/Comm - " & Format(Now, "short date")
            CrDescription = "Res# " & Trim$(CStr(grd.TextMatrix(i, 2))) & " - Ref/Comm - " & Format(Now, "short date")
            
            'Store the amount of the reservation in its selling currency
            foreign_amt = Val(grd.TextMatrix(i, 3))
            'Calculate and store the amount of the reservation in the default currency of the company
            base_amt = Format(Val(grd.TextMatrix(i, 3)) / Val(grd.TextMatrix(i, 8)), "#0.00")
            
            'Insert record into Transaction File
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, customer, name, currency_code, exchange, check_mco, gross, net, debit_credit, description, open_item, status1, due_date, address_1, address_2, address_3, address_4, creator_id, paid_amt, note) VALUES "
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", '" & Format(Now, gDateFmt) & "', " & gCoID & ", '" & Left$(Trim$(cmbJour.Text), InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', 'C', " & Val(grd.TextMatrix(i, 7)) & ", '" & Trim$(FixQuote(grd.TextMatrix(i, 6))) & "', '" & Left$(Trim$(cmbCurr.Text), InStr(cmbCurr.Text, "-") - 1) & "', " & Val(grd.TextMatrix(i, 8)) & ", '', CONVERT(Money, '" & base_amt & "'), CONVERT(Money, '" & base_amt & "'), '" & Trim$(lblJourAcctDrCr.Caption) & "', '" & Trim$(FixQuote(CrDescription)) & "', 1, 1, '" & Format(DateAdd("d", 7, Now), gDateFmt) & "', '" & Left$(Trim$(FixQuote(address1)), 49) & "', '" & Left$(Trim$(FixQuote(address2)), 49) & "', '" & Left$(Trim$(FixQuote(address3)), 49) & "', '" & Left$(Trim$(FixQuote(address4)), 49) & "', '" & FixQuote(gUSRID) & "', 0, '" & Trim(grd.TextMatrix(i, 9)) & "')"
            
            'Insert leg 0 record into transaction_detail file
            txtSQL$ = txtSQL$ & ";INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, app_local, app_us, created_by, description) VALUES "
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", 0, '" & Trim$(lblJourAcctDrCr.Caption) & "', '" & Trim$(lblJourAcct.Caption) & "', 'T', '', " & Val(foreign_amt) & ", " & Val(base_amt) & ", 2,'" & Trim$(FixQuote(CrDescription)) & "' )"
            
            'Insert Leg 1 into transaction_detail file
            txtSQL$ = txtSQL$ & ";INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES "
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", 1, 'D', '" & Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1) & "', 'B', '" & Val(grd.TextMatrix(i, 2)) & "', 'R', '" & Trim$(FixQuote(DrDescription)) & "', " & foreign_amt & ", " & base_amt & ", 1, 0, 0, '0', 0, 0, 0, 0)"
            
            'Update Trip_Header
            txtSQL$ = txtSQL$ & ";UPDATE trip_header SET totRec = (totRec - " & base_amt & "), totRecf = (totRecf - " & foreign_amt & "), totRef = (totRef + " & base_amt & ") WHERE trip_id = " & Val(grd.TextMatrix(i, 2))
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
        End If
    Next i
    gDB.CommitTrans
    
    MsgBox "Reservations were successfully processed!", vbExclamation, GetAppTitle
    
    Unload Me
End Sub
Private Sub FindReservations()
Dim txtSQL$
Dim brands$
Dim packageTypes$
Dim tourMarkets$
Dim tourClassifications$
Dim i As Integer
    
    txtAmt.Visible = False
    txtAmt.Text = ""
    txtNote.Visible = False
    txtNote.Text = ""
    
    'Determine brand selection criteria
    brands = ""
    If lstBrand.Selected(0) = True Then  'All brands are selected
        For i = 1 To lstBrand.ListCount - 1
            If i = 1 Then
                brands = lstBrand.ItemData(i)
            Else
                brands = brands & ", " & lstBrand.ItemData(i)
            End If
        Next i
    Else    'only include selected brands
        For i = 1 To lstBrand.ListCount - 1
            If lstBrand.Selected(i) = True Then
                If Len(brands) = 0 Then
                    brands = lstBrand.ItemData(i)
                Else
                    brands = brands & ", " & lstBrand.ItemData(i)
                End If
            End If
        Next i
    End If
    
    'Determine package type selection criteria
    packageTypes = ""
    If lstPackageType.Selected(0) = True Then  'All package types are selected
        For i = 1 To lstPackageType.ListCount - 1
            If i = 1 Then
                packageTypes = lstPackageType.ItemData(i)
            Else
                packageTypes = packageTypes & ", " & lstPackageType.ItemData(i)
            End If
        Next i
    Else    'only include selected Package Types
        For i = 1 To lstPackageType.ListCount - 1
            If lstPackageType.Selected(i) = True Then
                If Len(packageTypes) = 0 Then
                    packageTypes = lstPackageType.ItemData(i)
                Else
                    packageTypes = packageTypes & ", " & lstPackageType.ItemData(i)
                End If
            End If
        Next i
    End If
    
    'Determine tour market selection criteria
    tourMarkets = ""
    If lstTourMarket.Selected(0) = True Then  'All tour markets are selected
        For i = 1 To lstTourMarket.ListCount - 1
            If i = 1 Then
                tourMarkets = lstTourMarket.ItemData(i)
            Else
                tourMarkets = tourMarkets & ", " & lstTourMarket.ItemData(i)
            End If
        Next i
    Else    'only include selected tour market
        For i = 1 To lstTourMarket.ListCount - 1
            If lstTourMarket.Selected(i) = True Then
                If Len(tourMarkets) = 0 Then
                    tourMarkets = lstTourMarket.ItemData(i)
                Else
                    tourMarkets = tourMarkets & ", " & lstTourMarket.ItemData(i)
                End If
            End If
        Next i
    End If
    
    'Determine tour classification selection criteria
    tourClassifications = ""
    If lstTourClassification.Selected(0) = True Then  'All tour classifications are selected
        For i = 1 To lstTourClassification.ListCount - 1
            If i = 1 Then
                tourClassifications = lstTourClassification.ItemData(i)
            Else
                tourClassifications = tourClassifications & ", " & lstTourClassification.ItemData(i)
            End If
        Next i
    Else    'only include selected Tour Classifications
        For i = 1 To lstTourClassification.ListCount - 1
            If lstTourClassification.Selected(i) = True Then
                If Len(tourClassifications) = 0 Then
                    tourClassifications = lstTourClassification.ItemData(i)
                Else
                    tourClassifications = tourClassifications & ", " & lstTourClassification.ItemData(i)
                End If
            End If
        Next i
    End If

    'Note : trip_header_view is used here instead of trip_header_acct_view
    ' because actual payments/cheques are paid to the specific customer and not the "bill to" customer
    
    'Build search criteria string (convert the balance to a positive amount)
    txtSQL$ = "SELECT DISTINCT TOP 500 trip_header_view1.trip_id, '', trip_header_view1.trip_id as trip_num, (trip_header_view1.totPricef - trip_header_view1.totCommf - trip_header_view1.totRecf) * -1 as bal, trip_header_view1.sale_curr, trip_header_view1.start_date, ltrim(rtrim(trip_header_view1.name)), trip_header_view1.customer_id, trip_header_view1.exchange FROM trip_header_view1 INNER JOIN fit_trip_detail_supplier ON trip_header_view1.trip_id = fit_trip_detail_supplier.trip_id WHERE trip_header_view1.company_code = " & gCoID & " AND (trip_header_view1.totPricef - trip_header_view1.totCommf - trip_header_view1.totRecf) < 0 AND trip_header_view1.start_date >= '" & Format(dtPick(0).Value, gDateFmt) & "' AND trip_header_view1.start_date <= '" & Format(dtPick(1).Value, gDateFmt) & "' AND trip_header_view1.sale_curr = '" & Trim$(Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1)) & "'"

    'Include search criteria - customer
    If lblCust.Caption <> "" Then
        txtSQL$ = txtSQL$ & " AND trip_header_view1.customer_id = " & lblCust.Tag & ""
    End If
    
    'Include search criteria - brands
    If brands <> "" Then
        txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.brand_id IN (" & brands & ")"
    End If
    
    'Include search criteria - product type
    If packageTypes <> "" Then
        txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.pckg_type IN (" & packageTypes & ")"
    End If
    
    'Include search criteria - tour market
    If tourMarkets <> "" Then
        txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.tour_market_id IN (" & tourMarkets & ")"
    End If
    
    'Include search criteria - tour class
    If tourClassifications <> "" Then
        txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.tour_classification_id IN (" & tourClassifications & ")"
    End If
        
    'Include sort criteria
    If srtmnu(0).checked Then
        txtSQL$ = txtSQL$ & " order by trip_header_view1.name"
    ElseIf srtmnu(1).checked Then
        txtSQL$ = txtSQL$ & " order by trip_header_view1.trip_id"
    ElseIf srtmnu(2).checked Then
        txtSQL$ = txtSQL$ & " order by trip_header_view1.start_date"
    End If
        
    'Set grid column widths
    grd.Cols = 10
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 180   'x
    grd.ColWidth(2) = 800   'Reservation#
    grd.ColWidth(3) = 1000  'Balance Due
    grd.ColWidth(4) = 750   'Currency
    grd.ColWidth(5) = 1000  'Dept. Date
    grd.ColWidth(6) = 3000  'Customer Name
    grd.ColAlignment(6) = flexAlignLeftCenter
    grd.ColWidth(7) = 0     'Customer#(Hidden)
    grd.ColWidth(8) = 0     'Exchange Rate(Hidden)
    grd.ColWidth(9) = 4000  'Remittance Note
    
    'Clear and LoadVBForm the grid
    Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Bal. Due(-)" & vbTab & "Currency" & "Dept. Date" & vbTab & "Booking Customer" & vbTab & "Cust#" & vbTab & "Exchange" & vbTab & "Remittance Note")
    Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Bal. Due(-)" & vbTab & "Currency" & vbTab & "Dept. Date" & vbTab & "Booking Customer" & vbTab & "Cust#" & vbTab & "Exchange" & vbTab & "Remittance Note")

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    If Loading Then Exit Sub
    
    txtAmt.Visible = False
    txtNote.Visible = False
    'Place enterable text box into correct grid position
    If grd.row > 0 And (grd.col = 3) Then   'Balance Due Amount
        txtAmt.Visible = True
        txtAmt.Left = grd.CellLeft + grd.Left
        txtAmt.height = grd.cellheight
        txtAmt.Top = grd.CellTop + grd.Top
        txtAmt.width = grd.cellwidth
        txtAmt.Text = grd.Text
        txtAmt.ZOrder 0
        txtAmt.SetFocus
    ElseIf grd.row > 0 And (grd.col = 9) Then   'Remittance Note
        txtNote.Visible = True
        txtNote.Left = grd.CellLeft + grd.Left
        txtNote.height = grd.cellheight
        txtNote.Top = grd.CellTop + grd.Top
        txtNote.width = grd.cellwidth
        txtNote.Text = Trim(grd.Text)
        txtNote.ZOrder 0
        txtNote.SetFocus
    ElseIf grd.row > 0 And grd.col = 1 Then 'Select/Deselect row
        If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
            grd.Text = "x"
        Else
            grd.Text = ""
        End If
    End If
    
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

Private Sub lstPackageType_Click()
Dim i As Integer
    
    'Select/Deselect appropriate companies within the list
    If lstPackageType.ListIndex = 0 Then
        For i = 1 To lstPackageType.ListCount - 1
            lstPackageType.Selected(i) = False
        Next i
    Else
        lstPackageType.Selected(0) = False
    End If

End Sub

Private Sub lstTourClassification_Click()
Dim i As Integer
    
    'Select/Deselect appropriate companies within the list
    If lstTourClassification.ListIndex = 0 Then
        For i = 1 To lstTourClassification.ListCount - 1
            lstTourClassification.Selected(i) = False
        Next i
    Else
        lstTourClassification.Selected(0) = False
    End If

End Sub

Private Sub lstTourMarket_Click()
Dim i As Integer
    
    'Select/Deselect appropriate companies within the list
    If lstTourMarket.ListIndex = 0 Then
        For i = 1 To lstTourMarket.ListCount - 1
            lstTourMarket.Selected(i) = False
        Next i
    Else
        lstTourMarket.Selected(0) = False
    End If

End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer

    For i = 0 To 1
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i
    srtmnu(Index).checked = True

End Sub

Private Sub TabStrip1_Click()
Dim x As Integer
    fme(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To 4
        If x = TabStrip1.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x

End Sub

Private Sub txtAmt_Change()
Dim i As Integer

    If Loading Then Exit Sub
    'Set selected grid cell with value from text box
    If grd.rowsel > 0 And grd.ColSel > 1 Then
        For i = grd.row To grd.rowsel
            grd.TextMatrix(i, grd.col) = txtAmt.Text
        Next i
    End If
End Sub
Private Sub txtAmt_GotFocus()
    txtAmt.SelStart = 0
    txtAmt.SelLength = Len(txtAmt.Text)
End Sub

Private Sub txtAmt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft Then
        If grd.col > grd.FixedCols Then
            grd.col = grd.col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grd.col < grd.Cols - 1 Then
            grd.col = grd.col + 1
        End If
    ElseIf KeyCode = vbKeyDown Then
        If grd.row < grd.Rows - 1 Then
            grd.row = grd.row + 1
        End If
    ElseIf KeyCode = vbKeyUp Then
        If grd.row > grd.FixedRows Then
            grd.row = grd.row - 1
        End If
    End If
End Sub

Private Sub txtNote_Change()
Dim i As Integer

    If Loading Then Exit Sub
    'Set selected grid cell with value from text box
    If grd.rowsel > 0 And grd.ColSel > 1 Then
        For i = grd.row To grd.rowsel
            grd.TextMatrix(i, grd.col) = txtNote.Text
        Next i
    End If
End Sub

Private Sub txtNote_GotFocus()
    txtNote.SelStart = 0
    txtNote.SelLength = Len(txtNote.Text)
End Sub

Private Sub txtNote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft Then
        If grd.col > grd.FixedCols Then
            grd.col = grd.col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grd.col < grd.Cols - 1 Then
            grd.col = grd.col + 1
        End If
    ElseIf KeyCode = vbKeyDown Then
        If grd.row < grd.Rows - 1 Then
            grd.row = grd.row + 1
        End If
    ElseIf KeyCode = vbKeyUp Then
        If grd.row > grd.FixedRows Then
            grd.row = grd.row - 1
        End If
    End If
End Sub
