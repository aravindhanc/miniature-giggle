VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmARFind 
   Caption         =   "Search For Receivables"
   ClientHeight    =   8628
   ClientLeft      =   2148
   ClientTop       =   888
   ClientWidth     =   11148
   LinkTopic       =   "Form1"
   ScaleHeight     =   8628
   ScaleWidth      =   11148
   Begin VB.Frame frme 
      Height          =   4215
      Index           =   1
      Left            =   120
      TabIndex        =   22
      Top             =   4320
      Width           =   10935
      Begin VB.CommandButton btnsel 
         Caption         =   "&Print"
         Height          =   375
         Index           =   4
         Left            =   2880
         TabIndex        =   48
         Top             =   3720
         Width           =   1215
      End
      Begin VB.CheckBox chkOpenItem 
         Caption         =   "Open Item Balance"
         Height          =   255
         Left            =   960
         TabIndex        =   47
         Top             =   3840
         Width           =   1815
      End
      Begin VB.TextBox txtBatchDesc 
         Enabled         =   0   'False
         Height          =   195
         Left            =   120
         MaxLength       =   50
         TabIndex        =   18
         Top             =   3840
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   9480
         TabIndex        =   15
         Top             =   3720
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   1
         Left            =   7800
         TabIndex        =   14
         Top             =   3720
         Width           =   1215
      End
      Begin VB.CheckBox chk 
         Caption         =   "Select All"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   3480
         Width           =   1095
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   3135
         Left            =   120
         TabIndex        =   12
         Top             =   360
         Width           =   10695
         _ExtentX        =   18860
         _ExtentY        =   5525
         _Version        =   393216
         Cols            =   8
         SelectionMode   =   1
         AllowUserResizing=   1
      End
      Begin VB.Label lblBatch 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5520
         TabIndex        =   27
         Top             =   3840
         Width           =   1335
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to select a booking for receivables."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   165
         Width           =   4575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Batch # :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   4560
         TabIndex        =   23
         Top             =   3840
         Width           =   975
      End
   End
   Begin VB.Frame frme 
      Caption         =   "Search Criteria For Receivables"
      Height          =   4215
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   0
      Width           =   10935
      Begin VB.TextBox txtFileName 
         Height          =   975
         Left            =   7080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   46
         Top             =   960
         Width           =   3735
      End
      Begin VB.CommandButton cmdImportFile 
         Caption         =   "Import File :"
         Height          =   375
         Left            =   5950
         TabIndex        =   45
         Top             =   960
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   6960
         TabIndex        =   39
         Top             =   2760
         Width           =   3855
         Begin VB.CheckBox chkSearch 
            Caption         =   "Search by Departure Date"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   8
            Top             =   120
            Width           =   2295
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   300
            Index           =   0
            Left            =   600
            TabIndex        =   9
            Top             =   480
            Width           =   1395
            _ExtentX        =   2455
            _ExtentY        =   529
            _Version        =   393216
            Format          =   83099649
            CurrentDate     =   36804
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   300
            Index           =   1
            Left            =   2400
            TabIndex        =   10
            Top             =   480
            Width           =   1395
            _ExtentX        =   2455
            _ExtentY        =   529
            _Version        =   393216
            Format          =   83099649
            CurrentDate     =   36804
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   2040
            TabIndex        =   41
            Top             =   480
            Width           =   255
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   0
            TabIndex        =   40
            Top             =   510
            Width           =   495
         End
      End
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   6960
         TabIndex        =   36
         Top             =   1920
         Width           =   3855
         Begin VB.TextBox txtTripId 
            Height          =   285
            Index           =   0
            Left            =   720
            TabIndex        =   6
            Top             =   480
            Width           =   975
         End
         Begin VB.TextBox txtTripId 
            Height          =   285
            Index           =   1
            Left            =   2400
            TabIndex        =   7
            Top             =   480
            Width           =   975
         End
         Begin VB.CheckBox chkSearch 
            Caption         =   "Search by Reservation#"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   5
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   38
            Top             =   480
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "To:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   5
            Left            =   1920
            TabIndex        =   37
            Top             =   480
            Width           =   375
         End
      End
      Begin VB.ComboBox cmbCompany 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   960
         Width           =   4455
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Reset"
         Height          =   375
         Index           =   3
         Left            =   9480
         TabIndex        =   16
         Top             =   3720
         Width           =   1215
      End
      Begin VB.Frame frme 
         Caption         =   "Batch Type"
         Height          =   615
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   10695
         Begin VB.ComboBox cmbCurr 
            Height          =   315
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   210
            Width           =   3615
         End
         Begin VB.OptionButton optType 
            Caption         =   "Post / Clear From Debtors"
            Height          =   255
            Index           =   1
            Left            =   2640
            TabIndex        =   1
            Top             =   240
            Width           =   2295
         End
         Begin VB.OptionButton optType 
            Caption         =   "Print / Move To Debtors"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   0
            Top             =   240
            Value           =   -1  'True
            Width           =   2175
         End
         Begin VB.Label lbl 
            Caption         =   "Currency:"
            Height          =   255
            Index           =   4
            Left            =   6120
            TabIndex        =   42
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdCust 
         Caption         =   "..."
         Height          =   255
         Left            =   6480
         TabIndex        =   17
         Top             =   3720
         Width           =   435
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Find (max 1000)"
         Height          =   375
         Index           =   0
         Left            =   7560
         TabIndex        =   11
         Top             =   3720
         Width           =   1335
      End
      Begin VB.Frame fme 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   1
         Left            =   240
         TabIndex        =   28
         Top             =   1800
         Width           =   5415
         Begin VB.ListBox lstBrand 
            Height          =   1128
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   29
            Top             =   240
            Width           =   5175
         End
      End
      Begin VB.Frame fme 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   5
         Left            =   240
         TabIndex        =   43
         Top             =   1800
         Width           =   5415
         Begin VB.ListBox lstOffice 
            Height          =   1128
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   44
            Top             =   240
            Width           =   5175
         End
      End
      Begin VB.Frame fme 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   4
         Left            =   240
         TabIndex        =   34
         Top             =   1800
         Width           =   5415
         Begin VB.ListBox lstTourClassification 
            Height          =   1128
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   35
            Top             =   240
            Width           =   5175
         End
      End
      Begin VB.Frame fme 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   3
         Left            =   240
         TabIndex        =   32
         Top             =   1800
         Width           =   5415
         Begin VB.ListBox lstTourMarket 
            Height          =   1128
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   240
            Width           =   5175
         End
      End
      Begin VB.Frame fme 
         BorderStyle     =   0  'None
         Height          =   1695
         Index           =   2
         Left            =   240
         TabIndex        =   30
         Top             =   1800
         Width           =   5415
         Begin VB.ListBox lstPackageType 
            Height          =   1128
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   240
            Width           =   5175
         End
      End
      Begin MSComctlLib.TabStrip TabStrip1 
         Height          =   2175
         Left            =   120
         TabIndex        =   4
         Top             =   1440
         Width           =   5775
         _ExtentX        =   10181
         _ExtentY        =   3831
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   5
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
            BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               Caption         =   "Booking Location"
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   5400
         Top             =   960
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label lblCust 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000001&
         Height          =   375
         Left            =   960
         TabIndex        =   25
         Top             =   3720
         Width           =   5415
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Company:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   21
         Top             =   960
         Width           =   735
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Customer:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   20
         Top             =   3720
         Width           =   735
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
      Caption         =   "S&ort"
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
         Caption         =   "By &Start Date"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmARFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type ImportType
    res_no As Long
    dept_date As String
    paid_amount As Currency
    lead_pax As String
End Type

Private ImportType_id() As ImportType

Dim Loading As Integer
Dim reservation_numbers As String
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

Private Sub chkSearch_Click(Index As Integer)
    If Index = 0 Then   'Search by Reservation#
        If chkSearch(0).Value = 1 Then
            txtTripId(0).enabled = True
            txtTripId(1).enabled = True
        Else
            txtTripId(0).enabled = False
            txtTripId(1).enabled = False
        End If
    Else    'Search by Departure Date
        If chkSearch(1).Value = 1 Then
            DTPick(0).enabled = True
            DTPick(1).enabled = True
        Else
            DTPick(0).enabled = False
            DTPick(1).enabled = False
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
                lblCust.Caption = Trim(frmFindRef.txtItem(0).Text)
                lblCust.Tag = "(" & Val(frmFindRef.Tag) & ")"
            Else
                lblCust.Caption = Trim(frmFindRef.txtItem(0).Text)
                txtSQL$ = "Select customer_id FROM customer "
                txtSQL$ = txtSQL$ & " WHERE third_party_id = " & Val(frmFindRef.Tag)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    lblCust.Tag = "(" & Val(frmFindRef.Tag)
                    Do Until RECSET(0).EOF
                        lblCust.Tag = lblCust.Tag & ","
                        lblCust.Tag = lblCust.Tag & RECSET(0)("customer_id")
                        RECSET(0).MoveNext
                    Loop
                    lblCust.Tag = lblCust.Tag & ")"
                End If
            End If
        End If
       Unload frmFindRef
       Set frmFindRef = Nothing
    End If

End Sub

Private Sub cmdImportFile_Click()
 ' Set CancelError is True
  CommonDialog1.CancelError = True
  On Error GoTo ErrHandler
  ' Set flags
  CommonDialog1.flags = cdlOFNHideReadOnly
  ' Set filters
  CommonDialog1.Filter = "Text (*.txt)|*.txt"
  ' Specify default filter
  CommonDialog1.FilterIndex = 2
  ' Display the Open dialog box
  CommonDialog1.ShowOpen
  ' Display name of selected file
  txtFileName.Text = Trim(CommonDialog1.fileName)
  Exit Sub
  
ErrHandler:
  'User pressed the Cancel button
  Exit Sub
End Sub


Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim jType As String

'KC fix error batch overflow
'Dim i, batch As Integer
Dim i As Integer
Dim batch As Long
Dim batchType As String
Dim totRows As Long
Dim rcds&
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim param() As String
Dim subfrmTxt() As String
Dim rptTitle As String
Dim rptName As String
Dim trips As String

    Select Case Index
    Case 0:     'Find reservations
        If txtFileName.Text = "" Then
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
            If lstOffice.ListCount > 0 Then
                If lstOffice.selCount <= 0 Then
                    Call MsgBox("Select an Office.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
            
            If CDate(DTPick(0).Value) > CDate(DTPick(1).Value) Then
                MsgBox "Please check the dates", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        Else
            'File has been imported
            
            If Trim(lblCust.Tag) = "" Then
                MsgBox "Please select a customer for this import file.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            
        End If
        Call FindTransactions
        
    Case 1:     'Save Reservations
        gCHANGE = False
       
        'Save batch type (M - Print/Move Batch, P - Post/Clear Batch)
        If optType(0).Value = True Then
            batchType = "M"
        Else
            batchType = "P"
        End If

        'Prevent duplicate entries from being saved
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                'Search receivable file for this booking
                txtSQL$ = "SELECT trip_id, batch_no FROM receivable WHERE trip_id = " & grd.TextMatrix(i, 2) & " AND batch_type = '" & batchType & "'"
                rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                If rcds& > 0 Then
                    MsgBox "Reservation# " & RECSET(0)("trip_id") & " already exists in the batch # " & Trim(RECSET(0)("batch_no")) & ". Deselect this reservation before saving.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            End If
        Next i
            
        batch = Val(lblBatch.Caption)
        
        gDB.BeginTrans
        'Batch Type is Print/Move
        If optType(0).Value = True Then
            'Loop through selected grid rows
            For i = 1 To grd.Rows - 1
                If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                    'Insert record into receivable file
                    txtSQL$ = "INSERT INTO receivable (batch_no, trip_id, transaction_number, amt, currency_code, company_code, customer_id, name, print_item, batch_type, exchange, office_id, user_id)"
                    txtSQL$ = txtSQL$ & " VALUES (" & batch & ", " & grd.TextMatrix(i, 2) & ", 0, " & grd.TextMatrix(i, 3) & ", '" & grd.TextMatrix(i, 4) & "', " & grd.TextMatrix(i, 11) & ", " & grd.TextMatrix(i, 8) & ", '" & FixQuote(grd.TextMatrix(i, 7)) & "', 0, '" & batchType & "', " & grd.TextMatrix(i, 9) & ", " & gOffID & ", '" & FixQuote(gUSRID) & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next i
        
        Else    'Batch Type is Post/Clear
            'Loop through selected grid rows
            For i = 1 To grd.Rows - 1
                If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                    'Insert record into receivable file
                    If RTrim(txtFileName) = "" Then
                        txtSQL$ = "INSERT INTO receivable (batch_no, trip_id, transaction_number, amt, currency_code, company_code, customer_id, name, print_item, batch_type, exchange, office_id, user_id)"
                        txtSQL$ = txtSQL$ & " VALUES (" & batch & ", " & grd.TextMatrix(i, 2) & ", " & grd.TextMatrix(i, 5) & ", " & grd.TextMatrix(i, 3) & ", '" & grd.TextMatrix(i, 4) & "', " & gCoID & ", " & grd.TextMatrix(i, 8) & ", '" & FixQuote(grd.TextMatrix(i, 7)) & "', 0, '" & batchType & "', 0, " & gOffID & ", '" & FixQuote(gUSRID) & "')"
                    Else
                        txtSQL$ = "INSERT INTO receivable (batch_no, trip_id, transaction_number, amt, currency_code, company_code, customer_id, name, print_item, batch_type, exchange, office_id, user_id, paid_amt)"
                        txtSQL$ = txtSQL$ & " VALUES (" & batch & ", " & grd.TextMatrix(i, 2) & ", " & grd.TextMatrix(i, 5) & ", " & grd.TextMatrix(i, 3) & ", '" & grd.TextMatrix(i, 4) & "', " & gCoID & ", " & grd.TextMatrix(i, 8) & ", '" & FixQuote(grd.TextMatrix(i, 7)) & "', 0, '" & batchType & "', 0, " & gOffID & ", '" & FixQuote(gUSRID) & "', " & grd.TextMatrix(i, 10) & ")"
                    End If
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            Next i
        End If
        gDB.CommitTrans
        MsgBox "Batch # " & batch & " successfully saved!", vbExclamation, GetAppTitle
        Unload Me
        
    Case 2:     'Cancel
        Unload Me
    
    Case 3:     'Reset Search fields
        'clear grid
        totRows = grd.Rows - 1
        grd.clear
        For i = totRows To 2 Step -1
            grd.RemoveItem i
        Next i
        frme(2).enabled = True
        optType(0).enabled = True
        optType(1).enabled = True
        
        txtFileName.Text = ""

    Case 4:     'Print Invoices
        trips = ""
        For i = 1 To grd.Rows - 1
            If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
                'Determine Trip Numbers selected
                If Trim(trips) = "" Then
                    trips = Val(grd.TextMatrix(i, 2))
                Else
                    trips = trips & ", " & Val(grd.TextMatrix(i, 2))
                End If
            End If
        Next i

        frmTxt$ = "{trip_header_view.trip_id} IN [" & trips & "]"
        ReDim param(8)
        param(1) = ""
        param(2) = ""
        param(3) = ""
        param(4) = ""
        param(5) = ""
        param(6) = 0
        If chkOpenItem.Value = vbChecked Then
            param(7) = "Y"
        Else
            param(7) = "N"
        End If
        param(8) = 0
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptTitle = "Invoices"
        rptName = gRPTDIR & "invoice" & gCoID & "_" & gOffID & ".rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
     
    'Set batch #
    If Val(Me.Tag) > 0 Then
        txtSQL$ = "SELECT DISTINCT batch_no, batch_type from receivable WHERE batch_no = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            lblBatch.Caption = RECSET(0)("batch_no")
            'Batch Type is Print/Move
            If RECSET(0)("batch_type") = "M" Then
                optType(0).enabled = True
                optType(0).Value = True
                optType(1).enabled = False
            Else    'Batch Type is Clear from Debtors
                optType(0).enabled = False
                optType(1).enabled = True
                optType(1).Value = True
                cmbCurr.enabled = False
            End If
        End If
        btnSel(3).Visible = False
        cmdImportFile.enabled = False
        txtFileName.enabled = False
        txtFileName.Text = ""
    Else
        'Get next available A/R Batch Number
        If Trim(lblBatch.Caption) = "0" Then
            lblBatch.Caption = Val(GetId("ARP_BATCH"))
        End If
        btnSel(3).Visible = True
    End If
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
         
    'Load currency combo box
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox_wText(cmbCurr, txtSQL, 0, vALL)
    cmbCurr.ListIndex = 0
    
    'Load company combo box
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbCompany, txtSQL, 0)
    
    'Load brand combo box
    txtSQL$ = "SELECT id, description FROM lookup WHERE type='BRAND TYPE' AND id > 0 "
    Call LoadBox_wText(lstBrand, txtSQL, 0, vALL)
    lstBrand.Selected(0) = True
    
    'Load product type combo box(exclude sub package)
    txtSQL$ = "SELECT id, description FROM lookup WHERE type='PACKAGE TYPE' AND id > 1"
    Call LoadBox_wText(lstPackageType, txtSQL, 0, vALL)
    lstPackageType.Selected(0) = True
    
    'Load tour market combo box
    txtSQL$ = "SELECT id, description FROM lookup WHERE type='TOUR MARKET TYPE' AND id > 0 "
    Call LoadBox_wText(lstTourMarket, txtSQL, 0, vALL)
    lstTourMarket.Selected(0) = True

    'Load tour region combo box
    txtSQL$ = "SELECT id, description FROM lookup WHERE type='TOUR CLASSIFICATION TYPE' AND id > 0 "
    Call LoadBox_wText(lstTourClassification, txtSQL, 0, vALL)
    lstTourClassification.Selected(0) = True
    
    'pgh mod1857 - Add Office selection
    'Load offices combo box
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(lstOffice, txtSQL$, 0, vALL)
    lstOffice.Selected(0) = True

    txtBatchDesc.Text = ""
    lblBatch.Caption = "0"
        
    chkSearch(0).Value = 0
    chkSearch(1).Value = 0
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(1).Value = Format(Now, gDateFmt)
    
    txtTripId(0).enabled = False
    txtTripId(1).enabled = False
    DTPick(0).enabled = False
    DTPick(1).enabled = False

    cmdImportFile.enabled = False
    txtFileName.enabled = False
    
    fme(1).ZOrder 0

    gCHANGE = False
    
    Call InitForm(Me)
    
End Sub
Private Sub FindTransactions()
Dim txtSQL$
Dim extraSQL$
Dim companies$
Dim brands$
Dim packageTypes$
Dim tourMarkets$
Dim tourClassifications$
Dim offices$
Dim i As Integer
Dim x As Long
Dim tempstr As String
Dim toprows As Integer

    toprows = 1000
    
    If txtFileName <> "" Then
        Call ImportTextFile
    End If
    
    If chkSearch(0).Value = 0 Then
        'Determine brand selection criteria
        brands = ""
        If lstBrand.Selected(0) = True Then  'All brands are selected
            For i = 1 To lstBrand.ListCount - 1
                If i = 1 Then
                    brands = "0, " & lstBrand.ItemData(i)
                Else
                    brands = brands & ", " & lstBrand.ItemData(i)
                End If
            Next i
        Else    'only include selected brands
            For i = 1 To lstBrand.ListCount - 1
                If lstBrand.Selected(i) = True Then
                    If Len(brands) = 0 Then
                        brands = "0, " & lstBrand.ItemData(i)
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
                    packageTypes = "0, " & lstPackageType.ItemData(i)
                Else
                    packageTypes = packageTypes & ", " & lstPackageType.ItemData(i)
                End If
            Next i
        Else    'only include selected Package Types
            For i = 1 To lstPackageType.ListCount - 1
                If lstPackageType.Selected(i) = True Then
                    If Len(packageTypes) = 0 Then
                        packageTypes = "0, " & lstPackageType.ItemData(i)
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
                    tourMarkets = "0, " & lstTourMarket.ItemData(i)
                Else
                    tourMarkets = tourMarkets & ", " & lstTourMarket.ItemData(i)
                End If
            Next i
        Else    'only include selected tour market
            For i = 1 To lstTourMarket.ListCount - 1
                If lstTourMarket.Selected(i) = True Then
                    If Len(tourMarkets) = 0 Then
                        tourMarkets = "0, " & lstTourMarket.ItemData(i)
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
                    tourClassifications = "0, " & lstTourClassification.ItemData(i)
                Else
                    tourClassifications = tourClassifications & ", " & lstTourClassification.ItemData(i)
                End If
            Next i
        Else    'only include selected Tour Classifications
            For i = 1 To lstTourClassification.ListCount - 1
                If lstTourClassification.Selected(i) = True Then
                    If Len(tourClassifications) = 0 Then
                        tourClassifications = "0, " & lstTourClassification.ItemData(i)
                    Else
                        tourClassifications = tourClassifications & ", " & lstTourClassification.ItemData(i)
                    End If
                End If
            Next i
        End If
        
        'pgh mod1857 20.01.2006
        offices = ""
        If lstOffice.Selected(0) = True Then  'All offices selected
            For i = 1 To lstOffice.ListCount - 1
                If i = 1 Then
                    offices = "0, " & lstOffice.ItemData(i)
                Else
                    offices = offices & ", " & lstOffice.ItemData(i)
                End If
            Next i
        Else    'only include selected Package Types
            For i = 1 To lstOffice.ListCount - 1
                If lstOffice.Selected(i) = True Then
                    If Len(offices) = 0 Then
                        offices = "0, " & lstOffice.ItemData(i)
                    Else
                        offices = offices & ", " & lstOffice.ItemData(i)
                    End If
                End If
            Next i
        End If
    End If
    
    'Search for reservations to "Move to Debtors"
    If optType(0).Value = True Then
        txtSQL$ = "SELECT TOP " & toprows & " trip_id, '', trip_id as trip_num, (totPricef - totCommf - totRecf) as amt, sale_curr, group_name, start_date, name, customer_id, exchange, company_name, company_code FROM trip_header_acct_view WHERE status2 <> 'CI' AND company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex) & " AND (totPricef - totCommf - totRecf) <> 0"
        If lblCust.Caption <> "" Then
            txtSQL$ = txtSQL$ & " AND customer_id IN " & lblCust.Tag & ""
        End If
        If cmbCurr.ListIndex <> 0 Then     'pgh mod1857 - Optional Select Currency
            txtSQL$ = txtSQL$ & " AND sale_curr = '" & Trim(Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1)) & "'"
        End If
        
        'Include search criteria - reservation numbers
        If chkSearch(0).Value = 1 Then
            If Val(txtTripId(0).Text) <= 0 Or Val(txtTripId(1).Text) <= 0 Then
                MsgBox "Reservation# must be greater than zero.", vbOKOnly, GetAppTitle
                Exit Sub
            Else
                txtSQL$ = txtSQL$ & " AND trip_id >= " & txtTripId(0).Text & " AND trip_id <= " & txtTripId(1).Text
            End If
        End If
        
        'Include search criteria - departure date of reservations
        If chkSearch(1).Value = 1 Then
            txtSQL$ = txtSQL$ & " AND start_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND start_date <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
        End If
        
        'Include search criteria - brands/package types/tour markets/tour classification/offices
        If brands <> "" Or packageTypes <> "" Or tourMarkets <> "" Or tourClassifications <> "" Or offices <> "" Then
            extraSQL$ = " AND trip_header_acct_view.trip_id IN (SELECT DISTINCT trip_header_view1.trip_id FROM trip_header_view1, fit_trip_detail_supplier "
            extraSQL$ = extraSQL$ & " WHERE trip_header_view1.trip_id = fit_trip_detail_supplier.trip_id AND "
            'extraSQL$ = extraSQL$ & " fit_trip_detail_supplier.supplier_type = 0 and fit_trip_detail_supplier.contract_id = 0 and fit_trip_detail_supplier.supplier_id = 0 and fit_trip_detail_supplier.package_id > 0 AND"
            extraSQL$ = extraSQL$ & " trip_header_view1.status2 <> 'CI'"
            If companies <> "" Then
                extraSQL$ = extraSQL$ & " AND trip_header_view1.company_code IN (" & companies & ")"
            End If
            If lblCust.Caption <> "" Then
                extraSQL$ = extraSQL$ & " AND trip_header_view1.customer_id IN " & lblCust.Tag & ""
            End If
            'Include search criteria - reservation numbers
            If chkSearch(0).Value = 1 Then
                extraSQL$ = extraSQL$ & " AND trip_header_view1.trip_id >= " & txtTripId(0).Text & " AND trip_header_view1.trip_id <= " & txtTripId(1).Text & ""
            End If
            'Include search criteria - departure date of reservations
            If chkSearch(1).Value = 1 Then
                extraSQL$ = extraSQL$ & " AND trip_header_view1.start_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND trip_header_view1.start_date <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
            End If
            If brands <> "" Then
                extraSQL$ = extraSQL$ & " AND fit_trip_detail_supplier.brand_id IN (" & brands & ")"
            End If
            If packageTypes <> "" Then
                extraSQL$ = extraSQL$ & " AND fit_trip_detail_supplier.pckg_type IN (" & packageTypes & ")"
            End If
            If tourMarkets <> "" Then
                extraSQL$ = extraSQL$ & " AND fit_trip_detail_supplier.tour_market_id IN (" & tourMarkets & ")"
            End If
            If tourClassifications <> "" Then
                extraSQL$ = extraSQL$ & " AND fit_trip_detail_supplier.tour_classification_id IN (" & tourClassifications & ")"
            End If
            'pgh mod1857 20.01.2006
            If offices <> "" Then
                extraSQL$ = extraSQL$ & " AND trip_header_view1.office_id IN (" & offices & ")"
            End If
            txtSQL$ = txtSQL$ & extraSQL$ & ")"
        End If
        
        'Include sort criteria
        If srtmnu(0).checked Then
            txtSQL$ = txtSQL$ & " order by name"
        ElseIf srtmnu(1).checked Then
            txtSQL$ = txtSQL$ & " order by trip_id"
        ElseIf srtmnu(2).checked Then
            txtSQL$ = txtSQL$ & " order by start_date"
        End If
        
        'Set grid column widths
        grd.Cols = 12
        grd.ColWidth(0) = 0
        grd.ColWidth(1) = 180   'x
        grd.ColWidth(2) = 800   'Reservation#
        grd.ColWidth(3) = 1100  'Amount
        grd.ColWidth(4) = 750   'Currency
        grd.ColWidth(5) = 1800  'Passenger
        grd.ColWidth(6) = 1000  'Dept. Date
        grd.ColWidth(7) = 3000  'Customer Name
        grd.ColWidth(8) = 800   'Customer#
        grd.ColWidth(9) = 0     'Exchange Rate (Hidden)
        grd.ColWidth(10) = 800  'Company Name
        grd.ColWidth(11) = 0    'Company Code (Hidden)
        
        'Clear and LoadVBForm the grid
        Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Amount Owed" & vbTab & "Currency" & vbTab & "Lead Passenger" & vbTab & "Dept. Date" & vbTab & "Booking Customer" & vbTab & "Cust#" & vbTab & "Exchange" & vbTab & "Company Name" & vbTab & "Company Code")
        Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Amount Owed" & vbTab & "Currency" & vbTab & "Lead Passenger" & vbTab & "Dept. Date" & vbTab & "Booking Customer" & vbTab & "Cust#" & vbTab & "Exchange" & vbTab & "Company Name" & vbTab & "Company Code")
                
    Else    'Search for transactions to "Clear From Debtors" (ie. open items)
        If Trim(txtFileName) = "" Then

            txtSQL$ = "SELECT DISTINCT TOP " & toprows & " ref_number, '', CONVERT(int, ref_number) as trip_num, ROUND(((transaction_file.net - transaction_file.paid_amt) * transaction_file.exchange), 2) AS Outstanding , sale_curr, transaction_file.transaction_number, start_date, name, customer, trip_header.group_name FROM transaction_file, transaction_detail, trip_header, company, journal WHERE transaction_file.transaction_number = transaction_detail.transaction_number AND transaction_detail.ref_number = trip_header.trip_id AND transaction_file.journal_code = journal.journal_code AND open_item = 1 AND apply_to = 'B' AND journal.type = 'R' AND customer > 0 AND trip_header.company_code = " & cmbCompany.ItemData(cmbCompany.ListIndex)
            If lblCust.Caption <> "" Then
                txtSQL$ = txtSQL$ & " AND customer in " & lblCust.Tag & ""
            End If
            'pgh mod1857 - Select Currency
            txtSQL$ = txtSQL$ & " AND trip_header.sale_curr = '" & Trim(Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1)) & "'"
            
            'Search for transactions based on import file reservation numbers
            If reservation_numbers <> "" Then
                txtSQL$ = txtSQL$ & " AND CONVERT(int, ref_number) IN (" & reservation_numbers & ")"
            Else
            
                'Include search criteria - reservation numbers
                If chkSearch(0).Value = 1 Then
                    If txtTripId(0).Text <> "" Or txtTripId(1).Text <> "" Then
                        If (Val(txtTripId(0).Text) <= 0) Or (Val(txtTripId(1).Text) <= 0) Then
                            MsgBox "Reservation# must be greater than zero.", vbOKOnly, GetAppTitle
                            Exit Sub
                        Else
                            txtSQL$ = txtSQL$ & " AND CONVERT(int, ref_number) >= " & txtTripId(0).Text & " AND CONVERT(int, ref_number) <= " & txtTripId(1).Text
                        End If
                    End If
                End If
                               
                'Include search criteria - departure date of reservations
                If chkSearch(1).Value = 1 Then
                    txtSQL$ = txtSQL$ & " AND start_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND start_date <= '" & Format(DTPick(1).Value, gDateFmt) & "'"
                End If
                   
                'Include search criteria - brands/package types/tour markets/tour classification/offices
                If brands <> "" Or packageTypes <> "" Or tourMarkets <> "" Or tourClassifications <> "" Or offices <> "" Then
                    extraSQL$ = " AND trip_header.trip_id IN (SELECT DISTINCT trip_header_view1.trip_id FROM trip_header_view1 "
                    extraSQL$ = extraSQL$ & " LEFT JOIN fit_trip_detail_supplier ON trip_header_view1.trip_id = fit_trip_detail_supplier.trip_id"
                    extraSQL$ = extraSQL$ & " LEFT JOIN package_header ON fit_trip_detail_supplier.package_id = package_header.package_id"
                    extraSQL$ = extraSQL$ & " LEFT JOIN lookup AS a ON (package_header.brand_id = a.id AND a.type = 'BRAND TYPE')"
                    extraSQL$ = extraSQL$ & " LEFT JOIN lookup AS b ON (package_header.pckg_type = b.id AND b.type = 'PACKAGE TYPE')"
                    extraSQL$ = extraSQL$ & " LEFT JOIN lookup AS c ON (package_header.tour_market_id = c.id AND c.type = 'TOUR MARKET TYPE')"
                    extraSQL$ = extraSQL$ & " LEFT JOIN lookup AS d ON (package_header.tour_classification_id = d.id AND d.type = 'TOUR CLASSIFICATION TYPE')"
                    extraSQL$ = extraSQL$ & " WHERE "
                    If lblCust.Caption <> "" Then
                        extraSQL$ = extraSQL$ & " trip_header_view1.customer_id in " & lblCust.Tag & " AND"
                    End If
                    'Include search criteria - departure date of reservations
                    If chkSearch(1).Value = 1 Then
                        extraSQL$ = extraSQL$ & " trip_header_view1.start_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND trip_header_view1.start_date <= '" & Format(DTPick(1).Value, gDateFmt) & "' AND"
                    End If
                    If brands <> "" Then
                        extraSQL$ = extraSQL$ & " fit_trip_detail_supplier.brand_id IN (0, " & brands & ") AND"
                    End If
                    If packageTypes <> "" Then
                        extraSQL$ = extraSQL$ & " fit_trip_detail_supplier.pckg_type IN (0, " & packageTypes & ") AND"
                    End If
                    If tourMarkets <> "" Then
                        extraSQL$ = extraSQL$ & " fit_trip_detail_supplier.tour_market_id IN (0, " & tourMarkets & ") AND"
                    End If
                    If tourClassifications <> "" Then
                        extraSQL$ = extraSQL$ & " fit_trip_detail_supplier.tour_classification_id IN (0, " & tourClassifications & ") AND"
                    End If
                    'pgh mod1857 20.01.2006
                    If offices <> "" Then
                        extraSQL$ = extraSQL$ & " trip_header_view1.office_id IN (" & offices & ") AND"
                    End If
                    txtSQL$ = txtSQL$ & Left(extraSQL$, Len(extraSQL$) - 4) & ")"
                End If
            End If
            
            'Include sort criteria
            If srtmnu(0).checked Then
                txtSQL$ = txtSQL$ & " order by name"
            ElseIf srtmnu(1).checked Then
                txtSQL$ = txtSQL$ & " order by trip_num"
            ElseIf srtmnu(2).checked Then
                txtSQL$ = txtSQL$ & " order by start_date"
            End If
            
            'Set grid column widths
            grd.Cols = 10
            grd.ColWidth(0) = 0
            grd.ColWidth(1) = 180   'x
            grd.ColWidth(2) = 800   'Reservation#
            grd.ColWidth(3) = 1300  'Amt still owed by customer
            grd.ColWidth(4) = 750   'Currency
            grd.ColWidth(5) = 800   'Transaction#
            grd.ColWidth(6) = 1000  'Dept. Date
            grd.ColWidth(7) = 2500  'Customer Name
            grd.ColWidth(8) = 800   'Customer#
            grd.ColWidth(9) = 2000  'Lead Pax
            
            'Clear and LoadVBForm the grid
            Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Amt Outstanding" & vbTab & "Currency" & vbTab & "Trans#" & vbTab & "Dept. Date" & vbTab & "Customer Name" & vbTab & "Cust#" & vbTab & "Lead Pax")
            Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Amt Outstanding" & vbTab & "Currency" & vbTab & "Trans#" & vbTab & "Dept. Date" & vbTab & "Customer Name" & vbTab & "Cust#" & vbTab & "Lead Pax")
        Else
            'Imported Text File
            txtSQL$ = "SELECT DISTINCT TOP " & toprows & " transaction_detail.ref_number, '', CONVERT(int, transaction_detail.ref_number) as trip_num, ROUND(((transaction_file.net - transaction_file.paid_amt) * transaction_file.exchange), 2) AS Outstanding , trip_header.sale_curr, transaction_file.transaction_number, trip_header.start_date, transaction_file.name, transaction_file.customer, trip_header.group_name, receivable_agent_imports.amount_paid "
            txtSQL$ = txtSQL$ & " FROM dbo.trip_header "
            txtSQL$ = txtSQL$ & " INNER JOIN dbo.receivable_agent_imports ON trip_header.trip_id = receivable_agent_imports.trip_id AND receivable_agent_imports.batch_no = " & Val(lblBatch.Caption)
            txtSQL$ = txtSQL$ & " INNER JOIN dbo.transaction_detail ON trip_header.trip_id = transaction_detail.ref_number "
            txtSQL$ = txtSQL$ & " INNER JOIN dbo.transaction_file ON transaction_detail.transaction_number = transaction_file.transaction_number "
            txtSQL$ = txtSQL$ & " INNER JOIN dbo.journal ON transaction_file.journal_code = journal.journal_code "
            txtSQL$ = txtSQL$ & " WHERE transaction_file.open_item = 1 AND transaction_detail.apply_to = 'B' AND journal.type = 'R' AND transaction_file.customer in " & lblCust.Tag
            txtSQL$ = txtSQL$ & " AND trip_header.sale_curr = '" & Trim(Left(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1)) & "'"
            
            'Include sort criteria
            If srtmnu(0).checked Then
                txtSQL$ = txtSQL$ & " order by transaction_file.name"
            ElseIf srtmnu(1).checked Then
                txtSQL$ = txtSQL$ & " order by trip_num"
            ElseIf srtmnu(2).checked Then
                txtSQL$ = txtSQL$ & " order by trip_header.start_date"
            End If
            
            'Set grid column widths
            grd.Cols = 11
            grd.ColWidth(0) = 0
            grd.ColWidth(1) = 180   'x
            grd.ColWidth(2) = 800   'Reservation#
            grd.ColWidth(3) = 1300  'Amt still owed by customer
            grd.ColWidth(4) = 600   'Currency
            grd.ColWidth(5) = 800   'Transaction#
            grd.ColWidth(6) = 1000  'Dept. Date
            grd.ColWidth(7) = 2500  'Customer Name
            grd.ColWidth(8) = 700   'Customer#
            grd.ColWidth(9) = 1300  'Lead Pax
            grd.ColWidth(10) = 1300  'Amount Paid
            
            'Clear and LoadVBForm the grid
            Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Amt Outstanding" & vbTab & "Curr" & vbTab & "Trans#" & vbTab & "Dept. Date" & vbTab & "Customer Name" & vbTab & "Cust#" & vbTab & "Lead Pax" & vbTab & "Amt Paid")
            Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Amt Outstanding" & vbTab & "Curr" & vbTab & "Trans#" & vbTab & "Dept. Date" & vbTab & "Customer Name" & vbTab & "Cust#" & vbTab & "Lead Pax" & vbTab & "Amt Paid")
        End If
        
    End If
    
    'Disable option buttons
    frme(2).enabled = False
    optType(0).enabled = False
    optType(1).enabled = False

    Exit Sub
    
importerr:
    
    MsgBox "There is an error with the import process", vbOKOnly, GetAppTitle
    Exit Sub

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    
    'Select/Deselect row
    If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
        grd.Text = "x"
    Else
        grd.Text = ""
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


Private Sub lstOffice_Click()
Dim i As Integer
    
    'Select/Deselect appropriate offices within the list
    If lstOffice.ListIndex = 0 Then
        For i = 1 To lstOffice.ListCount - 1
            lstOffice.Selected(i) = False
        Next i
    Else
        lstOffice.Selected(0) = False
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

Private Sub optType_Click(Index As Integer)
Dim i As Integer
    'Print/Move batch type can be of any currency
    If optType(0).Value = True Then
        cmbCurr.AddItem vALL, 0     'pgh mod1857
        cmbCurr.ItemData(0) = 0
        cmbCurr.ListIndex = 0
        cmdImportFile.enabled = False
        txtFileName.enabled = False
        txtFileName.Text = ""
    Else    'Clear from debtors the batch type can only be in one currency
        'Remove [All] Item if exists
        For i = 0 To cmbCurr.ListCount - 1
            If StrComp(Trim$(cmbCurr.List(i)), vALL, 1) = 0 Then
                cmbCurr.RemoveItem (i)
                Exit For
            End If
        Next i
        
        If cmbCurr.enabled Then
            If gDSBCurr = "" Then
                Call ChooseText_wDash(cmbCurr, gCurr)
            Else
                Call ChooseText_wDash(cmbCurr, gARCurr)
            End If
        End If
        If Val(Me.Tag) > 0 Then
            cmdImportFile.enabled = False
            txtFileName.enabled = False
            txtFileName.Text = ""
        Else
            cmdImportFile.enabled = True
            txtFileName.enabled = True
        End If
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
Dim txtSQL$
    fme(TabStrip1.SelectedItem.Index).ZOrder 0
    For x = 1 To TabStrip1.tabs.count
        If x = TabStrip1.SelectedItem.Index Then
            fme(x).enabled = True
            fme(x).Visible = True
        Else
            fme(x).enabled = False
            fme(x).Visible = False
        End If
    Next x
End Sub

Private Sub ImportTextFile()
Dim delimiter As String
Dim contents As String
Dim lines() As String
Dim fields() As String
Dim fNum As Integer
Dim line_num As Integer
Dim field_num As Integer
Dim sql_statement As String
Dim num_records As Long

    delimiter = "|"

    ' Grab the file's contents.
    fNum = FreeFile
    On Error GoTo NoTextFile
    Open Trim(txtFileName.Text) For Input As fNum
    contents = Input$(LOF(fNum), #fNum)
    Close #fNum

    ' Split the contents into lines.
    lines = Split(contents, vbCrLf)

    On Error GoTo 0

    gDB.BeginTrans
    sql_statement = "DELETE FROM dbo.receivable_agent_imports WHERE batch_no = " & CLng(lblBatch.Caption) & " OR creation_date < dateadd(mm, -1, getdate())"
    If ATTEMPT(0, TRANSACTION, sql_statement, False) < 0 Then
        gDB.RollbackTrans
        Exit Sub
    End If
    
    ' Process the lines and create records.
    For line_num = LBound(lines) To UBound(lines)
        ' Read a text line.
        If Len(lines(line_num)) > 0 Then
            fields = Split(lines(line_num), delimiter)
            
            ' Build an INSERT statement.
            sql_statement = "INSERT INTO dbo.receivable_agent_imports (batch_no, usr_id, trip_id, amount_paid) VALUES ("
            sql_statement = sql_statement & CLng(lblBatch.Caption) & ", '" & FixQuote(gUSRID) & "'"
            sql_statement = sql_statement & ", " & CLng(fields(0))
            sql_statement = sql_statement & ", " & CCur(fields(1)) & ")"
            
            ' Insert the record.
            If ATTEMPT(0, TRANSACTION, sql_statement, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If

            num_records = num_records + 1
        End If
    Next line_num
    gDB.CommitTrans
    Exit Sub

NoTextFile:
    MsgBox "Error opening import text file.", vbOKOnly, GetAppTitle
    Exit Sub

SQLError:
    MsgBox "Error executing SQL statement '" & sql_statement & "'", vbOKOnly, GetAppTitle
    Close fNum
    Exit Sub
End Sub

