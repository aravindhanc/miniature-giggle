VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDisb 
   Caption         =   "Disbursements Transaction Entry"
   ClientHeight    =   7005
   ClientLeft      =   240
   ClientTop       =   2415
   ClientWidth     =   9855
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7005
   ScaleWidth      =   9855
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   1305
      Index           =   3
      Left            =   2640
      MaxLength       =   1000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Top             =   3120
      Width           =   6585
   End
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   51
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   70582275
      CurrentDate     =   36942
   End
   Begin VB.Frame Frame1 
      Caption         =   "Payments"
      Height          =   2295
      Left            =   120
      TabIndex        =   23
      Top             =   4560
      Width           =   6855
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   960
         TabIndex        =   25
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Delete"
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   26
         Top             =   1920
         Width           =   975
      End
      Begin VB.CommandButton cmdOpt 
         Caption         =   "&Modify"
         Height          =   255
         Index           =   2
         Left            =   5160
         TabIndex        =   27
         Top             =   1920
         Width           =   975
      End
      Begin MSFlexGridLib.MSFlexGrid grdTrans 
         Height          =   1575
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   2778
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   7800
      MaxLength       =   50
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   2760
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   7
      Left            =   7800
      MaxLength       =   50
      TabIndex        =   20
      Top             =   2160
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   2640
      MaxLength       =   30
      TabIndex        =   17
      Top             =   2760
      Width           =   4905
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   6120
      MaxLength       =   50
      TabIndex        =   15
      Top             =   2400
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   6
      Left            =   6720
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   2040
      Width           =   825
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   2640
      MaxLength       =   50
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   2040
      Width           =   3945
   End
   Begin VB.TextBox txtRef 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Left            =   2640
      MaxLength       =   50
      TabIndex        =   3
      Top             =   600
      Width           =   3945
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&New"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   30
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "F&ind ..."
      Height          =   375
      Index           =   2
      Left            =   240
      TabIndex        =   31
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Rec&ord"
      Height          =   375
      Index           =   7
      Left            =   8520
      TabIndex        =   28
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   9
      Left            =   8520
      TabIndex        =   29
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "Nam&e:"
      Height          =   255
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2400
      Width           =   3255
   End
   Begin VB.ComboBox cmbJType 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1680
      Width           =   4815
   End
   Begin VB.ComboBox cmbJour 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1320
      Width           =   4815
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   960
      Width           =   3975
   End
   Begin VB.Frame fraInfo 
      Caption         =   "Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   2295
      Left            =   7080
      TabIndex        =   39
      Top             =   4560
      Width           =   2775
      Begin VB.TextBox txtItem 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         ForeColor       =   &H000000FF&
         Height          =   585
         Index           =   1
         Left            =   120
         MaxLength       =   50
         MultiLine       =   -1  'True
         TabIndex        =   48
         Top             =   1680
         Width           =   2505
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   4
         Left            =   1320
         TabIndex        =   47
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   5
         Left            =   1320
         TabIndex        =   46
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Created By:"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   45
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Created On:"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   44
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         Caption         =   "Period Status:"
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   43
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         Caption         =   "Reconciliation Status:"
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   42
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   255
         Index           =   1
         Left            =   1320
         TabIndex        =   41
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H80000001&
         Height          =   375
         Index           =   0
         Left            =   1320
         TabIndex        =   40
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame fraSum 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   7080
      TabIndex        =   32
      Top             =   4560
      Width           =   2775
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1440
         TabIndex        =   38
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Check Total:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   37
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Line Line3 
         X1              =   240
         X2              =   2640
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label lblRemain 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   36
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label lblSum 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1440
         TabIndex        =   35
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Unassigned:"
         Height          =   255
         Index           =   4
         Left            =   480
         TabIndex        =   34
         Top             =   720
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Payments:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   33
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Note:"
      Height          =   255
      Index           =   8
      Left            =   840
      TabIndex        =   52
      Top             =   3120
      Width           =   1695
   End
   Begin VB.Label lblCur 
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   7920
      TabIndex        =   50
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label lblCur 
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   7920
      TabIndex        =   49
      Top             =   2520
      Width           =   495
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      Index           =   1
      X1              =   0
      X2              =   9720
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Caption         =   "Amount:"
      Height          =   255
      Index           =   3
      Left            =   8520
      TabIndex        =   21
      Top             =   2520
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "A&mount:"
      Height          =   255
      Index           =   11
      Left            =   8520
      TabIndex        =   19
      Top             =   1920
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Account #/ Trans:"
      Height          =   255
      Index           =   10
      Left            =   600
      TabIndex        =   10
      Top             =   2040
      Width           =   1935
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currenc&y/Rate:"
      Height          =   255
      Index           =   9
      Left            =   840
      TabIndex        =   13
      Top             =   2400
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Cheque/CC#:"
      Height          =   255
      Index           =   7
      Left            =   840
      TabIndex        =   16
      Top             =   2760
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Date:"
      Height          =   255
      Index           =   6
      Left            =   1920
      TabIndex        =   0
      Top             =   240
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal &Type:"
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   8
      Top             =   1680
      Width           =   2055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Journal:"
      Height          =   255
      Index           =   1
      Left            =   840
      TabIndex        =   6
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compan&y:"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   4
      Top             =   960
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&New Transaction"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Open Transaction"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find Transaction ..."
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Delete Transaction"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Void Transaction"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Record Transaction"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   9
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Cheque/EFT"
      Index           =   1
      Begin VB.Menu chkmnu 
         Caption         =   "&Select Items for Cheque Processing"
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu chkmnu 
         Caption         =   "&Select Items for EFT Processing"
         Enabled         =   0   'False
         Index           =   1
      End
      Begin VB.Menu chkmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu chkmnu 
         Caption         =   "&Print && Post Cheques"
         Enabled         =   0   'False
         Index           =   3
      End
      Begin VB.Menu chkmnu 
         Caption         =   "&Electronic Funds Transfer"
         Enabled         =   0   'False
         Index           =   4
      End
      Begin VB.Menu chkmnu 
         Caption         =   "&Select EFT/Cheque Transactions"
         Index           =   5
      End
      Begin VB.Menu chkmnu 
         Caption         =   "&Process EFT/Cheques"
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   2
      Begin VB.Menu rptmnu 
         Caption         =   "&Daily Transaction Report"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Cheque Register Report"
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Outstanding Cheques"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Current Transaction"
         Index           =   5
      End
   End
End
Attribute VB_Name = "frmDisb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const title As String = "Disbursements Transaction Entry"

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Type refType
    address_1 As String
    address_2 As String
    address_3 As String
    address_4 As String
End Type
Private Ref As refType

Private Type detailType
    leg_number As Integer
    debit_credit As String
    account_number As String
    apply_to As String
    ref_number As String
    transaction_type As String
    Description As String
    app_local As Currency
    app_us As Currency
    created_by As Integer
    cost_detail As Integer
    ref_2 As Integer
    ref_2_group As Integer
    brand_id As Integer
    pckg_type As Integer
    tour_market_id As Integer
    tour_classification_id As Integer
End Type

Private detail_id() As detailType  'Current array of transaction legs
Private orig_id() As detailType    'Original Array for Modify transaction

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub chkmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    Select Case Index
    Case 0:     'SELECT items for cheque processing
        LoadVBForm frmDisbSel
        frmDisbSel.Tag = "CHQ"
        frmDisbSel.Caption = "Batches (Cheque Processing)"
        frmDisbSel.Show vbModal
        
    Case 1:     'SELECT items for EFT processing
        LoadVBForm frmDisbSel
        frmDisbSel.Tag = "EFT"
        frmDisbSel.Caption = "Batches (EFT Processing)"
        frmDisbSel.Show vbModal
    Case 3:     'Print & Post Cheques
        If Len(Trim$(txtItem(5).Text)) > 0 Then
            If MsgBox("A cheque has already been recorded for this transaction [No " & txtItem(5).Text & "].  Are you sure you want to rewrite a cheque?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
        End If
        LoadVBForm frmPrintChk
        If Val(Me.tagData) > 0 Then
            frmPrintChk.Tag = Me.tagData
        Else
            frmPrintChk.Tag = 0
        End If
        frmPrintChk.Show vbModal
    
    Case 4:     'EFT Payment
        LoadVBForm frmEFT
        If Val(Me.tagData) > 0 Then
            frmEFT.Tag = Me.tagData
        Else
            frmEFT.Tag = 0
        End If
        frmEFT.Show vbModal
    
    Case 5:     'Select EFT/Cheque transactions
        LoadVBForm frmDisbSel
        frmDisbSel.Tag = "DSB"
        frmDisbSel.Caption = "Batches (Disbursement Processing)"
        frmDisbSel.Show vbModal
    
    Case 6:     'Process EFT/Cheques
        frmEFTCheques.Show vbModal
    
    End Select
    fraSum.Visible = True
    fraInfo.Visible = False
    
End Sub
Private Sub cmbComp_Click()
Dim txtSQL$

    cmbJour.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'D' ORDER by journal_code"
        Call LoadBox(cmbJour, txtSQL, 0)
        If Len(Trim$(gDSBJour)) > 0 Then
            Call ChooseText_wDash(cmbJour, gDSBJour)
        End If
    End If
    txtSQL$ = "SELECT currency_code FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        lblCur(0).Caption = RECSET(4)("currency_code")
    End If
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & lblCur(0).Caption & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    If gDSBCurr = "" Then
        Call ChooseText_wDash(cmbCurr, lblCur(0).Caption)
        lblCur(1).Caption = Left(cmbCurr.List(cmbCurr.ListIndex), 3)
    Else
        Call ChooseText_wDash(cmbCurr, gDSBCurr)
        lblCur(1).Caption = gDSBCurr
    End If
        
    If Loading = True Then Exit Sub
    gCHANGE = True
    
End Sub
Private Sub cmbCurr_Click()
Dim txtSQL$
    If cmbCurr.ListIndex > -1 Then
        txtSQL$ = "SELECT exchange, curr_start_date FROM curr WHERE currency_type = 2 AND currency_code = '" & Left$(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1) & "' AND base_currency = '" & lblCur(0).Caption & "' AND curr_start_date <= '" & Format(DTPick.Value, gDateFmt) & "' ORDER BY curr_start_date DESC"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            txtItem(4).Text = Format(RECSET(4).fields(0).Value, "#0.00000000")
        Else
            txtItem(4).Text = Format(0, "#0.00000000")
        End If
        calTotal
    End If
    lblCur(1).Caption = Left$(cmbCurr.List(cmbCurr.ListIndex), 3)
    
    gCHANGE = True
    
End Sub
Private Sub cmbJour_Click()
Dim txtSQL$

    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT journal.account_number + '-' + gl.description, journal.debit_credit, open_sw FROM journal, gl WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        txtItem(0).Text = RECSET(4).fields(0).Value
        If RECSET(4).fields(1).Value = "C" Then
            txtItem(6).Text = "Credit"
            txtItem(6).Tag = "C"
        ElseIf RECSET(4).fields(1).Value = "D" Then
            txtItem(6).Text = "Debit"
            txtItem(6).Tag = "D"
        End If
        If RECSET(4).fields(2).Value = "1" Then
            cmbJour.Tag = 1
        Else
            cmbJour.Tag = 0
        End If
    End If
    If Loading = True Then Exit Sub
    gCHANGE = True
    
End Sub
Private Sub cmdFind_Click()

    LoadVBForm frmFindRef
    frmFindRef.txtItem(0).Text = trans_ref.Name
    frmFindRef.txtItem(1).Text = trans_ref.address_1
    frmFindRef.txtItem(2).Text = trans_ref.address_2
    frmFindRef.txtItem(3).Text = trans_ref.address_3
    frmFindRef.txtItem(4).Text = trans_ref.address_4
    
    frmFindRef.Show vbModal
    If gCHANGE Then
        If frmFindRef.optRef(0).Value = True Then
            trans_ref.cust_sup = "C"
        Else
            trans_ref.cust_sup = "S"
        End If
        trans_ref.cust_sup_id = Val(frmFindRef.Tag)
        trans_ref.Name = Trim$(frmFindRef.txtItem(0).Text)
        txtRef.Text = trans_ref.Name
        trans_ref.address_1 = Trim$(frmFindRef.txtItem(1).Text)
        trans_ref.address_2 = Trim$(frmFindRef.txtItem(2).Text)
        trans_ref.address_3 = Trim$(frmFindRef.txtItem(3).Text)
        trans_ref.address_4 = Trim$(frmFindRef.txtItem(4).Text)
        Unload frmFindRef
        Set frmFindRef = Nothing
    End If
    
End Sub
Private Sub cmdOpt_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    Select Case Index
    Case 0:     'Add Manual
        If cmbComp.ListIndex <= -1 And cmbJour.ListIndex <= -1 Then
            Call MsgBox("Please Select a Journal and Journal Type Before Splitting a Transaction.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        gCHANGEITEM = False
        gMODIFYITEM = False
        LoadVBForm frmDisbDetail
        frmDisbDetail.Caption = "Add " & frmDisbDetail.Caption
        If Len(Me.tagData) > 0 Then
            frmDisbDetail.Tag = Me.tagData
        Else
            frmDisbDetail.Tag = 0
        End If
        frmDisbDetail.txtItem(0).Text = UBound(detail_id) + 1
        frmDisbDetail.lbl(0).Tag = txtItem(6).Text
        frmDisbDetail.lbl(3).Tag = Val(txtItem(4).Text)
        frmDisbDetail.lblCur(0).Tag = lblCur(0).Caption
        frmDisbDetail.lblCur(1).Tag = lblCur(1).Caption
        frmDisbDetail.Show vbModal
        If gCHANGEITEM Then
            ReDim Preserve detail_id(UBound(detail_id) + 1)
            detail_id(UBound(detail_id)).leg_number = frmDisbDetail.txtItem(0).Text
            detail_id(UBound(detail_id)).debit_credit = frmDisbDetail.txtItem(1).Tag
            detail_id(UBound(detail_id)).account_number = Left$(frmDisbDetail.cmbAcct.Text, InStr(frmDisbDetail.cmbAcct.Text, "-") - 1)
            detail_id(UBound(detail_id)).ref_number = frmDisbDetail.txtItem(2).Text
            If frmDisbDetail.optApply(0).Value = True Then      'Booking
                detail_id(UBound(detail_id)).apply_to = frmDisbDetail.optApply(0).Tag
                If frmDisbDetail.optBooking(0).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(0).Tag
                    detail_id(UBound(detail_id)).cost_detail = CInt(frmDisbDetail.cmbContractType.ItemData(frmDisbDetail.cmbContractType.ListIndex))
                    detail_id(UBound(detail_id)).brand_id = frmDisbDetail.cmbBrand.ItemData(frmDisbDetail.cmbBrand.ListIndex)
                    detail_id(UBound(detail_id)).pckg_type = frmDisbDetail.cmbPckgType.ItemData(frmDisbDetail.cmbPckgType.ListIndex)
                    detail_id(UBound(detail_id)).tour_market_id = frmDisbDetail.cmbTourMarket.ItemData(frmDisbDetail.cmbTourMarket.ListIndex)
                    detail_id(UBound(detail_id)).tour_classification_id = frmDisbDetail.cmbTourClass.ItemData(frmDisbDetail.cmbTourClass.ListIndex)
                ElseIf frmDisbDetail.optBooking(1).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(1).Tag
                ElseIf frmDisbDetail.optBooking(2).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(2).Tag
                End If
            ElseIf frmDisbDetail.optApply(1).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmDisbDetail.optApply(1).Tag
                If frmDisbDetail.optBooking(0).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(0).Tag
                    detail_id(UBound(detail_id)).cost_detail = CInt(frmDisbDetail.cmbContractType.ItemData(frmDisbDetail.cmbContractType.ListIndex))
                    detail_id(UBound(detail_id)).brand_id = frmDisbDetail.cmbBrand.ItemData(frmDisbDetail.cmbBrand.ListIndex)
                    detail_id(UBound(detail_id)).pckg_type = frmDisbDetail.cmbPckgType.ItemData(frmDisbDetail.cmbPckgType.ListIndex)
                    detail_id(UBound(detail_id)).tour_market_id = frmDisbDetail.cmbTourMarket.ItemData(frmDisbDetail.cmbTourMarket.ListIndex)
                    detail_id(UBound(detail_id)).tour_classification_id = frmDisbDetail.cmbTourClass.ItemData(frmDisbDetail.cmbTourClass.ListIndex)
                ElseIf frmDisbDetail.optBooking(1).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(1).Tag
                ElseIf frmDisbDetail.optBooking(2).Value = True Then
                    detail_id(UBound(detail_id)).transaction_type = frmDisbDetail.optBooking(2).Tag
                End If
            ElseIf frmDisbDetail.optApply(2).Value = True Then
                detail_id(UBound(detail_id)).apply_to = frmDisbDetail.optApply(2).Tag
                detail_id(UBound(detail_id)).transaction_type = " "
                detail_id(UBound(detail_id)).cost_detail = 0
                detail_id(UBound(detail_id)).brand_id = 0
                detail_id(UBound(detail_id)).pckg_type = 0
                detail_id(UBound(detail_id)).tour_market_id = 0
                detail_id(UBound(detail_id)).tour_classification_id = 0
            End If
            detail_id(UBound(detail_id)).Description = Left$(Trim$(frmDisbDetail.cmbDesc.Text), 50)
            detail_id(UBound(detail_id)).app_local = Val(frmDisbDetail.txtItem(4).Text)
            detail_id(UBound(detail_id)).app_us = Val(frmDisbDetail.txtItem(5).Text)
            detail_id(UBound(detail_id)).created_by = 1
            detail_id(UBound(detail_id)).ref_2 = Val(frmDisbDetail.txtTour(0).Text)
            detail_id(UBound(detail_id)).ref_2_group = Val(frmDisbDetail.txtTour(1).Text)
            Unload frmDisbDetail
            Set frmDisbDetail = Nothing
            loadDetails
        End If
            
    Case 1:     'delete
        If grdTrans.RowData(grdTrans.row) <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Transaction Split", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        For i = grdTrans.row To grdTrans.Rows - 2
            grdTrans.RowData(i) = grdTrans.RowData(i + 1)
            detail_id(i).leg_number = detail_id(i + 1).leg_number
            detail_id(i).debit_credit = detail_id(i + 1).debit_credit
            detail_id(i).account_number = detail_id(i + 1).account_number
            detail_id(i).apply_to = detail_id(i + 1).apply_to
            detail_id(i).ref_number = detail_id(i + 1).ref_number
            detail_id(i).transaction_type = detail_id(i + 1).transaction_type
            detail_id(i).Description = detail_id(i + 1).Description
            detail_id(i).app_local = detail_id(i + 1).app_local
            detail_id(i).app_us = detail_id(i + 1).app_us
            detail_id(i).created_by = detail_id(i + 1).created_by
            detail_id(i).cost_detail = detail_id(i + 1).cost_detail
            detail_id(i).brand_id = detail_id(i + 1).brand_id
            detail_id(i).pckg_type = detail_id(i + 1).pckg_type
            detail_id(i).tour_market_id = detail_id(i + 1).tour_market_id
            detail_id(i).tour_classification_id = detail_id(i + 1).tour_classification_id
            detail_id(i).ref_2 = detail_id(i + 1).ref_2
            detail_id(i).ref_2_group = detail_id(i + 1).ref_2_group
        Next i
        ReDim Preserve detail_id(UBound(detail_id) - 1)
        loadDetails
            
    Case 2:     'modify
        If grdTrans.RowData(grdTrans.row) <= 0 Then Exit Sub
        
        If cmbComp.ListIndex <= -1 And cmbJour.ListIndex <= -1 Then
            Call MsgBox("Please Select a Journal and Journal Type Before Splitting a Transaction.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        gCHANGEITEM = False
        gMODIFYITEM = True
        LoadVBForm frmDisbDetail
        frmDisbDetail.Tag = Me.tagData
        frmDisbDetail.lblCur(0).Tag = lblCur(0).Caption
        frmDisbDetail.lblCur(1).Tag = lblCur(1).Caption
        frmDisbDetail.Caption = "Modify " & frmDisbDetail.Caption
        frmDisbDetail.txtItem(0).Text = grdTrans.RowData(grdTrans.row)
        frmDisbDetail.txtItem(1).Tag = detail_id(grdTrans.row).debit_credit
        Call ChooseText_wDash(frmDisbDetail.cmbAcct, detail_id(grdTrans.row).account_number)
        frmDisbDetail.txtItem(2).Text = detail_id(grdTrans.row).ref_number
        If detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(0).Tag Then
            frmDisbDetail.optApply(0).Value = True
        ElseIf detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(1).Tag Then
            frmDisbDetail.optApply(1).Value = True
        ElseIf detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(2).Tag Then
            frmDisbDetail.optApply(2).Value = True
        End If
        If detail_id(grdTrans.row).transaction_type = frmDisbDetail.optBooking(0).Tag Then
            frmDisbDetail.optBooking(0).Value = True
            Call ChooseItem(frmDisbDetail.cmbContractType, CInt(detail_id(grdTrans.row).cost_detail))
            Call ChooseItem(frmDisbDetail.cmbBrand, detail_id(grdTrans.row).brand_id)
            Call ChooseItem(frmDisbDetail.cmbPckgType, detail_id(grdTrans.row).pckg_type)
            Call ChooseItem(frmDisbDetail.cmbTourMarket, detail_id(grdTrans.row).tour_market_id)
            Call ChooseItem(frmDisbDetail.cmbTourClass, detail_id(grdTrans.row).tour_classification_id)
        ElseIf detail_id(grdTrans.row).transaction_type = frmDisbDetail.optBooking(1).Tag Then
            frmDisbDetail.optBooking(1).Value = True
        ElseIf detail_id(grdTrans.row).transaction_type = frmDisbDetail.optBooking(2).Tag Then
            frmDisbDetail.optBooking(2).Value = True
        Else
            frmDisbDetail.fraBooking.enabled = False
        End If
        frmDisbDetail.cmbDesc.Text = detail_id(grdTrans.row).Description
        frmDisbDetail.txtItem(4).Text = Format(detail_id(grdTrans.row).app_local, "0.00")
        frmDisbDetail.txtItem(5).Text = Format(detail_id(grdTrans.row).app_us, "0.00")
        frmDisbDetail.lbl(1).Tag = grdTrans.RowData(grdTrans.row)
        frmDisbDetail.lbl(3).Tag = Val(txtItem(4).Text)
        frmDisbDetail.txtTour(0).Text = detail_id(grdTrans.row).ref_2
        frmDisbDetail.txtTour(1).Text = detail_id(grdTrans.row).ref_2_group
        frmDisbDetail.Show vbModal
        
        If gCHANGEITEM Then
            detail_id(grdTrans.row).leg_number = frmDisbDetail.txtItem(0).Text
            detail_id(grdTrans.row).debit_credit = frmDisbDetail.txtItem(1).Tag
            detail_id(grdTrans.row).account_number = Left$(frmDisbDetail.cmbAcct.Text, InStr(frmDisbDetail.cmbAcct.Text, "-") - 1)
            detail_id(grdTrans.row).ref_number = frmDisbDetail.txtItem(2).Text
            If frmDisbDetail.optApply(0).Value = True Then
                detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(0).Tag
                If frmDisbDetail.optBooking(0).Value = True Then
                    detail_id(grdTrans.row).transaction_type = "P"
                    detail_id(grdTrans.row).cost_detail = CInt(frmDisbDetail.cmbContractType.ItemData(frmDisbDetail.cmbContractType.ListIndex))
                    detail_id(grdTrans.row).brand_id = frmDisbDetail.cmbBrand.ItemData(frmDisbDetail.cmbBrand.ListIndex)
                    detail_id(grdTrans.row).pckg_type = frmDisbDetail.cmbPckgType.ItemData(frmDisbDetail.cmbPckgType.ListIndex)
                    detail_id(grdTrans.row).tour_market_id = frmDisbDetail.cmbTourMarket.ItemData(frmDisbDetail.cmbTourMarket.ListIndex)
                    detail_id(grdTrans.row).tour_classification_id = frmDisbDetail.cmbTourClass.ItemData(frmDisbDetail.cmbTourMarket.ListIndex)
                ElseIf frmDisbDetail.optBooking(1).Value = True Then
                    detail_id(grdTrans.row).transaction_type = "N"
                    detail_id(grdTrans.row).cost_detail = 0
                    detail_id(grdTrans.row).brand_id = 0
                    detail_id(grdTrans.row).pckg_type = 0
                    detail_id(grdTrans.row).tour_market_id = 0
                    detail_id(grdTrans.row).tour_classification_id = 0
                ElseIf frmDisbDetail.optBooking(2).Value = True Then
                    detail_id(grdTrans.row).transaction_type = "R"
                    detail_id(grdTrans.row).cost_detail = 0
                    detail_id(grdTrans.row).brand_id = 0
                    detail_id(grdTrans.row).pckg_type = 0
                    detail_id(grdTrans.row).tour_market_id = 0
                    detail_id(grdTrans.row).tour_classification_id = 0
                End If
            ElseIf frmDisbDetail.optApply(1).Value = True Then
                detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(1).Tag
                detail_id(grdTrans.row).transaction_type = ""
            ElseIf frmDisbDetail.optApply(2).Value = True Then
                detail_id(grdTrans.row).apply_to = frmDisbDetail.optApply(2).Tag
                detail_id(grdTrans.row).transaction_type = ""
            End If
            detail_id(grdTrans.row).Description = Left$(Trim$(frmDisbDetail.cmbDesc.Text), 50)
            detail_id(grdTrans.row).app_local = Val(frmDisbDetail.txtItem(4).Text)
            detail_id(grdTrans.row).app_us = Val(frmDisbDetail.txtItem(5).Text)
            detail_id(grdTrans.row).created_by = 1
            detail_id(grdTrans.row).ref_2 = Val(frmDisbDetail.txtTour(0).Text)
            detail_id(grdTrans.row).ref_2_group = Val(frmDisbDetail.txtTour(1).Text)
            loadDetails
            Unload frmDisbDetail
            Set frmDisbDetail = Nothing
        End If
    
    End Select
    fraSum.Visible = True
    fraInfo.Visible = False
    
End Sub
Private Sub dtPick_Click()
    If Not Loading Then Call calTotal
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, tmpstr$
Dim cmptot As Currency
Dim loctot As Currency
Dim sc_name As String
Dim sup_cust As String
Dim jType As String
Dim j As Long
Dim i As Integer
Dim boxResult   As VbMsgBoxResult
Dim cib         As New clsInputBox
Dim m           As VbMsgBoxResult

    Select Case Index
    Case 0:     'New
        Me.tagData = 0
        Me.Caption = title
        fraSum.Visible = True
        fraInfo.Visible = False
        
        txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'D'"
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
        ReDim detail_id(0)
        ReDim orig_id(0)
        
        cmbComp.enabled = True
        Call cmbComp_Click
        cmbCurr.enabled = True
        If gDSBCurr = "" Then
            Call ChooseText_wDash(cmbCurr, gCurr)
        Else
            Call ChooseText_wDash(cmbCurr, gDSBCurr)
        End If
        txtItem(4).enabled = True
        txtItem(1).Text = ""
        txtItem(2).Text = ""
        txtItem(3).Text = ""
        txtItem(5).Text = ""
        txtItem(7).Text = ""
        txtRef.Text = ""
        txtRef.Tag = 0
        cmdFind.Tag = 0
        Ref.address_1 = ""
        Ref.address_2 = ""
        Ref.address_3 = ""
        Ref.address_4 = ""
        trans_ref.cust_sup_id = 0
        cmbJour.enabled = True
        cmbJType.enabled = True
        
        calTotal
        loadDetails
        flemnu(7).enabled = False
        btnSel(7).enabled = False
        DTPick.Value = Format(Now, gDateFmt)
        
    Case 1:     'Open
        With cib
            .BoxCaption = "Open Transaction"
            .BoxPromptText = "Enter Transaction #:"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", tmpstr$, m
        End With
        If m <> vbCancel Then
            If Val(tmpstr$) > 0 Then
                fraSum.Visible = False
                fraInfo.Visible = True
                Me.tagData = Val(tmpstr$)
                gMODIFY = True
                loadTrans
                flemnu(7).enabled = False
                btnSel(7).enabled = False
            End If
        End If
    Case 2:     'find
        LoadVBForm frmFindTrans
        frmFindTrans.Tag = 4
        frmFindTrans.lbl.Tag = "D"
        frmFindTrans.Caption = "Find Disbursement " & frmFindTrans.Caption
        Call ChooseItem(frmFindTrans.cmbComp, cmbComp.ItemData(cmbComp.ListIndex))
        frmFindTrans.Show vbModal
        If Val(Me.tagData) > 0 Then
            loadTrans
            flemnu(7).enabled = False
            btnSel(7).enabled = False
            fraSum.Visible = False
            fraInfo.Visible = True
        End If
        
    Case 4:     'Delete
        If Val(Me.tagData) > 0 Then
            'check for month closed
            txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
            txtSQL$ = txtSQL$ & " company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND"
            txtSQL$ = txtSQL$ & " fiscal_year = '" & Year(DTPick.Value) & "' AND month = " & Month(DTPick.Value)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("month") = Month(DTPick.Value) Then
                    MsgBox "Month has been closed.  Transactions cannot be Saved.", vbOKOnly, GetAppTitle
                    GoTo FLM_END
                End If
            End If
            If MsgBox("Are you sure you want to DELETE this Transaction [No " & Me.tagData & "]? ", vbYesNo + vbQuestion, GetAppTitle) = vbNo Then
                GoTo FLM_END
            End If
            
            txtSQL$ = "SELECT ref_number, app_us, apply_to, transaction_type FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do Until RECSET(0).EOF
                    If RECSET(0)("apply_to") = "B" Then   'booking
                        If RECSET(0)("transaction_type") = "R" And IsNumeric(RECSET(0)("ref_number")) Then   'refund
                            txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & RECSET(0)("app_us") & "), totRecf = (totRecf + " & RECSET(0)("app_local") & "), totRef = (totRef - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                GoTo FLM_END
                            End If
                        ElseIf RECSET(0)("transaction_type") = "P" And IsNumeric(RECSET(0)("ref_number")) Then
                            txtSQL$ = "UPDATE trip_header SET totpay = (totpay - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                GoTo FLM_END
                            End If
                        End If
                    ElseIf RECSET(0)("apply_to") = "T" And IsNumeric(RECSET(0)("ref_number")) Then  'transaction, reopen
                        txtSQL$ = "UPDATE transaction_file SET open_item = 1, paid_amt = (paid_amt - " & RECSET(0)("app_us") & ")  WHERE transaction_number = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            GoTo FLM_END
                        End If
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            
            txtSQL$ = "DELETE FROM transaction_file WHERE transaction_number = " & Me.tagData
            Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
            Call flemnu_Click(0)
        End If
        
    Case 5:     'Void Transacion
        If Val(Me.tagData) > 0 Then
            If MsgBox("Are you sure you want to VOID this Transaction [No " & Me.tagData & "], Cheque # " & txtItem(5).Text & " ? ", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
            gDB.BeginTrans
            txtSQL$ = "SELECT ref_number, app_us, apply_to, transaction_type FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                Do Until RECSET(0).EOF
                    If RECSET(0)("apply_to") = "B" Then   'booking
                        If RECSET(0)("transaction_type") = "R" And IsNumeric(RECSET(0)("ref_number")) Then   'refund
                            txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & RECSET(0)("app_us") & "), totRecf = (totRecf + " & RECSET(0)("app_local") & "), totRef = (totRef - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                GoTo FLM_END
                            End If
                        ElseIf RECSET(0)("transaction_type") = "P" And IsNumeric(RECSET(0)("ref_number")) Then
                            txtSQL$ = "UPDATE trip_header SET totpay = (totpay - " & RECSET(0)("app_us") & ") WHERE trip_id = " & Int(RECSET(0)("ref_number"))
                            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                GoTo FLM_END
                            End If
                        End If
                    ElseIf RECSET(0)("apply_to") = "T" And IsNumeric(RECSET(0)("ref_number")) Then  'transaction, reopen
                        txtSQL$ = "UPDATE transaction_file SET open_item = 1, paid_amt = (paid_amt - " & RECSET(0)("app_us") & ") WHERE transaction_number = " & Int(RECSET(0)("ref_number"))
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            GoTo FLM_END
                        End If
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            
            txtSQL$ = "UPDATE transaction_file SET gross = 0, net = 0, description = CONVERT(varchar(50), 'VOID Cheque on ' + CONVERT(varchar(12), GETDATE(), 6) + ' for ' + CONVERT(varchar(10), " & txtItem(2).Text & ")), rec_status = 'R' WHERE transaction_number = " & Me.tagData
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                GoTo FLM_END
            End If
            
            txtSQL$ = "UPDATE transaction_detail SET app_local=0, app_us = 0, description = CONVERT(varchar(50), description + ' - VOID - ' + CONVERT(varchar(10), app_local)), Posted_To_Sage = '' WHERE transaction_number = " & Me.tagData
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                GoTo FLM_END
            End If
            gDB.CommitTrans
            
            Call MsgBox("Transaction [# " & Me.tagData & "], Cheque [# " & txtItem(5).Text & "] has been Voided.", vbOKOnly, "Void")
            Call flemnu_Click(0)
        End If
        
    Case 7:     'save
        If Len(txtItem(7).Text) <= 1 Then
            loctot = 0
        Else
            loctot = txtItem(7).Text
        End If
        If Len(lblSum.Tag) <= 1 Then
            cmptot = 0
        Else
            cmptot = lblSum.Tag
        End If
        If Len(Trim$(txtItem(7).Text)) <= 0 Or Len(lblSum.Tag) <= 1 Or loctot <> cmptot Then
            Call MsgBox("Your transaction cannot be completed until the components total equals the local amount.", vbOKOnly, GetAppTitle)
            GoTo FLM_END
        End If
        
        If Len(trans_ref.Name) <= 0 Then
            Call MsgBox("Please Select a Reference before Saving.", vbExclamation, GetAppTitle)
            GoTo FLM_END
        End If
        
        If trans_ref.cust_sup = "C" Then
            sc_name = "customer"
        ElseIf trans_ref.cust_sup = "S" Then
            sc_name = "supplier"
            sup_cust = "S"
        Else
            sc_name = "supplier"
        End If
        
        'Get Journal Type
        If cmbJType.ListIndex > -1 Then
           jType = Trim$(Left$(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
        Else
           jType = ""
        End If
        
        'check for month closed
        txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
        txtSQL$ = txtSQL$ & " company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND "
        txtSQL$ = txtSQL$ & "fiscal_year = " & Year(DTPick.Value) & " AND month = " & Month(DTPick.Value)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("month") = Month(DTPick.Value) Then
                MsgBox "Month has been already closed. Transactions are not allowed", vbOKOnly, GetAppTitle
                GoTo FLM_END
            End If
        End If
            
        ' Check if record has already been exported to Sage
        txtSQL$ = "SELECT * FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and isnull(Posted_To_Sage, '') <> ''"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                MsgBox ("Transaction (" & Me.tagData & ") has already been exported to Sage. You are not allowed to modify it?"), vbCritical
                GoTo FLM_END
        End If
            
        'Check if Debit Acct # is the same as Credit Acct#
        For i = 1 To UBound(detail_id)
            If InStr(txtItem(0).Text, "-") > 0 Then
                If Trim$(detail_id(i).account_number) = Trim$(Left$(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1)) Then
                    If txtItem(6).Tag = "D" Then 'Debit
                        boxResult = MsgBox("You are Attempting to Debit Account #" & txtItem(0).Text & " and " & vbCrLf & "Credit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo, GetAppTitle)
                        If boxResult = vbNo Then
                            GoTo FLM_END
                        Else
                            Exit For
                        End If
                    Else
                        boxResult = MsgBox("You are Attempting to Credit Account #" & txtItem(0).Text & " and " & vbCrLf & "Debit Account #" & txtItem(0).Text & " in the Split(s)." & vbCrLf & "Are you SURE that this is a Valid Transaction?", vbYesNo, GetAppTitle)
                        If boxResult = vbNo Then
                            GoTo FLM_END
                        Else
                            Exit For
                        End If
                    End If
                End If
            End If
        Next i
            
        If Val(Me.tagData) > 0 Then  'update
            txtSQL$ = "SELECT rec_status FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("rec_status") = "R" Then
                    If MsgBox("This transaction has been reconciled.  Changes can affect other transactions.  Are you sure you wish to Save?", vbYesNo, GetAppTitle) = vbNo Then
                        GoTo FLM_END
                    End If
                End If
            End If
            
            ' Check if record has already been exported to Sage
            txtSQL$ = "SELECT * FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and isnull(Posted_To_Sage, '') <> ''"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    MsgBox ("Transaction (" & Me.tagData & ") has already been exported to Sage. You are not allowed to modify it?"), vbCritical
                    Exit Sub
            End If
            
                       
            gDB.BeginTrans
           'Undo Old legs
            For i = 1 To UBound(orig_id)
                If orig_id(i).apply_to = "T" Then     'open item for receivable
                    txtSQL$ = "UPDATE transaction_file SET open_item = 1, paid_amt = (paid_amt - " & orig_id(i).app_us & ") WHERE transaction_number = CONVERT(float, " & orig_id(i).ref_number & ")"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        GoTo FLM_END
                    End If
                End If
                
                If orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "R" Then    'Refund on Booking, Subtract from Total Received
                    txtSQL$ = "UPDATE trip_header SET totRec = (totRec + " & orig_id(i).app_us & "), totRecf = (totRecf + " & orig_id(i).app_local & "), totRef = (totRef - " & orig_id(i).app_us & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        GoTo FLM_END
                    End If
                End If
               
                If orig_id(i).apply_to = "B" And orig_id(i).transaction_type = "P" Then
                    txtSQL$ = "UPDATE trip_header SET totpay = (totpay - " & orig_id(i).app_us & ") WHERE trip_id = " & Int(orig_id(i).ref_number)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        GoTo FLM_END
                    End If
                End If
            Next i
                
            'Update transaction_file
            txtSQL$ = "UPDATE transaction_file SET transaction_date = '" & Format(DTPick.Value, gDateFmt) & "', company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ", journal_code = '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', journal_type = '" & jType & "', supplier_customer = '" & trans_ref.cust_sup & "', " & sc_name & " = " & trans_ref.cust_sup_id & ", name = '" & FixQuote(trans_ref.Name) & "', currency_code = '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', exchange = " & txtItem(4).Text & ", check_mco = '" & FixQuote(txtItem(5).Text) & "', gross = CONVERT(Money, '" & txtItem(2).Text & "'), net = CONVERT(Money, '" & txtItem(2).Text & "'), debit_credit = '" & txtItem(6).Tag & "', address_1 = '" & FixQuote(trans_ref.address_1) & "', address_2 = '" & FixQuote(trans_ref.address_2) & "', address_3 = '" & FixQuote(trans_ref.address_3) & "', address_4 = '" & FixQuote(trans_ref.address_4) & "'"
            txtSQL$ = txtSQL$ & ", note = '" & FixQuote(txtItem(3).Text) & "' WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                GoTo FLM_END
            End If
            
            txtSQL$ = "UPDATE transaction_detail SET debit_credit = '" & txtItem(6).Tag & "', account_number = '" & Left$(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1) & "', apply_to = 'T', ref_number = '', app_local = CONVERT(Money, '" & txtItem(7).Text & "'), app_us = CONVERT(Money, '" & txtItem(2).Text & "'), created_by = 2,description='" & FixQuote(txtItem(5).Text) & "', Posted_To_Sage = '' WHERE transaction_number = " & Me.tagData & " AND leg_number = 0"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                GoTo FLM_END
            End If
            
            txtSQL$ = "DELETE FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                GoTo FLM_END
            End If
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "T" Then
                     txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & detail_id(i).ref_number & ""
                        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                            If RECSET(0)("net") = RECSET(0)("paid_amt") + detail_id(i).app_us Then
                                txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & ", open_item = 0 WHERE transaction_number = " & detail_id(i).ref_number & ""
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Me.tagData = 0
                                    GoTo FLM_END
                                End If
                            Else
                                txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & " WHERE transaction_number = " & detail_id(i).ref_number
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Me.tagData = 0
                                    GoTo FLM_END
                                End If
                            End If
                        End If
                ElseIf detail_id(i).apply_to = "B" Then
                    If detail_id(i).transaction_type = "P" Then
                        txtSQL$ = "UPDATE trip_header SET totpay = (totpay + " & detail_id(i).app_us & " ) WHERE trip_id = " & Int(detail_id(i).ref_number)
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            GoTo FLM_END
                        End If
                    ElseIf detail_id(i).transaction_type = "R" Then
                        txtSQL$ = "UPDATE trip_header SET totrec = (totrec - " & detail_id(i).app_us & " ), totrecf = (totrecf - " & detail_id(i).app_local & " ), totRef = (totRef + " & detail_id(i).app_us & " ) WHERE trip_id = " & Int(detail_id(i).ref_number)
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            GoTo FLM_END
                        End If
                    End If
                End If
       
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by,cost_detail,ref_2,ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES (" & Me.tagData & ", " & i & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', CONVERT(varchar(50), '" & FixQuote(detail_id(i).Description) & "'), " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1, " & CInt(detail_id(i).cost_detail) & ", " & detail_id(i).ref_2 & ", '" & detail_id(i).ref_2_group & "', " & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    GoTo FLM_END
                End If
            Next i
            gDB.CommitTrans
        Else    'new
            'Check for existing cheque #
            txtSQL$ = "SELECT transaction_number,check_MCO "
            txtSQL$ = txtSQL$ & "FROM transaction_detail_view "
            txtSQL$ = txtSQL$ & "WHERE leg_number = 0 AND type = 'D' AND check_MCO = '" & Trim$(txtItem(5).Text) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("check_MCO") <> "" Then
                    If MsgBox("Cheque # " & RECSET(0)("check_mco") & " was recorded by Transaction #" & RECSET(0)("transaction_number") & ".  Saving will create a duplicate cheque.  Do you want to Continue?", vbYesNo, GetAppTitle) = vbNo Then
                        GoTo FLM_END
                    End If
                End If
            End If
            
            'Get transaction_number
            Me.tagData = GetId("TRANSACTION")
            If Val(Me.tagData) <= 0 Then
                Me.tagData = 0
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbExclamation, GetAppTitle
                GoTo FLM_END
            End If
            
            gDB.BeginTrans
            
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & sc_name & ", name, currency_code, exchange, check_mco, gross, net, debit_credit, open_item, status1, address_1, address_2, address_3, address_4, creator_id, paid_amt, note)"
            txtSQL$ = txtSQL$ & " VALUES (" & Me.tagData & ", '" & Format(DTPick.Value, gDateFmt) & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & FixQuote(trans_ref.Name) & "', '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", '" & txtItem(5).Text & "', CONVERT(Money, '" & txtItem(2).Text & "'), CONVERT(Money, '" & txtItem(2).Text & "'), '" & txtItem(6).Tag & "', " & cmbJour.Tag & ", 1, '" & Left$(FixQuote(trans_ref.address_1), 49) & "', '" & Left$(FixQuote(trans_ref.address_2), 49) & "', '" & Left$(FixQuote(trans_ref.address_3), 49) & "', '" & Left$(FixQuote(trans_ref.address_4), 49) & "', '" & FixQuote(gUSRID) & "', 0, '" & FixQuote(txtItem(3).Text) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                GoTo FLM_END
            End If
            
            txtSQL$ = "INSERT INTO transaction_detail ("
            txtSQL$ = txtSQL$ & "transaction_number, leg_number, debit_credit, account_number, "
            txtSQL$ = txtSQL$ & "apply_to, ref_number, app_local, app_us, created_by, cost_detail, brand_id, pckg_type, tour_market_id, tour_classification_id, description"
            txtSQL$ = txtSQL$ & ") VALUES ("
            txtSQL$ = txtSQL$ & "" & Me.tagData & ", 0, '" & txtItem(6).Tag & "', "
            txtSQL$ = txtSQL$ & "'" & Left$(txtItem(0).Text, InStr(txtItem(0).Text, "-") - 1) & "', "
            txtSQL$ = txtSQL$ & "'T', '', CONVERT(Money, '" & txtItem(7).Text & "'), "
            txtSQL$ = txtSQL$ & "CONVERT(Money, '" & txtItem(2).Text & "'), 2, 0, 0, 0, 0, 0, '" & FixQuote(txtItem(5).Text) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                GoTo FLM_END
            End If
            
            For i = 1 To UBound(detail_id)
                If detail_id(i).apply_to = "T" Then
                    txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & detail_id(i).ref_number & ""
                    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                        If RECSET(0)("net") = RECSET(0)("paid_amt") + detail_id(i).app_us Then
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & ", open_item = 0 WHERE transaction_number = " & detail_id(i).ref_number
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                GoTo FLM_END
                            End If
                        Else
                            txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & detail_id(i).app_us & " WHERE transaction_number = " & detail_id(i).ref_number
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Me.tagData = 0
                                GoTo FLM_END
                            End If
                        End If
                    End If

                ElseIf detail_id(i).apply_to = "B" Then
                    If detail_id(i).transaction_type = "P" Then
                        'Check cost_detail
                        txtSQL$ = "UPDATE trip_header SET totpay = (totpay + " & detail_id(i).app_us & " ) WHERE trip_id = " & Int(detail_id(i).ref_number)
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Me.tagData = 0
                            GoTo FLM_END
                        End If
                    ElseIf detail_id(i).transaction_type = "R" Then
                        txtSQL$ = "UPDATE trip_header SET totrec = (totrec - " & detail_id(i).app_us & "), totrecf = (totrecf - " & detail_id(i).app_local & "), totRef = (totRef + " & detail_id(i).app_us & ") WHERE trip_id = " & Int(detail_id(i).ref_number)
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Me.tagData = 0
                            GoTo FLM_END
                        End If
                    End If
 
                End If
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail,ref_2,ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES (" & Me.tagData & ", " & i & ", '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1 , " & CInt(detail_id(i).cost_detail) & ", " & detail_id(i).ref_2 & ", '" & detail_id(i).ref_2_group & "', " & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Me.tagData = 0
                    GoTo FLM_END
                End If
            Next i
            gDB.CommitTrans
        End If
        
        Call MsgBox("Transaction Recorded: # " & Me.tagData, vbOKOnly, GetAppTitle)
        Call flemnu_Click(0)
    Case 9:     'close
        Unload Me
        
    End Select
    
FLM_END:
    Exit Sub
End Sub
Private Sub Form_Activate()
    Dim i As Integer
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.mnu(1).enabled = prvModify
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(7).enabled = prvModify
    Me.flemnu(4).enabled = prvDelete
    Me.flemnu(5).enabled = prvDelete
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(7).enabled = prvModify
    Me.cmdOpt(0).enabled = prvModify
    Me.cmdOpt(2).enabled = prvModify
    Me.cmdOpt(1).enabled = prvDelete
    
    If Loading Then
        loadTrans
        calTotal
        Loading = False
    End If
        
    Me.mnu.item(2).enabled = True
    For i = 0 To Me.rptmnu.count - 1
        Me.rptmnu.item(i).enabled = True
    Next i
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    Me.tagData = 0
    ReDim detail_id(0)
    DTPick.Value = Format(Now, gDateFmt)
    
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If

    grdTrans.CellAlignment = flexAlignLeftCenter
    grdTrans.Cols = 6
    grdTrans.ColWidth(0) = 0
    grdTrans.ColWidth(1) = 600
    grdTrans.ColWidth(2) = 750
    grdTrans.ColWidth(3) = 800
    grdTrans.ColWidth(4) = 3000
    grdTrans.ColWidth(5) = 2000

    trans_ref.cust_sup = ""
    trans_ref.cust_sup_id = 0
    trans_ref.Name = ""
    trans_ref.address_1 = ""
    trans_ref.address_2 = ""
    trans_ref.address_3 = ""
    trans_ref.address_4 = ""
    
    flemnu(7).enabled = False
    btnSel(7).enabled = False
    
    fraSum.Visible = True
    fraInfo.Visible = False

    Call InitForm(Me)
    
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Dim txtSQL$
    Dim Tmp&
    Dim sc_name As String
    Dim sup_cust As String
    Dim jType As String
    Dim i As Integer
        
    If Val(Me.tagData) <= 0 And UBound(detail_id) > 0 Then
        Tmp& = MsgBox("You are attempting to close without saving.  Would you like to save this data to a temporary file?", vbYesNoCancel, GetAppTitle)
        If Tmp& = vbCancel Then
            Cancel = True
            Exit Sub
        ElseIf Tmp& = vbYes Then
            If cmbJType.ListIndex > -1 Then
                jType = Trim$(Left$(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
            Else
                jType = ""
            End If
    
            gDB.BeginTrans
            txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'D'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            If trans_ref.cust_sup = "C" Then
                sc_name = "customer"
            ElseIf trans_ref.cust_sup = "S" Then
                sc_name = "supplier"
            Else
                sc_name = "supplier"
                sup_cust = ""
            End If
            
            txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, company_code, journal_code, journal_type, supplier_customer, " & sc_name & ", name, address_1, address_2, address_3, address_4, currency_code, exchange, check_mco, debit_credit, net, net_us) VALUES "
            txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', -1, 'D', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & trans_ref.cust_sup & "', " & trans_ref.cust_sup_id & ", '" & FixQuote(trans_ref.Name) & "', '" & FixQuote(trans_ref.address_1) & "', '" & FixQuote(trans_ref.address_2) & "', '" & FixQuote(trans_ref.address_3) & "', '" & FixQuote(trans_ref.address_4) & "', '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", '" & FixQuote(Trim$(txtItem(5).Text)) & "', '" & txtItem(6).Tag & "', " & Val(txtItem(7).Text) & ", " & Val(txtItem(2).Text) & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            For i = 1 To UBound(detail_id)
                txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by, cost_detail, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id) VALUES "
                txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', " & detail_id(i).leg_number & ", 'D', '" & detail_id(i).debit_credit & "', '" & detail_id(i).account_number & "', '" & detail_id(i).apply_to & "', '" & detail_id(i).ref_number & "', '" & detail_id(i).transaction_type & "', '" & FixQuote(detail_id(i).Description) & "', " & detail_id(i).app_local & ", " & detail_id(i).app_us & ", 1, " & CInt(detail_id(i).cost_detail) & ", " & detail_id(i).ref_2 & ", " & detail_id(i).ref_2_group & ", " & detail_id(i).brand_id & ", " & detail_id(i).pckg_type & ", " & detail_id(i).tour_market_id & ", " & detail_id(i).tour_classification_id & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
            gDB.CommitTrans
        End If
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
 
    Select Case Index
        Case 0:     'daily transaction journal
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "Disbursement Transaction Journal"
            frmJourRpt.tagData = "D"
            frmJourRpt.Show vbModal
        Case 2:
            LoadVBForm frmJourRpt 'cheque register
            frmJourRpt.Caption = "Cheque Register Report  "
            frmJourRpt.tagData = "C"
            frmJourRpt.Show vbModal
        Case 3:
            LoadVBForm frmJourRpt 'outstanding cheque
            frmJourRpt.Caption = "Outstanding Cheques Registry"
            frmJourRpt.tagData = "O"
            frmJourRpt.Show vbModal
        Case 5: 'print current transaction
            If Me.tagData > 0 Then
                frmTxt$ = "{transaction_file.transaction_number} = " & Me.tagData & ""
                ReDim param(0)
                ReDim sort(0)
                ReDim subfrmTxt(0)
                frmGrpTxt = ""
                rptTitle = "Transaction # " & Me.tagData & ""
                rptName = gRPTDIR & "curr_trans.rpt"
                Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                Exit Sub
            End If
    End Select

End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    If Not Loading Then
        txtItem(Index).SelStart = 0
        txtItem(Index).SelLength = Len(txtItem(Index))
    End If
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Not Loading Then
        Select Case Index
        Case 0, 2, 6
            KeyAscii = 0
        End Select
    End If
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
    If Not Loading Then
        Select Case Index
        Case 4:
            txtItem(4).Text = Format(txtItem(4).Text, "#0.00000000")
        Case 7:
            If Not IsNumeric(txtItem(7).Text) And Len(Trim$(txtItem(7).Text)) > 0 Then
                Call MsgBox("Value must be numeric.", vbOKOnly, GetAppTitle)
                txtItem(7).Text = ""
                txtItem(7).SetFocus
                Exit Sub
            End If
        End Select
        calTotal
    End If
End Sub
Private Sub calTotal()
Dim cur As Double
Dim Amt As Double

    If Len(Trim$(txtItem(7).Text)) > 0 And Len(Trim$(txtItem(4).Text)) > 0 Then
        Amt = txtItem(7).Text 'Foreign Amount
        cur = txtItem(4).Text 'Exchange Rate
        txtItem(7).Text = Format(txtItem(7).Text, "###0.00;-###0.00")
        If cur <= 0 Then
            txtItem(2).Text = txtItem(7).Text
        Else
            txtItem(2).Text = Format(Amt / cur, "###0.00;-###0.00")
        End If
        
        If Val(lblSum.Tag) <> 0 And Val(lblSum.Tag) = Amt Then   'If foreign amt is equal to the sum of app_local then set the base amount equal to the sum of app_us
            txtItem(2).Text = Format(Val(lblSum.Caption), "###0.00;-###0.00")
        End If
        
        lblTotal.Caption = Format(txtItem(2).Text, "###0.00;-###0.00")
    Else
        txtItem(2).Text = "0.00"
        lblTotal.Caption = "0.00"
    End If
    
    If txtItem(2).Text > 0 And Len(lblSum.Caption) > 0 Then
        lblRemain.Caption = Format(txtItem(2).Text - lblSum.Caption, "###0.00;-###0.00")
    Else
        lblRemain.Caption = "0.00"
    End If
    
    If Val(txtItem(2).Text) = Val(lblSum.Caption) And UBound(detail_id) > 0 Then
        If prvModify Then
            flemnu(7).enabled = True
            btnSel(7).enabled = True
        End If
    Else
        flemnu(7).enabled = False
        btnSel(7).enabled = False
    End If

End Sub
Private Sub loadDetails()
Dim app_local As Currency
Dim app_us As Currency
Dim rcds&
Dim sTour As String
Dim i As Integer

    app_local = 0
    app_us = 0
    Call CLEARGrid(grdTrans, "Acct #" & vbTab & "Ref" & vbTab & "Amount" & vbTab & "Description" & vbTab & "Tour Series Info")
    
    If UBound(detail_id) > 0 Then
        cmbComp.enabled = False
        cmbCurr.enabled = False
        txtItem(4).enabled = False
        cmbJour.enabled = False
        cmbJType.enabled = False
        
        app_local = 0
        app_us = 0
        
        'load grid, the first value is an ID and entered into the grid array
        grdTrans.Rows = UBound(detail_id) + 1
        For i = 1 To UBound(detail_id)
            grdTrans.RowData(i) = detail_id(i).leg_number
            grdTrans.TextMatrix(i, 1) = detail_id(i).account_number
            grdTrans.TextMatrix(i, 2) = detail_id(i).apply_to & "-" & detail_id(i).ref_number
            grdTrans.TextMatrix(i, 3) = Format(detail_id(i).app_local, "###0.00;-###0.00")
            grdTrans.TextMatrix(i, 4) = detail_id(i).Description
            If detail_id(i).ref_2 > 0 Then
                sTour = "TS - " & detail_id(i).ref_2
                sTour = sTour & " - " & detail_id(i).ref_2_group
                grdTrans.TextMatrix(i, 5) = sTour
            End If
            app_local = app_local + detail_id(i).app_local
            app_us = app_us + detail_id(i).app_us
        Next i
        grdTrans.row = 1
    Else
        grdTrans.Rows = 2
        cmbComp.enabled = True
        cmbCurr.enabled = True
        txtItem(4).enabled = True
        cmbJour.enabled = True
        cmbJType.enabled = True
    End If
    
    If Val(app_local) <> 0 Then
        lblSum.Caption = Format(app_us, "###0.00;-###0.00")
        lblSum.Tag = Format(app_local, "###0.00;-###0.00")
    Else
        lblSum.Caption = "0.00"
        lblSum.Tag = "0.00"
    End If
    calTotal
    
End Sub
Private Sub loadTrans()
Dim txtSQL$, f_year$
Dim rcds&
Dim i As Integer
Dim mnth As Integer
Dim sJcode As String
Dim smsg_0 As String
Dim smsg_1 As String

    If Val(Me.tagData) > 0 Then
        txtSQL$ = "SELECT transaction_number, transaction_date, company_code, "
        txtSQL$ = txtSQL$ & " journal_code, journal_type, "
        txtSQL$ = txtSQL$ & " supplier_customer, customer, supplier, "
        txtSQL$ = txtSQL$ & " name, currency_code, exchange, check_mco, "
        txtSQL$ = txtSQL$ & " gross, net, debit_credit, address_1, address_2, address_3, address_4, "
        txtSQL$ = txtSQL$ & " open_item, status1, rec_status, "
        txtSQL$ = txtSQL$ & " creator_id, creation_date, description, note "
        txtSQL$ = txtSQL$ & " FROM transaction_file WHERE transaction_number = " & Me.tagData
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            sJcode = RECSET(0)("journal_code")
            txtSQL$ = "SELECT type FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Format(RECSET(1)("type")) <> "D" Then
                    Call flemnu_Click(0)
                    Exit Sub
                End If
            Else
                Call flemnu_Click(0)
                Exit Sub
            End If
            
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            If cmbJType.ListIndex > -1 Then
                Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            End If
            
            Me.Caption = title & " [#" & Me.tagData & "]"
            
            If RECSET(0)("rec_status") = "R" Then
                smsg_0 = "Reconciled"
            Else
                smsg_0 = "Not Reconciled"
            End If
            lblMsg(0).Caption = smsg_0
            
            mnth = Month(RECSET(0)("transaction_date"))
            f_year = CStr(Year(RECSET(0)("transaction_date")))
            txtSQL$ = "SELECT account_number FROM balance"
            txtSQL$ = txtSQL$ & " WHERE company_code = " & RECSET(0)("company_code") & " AND month= " & mnth
            txtSQL$ = txtSQL$ & " AND account_number = 'FISCAL' AND fiscal_year = '" & f_year & "'"
            If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                smsg_1 = "Closed"
            Else
                smsg_1 = "Open"
            End If
         
            lblMsg(1).Caption = smsg_1
            lblMsg(4).Caption = RECSET(0)("creator_id")
            lblMsg(5).Caption = Format(RECSET(0)("creation_date"), "dMMMYY h:mmAMPM")
            DTPick.Value = Format(RECSET(0)("transaction_date"), gDateFmt)
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            trans_ref.cust_sup = RECSET(0)("supplier_customer")
            If RECSET(0)("supplier_customer") = "C" Then
                trans_ref.cust_sup_id = RECSET(0)("customer")
            Else
                trans_ref.cust_sup_id = RECSET(0)("supplier")
            End If
            trans_ref.Name = Format(RECSET(0)("name"))
            txtRef.Text = trans_ref.Name
            trans_ref.address_1 = Format(RECSET(0).fields(15).Value)
            trans_ref.address_2 = Format(RECSET(0).fields(16).Value)
            trans_ref.address_3 = Format(RECSET(0).fields(17).Value)
            trans_ref.address_4 = Format(RECSET(0).fields(18).Value)
            
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            txtItem(4).Text = Format(RECSET(0)("exchange"), "##.00000000")
            txtItem(3).Text = RECSET(0)("note")
            txtItem(5).Text = RECSET(0)("check_mco")
            txtItem(2).Text = Format(RECSET(0)("net"), "###0.00;-###0.00")
            If Len(Trim$(Format(RECSET(0)("description")))) > 0 Then
                txtItem(1).Text = Trim$(Format(RECSET(0)("description")))
            Else
                txtItem(1).Text = ""
            End If
            txtSQL = "SELECT app_local FROM transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(7).Text = RECSET(0)("app_local")
            End If
        Else
            Call flemnu_Click(0)
        End If
    Else
        txtSQL$ = "SELECT company_code, journal_code, journal_type, supplier_customer, customer, supplier, name, currency_code, exchange, check_mco, debit_credit, address_1, address_2, address_3, address_4, net, net_us FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'D' AND leg_number = -1"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))

            If RECSET(0)("supplier_customer") = "C" Then
                trans_ref.cust_sup = RECSET(0)("supplier_customer")
                trans_ref.cust_sup_id = RECSET(0).fields(4).Value
            ElseIf RECSET(0)("supplier_customer") = "S" Then
                trans_ref.cust_sup = RECSET(0)("supplier_customer")
                trans_ref.cust_sup_id = RECSET(0).fields(5).Value
            End If
            trans_ref.Name = Format(RECSET(0)("name"))
            txtRef.Text = trans_ref.Name
            trans_ref.address_1 = "" & RECSET(0)("address_1")
            trans_ref.address_2 = "" & RECSET(0)("address_2")
            trans_ref.address_3 = "" & RECSET(0)("address_3")
            trans_ref.address_4 = "" & RECSET(0)("address_4")
            
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            
            txtItem(4).Text = Format(RECSET(0)("exchange"), "##.00000000")
            txtItem(3).Text = ""
            txtItem(5).Text = RECSET(0)("check_mco")
            txtItem(7).Text = Format(RECSET(0)("net"), "###0.00;-###0.00")
            txtItem(2).Text = Format(RECSET(0)("net_us"), "###0.00;-###0.00")
        End If
    End If
    
    If Val(Me.tagData) > 0 Then
        txtSQL = "SELECT leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by, cost_detail, transaction_type, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id FROM "
        txtSQL$ = txtSQL$ & "transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number > 0 ORDER by leg_number"
    Else
        txtSQL = "SELECT leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by, cost_detail, transaction_type, ref_2, ref_2_group, brand_id, pckg_type, tour_market_id, tour_classification_id FROM "
        txtSQL$ = txtSQL$ & "temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'D' AND leg_number > 0 ORDER by leg_number"
    End If
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        If Val(Me.tagData) > 0 Then
            ReDim detail_id(rcds&)
            ReDim orig_id(rcds&)
            For i = 1 To rcds&
                detail_id(i).leg_number = RECSET(0)("leg_number")
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                detail_id(i).created_by = RECSET(0)("created_by")
                If Not vb6IsNull(RECSET(0)("transaction_type")) Then
                    detail_id(i).transaction_type = RECSET(0)("transaction_type")
                Else
                    detail_id(i).transaction_type = ""
                End If
                If Not vb6IsNull(RECSET(0)("cost_detail")) Then
                    detail_id(i).cost_detail = RECSET(0)("cost_detail")
                Else
                    detail_id(i).cost_detail = 0
                End If
                detail_id(i).brand_id = RECSET(0)("brand_id")
                detail_id(i).pckg_type = RECSET(0)("pckg_type")
                detail_id(i).tour_market_id = RECSET(0)("tour_market_id")
                detail_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
                detail_id(i).ref_2 = RECSET(0)("ref_2")
                If Not vb6IsNull(RECSET(0)("ref_2_group")) Then
                    detail_id(i).ref_2_group = RECSET(0)("ref_2_group")
                End If
                
                'Load original array for modify purposes
                orig_id(i).leg_number = RECSET(0)("leg_number")
                orig_id(i).debit_credit = RECSET(0)("debit_credit")
                orig_id(i).account_number = RECSET(0)("account_number")
                orig_id(i).apply_to = RECSET(0)("apply_to")
                orig_id(i).ref_number = RECSET(0)("ref_number")
                orig_id(i).Description = RECSET(0)("description")
                orig_id(i).app_local = RECSET(0)("app_local")
                orig_id(i).app_us = RECSET(0)("app_us")
                orig_id(i).created_by = RECSET(0)("created_by")
                If Not vb6IsNull(RECSET(0)("transaction_type")) Then
                    orig_id(i).transaction_type = RECSET(0)("transaction_type")
                Else
                    orig_id(i).transaction_type = ""
                End If
                If Not vb6IsNull(RECSET(0)("cost_detail")) Then
                    orig_id(i).cost_detail = RECSET(0)("cost_detail")
                Else
                    orig_id(i).cost_detail = 0
                End If
                orig_id(i).brand_id = RECSET(0)("brand_id")
                orig_id(i).pckg_type = RECSET(0)("pckg_type")
                orig_id(i).tour_market_id = RECSET(0)("tour_market_id")
                orig_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
                orig_id(i).ref_2 = RECSET(0)("ref_2")
                If Not vb6IsNull(RECSET(0)("ref_2_group")) Then
                    orig_id(i).ref_2_group = RECSET(0)("ref_2_group")
                End If
                RECSET(0).MoveNext
            Next i
        Else
            ReDim detail_id(rcds&)
            For i = 1 To rcds&
                detail_id(i).leg_number = RECSET(0)("leg_number")
                detail_id(i).debit_credit = RECSET(0)("debit_credit")
                detail_id(i).account_number = RECSET(0)("account_number")
                detail_id(i).apply_to = RECSET(0)("apply_to")
                detail_id(i).ref_number = RECSET(0)("ref_number")
                detail_id(i).Description = RECSET(0)("description")
                detail_id(i).app_local = RECSET(0)("app_local")
                detail_id(i).app_us = RECSET(0)("app_us")
                detail_id(i).created_by = RECSET(0)("created_by")
                If Not vb6IsNull(RECSET(0)("transaction_type")) Then
                    detail_id(i).transaction_type = RECSET(0)("transaction_type")
                Else
                    detail_id(i).transaction_type = ""
                End If
                If Not vb6IsNull(RECSET(0)("cost_detail")) Then
                    detail_id(i).cost_detail = RECSET(0)("cost_detail")
                Else
                    detail_id(i).cost_detail = 0
                End If
                detail_id(i).brand_id = RECSET(0)("brand_id")
                detail_id(i).pckg_type = RECSET(0)("pckg_type")
                detail_id(i).tour_market_id = RECSET(0)("tour_market_id")
                detail_id(i).tour_classification_id = RECSET(0)("tour_classification_id")
                detail_id(i).ref_2 = RECSET(0)("ref_2")
                detail_id(i).ref_2_group = RECSET(0)("ref_2_group")
            Next i
        End If
        loadDetails
    End If
    
End Sub
Private Sub txtRef_Change()
    If Not Loading Then gCHANGE = True
End Sub
Private Sub txtRef_GotFocus()
    txtRef.SelStart = 0
    txtRef.SelLength = Len(txtRef)
End Sub
