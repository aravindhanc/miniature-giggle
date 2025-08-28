VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGenJour 
   Caption         =   "General Ledger Transaction Entry"
   ClientHeight    =   5385
   ClientLeft      =   240
   ClientTop       =   2415
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5385
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   120
      TabIndex        =   45
      Top             =   1200
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Left            =   2400
      TabIndex        =   1
      Top             =   240
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   164298755
      CurrentDate     =   36942
   End
   Begin VB.Frame Frame2 
      Caption         =   "Credits"
      Height          =   2655
      Left            =   4800
      TabIndex        =   18
      Top             =   2640
      Width           =   4455
      Begin VB.CommandButton cmdCdt 
         Caption         =   "Modify ..."
         Height          =   255
         Index           =   2
         Left            =   3000
         TabIndex        =   22
         Top             =   2280
         Width           =   855
      End
      Begin VB.CommandButton cmdCdt 
         Caption         =   "Delete"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   21
         Top             =   2280
         Width           =   855
      End
      Begin VB.CommandButton cmdCdt 
         Caption         =   "Add ..."
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   20
         Top             =   2280
         Width           =   855
      End
      Begin MSFlexGridLib.MSFlexGrid grdCredit 
         Height          =   1935
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   3413
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Debits"
      Height          =   2655
      Left            =   120
      TabIndex        =   13
      Top             =   2640
      Width           =   4455
      Begin VB.CommandButton cmdDbt 
         Caption         =   "Add ..."
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   15
         Top             =   2280
         Width           =   855
      End
      Begin VB.CommandButton cmdDbt 
         Caption         =   "Delete"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   16
         Top             =   2280
         Width           =   855
      End
      Begin VB.CommandButton cmdDbt 
         Caption         =   "Modify ..."
         Height          =   255
         Index           =   2
         Left            =   3000
         TabIndex        =   17
         Top             =   2280
         Width           =   855
      End
      Begin MSFlexGridLib.MSFlexGrid grdDebit 
         Height          =   1935
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   3413
         _Version        =   393216
         SelectionMode   =   1
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&New"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   25
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "F&ind ..."
      Height          =   375
      Index           =   2
      Left            =   240
      TabIndex        =   26
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Rec&ord"
      Height          =   375
      Index           =   6
      Left            =   7800
      TabIndex        =   23
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   8
      Left            =   7800
      TabIndex        =   24
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   2400
      MaxLength       =   50
      TabIndex        =   12
      Top             =   2280
      Width           =   3945
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   4920
      MaxLength       =   50
      TabIndex        =   10
      Top             =   1920
      Width           =   1425
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1920
      Width           =   2415
   End
   Begin VB.ComboBox cmbJType 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1320
      Width           =   3135
   End
   Begin VB.ComboBox cmbJour 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   960
      Width           =   3135
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   3135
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
      Height          =   1455
      Left            =   6480
      TabIndex        =   34
      Top             =   1080
      Width           =   2655
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H8000000D&
         Height          =   255
         Index           =   3
         Left            =   1320
         TabIndex        =   42
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "Bank Status:"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   41
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Created On:"
         Height          =   255
         Index           =   19
         Left            =   120
         TabIndex        =   40
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Created By:"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   39
         Top             =   840
         Width           =   855
      End
      Begin VB.Label lblMsg 
         Alignment       =   2  'Center
         BackColor       =   &H8000000B&
         ForeColor       =   &H8000000D&
         Height          =   255
         Index           =   5
         Left            =   1200
         TabIndex        =   38
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H8000000D&
         Height          =   255
         Index           =   4
         Left            =   1320
         TabIndex        =   37
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         ForeColor       =   &H8000000D&
         Height          =   255
         Index           =   1
         Left            =   1320
         TabIndex        =   35
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label lblMsg 
         BackColor       =   &H8000000B&
         Caption         =   "Period Status:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   36
         Top             =   360
         Width           =   1095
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
      Height          =   1455
      Left            =   6480
      TabIndex        =   27
      Top             =   1080
      Width           =   2655
      Begin VB.Label lbl 
         Caption         =   "Transaction Balance:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   33
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label lblBal 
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
         Left            =   1560
         TabIndex        =   32
         Top             =   1080
         Width           =   975
      End
      Begin VB.Line Line3 
         X1              =   240
         X2              =   2520
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Label lblCredit 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1440
         TabIndex        =   31
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblDebit 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Left            =   1440
         TabIndex        =   30
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Credits:"
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   29
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Sum of Debits:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   28
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Label lblCur 
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   2400
      TabIndex        =   44
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currency Base:"
      Height          =   255
      Index           =   3
      Left            =   840
      TabIndex        =   43
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Descri&ption:"
      Height          =   255
      Index           =   4
      Left            =   1080
      TabIndex        =   11
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Currenc&y/Rate:"
      Height          =   255
      Index           =   9
      Left            =   1080
      TabIndex        =   8
      Top             =   2000
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Date:"
      Height          =   255
      Index           =   6
      Left            =   1800
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Journal &Type:"
      Height          =   255
      Index           =   2
      Left            =   1320
      TabIndex        =   6
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Journal:"
      Height          =   255
      Index           =   1
      Left            =   1560
      TabIndex        =   4
      Top             =   960
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   0
      Left            =   1440
      TabIndex        =   2
      Top             =   600
      Width           =   855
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
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Record Transaction"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Debits"
      Index           =   1
      Begin VB.Menu dbtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu dbtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu dbtmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Credits"
      Index           =   2
      Begin VB.Menu cdtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu cdtmnu 
         Caption         =   "&Delete "
         Index           =   1
      End
      Begin VB.Menu cdtmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Adjustment Register Report ..."
         Enabled         =   0   'False
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Monthly &G/L Distribution ..."
         Index           =   2
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Print Current Transaction"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmGenJour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const title As String = "General Ledger Transaction Entry"
        
Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Type detailType
    leg_number As Integer
    debit_credit As String
    account_number As String
    ref_number As String
    Description As String
    app_local As Currency
    app_us As Currency
    created_by As Integer
End Type

Private debit_id() As detailType
Private credit_id() As detailType
Dim MaxLeg As Long

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub loadTrans()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim mnth As Integer
Dim f_year As String

    If Val(Me.tagData) > 0 Then
        txtSQL$ = "SELECT transaction_number, transaction_date, company_code, journal_code, journal_type, currency_code, exchange, debit_credit, description, status1, creator_id,creation_date, rec_status FROM transaction_file WHERE transaction_number = " & Me.tagData
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtSQL$ = "SELECT type FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Format(RECSET(1)("type")) <> "G" Then
                    Call flemnu_Click(0)
                    Exit Sub
                End If
            Else
                Call flemnu_Click(0)
                Exit Sub
            End If
            'Change Caption
            Me.Caption = title & " [#" & Me.tagData & "]"
            
            mnth = Month(RECSET(0)("transaction_date"))
            f_year = CStr(Year(RECSET(0)("transaction_date")))
            
            txtSQL$ = "SELECT account_number FROM balance"
            txtSQL$ = txtSQL$ & " WHERE company_code = " & RECSET(0)("company_code") & " AND month= " & mnth
            txtSQL$ = txtSQL$ & " AND account_number = 'FISCAL' AND fiscal_year= '" & f_year & "'"
            If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                lblMsg(1).Caption = "Closed"
            Else
                lblMsg(1).Caption = "Open"
            End If
                    
            lblMsg(4).Caption = Format(RECSET(0)("creator_id"))
            lblMsg(5).Caption = Format(RECSET(0)("creation_date"), "m/d/yy h:m AMPM")
            If RECSET(0)("rec_status") = "R" Then
                lblMsg(3).Caption = "Reconciled"
            Else
                lblMsg(3).Caption = "Not Reconciled"
            End If
            
            '/////////////
            Me.tagData = RECSET(0)("transaction_number")
            dtPick.Value = Format(RECSET(0)("transaction_date"), gDateFmt)
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            If cmbJType.ListCount > 0 Then
                Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            End If
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            txtItem(4).Text = Format(RECSET(0)("exchange"), "#0.00000000")
            txtItem(1).Text = "" & RECSET(0)("description")
        Else
            Call flemnu_Click(0)
            Exit Sub
        End If
    Else
        txtSQL$ = "SELECT company_code, journal_code, journal_type, currency_code, exchange, description FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'G' AND leg_number = -1"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbComp, RECSET(0)("company_code"))
            Call ChooseText_wDash(cmbJour, RECSET(0)("journal_code"))
            If cmbJType.ListCount > 0 Then
                Call ChooseText_wDash(cmbJType, RECSET(0)("journal_type"))
            End If
            Call ChooseText_wDash(cmbCurr, RECSET(0)("currency_code"))
            txtItem(4).Text = Format(RECSET(0)("exchange"), "#0.00000000")
            txtItem(1).Text = "" & RECSET(0)("description")
        End If
    End If
    
    MaxLeg = 0
    ReDim debit_id(0)
    ReDim credit_id(0)
    txtSQL = "SELECT leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by FROM "
    If gMODIFY Then
        txtSQL$ = txtSQL$ & "transaction_detail WHERE transaction_number = " & Me.tagData & " and leg_number > 0 ORDER by leg_number"
    Else
        txtSQL$ = txtSQL$ & "temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'G' AND leg_number > 0 ORDER by leg_number"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        i = 0
        j = 0
        Do Until RECSET(0).EOF
            MaxLeg = RECSET(0)("leg_number")
            If RECSET(0)("debit_credit") = "D" Then
                i = i + 1
                If i = 1 Then
                    ReDim debit_id(1)
                Else
                    ReDim Preserve debit_id(i)
                End If
                debit_id(i).leg_number = RECSET(0)("leg_number")
                debit_id(i).debit_credit = RECSET(0)("debit_credit")
                debit_id(i).account_number = Trim$(RECSET(0)("account_number"))
                debit_id(i).ref_number = Trim$(RECSET(0)("ref_number"))
                debit_id(i).Description = Trim$(RECSET(0)("description"))
                debit_id(i).app_local = RECSET(0)("app_local")
                debit_id(i).app_us = RECSET(0)("app_us")
                debit_id(i).created_by = RECSET(0)("created_by")
            ElseIf RECSET(0)("debit_credit") = "C" Then
                j = j + 1
                If j = 1 Then
                    ReDim credit_id(1)
                Else
                    ReDim Preserve credit_id(j)
                End If
                
                credit_id(j).leg_number = RECSET(0)("leg_number")
                credit_id(j).debit_credit = RECSET(0)("debit_credit")
                credit_id(j).account_number = Trim$(RECSET(0)("account_number"))
                credit_id(j).ref_number = Trim$(RECSET(0)("ref_number"))
                credit_id(j).Description = Trim$(RECSET(0)("description"))
                credit_id(j).app_local = RECSET(0)("app_local")
                credit_id(j).app_us = RECSET(0)("app_us")
                credit_id(j).created_by = RECSET(0)("created_by")
            End If
            RECSET(0).MoveNext
        Loop
        loadDetails
    End If
    
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cdtmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    If cmbComp.ListIndex <= -1 And cmbJour.ListIndex <= -1 Then
        Call MsgBox("Please Select a Journal and Journal Type Before Entering Debits & Credits.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    gCHANGEITEM = False
    Select Case Index
    Case 0:     'Add
        LoadVBForm frmGJDetail
        If Len(Me.tagData) > 0 Then
            frmGJDetail.Tag = Me.tagData
        Else
            frmGJDetail.Tag = 0
        End If
        frmGJDetail.txtItem(0).Text = MaxLeg + 1
        frmGJDetail.lbl(0).Tag = "Credit"
        frmGJDetail.lblCur(0).Tag = lblCur.Caption
        frmGJDetail.lblCur(1).Tag = Left$(cmbCurr.List(cmbCurr.ListIndex), 3)
        frmGJDetail.lbl(3).Tag = Trim$(txtItem(4).Text)
        frmGJDetail.Show vbModal
        If gCHANGEITEM Then
            MaxLeg = MaxLeg + 1     'Leg Number
            ReDim Preserve credit_id(UBound(credit_id) + 1)
            credit_id(UBound(credit_id)).leg_number = MaxLeg
            credit_id(UBound(credit_id)).debit_credit = frmGJDetail.txtItem(1).Tag
            credit_id(UBound(credit_id)).account_number = Trim$(Left$(frmGJDetail.cmbAcct.Text, InStr(frmGJDetail.cmbAcct.Text, "-") - 1))
            credit_id(UBound(credit_id)).ref_number = Trim$(frmGJDetail.txtItem(2).Text)
            credit_id(UBound(credit_id)).Description = Left$(Trim$(frmGJDetail.cmbDesc.Text), 50)
            credit_id(UBound(credit_id)).app_local = Val(frmGJDetail.txtItem(4).Text)
            credit_id(UBound(credit_id)).app_us = Val(frmGJDetail.txtItem(5).Text)
            credit_id(UBound(credit_id)).created_by = 1
            Unload frmGJDetail
            Set frmGJDetail = Nothing
            loadDetails
        End If
        
    Case 1:     'delete
        If grdCredit.RowData(grdCredit.row) <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Credit?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
        
        For i = grdCredit.row To grdCredit.Rows - 2
            grdCredit.RowData(i) = grdCredit.RowData(i + 1)
            credit_id(i).leg_number = credit_id(i + 1).leg_number
            credit_id(i).debit_credit = credit_id(i + 1).debit_credit
            credit_id(i).debit_credit = credit_id(i + 1).debit_credit
            credit_id(i).account_number = credit_id(i + 1).account_number
            credit_id(i).ref_number = credit_id(i + 1).ref_number
            credit_id(i).Description = credit_id(i + 1).Description
            credit_id(i).app_local = credit_id(i + 1).app_local
            credit_id(i).app_us = credit_id(i + 1).app_us
            credit_id(i).created_by = credit_id(i + 1).created_by
        Next i
        ReDim Preserve credit_id(UBound(credit_id) - 1)
        loadDetails
        flemnu(6).enabled = True
        btnsel(6).enabled = True
       
    Case 2:     'modify
        If grdCredit.RowData(grdCredit.row) <= 0 Then Exit Sub
        
        LoadVBForm frmGJDetail
        frmGJDetail.Tag = Me.tagData
        frmGJDetail.txtItem(0).Text = grdCredit.RowData(grdCredit.row)
        frmGJDetail.lbl(0).Tag = "Credit"
        frmGJDetail.lblCur(0).Tag = lblCur.Caption
        frmGJDetail.lblCur(1).Tag = Left$(cmbCurr.List(cmbCurr.ListIndex), 3)
        frmGJDetail.lbl(3).Tag = txtItem(4).Text
        frmGJDetail.txtItem(1).Tag = credit_id(grdCredit.row).debit_credit
        If frmGJDetail.cmbAcct.ListCount > 0 Then
            Call ChooseText_wDash(frmGJDetail.cmbAcct, credit_id(grdCredit.row).account_number)
        End If
        frmGJDetail.txtItem(2).Text = credit_id(grdCredit.row).ref_number
        frmGJDetail.cmbDesc.Text = credit_id(grdCredit.row).Description
        frmGJDetail.txtItem(4).Text = Format(credit_id(grdCredit.row).app_local, "0.00")
        frmGJDetail.txtItem(5).Text = Format(credit_id(grdCredit.row).app_us, "0.00")
        
        gMODIFYITEM = True
        frmGJDetail.Show vbModal
        If gCHANGEITEM Then
            credit_id(grdCredit.row).debit_credit = frmGJDetail.txtItem(1).Tag
            credit_id(grdCredit.row).account_number = Trim$(Left$(frmGJDetail.cmbAcct.Text, InStr(frmGJDetail.cmbAcct.Text, "-") - 1))
            credit_id(grdCredit.row).ref_number = Trim$(frmGJDetail.txtItem(2).Text)
            credit_id(grdCredit.row).Description = Left$(Trim$(frmGJDetail.cmbDesc.Text), 50)
            credit_id(grdCredit.row).app_local = frmGJDetail.txtItem(4).Text
            credit_id(grdCredit.row).app_us = frmGJDetail.txtItem(5).Text
            credit_id(grdCredit.row).created_by = 1
            loadDetails
            fraSum.Visible = True
            fraInfo.Visible = False
            Unload frmGJDetail
            Set frmGJDetail = Nothing
        End If
        
    End Select
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    cmbJour.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'G' ORDER by journal_code"
        Call LoadBox(cmbJour, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT currency_code FROM company WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ""
    If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
        lblCur.Caption = RECSET(4)("currency_code")
    End If
    
    txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM curr WHERE currency_type = 2 AND base_currency = '" & lblCur.Caption & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(cmbCurr, txtSQL, 0)
    If cmbCurr.ListCount > 0 Then
        Call ChooseText_wDash(cmbCurr, lblCur.Caption)
    End If
    Call ChooseText_wDash(cmbCurr, lblCur.Caption)

End Sub

Private Sub cmbCurr_Click()
Dim txtSQL$

    If cmbCurr.ListIndex > -1 Then
        txtSQL$ = "SELECT exchange, curr_start_date FROM curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' AND currency_code = '" & Left$(cmbCurr.Text, (InStr(cmbCurr.Text, "-")) - 1) & "' AND curr_start_date <= '" & Format(dtPick.Value, gDateFmt) & "' ORDER BY curr_start_date DESC"
        If ATTEMPT(4, QUERY, txtSQL$, True) > 0 Then
            txtItem(4).Text = Format(RECSET(4).fields(0).Value, "#0.00000000")
        Else
            txtItem(4).Text = Format(0, "#0.00000000")
        End If
    End If
    
End Sub


Private Sub cmbJour_Click()
Dim txtSQL$

    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
End Sub
Private Sub cmdCdt_Click(Index As Integer)
    cdtmnu_Click (Index)
End Sub
Private Sub cmdDbt_Click(Index As Integer)
    dbtmnu_Click (Index)
End Sub
Private Sub dbtmnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    If cmbComp.ListIndex <= -1 And cmbJour.ListIndex <= -1 Then
        Call MsgBox("Please Select a Journal Before Entering Debits & Credits.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If
    
    gCHANGEITEM = False
    Select Case Index
    Case 0:     'Add
        LoadVBForm frmGJDetail
        If Len(Me.tagData) > 0 Then
            frmGJDetail.Tag = Me.tagData
        Else
            frmGJDetail.Tag = 0
        End If
        frmGJDetail.txtItem(0).Text = MaxLeg + 1
        frmGJDetail.lbl(0).Tag = "Debit"
        frmGJDetail.lblCur(0).Tag = lblCur.Caption
        frmGJDetail.lblCur(1).Tag = Left$(cmbCurr.List(cmbCurr.ListIndex), 3)
        frmGJDetail.lbl(3).Tag = Trim$(txtItem(4).Text)
        frmGJDetail.Show vbModal
        If gCHANGEITEM Then
            MaxLeg = MaxLeg + 1     'Leg Number
            ReDim Preserve debit_id(UBound(debit_id) + 1)
            debit_id(UBound(debit_id)).leg_number = MaxLeg
            debit_id(UBound(debit_id)).debit_credit = frmGJDetail.txtItem(1).Tag
            debit_id(UBound(debit_id)).account_number = Trim$(Left$(frmGJDetail.cmbAcct.Text, InStr(frmGJDetail.cmbAcct.Text, "-") - 1))
            debit_id(UBound(debit_id)).ref_number = Trim$(frmGJDetail.txtItem(2).Text)
            
            debit_id(UBound(debit_id)).Description = Left$(Trim$(frmGJDetail.cmbDesc.Text), 50)
            debit_id(UBound(debit_id)).app_local = Val(frmGJDetail.txtItem(4).Text)
            debit_id(UBound(debit_id)).app_us = Val(frmGJDetail.txtItem(5).Text)
            debit_id(UBound(debit_id)).created_by = 1
            Unload frmGJDetail
            Set frmGJDetail = Nothing
            loadDetails
        End If
        
    Case 1:     'delete
        If grdDebit.RowData(grdDebit.row) <= 0 Then Exit Sub
        
        If MsgBox("Are you sure you want to Delete this Debit?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        For i = grdDebit.row To grdDebit.Rows - 2
            grdDebit.RowData(i) = grdDebit.RowData(i + 1)
            debit_id(i).leg_number = debit_id(i + 1).leg_number
            debit_id(i).debit_credit = debit_id(i + 1).debit_credit
            debit_id(i).debit_credit = debit_id(i + 1).debit_credit
            debit_id(i).account_number = debit_id(i + 1).account_number
            debit_id(i).ref_number = debit_id(i + 1).ref_number
            debit_id(i).Description = debit_id(i + 1).Description
            debit_id(i).app_local = debit_id(i + 1).app_local
            debit_id(i).app_us = debit_id(i + 1).app_us
            debit_id(i).created_by = debit_id(i + 1).created_by
        Next i
        ReDim Preserve debit_id(UBound(debit_id) - 1)
        loadDetails
        If prvModify Then
            flemnu(6).enabled = True
            btnsel(6).enabled = True
        End If
    Case 2:     'modify
        If grdDebit.RowData(grdDebit.row) <= 0 Then Exit Sub
        
        LoadVBForm frmGJDetail
        frmGJDetail.Tag = Me.tagData
        frmGJDetail.txtItem(0).Text = grdDebit.RowData(grdDebit.row)
        frmGJDetail.lblCur(0).Tag = lblCur.Caption
        frmGJDetail.lblCur(1).Tag = Left$(cmbCurr.List(cmbCurr.ListIndex), 3)
        frmGJDetail.lbl(0).Tag = "Debit"
        frmGJDetail.lbl(3).Tag = Trim$(txtItem(4).Text)
        frmGJDetail.txtItem(1).Tag = debit_id(grdDebit.row).debit_credit
        If frmGJDetail.cmbAcct.ListCount > 0 Then
            Call ChooseText_wDash(frmGJDetail.cmbAcct, debit_id(grdDebit.row).account_number)
        End If
        frmGJDetail.txtItem(2).Text = debit_id(grdDebit.row).ref_number
        frmGJDetail.cmbDesc.Text = debit_id(grdDebit.row).Description
        frmGJDetail.txtItem(4).Text = Format(debit_id(grdDebit.row).app_local, "0.00")
        frmGJDetail.txtItem(5).Text = Format(debit_id(grdDebit.row).app_us, "0.00")
    
        gMODIFYITEM = True
        frmGJDetail.Show vbModal
        If gCHANGEITEM Then
            debit_id(grdDebit.row).debit_credit = frmGJDetail.txtItem(1).Tag
            debit_id(grdDebit.row).account_number = Left$(frmGJDetail.cmbAcct.Text, InStr(frmGJDetail.cmbAcct.Text, "-") - 1)
            debit_id(grdDebit.row).ref_number = frmGJDetail.txtItem(2).Text
            debit_id(grdDebit.row).Description = Left$(frmGJDetail.cmbDesc.Text, 50)
            debit_id(grdDebit.row).app_local = frmGJDetail.txtItem(4).Text
            debit_id(grdDebit.row).app_us = frmGJDetail.txtItem(5).Text
            debit_id(grdDebit.row).created_by = 1
            loadDetails
            fraSum.Visible = True
            fraInfo.Visible = False
            Unload frmGJDetail
            Set frmGJDetail = Nothing
        End If
        
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)

Dim txtSQL$, tmpstr$, sYear$
Dim jType As String
Dim imnth As String
Dim net As Single
Dim l As Integer
Dim i As Integer
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:     'New
        Me.tagData = 0
        MaxLeg = 0
        Me.Caption = title
        gMODIFY = False
        
        txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'G'"
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
        ReDim debit_id(0)
        ReDim credit_id(0)
        
        cmbComp.enabled = True
        Call cmbComp_Click
        cmbCurr.enabled = True
        Call ChooseText_wDash(cmbCurr, "AUD")
        txtItem(4).enabled = True
        
        txtItem(1).Text = ""
        cmbJour.enabled = True
        cmbJType.enabled = True
        
        fraSum.Visible = True
        fraInfo.Visible = False
        
        loadDetails
        flemnu(6).enabled = False
        btnsel(6).enabled = False
        dtPick.Value = Format(Now, gDateFmt)
        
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
                Me.tagData = Val(tmpstr$)
                gMODIFY = True
                loadTrans
                flemnu(6).enabled = False
                btnsel(6).enabled = False
            End If
        End If
    Case 2:     'find
        LoadVBForm frmFindTrans
        frmFindTrans.Tag = 3
        frmFindTrans.lbl.Tag = "G"
        frmFindTrans.Caption = "Find GL " & frmFindTrans.Caption
        Call ChooseItem(frmFindTrans.cmbComp, cmbComp.ItemData(cmbComp.ListIndex))
        frmFindTrans.opt(3).enabled = False
        frmFindTrans.Show vbModal
        If Val(Me.tagData) > 0 Then
            gMODIFY = True
            loadTrans
            flemnu(6).enabled = False
            btnsel(6).enabled = False
            
            fraSum.Visible = False
            fraInfo.Visible = True
        End If
         
    Case 4:     'Delete
        If Val(Me.tagData) > 0 Then
            'check for month closed
            txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
            txtSQL$ = txtSQL$ & " company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND"
            txtSQL$ = txtSQL$ & " fiscal_year = '" & Year(dtPick.Value) & "' AND month = " & Month(dtPick.Value)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("month") = Month(dtPick.Value) Then
                    MsgBox "Month has been closed.  Transactions Cannot be Saved.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            End If
            
            If MsgBox("Are you sure you want to DELETE this Transaction [No " & Me.tagData & "]? ", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
            txtSQL$ = "DELETE FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            Call flemnu_Click(0)
        End If
        
    Case 6:     'save
        If Val(lblDebit.Caption) <> Val(lblCredit.Caption) Then
            Call MsgBox("Your transaction cannot be completed until the debit total equals the credit total.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
                
        'check for month closed
        sYear$ = Year(dtPick.Value)
        imnth = Month(dtPick.Value)
        txtSQL$ = "SELECT month FROM balance WHERE account_number = 'FISCAL' AND "
        txtSQL$ = txtSQL$ & " company_code=" & cmbComp.ItemData(cmbComp.ListIndex) & " AND "
        txtSQL$ = txtSQL$ & "fiscal_year = '" & Year(dtPick.Value) & "' AND month = " & Month(dtPick.Value)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("month") = Month(dtPick.Value) Then
                MsgBox "Month has been already closed. Transactions are not allowed", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
        
        If Val(Me.tagData) > 0 Then  'Modify
            txtSQL$ = "SELECT rec_status FROM transaction_file WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0)("rec_status") = "R" Then
                    If MsgBox("This transaction has been reconciled.  Changes can affect other transactions.  Are you sure you wish to Save?", vbYesNo, GetAppTitle) = vbNo Then
                        Exit Sub
                    End If
                End If
            End If
        End If
        
        If cmbJType.ListIndex > -1 Then
            jType = Trim$(Left$(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
        Else
            jType = ""
        End If

        net = 0
        For i = 1 To UBound(debit_id)
            net = net + debit_id(i).app_us
        Next i
        
        If Val(Me.tagData) > 0 Then  'Modify
            gDB.BeginTrans
            txtSQL$ = "UPDATE transaction_file SET transaction_date = '" & dtPick.Value & "', company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & ", journal_code = '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', journal_type = '" & jType & "', currency_code = '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', exchange = " & txtItem(4).Text & ", gross = $0.00, net = " & net & ", debit_credit = '', description = '" & FixQuote(txtItem(1).Text) & "' WHERE transaction_number = " & Me.tagData
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            txtSQL$ = "DELETE FROM transaction_detail WHERE transaction_number = " & Me.tagData & " AND leg_number > 0"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            l = 1
            For i = 1 To UBound(debit_id)
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & l & ", '" & debit_id(i).debit_credit & "', '" & debit_id(i).account_number & "', '" & debit_id(i).ref_number & "', CONVERT(VarChar(50),'" & FixQuote(debit_id(i).Description) & "'), " & debit_id(i).app_local & ", " & debit_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                l = l + 1
            Next i
            For i = 1 To UBound(credit_id)
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & l & ", '" & credit_id(i).debit_credit & "', '" & credit_id(i).account_number & "', '" & credit_id(i).ref_number & "', CONVERT(VarChar(50),'" & FixQuote(credit_id(i).Description) & "'), " & credit_id(i).app_local & ", " & credit_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                l = l + 1
            Next i
            gDB.CommitTrans
        Else
            Me.tagData = GetId("TRANSACTION")
            If Val(Me.tagData) <= 0 Then
                Me.tagData = 0
                MsgBox "Error Generating Transaction Number.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
            
            gDB.BeginTrans
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, currency_code, exchange, gross, net, debit_credit, description, open_item, status1, creator_id) VALUES (" & Me.tagData & ", '" & Format(dtPick.Value, gDateFmt) & "', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", " & net & ", " & net & ", '', '" & FixQuote(Trim$(txtItem(1).Text)) & "', 1, 1, '" & FixQuote(gUSRID) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                Exit Sub
            End If
            
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, "
            txtSQL$ = txtSQL$ & " account_number, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & Me.tagData & ", 0, '', '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "','',CONVERT(VarChar(50),'" & FixQuote(txtItem(1).Text) & "'),"
            txtSQL$ = txtSQL$ & " 0, 0, 1)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Me.tagData = 0
                Exit Sub
            End If
            l = 1
            For i = 1 To UBound(debit_id)
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & l & ", '" & debit_id(i).debit_credit & "', '" & debit_id(i).account_number & "', '" & debit_id(i).ref_number & "', CONVERT(VarChar(50),'" & FixQuote(debit_id(i).Description) & "'), " & debit_id(i).app_local & ", " & debit_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Me.tagData = 0
                    Exit Sub
                End If
                l = l + 1
            Next i
            
            For i = 1 To UBound(credit_id)
                txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES (" & Me.tagData & ", " & l & ", '" & credit_id(i).debit_credit & "', '" & credit_id(i).account_number & "', '" & credit_id(i).ref_number & "', CONVERT(VarChar(50),'" & FixQuote(credit_id(i).Description) & "'), " & credit_id(i).app_local & ", " & credit_id(i).app_us & ", 1)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Me.tagData = 0
                    Exit Sub
                End If
                l = l + 1
            Next i
            gDB.CommitTrans
        End If
        
        Call MsgBox("Transaction Recorded: # " & Me.tagData, vbOKOnly, GetAppTitle)
        gMODIFY = False
        flemnu_Click (0)
    Case 8:     'close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
    Dim i As Integer
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.flemnu(0).enabled = prvModify
    Me.flemnu(6).enabled = prvModify
    Me.flemnu(4).enabled = prvDelete
    Me.dbtmnu(0).enabled = prvModify
    Me.dbtmnu(2).enabled = prvModify
    Me.dbtmnu(1).enabled = prvDelete
    Me.cdtmnu(0).enabled = prvModify
    Me.cdtmnu(2).enabled = prvModify
    Me.cdtmnu(1).enabled = prvDelete
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(6).enabled = prvModify
    Me.cmdCdt(0).enabled = prvModify
    Me.cmdCdt(2).enabled = prvModify
    Me.cmdCdt(1).enabled = prvDelete
    Me.cmdDbt(0).enabled = prvModify
    Me.cmdDbt(2).enabled = prvModify
    Me.cmdDbt(1).enabled = prvDelete
    
    If Loading Then
        loadTrans
        Loading = False
    End If
    Me.mnu.item(3).enabled = True
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    gMODIFY = False
    
    Me.tagData = 0
    MaxLeg = 0
    ReDim debit_id(0)
    ReDim credit_id(0)
    
    dtPick.Value = Format(Now, gDateFmt)
    
    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    grdDebit.Cols = 4
    grdDebit.ColWidth(0) = 0
    grdDebit.ColWidth(1) = 1000
    grdDebit.ColWidth(2) = 1600
    grdDebit.ColWidth(3) = 1200
    
    grdCredit.Cols = 4
    grdCredit.ColWidth(0) = 0
    grdCredit.ColWidth(1) = 1000
    grdCredit.ColWidth(2) = 1600
    grdCredit.ColWidth(3) = 1200
    
    flemnu(6).enabled = False
    btnsel(6).enabled = False
    
    fraSum.Visible = True
    fraInfo.Visible = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim txtSQL$, Tmp&
Dim i As Integer
Dim jType As String

    If Me.tagData <= 0 And UBound(debit_id) > 0 Then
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
            txtSQL$ = "DELETE FROM temp_detail WHERE usr_id = '" & FixQuote(gUSRID) & "' AND type = 'G'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, company_code, journal_code, journal_type, currency_code, exchange, description) VALUES ('" & FixQuote(gUSRID) & "', -1, 'G', " & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & Left$(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', '" & Left$(cmbCurr.Text, InStr(cmbCurr.Text, "-") - 1) & "', " & txtItem(4).Text & ", '" & FixQuote(txtItem(1).Text) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            If UBound(debit_id) > 0 Then
                For i = 1 To UBound(debit_id)
                    txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES "
                    txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', " & debit_id(i).leg_number & ", 'G', '" & debit_id(i).debit_credit & "', '" & debit_id(i).account_number & "', '" & debit_id(i).ref_number & "', ' " & FixQuote(debit_id(i).Description) & "', " & debit_id(i).app_local & ", " & debit_id(i).app_us & ", 1)"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next i
            End If
            If UBound(credit_id) > 0 Then
                For i = 1 To UBound(debit_id)
                    txtSQL$ = "INSERT INTO temp_detail (usr_id, leg_number, type, debit_credit, account_number, ref_number, description, app_local, app_us, created_by) VALUES "
                    txtSQL$ = txtSQL$ & "('" & FixQuote(gUSRID) & "', " & credit_id(i).leg_number & ", 'G', '" & credit_id(i).debit_credit & "', '" & credit_id(i).account_number & "', ' " & credit_id(i).ref_number & "', ' " & FixQuote(credit_id(i).Description) & "', " & credit_id(i).app_local & ", " & credit_id(i).app_us & ", 1)"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next i
            End If
            gDB.CommitTrans
        End If
    End If
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdCredit_DblClick()
    If prvModify Then cdtmnu_Click (2)
End Sub
Private Sub grdDebit_DblClick()
    If prvModify Then dbtmnu_Click (2)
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
        Case 0:     'adj journal register
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "Adjustment Register Report"
            frmJourRpt.tagData = "ADJ"
            frmJourRpt.Show vbModal
        Case 2:     'Monthly GL Distribution
            LoadVBForm frmJourRpt
            frmJourRpt.Caption = "G/L Account Distribution"
            frmJourRpt.tagData = "G2"
            frmJourRpt.Show vbModal
        Case 4: 'print current transaction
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
Private Sub loadDetails()
Dim debit_local As Currency
Dim debit_us As Currency
Dim credit_local As Currency
Dim credit_us As Currency
Dim i As Integer

    debit_local = 0
    debit_us = 0
    credit_local = 0
    credit_us = 0
    
    Call CLEARGrid(grdDebit, "Account" & vbTab & "Description" & vbTab & "Amount")
    Call CLEARGrid(grdCredit, "Account" & vbTab & "Description" & vbTab & "Amount")
    
    If UBound(debit_id) > 0 Or UBound(credit_id) > 0 Then
        cmbComp.enabled = False
        cmbCurr.enabled = False
        txtItem(4).enabled = False
        cmbJour.enabled = False
        cmbJType.enabled = False
    Else
        cmbComp.enabled = True
        cmbCurr.enabled = True
        txtItem(4).enabled = True
        cmbJour.enabled = True
        cmbJType.enabled = True
    End If
    
    If UBound(debit_id) > 0 Then
        debit_local = 0
        debit_us = 0
        
        'load grid, the first value is an ID and entered into the grid array
        grdDebit.Rows = UBound(debit_id) + 1
        For i = 1 To UBound(debit_id)
            grdDebit.RowData(i) = debit_id(i).leg_number
            grdDebit.TextMatrix(i, 1) = debit_id(i).account_number
            grdDebit.TextMatrix(i, 2) = debit_id(i).Description
            grdDebit.TextMatrix(i, 3) = Format(debit_id(i).app_us, "###0.00;-###0.00")
            debit_local = debit_local + debit_id(i).app_local
            debit_us = debit_us + debit_id(i).app_us
        Next i
        grdDebit.row = 1
    End If
    
    If UBound(credit_id) > 0 Then
        credit_local = 0
        credit_us = 0
        
        'load grid, the first value is an ID and entered into the grid array
        grdCredit.Rows = UBound(credit_id) + 1
        For i = 1 To UBound(credit_id)
            grdCredit.RowData(i) = credit_id(i).leg_number
            grdCredit.TextMatrix(i, 1) = credit_id(i).account_number
            grdCredit.TextMatrix(i, 2) = credit_id(i).Description
            grdCredit.TextMatrix(i, 3) = Format(credit_id(i).app_us, "###0.00;-###0.00")
            credit_local = credit_local + credit_id(i).app_local
            credit_us = credit_us + credit_id(i).app_us
        Next i
        grdCredit.row = 1
    End If
    
    lblDebit.Caption = Format(debit_local, "###0.00;-###0.00")
    lblDebit.Tag = Format(debit_us, "###0.00;-###0.00")
    lblCredit.Caption = Format(credit_local, "###0.00;-###0.00")
    lblCredit.Tag = Format(credit_us, "###0.00;-###0.00")
    lblBal.Caption = Format(debit_local - credit_local, "###0.00;-###0.00")
    If Val(lblBal.Caption) = 0 Then
        If prvModify Then
            flemnu(6).enabled = True
            btnsel(6).enabled = True
        End If
    Else
        flemnu(6).enabled = False
        btnsel(6).enabled = False
    End If
    
End Sub

