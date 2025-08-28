VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFindTrans 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Transaction"
   ClientHeight    =   6210
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   9705
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   9705
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   4
      Left            =   6480
      TabIndex        =   17
      Top             =   5640
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Show &Trans"
      Height          =   375
      Index           =   2
      Left            =   1920
      TabIndex        =   16
      Top             =   5640
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Criteria"
      Height          =   1695
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   9495
      Begin VB.OptionButton opt 
         Caption         =   "Reservation #"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Value           =   -1  'True
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dt1 
         Height          =   285
         Left            =   4680
         TabIndex        =   9
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   61865987
         CurrentDate     =   37347
      End
      Begin MSComCtl2.DTPicker dt2 
         Height          =   285
         Left            =   6720
         TabIndex        =   10
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   61865987
         CurrentDate     =   36731
      End
      Begin VB.OptionButton opt 
         Caption         =   "$ Amount"
         Height          =   255
         Index           =   4
         Left            =   6960
         TabIndex        =   6
         Top             =   840
         Width           =   1095
      End
      Begin VB.OptionButton opt 
         Caption         =   "Cheque/Invoice #"
         Height          =   255
         Index           =   3
         Left            =   5040
         TabIndex        =   5
         Top             =   840
         Width           =   1815
      End
      Begin VB.ComboBox cmbComp 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   480
         Width           =   3495
      End
      Begin VB.OptionButton opt 
         Caption         =   "Date"
         Height          =   255
         Index           =   5
         Left            =   8280
         TabIndex        =   7
         Top             =   840
         Width           =   855
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "F&ind Transactions"
         Height          =   375
         Index           =   0
         Left            =   7680
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
      Begin VB.TextBox txt 
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1200
         Width           =   2505
      End
      Begin VB.OptionButton opt 
         Caption         =   "Journal"
         Height          =   255
         Index           =   2
         Left            =   4080
         TabIndex        =   4
         Top             =   840
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Name"
         Height          =   255
         Index           =   1
         Left            =   3240
         TabIndex        =   3
         Top             =   840
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Transaction #"
         Height          =   255
         Index           =   0
         Left            =   1800
         TabIndex        =   2
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label lblComp 
         Caption         =   "Compa&ny"
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblDate 
         Caption         =   "T&o:"
         Height          =   255
         Index           =   1
         Left            =   6360
         TabIndex        =   14
         Top             =   1200
         Width           =   255
      End
      Begin VB.Label lblDate 
         Caption         =   "Fro&m:"
         Height          =   255
         Index           =   0
         Left            =   4200
         TabIndex        =   13
         Top             =   1200
         Width           =   375
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   3255
      Left            =   120
      TabIndex        =   15
      Top             =   2280
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   5741
      _Version        =   393216
      Cols            =   6
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Caption         =   "&List of Transactions"
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000009&
      Index           =   1
      X1              =   0
      X2              =   9600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   9600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Find"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Show Trans"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   1
      Begin VB.Menu srtmnu 
         Caption         =   "By &Transaction Number"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Date"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Name"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Journal"
         Index           =   3
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Check/Invoice #"
         Index           =   4
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Amount"
         Index           =   5
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Reservation #"
         Index           =   6
      End
   End
End
Attribute VB_Name = "frmFindTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub flemnu_Click(Index As Integer)

    Dim fx  As Integer
    
    Select Case Index
    Case 0:     'Find transaction
        If Len(Trim$(txt.Text)) = 0 And opt(5).Value = False Then
            MsgBox "Please enter a Search Criteria", vbOKOnly, GetAppTitle
            txt.SetFocus
            Exit Sub
        End If
        
        If opt(2).Value = True Then
            If Len(Trim$(txt.Text)) <= 2 Then
                Call MsgBox("You must enter at least 3 characters.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        End If
        Call LoadTransactions
        
    Case 2:     'Show Trans
        If grd.RowData(grd.row) <= 0 Then Exit Sub
        Select Case Me.Tag
        Case 1:     'receivable
            fx = LoadedFormIndex("frmARTrans")
            Forms(fx).tagData = grd.RowData(grd.row)
        Case 2:     'Payable
            fx = LoadedFormIndex("frmAPTrans")
            Forms(fx).tagData = grd.RowData(grd.row)
        Case 3:     'General
            fx = LoadedFormIndex("frmGenJour")
            Forms(fx).tagData = grd.RowData(grd.row)
        Case 4:     'Disbursements
            fx = LoadedFormIndex("frmDisb")
            Forms(fx).tagData = grd.RowData(grd.row)
        End Select
        Unload Me
    Case 4:     'Cancel
        Select Case Me.Tag
        Case 1:     'receivable
            fx = LoadedFormIndex("frmARTrans")
            Forms(fx).tagData = -1
        Case 2:     'Payable
            fx = LoadedFormIndex("frmAPTrans")
            Forms(fx).tagData = -1
        Case 3:     'General
        
        End Select
        Unload Me
        
    End Select
    
End Sub
Private Sub Form_Activate()
    txt.SetFocus
End Sub

Private Sub Form_Load()
Dim txtSQL$

    grd.Cols = 7
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 1300
    grd.ColWidth(2) = 1000
    grd.ColWidth(3) = 2000
    grd.ColWidth(4) = 1300
    grd.ColWidth(5) = 1500
    grd.ColWidth(6) = 2000
    grd.ColAlignment(3) = flexAlignLeftTop
    grd.ColAlignment(6) = flexAlignRightTop
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    
    dt1.Value = Format(Now, gDateFmt)
    dt2.Value = Format(Now, gDateFmt)
    dt1.enabled = False
    dt2.enabled = False
    
    lblDate(0).enabled = False
    lblDate(1).enabled = False
 
End Sub
Private Sub grd_DblClick()
    flemnu_Click (2)
End Sub
Private Sub opt_Click(Index As Integer)

    If (Index = 0) Or (Index = 6) Then
        dt1.enabled = False
        dt2.enabled = False
        lblDate(0).enabled = False
        lblDate(1).enabled = False
        txt.enabled = True
        txt.SetFocus
    ElseIf Index = 5 Then
        txt.enabled = False
        dt1.enabled = True
        dt2.enabled = True
        lblDate(0).enabled = True
        lblDate(1).enabled = True
    Else
        dt1.enabled = True
        dt2.enabled = True
        lblDate(0).enabled = True
        lblDate(1).enabled = True
        txt.enabled = True
        txt.SetFocus
    End If
    
End Sub
Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
   
    For i = 0 To 5
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True
    'load Add ons with new sort
    Call LoadTransactions
    
End Sub
Private Sub LoadTransactions()
Dim txtSQL$

    'build sql and sort string
    If opt(6).Value = True Then
        txtSQL$ = "SELECT DISTINCT transaction_number, transaction_number AS trans_no, transaction_date, name, journal_code, check_MCO, '$' + CONVERT(varchar(12), app_local) + ' (' + currency_code + ')' AS net FROM transaction_find_view1 WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = '" & lbl.Tag & "'"
    Else
        txtSQL$ = "SELECT DISTINCT transaction_number, transaction_number AS trans_no, transaction_date, name, journal_code, check_MCO, '$' + CONVERT(varchar(12), app_local) + ' (' + currency_code + ')' AS net FROM transaction_find_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = '" & lbl.Tag & "'"
    End If
    If opt(0).Value = True Then
        txtSQL$ = txtSQL & " AND transaction_number = " & Trim$(txt.Text) & ""
    ElseIf opt(1).Value = True Then
        txtSQL$ = txtSQL & " AND name LIKE '" & FixQuote(txt.Text) & "%'"
        txtSQL$ = txtSQL$ & " AND transaction_date >= '" & Format(dt1.Value, gDateFmt) & "' AND transaction_date < '" & Format(DateAdd("d", 1, dt2.Value), gDateFmt) & "'"
    ElseIf opt(2).Value = True Then
        txtSQL$ = txtSQL & " AND journal_code = '" & txt.Text & "'"
        txtSQL$ = txtSQL$ & " AND transaction_date >= '" & Format(dt1.Value, gDateFmt) & "' AND transaction_date < '" & Format(DateAdd("d", 1, dt2.Value), gDateFmt) & "'"
    ElseIf opt(3).Value = True Then
        txtSQL$ = txtSQL & " AND check_mco LIKE '" & FixQuote(txt.Text) & "%'"
        txtSQL$ = txtSQL$ & " AND transaction_date >= '" & Format(dt1.Value, gDateFmt) & "' AND transaction_date < '" & Format(DateAdd("d", 1, dt2.Value), gDateFmt) & "'"
    ElseIf opt(4).Value = True Then
        txtSQL$ = txtSQL & " AND net = CONVERT(money, '" & txt.Text & "')"
        txtSQL$ = txtSQL$ & " AND transaction_date >= '" & Format(dt1.Value, gDateFmt) & "' AND transaction_date < '" & Format(DateAdd("d", 1, dt2.Value), gDateFmt) & "'"
    ElseIf opt(6).Value = True Then
        txtSQL$ = txtSQL & " AND ref_number = '" & Trim$(txt.Text) & "'"
    Else
        txtSQL$ = txtSQL$ & " AND transaction_date >= '" & Format(dt1.Value, gDateFmt) & "' AND transaction_date < '" & Format(DateAdd("d", 1, dt2.Value), gDateFmt) & "'"
    End If
    
    If srtmnu(0).checked Then
        txtSQL$ = txtSQL$ & " order by transaction_number"
    ElseIf srtmnu(1).checked Then
        txtSQL$ = txtSQL$ & " order by transaction_date, transaction_number"
    ElseIf srtmnu(2).checked Then
        txtSQL$ = txtSQL$ & " order by name, transaction_date"
    ElseIf srtmnu(3).checked Then
        txtSQL$ = txtSQL$ & " order by check_mco, transaction_date"
    ElseIf srtmnu(4).checked Then
        txtSQL$ = txtSQL$ & " order by journal_code, transaction_date"
    ElseIf srtmnu(5).checked Then
        txtSQL$ = txtSQL$ & " order by net, transaction_date"
    ElseIf srtmnu(6).checked Then
        txtSQL$ = txtSQL$ & " order by ref_number, transaction_date"
    End If

    Call LoadGrid(grd, txtSQL$, "Transaction #" & vbTab & "Date" & vbTab & "Supplier/Customer" & vbTab & "Journal" & vbTab & "Check/Invoice" & vbTab & "Amount")
    
End Sub
Private Sub txt_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call LoadTransactions
        grd.SetFocus
    End If
    
End Sub
