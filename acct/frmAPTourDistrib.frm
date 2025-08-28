VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAPTourDistrib 
   Caption         =   "Tour Series / Supplier Distribution Payments"
   ClientHeight    =   10620
   ClientLeft      =   60
   ClientTop       =   645
   ClientWidth     =   12810
   LinkTopic       =   "Form1"
   ScaleHeight     =   10620
   ScaleWidth      =   12810
   Begin VB.CommandButton cmd 
      Caption         =   " &Distribute (by Est Cost)"
      Height          =   495
      Index           =   5
      Left            =   9600
      TabIndex        =   41
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CheckBox chkUnSelect 
      Caption         =   "Clear Selections"
      Height          =   255
      Left            =   120
      TabIndex        =   40
      Top             =   8400
      Width           =   1815
   End
   Begin VB.TextBox txtDetail 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   3840
      MultiLine       =   -1  'True
      TabIndex        =   37
      Top             =   2160
      Width           =   3975
   End
   Begin VB.ComboBox cmbContractType 
      Height          =   315
      Left            =   3240
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   9480
      Width           =   2535
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   600
      Left            =   0
      ScaleHeight     =   600
      ScaleWidth      =   12810
      TabIndex        =   33
      Top             =   10020
      Width           =   12810
      Begin VB.CommandButton cmd 
         Caption         =   "&Cancel"
         Height          =   390
         Index           =   3
         Left            =   10080
         TabIndex        =   19
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Apply"
         Height          =   390
         Index           =   0
         Left            =   8160
         TabIndex        =   18
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000005&
         Index           =   5
         X1              =   0
         X2              =   11520
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   7920
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Distribution "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1680
      Left            =   9480
      TabIndex        =   24
      Top             =   120
      Width           =   3135
      Begin VB.TextBox txtBal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2040
         TabIndex        =   13
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmd 
         Caption         =   " &Distribute (by amount)"
         Height          =   495
         Index           =   4
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   1695
      End
      Begin VB.Line Line2 
         X1              =   120
         X2              =   3000
         Y1              =   840
         Y2              =   840
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "$"
         Height          =   255
         Index           =   13
         Left            =   1850
         TabIndex        =   25
         Top             =   360
         Width           =   135
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search Criteria:"
      Height          =   1695
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   9255
      Begin VB.ComboBox cboDate 
         Height          =   315
         Left            =   5400
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2295
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1200
         TabIndex        =   0
         Top             =   240
         Width           =   2295
      End
      Begin VB.CheckBox chkDate 
         Caption         =   "&Inc. Service Date"
         Height          =   255
         Left            =   4440
         TabIndex        =   11
         Top             =   1350
         Width           =   1575
      End
      Begin VB.CheckBox chk 
         Caption         =   "Find Ot&her Supplier"
         Height          =   255
         Left            =   5760
         TabIndex        =   6
         Top             =   975
         Width           =   1815
      End
      Begin VB.OptionButton opt 
         Caption         =   "Pax Per Tour Res"
         Height          =   255
         Index           =   2
         Left            =   7560
         TabIndex        =   8
         Top             =   960
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.OptionButton opt 
         Caption         =   "Per Tour Item"
         Height          =   255
         Index           =   1
         Left            =   7560
         TabIndex        =   7
         Top             =   960
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Find Res"
         Height          =   270
         Index           =   1
         Left            =   8040
         TabIndex        =   12
         Top             =   1350
         Width           =   1095
      End
      Begin VB.ComboBox cboType 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   600
         Width           =   2295
      End
      Begin VB.ComboBox cboSupp 
         Height          =   315
         Left            =   4440
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   600
         Width           =   4695
      End
      Begin VB.CommandButton cmd 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   2
         Left            =   5400
         TabIndex        =   5
         Top             =   960
         Width           =   285
      End
      Begin VB.TextBox txtCust_Supp 
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   960
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   0
         Left            =   1200
         TabIndex        =   9
         Top             =   1320
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   75169793
         CurrentDate     =   36804
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   300
         Index           =   1
         Left            =   3000
         TabIndex        =   10
         Top             =   1320
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Format          =   75169793
         CurrentDate     =   36804
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Prec. &Tour :"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   39
         Top             =   270
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "&Group/Departure Date:"
         Height          =   255
         Index           =   1
         Left            =   3600
         TabIndex        =   38
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   16
         Left            =   2640
         TabIndex        =   35
         Top             =   1350
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "F&rom:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   17
         Left            =   600
         TabIndex        =   34
         Top             =   1350
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Contract &T&ype:"
         Height          =   255
         Index           =   11
         Left            =   110
         TabIndex        =   21
         Top             =   630
         Width           =   1095
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "S&upplier:"
         Height          =   255
         Index           =   2
         Left            =   3600
         TabIndex        =   22
         Top             =   630
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Other Supp:"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   23
         Top             =   975
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   120
      TabIndex        =   16
      Text            =   "cmbAcct"
      Top             =   9480
      Width           =   3015
   End
   Begin VB.TextBox txtGrid 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00404040&
      Height          =   285
      Left            =   2400
      TabIndex        =   30
      Top             =   2160
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdTour 
      Height          =   6375
      Left            =   120
      TabIndex        =   15
      Top             =   1920
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   11245
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   1
   End
   Begin VB.Label Label6 
      Caption         =   "Balance"
      Height          =   195
      Left            =   8760
      TabIndex        =   55
      Top             =   9720
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Amt. Paid"
      Height          =   195
      Left            =   8760
      TabIndex        =   54
      Top             =   9240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Est. Costs"
      Height          =   255
      Left            =   8760
      TabIndex        =   53
      Top             =   9000
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Passengers"
      Height          =   255
      Left            =   8760
      TabIndex        =   52
      Top             =   8760
      Width           =   855
   End
   Begin VB.Label totBalance 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   9840
      TabIndex        =   51
      Top             =   9720
      Width           =   1215
   End
   Begin VB.Label selBalance 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   11160
      TabIndex        =   50
      Top             =   9720
      Width           =   1215
   End
   Begin VB.Line Line4 
      X1              =   12360
      X2              =   9840
      Y1              =   9600
      Y2              =   9600
   End
   Begin VB.Label totAmtPaid 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   9840
      TabIndex        =   49
      Top             =   9240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label selAmtPaid 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   11160
      TabIndex        =   48
      Top             =   9240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label totEstCost 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   9840
      TabIndex        =   47
      Top             =   9000
      Width           =   1215
   End
   Begin VB.Label selEstCost 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   11160
      TabIndex        =   46
      Top             =   9000
      Width           =   1215
   End
   Begin VB.Label totPax 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   9840
      TabIndex        =   45
      Top             =   8760
      Width           =   1215
   End
   Begin VB.Label selPax 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   11160
      TabIndex        =   44
      Top             =   8760
      Width           =   1215
   End
   Begin VB.Line Line3 
      X1              =   12360
      X2              =   9840
      Y1              =   8640
      Y2              =   8640
   End
   Begin VB.Label Label2 
      Caption         =   "Selected"
      Height          =   255
      Left            =   11280
      TabIndex        =   43
      Top             =   8400
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Totals"
      Height          =   255
      Left            =   9840
      TabIndex        =   42
      Top             =   8400
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "Apply To Cost Type :"
      Height          =   255
      Index           =   14
      Left            =   3240
      TabIndex        =   36
      Top             =   9240
      Width           =   1575
   End
   Begin VB.Label lblTot 
      Height          =   255
      Index           =   1
      Left            =   1200
      TabIndex        =   32
      Top             =   8760
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lblTot 
      Height          =   255
      Index           =   0
      Left            =   4080
      TabIndex        =   31
      Top             =   8760
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lbl 
      Caption         =   "Passengers:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   255
      Index           =   12
      Left            =   0
      TabIndex        =   28
      Top             =   8760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "Total # of Reservations:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   255
      Index           =   7
      Left            =   1800
      TabIndex        =   26
      Top             =   8760
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Label lbl 
      Caption         =   " To Account # :"
      Height          =   255
      Index           =   8
      Left            =   720
      TabIndex        =   27
      Top             =   9240
      Width           =   1215
   End
   Begin VB.Label lbl 
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   29
      Top             =   9240
      Width           =   735
   End
End
Attribute VB_Name = "frmAPTourDistrib"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim fx As Integer
Dim m_SortColumn As Integer
Dim m_SortOrder As Integer

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cboType_Click()
    Dim txtSQL$
    If Loading Then Exit Sub
    If cmbTour.ListCount <= 0 Then
        MsgBox "Please Select a Tour First", vbOKOnly, GetAppTitle
        cmbTour.SetFocus
        Exit Sub
    End If
    txtSQL$ = "SELECT DISTINCT package_detail_supplier_view2_te.supplier_id, supplier.name "
    txtSQL$ = txtSQL$ & " FROM dbo.package_detail_supplier_view2_te (nolock) LEFT JOIN "
    txtSQL$ = txtSQL$ & " dbo.supplier (nolock) ON (package_detail_supplier_view2_te.supplier_id = supplier.supplier_id)"
    txtSQL$ = txtSQL$ & " WHERE package_id IN (SELECT DISTINCT package_id "
    txtSQL$ = txtSQL$ & " FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND tour.group_id = " & cboDate.ItemData(cboDate.ListIndex) & ")"
    txtSQL$ = txtSQL$ & " AND package_detail_supplier_view2_te.supplier_id > 0 "
    txtSQL$ = txtSQL$ & " AND package_detail_supplier_view2_te.supplier_type = " & cboType.ItemData(cboType.ListIndex)
    txtSQL$ = txtSQL$ & " ORDER BY supplier.name"
    
    cboSupp.clear
    Call LoadBox(cboSupp, txtSQL, 0)
    
    If chk.Value = vbUnchecked Then
        'Note : Hotel/Guide/Foreign Operator/Car Rental have been grouped into Land
        'Note : Cruise has been renamed to Sea
        txtSQL$ = "SELECT contract_type FROM dbo.cost_revenue_allocation (nolock) WHERE cost_rev_flag = 'C' AND misc_type = 0 AND contract_type = " & cboType.ItemData(cboType.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbContractType, RECSET(0)("contract_type"))
        Else
            Call ChooseItem(cmbContractType, 0)
        End If
    End If
    
End Sub

Private Sub chk_Click()
    Dim txtSQL$
    If chk.Value = vbChecked Then
        cmbTour.enabled = False
        cboDate.enabled = False
        cboType.enabled = False
        cboSupp.enabled = False
        txtCust_Supp.enabled = True
        cmd(2).enabled = True
        chkDate.enabled = False
        chkDate.Value = vbChecked
    Else
        cmbTour.enabled = True
        cboDate.enabled = True
        cboType.enabled = True
        cboSupp.enabled = True
        txtCust_Supp.enabled = False
        txtCust_Supp.Text = ""
        txtCust_Supp.Tag = 0
        cmd(2).enabled = False
        chkDate.enabled = True
    End If
    
    'Note : Hotel/Guide/Foreign Operator/Car Rental have been grouped into Land
    'Note : Cruise has been renamed to Sea
    txtSQL$ = "SELECT contract_type FROM cost_revenue_allocation (nolock) WHERE cost_rev_flag = 'C' AND misc_type = 0 AND contract_type = " & cboType.ItemData(cboType.ListIndex)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbContractType, RECSET(0)("contract_type"))
    Else
        Call ChooseItem(cmbContractType, 0)
    End If
    
End Sub

Private Sub chkUnSelect_Click()
Dim i As Integer

    'Clear all selections
    If chkUnSelect.Value = vbChecked Then
        For i = 1 To grdTour.Rows - 1
            If grdTour.TextMatrix(i, 1) = "x" Then
                grdTour.TextMatrix(i, 1) = ""
            End If
        Next i
        ' Kevin Thomas - 23/11/2011
        Call Tot_Pax_Res
        'lblEstTot.Caption = "0.00"
    End If
End Sub

Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        Call cmbAcct_LostFocus
    End If
    
End Sub

Private Sub cmbAcct_LostFocus()
    Dim txt$, txtSQL$
    If InStr(cmbAcct.Text, "-") > 0 Then
        txt$ = Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)
    Else
        txt$ = cmbAcct.Text
    End If
    If Len(Trim$(txt$)) > 0 Then
        txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM dbo.gl (nolock) WHERE company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & "  AND active=1 AND account_number LIKE '" & FixQuote(txt$) & "%' ORDER BY acc_no"
        Call LoadBox(cmbAcct, txtSQL$, 0)
    End If
End Sub

Private Sub cmbTour_Click()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT group_id, CONVERT(varchar(5),group_id) + ' - ' + group_desc"
    txtSQL$ = txtSQL$ & " FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " ORDER BY group_id"
    Call LoadBox(cboDate, txtSQL, 0)
   
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then   'CR
        Call cmbTour_LostFocus
    End If
    
End Sub


Private Sub cmbTour_LostFocus()
Dim txtSQL$

    If cmbTour.ListIndex < 0 Then
        If Len(Trim$(cmbTour.Text)) > 0 Then
            If IsNumeric(cmbTour.Text) Then
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.Text
            Else
                txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM dbo.tour (nolock) WHERE description LIKE '" & FixQuote(cmbTour.Text) & "%'"
            End If
            Call LoadBox(cmbTour, txtSQL$, 0)
        End If
    End If
    
End Sub

Private Sub cmd_Click(Index As Integer)
Dim iQty As Integer
Dim i As Integer
Dim cSumAdd As Currency
Dim cSum    As Currency
Dim cNewSum As Currency
Dim cNewBal As Currency
Dim cInv As Currency
Dim rowsel As Boolean
Dim tmpChange As Boolean

    Select Case Index
    Case 0: 'apply
        'If Val(txtBal.Text) <= 0 Then
        '    MsgBox "Amount(s) must be distributed against resources.", vbOKOnly, GetAppTitle
        '    txtBal.SetFocus
        '    Exit Sub
        'End If
        If cmbAcct.Text = "" Then
            MsgBox "Please enter account Number", vbOKOnly, GetAppTitle
            cmbAcct.SetFocus
            Exit Sub
        End If

        For i = 1 To grdTour.Rows - 1
            If grdTour.TextMatrix(i, 1) = "x" And Val(grdTour.TextMatrix(i, 7)) = 0 Then
                MsgBox "Selected item(s) must have an Actual Cost greater than zero.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        Next i

        rowsel = False
        For i = 1 To grdTour.Rows - 1
            If grdTour.TextMatrix(i, 1) = "x" And Val(grdTour.TextMatrix(i, 7)) > 0 Then
                rowsel = True
                Exit For
            End If
        Next i
        
        If rowsel = True Then
            For i = 1 To grdTour.Rows - 1
                If grdTour.TextMatrix(i, 1) <> "x" And Val(grdTour.TextMatrix(i, 7)) > 0 Then
                    MsgBox "You have entered a value for Reservation # " & grdTour.TextMatrix(i, 2) & " without selecting the reservation.  Please mark the row with an x before continuing.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            Next i
            gCHANGEITEM = True
        Else
            gCHANGEITEM = False
        End If
        Me.Hide
        
    Case 1: 'fill grid
        If cboSupp.ListCount > 0 Or Len(txtCust_Supp.Text) > 0 Then
            Call Fill_grdTour
        End If
        Call Tot_Pax_Res
        chkUnSelect.Value = vbUnchecked

    Case 2: 'find other suppliers
        tmpChange = gCHANGE
        gCHANGE = False
        txtCust_Supp.Text = ""
        LoadVBForm frmFindRef
        frmFindRef.optRef(0).enabled = False
        frmFindRef.optRef(1).Value = True
        frmFindRef.Show vbModal
        If gCHANGE = True Then
            If Val(frmFindRef.Tag) > 0 Then
                txtCust_Supp.Text = Trim$(frmFindRef.txtItem(0).Text)
                ''txtCust_Supp.Text = frmFindRef.grdList.TextMatrix(frmFindRef.grdList.Row, 2)
                txtCust_Supp.Tag = Val(frmFindRef.Tag)
                trans_ref.cust_sup = "S"
                trans_ref.cust_sup_id = Val(frmFindRef.Tag)
                trans_ref.Name = txtCust_Supp.Text
                trans_ref.address_1 = Trim$(frmFindRef.txtItem(1).Text)
                trans_ref.address_2 = Trim$(frmFindRef.txtItem(2).Text)
                trans_ref.address_3 = Trim$(frmFindRef.txtItem(3).Text)
                trans_ref.address_4 = Trim$(frmFindRef.txtItem(4).Text)
                cboSupp.enabled = False
            End If
            Unload frmFindRef
            Set frmFindRef = Nothing
        End If

        gCHANGE = tmpChange
        
    Case 3: 'cancel
        'Call CLEARGrid(grdTour, "")
        Unload Me
    Case 4: 'equally distribute (Actual Costs)
        If grdTour.Rows < 2 Then
            MsgBox "Please Find Reservations First", vbOKOnly, GetAppTitle
            cmd(1).SetFocus
            Exit Sub
        End If
        If Val(Trim$(txtBal.Text)) <= 0 Then
            MsgBox "Please enter the Invoice Total ", vbOKOnly, GetAppTitle
            txtBal.SetFocus
            Exit Sub
        Else
            Call Equal_Dist(1, CDbl(Trim$(txtBal.Text)))
        End If
    Case 5: 'equally distribute (base on Estimated Costs)
        If grdTour.Rows < 2 Then
            MsgBox "Please Find Reservations First", vbOKOnly, GetAppTitle
            cmd(1).SetFocus
            Exit Sub
        End If
        Call Equal_Dist(2, 0)
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
'Dim iQty, i As Integer
'Dim cSumAdd, cSum, cNewSum, cNewBal, cInv As Currency
'Dim rowsel As Boolean
'
'    Select Case Index
'    Case 0: 'apply
'        rowsel = False
'        For i = 1 To grdTour.Rows - 1
'           If grdTour.TextMatrix(i, 1) = "x" And Val(grdTour.TextMatrix(i, 7)) > 0 Then
'                rowsel = True
'                Exit For
'            End If
'        Next i
'
'        If rowsel = True Then
'            For i = 1 To grdTour.Rows - 1
'                If grdTour.TextMatrix(i, 1) <> "x" And Val(grdTour.TextMatrix(i, 7)) > 0 Then
'                    MsgBox "You have entered a value for Reservation # " & grdTour.TextMatrix(i, 2) & " without selecting the reservation.  Please mark the row with an x before continuing.", vbOKOnly, GetAppTitle
'                    Exit Sub
'                End If
'            Next i
'            gCHANGEITEM = True
'        Else
'            gCHANGEITEM = False
'        End If
'        Me.Hide
'    Case 1: 'fill grid
'        If IsNumeric(txtBal.Text) = True Then
'            iQty = 0
'            cSum = 0
'            cNewSum = 0
'            If grdTour.RowData(1) > 0 Then
'                For i = 1 To grdTour.Rows - 1 'calculate the total quantity
'                    iQty = iQty + CInt(grdTour.TextArray(i * grdTour.Cols + 3))
'                Next i
'                iSumAdd = CCur(txtBal.Text) / iQty  'calculates split amount
'                iQty = 0
'                For i = 1 To grdTour.Rows - 1
'                    iQty = CInt(grdTour.TextArray(i * grdTour.Cols + 3))
'                    cNewSum = iSumAdd * iQty
'                    grdTour.TextArray(i * grdTour.Cols + 5) = Format(cNewSum, "###0.00;-###0.00")
'                Next i
'                lblBal(0).Caption = Format(Trim$(txtBal.Text), "###0.00;-###0.00")
'                lblBal(1).Caption = Format(Trim$(txtBal.Text), "###0.00;-###0.00")
'                lblBal(2).Caption = CCur(Trim$(txtBal.Text)) - CCur(Trim$(txtBal.Text))
'                'Call CalculateTotal
'            End If
'          Else
'            'MsgBox "Please enter the invoice balance before filling a grid", vbOKOnly
'            Exit Sub
'        End If
'
'    Case 2: 'dash
'
'    Case 3: 'cancel
'        Unload Me
'
'    End Select
'
End Sub


Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    Loading = True
    fx = LoadedFormIndex("frmAPTrans")
    
    txtSQL$ = "SELECT DISTINCT contract_type, cost_rev_desc FROM dbo.cost_revenue_allocation (nolock) WHERE cost_rev_flag = 'C' AND misc_type = 0 ORDER BY cost_rev_desc"
    Call LoadBox(cmbContractType, txtSQL, 0)
    
    With grdTour
        .Cols = 24
        .ColWidth(0) = 0        'Trip Id
        .ColWidth(1) = 200      'x
        .ColWidth(2) = 800      'Trip Id
        .ColWidth(3) = 1100     'Date
        .ColWidth(4) = 5950     'Item Description
        .ColWidth(5) = 350      'Quantity/Pax Count
        .ColWidth(6) = 900      'Cost
        .ColWidth(7) = 900      'Total
        .ColWidth(8) = 800      'Curr
        .ColWidth(9) = 0        'Transaction Number (Hidden)
        .ColWidth(10) = 0       'Trip Id (Hidden)
        .ColWidth(11) = 0       'Detail Date (Hidden)
        .ColWidth(12) = 0       'Supplier Type (Hidden)
        .ColWidth(13) = 0       'Package Id (Hidden)
        .ColWidth(14) = 0       'Contract Id (Hidden)
        .ColWidth(15) = 0       'Supplier Id (Hidden)
        .ColWidth(16) = 0       'Guest Config Id (Hidden)
        .ColWidth(17) = 0       'Room Type Id (Hidden)
        .ColWidth(18) = 0       'Code1 (Hidden)
        .ColWidth(19) = 0       'Brand (Hidden)
        .ColWidth(20) = 0       'Package Type (Hidden)
        .ColWidth(21) = 0       'Tour Market (Hidden)
        .ColWidth(22) = 0       'Tour Class (Hidden)
        .ColWidth(23) = 0       'Converted Date Used For Sorting(YYYYMMDD) (Hidden)
    End With

    'cmd(1).Enabled = False
    ' Kevin Thomas - 23/11/2011 - Commented out, no longer used
'    lblBal(0).Caption = Format(0, "###0.00;-###0.00")
'    lblBal(1).Caption = Format(0, "###0.00;-###0.00")
'    lblBal(2).Caption = Format(0, "###0.00;-###0.00")
'    lblEstTot.Caption = Format(0, "###0.00;-###0.00")
    
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM dbo.gl (nolock) WHERE company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & "  AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    
    If gAPCostBM <> "" Then
        Call ChooseText_wDash(cmbAcct, gAPCostAM)
    End If
    
    txtSQL$ = "SELECT id, description FROM dbo.lookup (nolock) WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox(cboType, txtSQL$, 0)
    
    'optApply(1).Value = True
    
    If Forms(fx).txtItem(6).Tag = "C" Then
        lbl(9).Caption = "Debit"
    ElseIf Forms(fx).txtItem(6).Tag = "D" Then
        lbl(9).Caption = "Credit"
    End If
    
    If Val(Forms(fx).txtItem(7)) > 0 Then
        txtBal.Text = Forms(fx).txtItem(7).Text
    End If
    
    txtCust_Supp.enabled = False
    cmd(2).enabled = False
    cmd(0).enabled = True
    
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(1).Value = Format(Now, gDateFmt)
   
    opt(2).Value = True
    txtDetail.Visible = False
    
    'check for month closed
    txtSQL$ = "SELECT month FROM dbo.balance (nolock) WHERE account_number = 'FISCAL' AND "
    txtSQL$ = txtSQL$ & " company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND"
    txtSQL$ = txtSQL$ & " fiscal_year = '" & Year(Forms(fx).DTPick(0).Value) & "' AND month = " & Month(Forms(fx).DTPick(0).Value)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("month") = Month(Forms(fx).DTPick(0).Value) Then
            If gAPCostAM <> "" Then
                Call ChooseText_wDash(cmbAcct, gAPCostAM)
            End If
        Else
            If gAPCostBM <> "" Then
                Call ChooseText_wDash(cmbAcct, gAPCostBM)
            End If
        End If
    Else
        If gAPCostBM <> "" Then
            Call ChooseText_wDash(cmbAcct, gAPCostBM)
        End If
    End If
    Loading = False
    
    Call InitForm(Me)
    
End Sub

Public Sub Fill_grdTour()
Dim txtSQL$
Dim trip As String
Dim x As Integer
Dim i As Integer

    If chk.Value = vbChecked Then
        ' Only include resources for this supplier which fall within the start and end date
        txtSQL = "SELECT DISTINCT fit_trip_supplier_view.trip_id, case fit_trip_supplier_view.transaction_number WHEN 0 Then 'x' Else '' END, fit_trip_supplier_view.trip_id as trip, "
        txtSQL = txtSQL & " ltrim(CONVERT(varchar(11), fit_trip_supplier_view.detail_date, 106)), rtrim(fit_trip_supplier_view.comments), quantity, quantity * Round(((fit_trip_supplier_view.cost * fit_trip_supplier_view.exchange) + (fit_trip_supplier_view.gst_net * fit_trip_supplier_view.exchange)), 4) as cost, '0.00' AS tot, fit_trip_supplier_view.currency_code, fit_trip_supplier_view.transaction_number, fit_trip_supplier_view.trip_id, convert(varchar(20), fit_trip_supplier_view.detail_date, 113), fit_trip_supplier_view.supplier_type, fit_trip_supplier_view.package_id, fit_trip_supplier_view.contract_id, fit_trip_supplier_view.supplier_id, fit_trip_supplier_view.guest_config_id, fit_trip_supplier_view.room_type_id, fit_trip_supplier_view.code1, fit_trip_supplier_view.brand_id, fit_trip_supplier_view.pckg_type, fit_trip_supplier_view.tour_market_id, fit_trip_supplier_view.tour_classification_id, CONVERT(varchar(8), fit_trip_supplier_view.detail_date, 112)"
        txtSQL = txtSQL & " FROM dbo.fit_trip_supplier_view (nolock) INNER JOIN dbo.trip_header (nolock) ON fit_trip_supplier_view.trip_id = trip_header.trip_id "
        txtSQL = txtSQL & " WHERE fit_trip_supplier_view.supplier_id = " & txtCust_Supp.Tag
        'Always Include service date check (to prevent user from selecting ALL records in the system for this supplier
        txtSQL = txtSQL & " AND fit_trip_supplier_view.detail_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND fit_trip_supplier_view.detail_date < '" & Format(DateAdd("d", 1, DTPick(1).Value), gDateFmt) & "'"
        txtSQL = txtSQL & " ORDER BY fit_trip_supplier_view.trip_id, rtrim(fit_trip_supplier_view.comments), fit_trip_supplier_view.currency_code, fit_trip_supplier_view.transaction_number, convert(varchar(20), fit_trip_supplier_view.detail_date, 113), fit_trip_supplier_view.supplier_type , fit_trip_supplier_view.package_id, fit_trip_supplier_view.contract_id, fit_trip_supplier_view.supplier_id, fit_trip_supplier_view.guest_config_id, fit_trip_supplier_view.room_type_id, fit_trip_supplier_view.code1, fit_trip_supplier_view.brand_id, fit_trip_supplier_view.pckg_type, fit_trip_supplier_view.tour_market_id, fit_trip_supplier_view.tour_classification_id "
    Else
        'Instead of having a sub-query within the select statement,
        'We first get a list of the applicable reservation numbers
        trip = "0"
        txtSQL$ = "SELECT DISTINCT fit_trip_detail_supplier.trip_id FROM dbo.fit_trip_detail_supplier (nolock) INNER JOIN dbo.tour (nolock) ON (tour.package_id = fit_trip_detail_supplier.package_id AND tour.tour_date = CONVERT(datetime, CONVERT(varchar(16), fit_trip_detail_supplier.detail_date, 106)))"
        txtSQL = txtSQL & " WHERE fit_trip_detail_supplier.supplier_type = 0 AND fit_trip_detail_supplier.package_id > 0"
        txtSQL = txtSQL & " AND tour.tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND tour.group_id = " & cboDate.ItemData(cboDate.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            x = 1
            Do Until RECSET(0).EOF
                If x = 1 Then
                    trip = RECSET(0)("trip_id")
                Else
                    trip = trip & "," & RECSET(0)("trip_id")
                End If
                x = x + 1
                RECSET(0).MoveNext
            Loop
        End If
    
        ' Only include resources which fall within the tour series start and end date
        txtSQL = "SELECT a.trip_id, case a.transaction_number WHEN 0 Then 'x' Else '' END, a.trip_id as trip, "
        txtSQL = txtSQL & " LTRIM(CONVERT(varchar(11), a.detail_date, 106)), RTRIM(a.comments), sum(quantity), sum(quantity) * Round(((a.cost * a.exchange) + (a.gst_net * a.exchange)), 4) as cost, '0.00' AS tot, a.currency_code, a.transaction_number, a.trip_id, convert(varchar(20), a.detail_date, 113), a.supplier_type, a.package_id, a.contract_id, a.supplier_id, a.guest_config_id, a.room_type_id, a.code1, a.brand_id, a.pckg_type, a.tour_market_id, a.tour_classification_id, CONVERT(varchar(8), a.detail_date, 112)"
        txtSQL = txtSQL & " FROM ((dbo.fit_trip_supplier_view (nolock) a"
        txtSQL = txtSQL & " inner join dbo.tour (nolock) on a.package_id = tour.package_id"
        txtSQL = txtSQL & " and ((convert(datetime, convert(varchar(12),a.detail_Date)) = dateadd(d, joining_day - 1, tour_date)"
        txtSQL = txtSQL & " and convert(datetime, Right(a.detail_date,8),1)  >=  convert(datetime, joining_time,1))"
        txtSQL = txtSQL & " or (convert(datetime, convert(varchar(12),a.detail_Date)) = dateadd(d, leaving_day - 1, tour_date)"
        txtSQL = txtSQL & " and convert(datetime, Right(a.detail_date,8),1)  <=  convert(datetime, leaving_time,1)  )"
        txtSQL = txtSQL & " or (convert(datetime, convert(varchar(12),a.detail_Date)) >dateadd(d, joining_day - 1, tour_date)"
        txtSQL = txtSQL & " and convert(datetime, convert(varchar(12),a.detail_Date)) < dateadd(d, leaving_day - 1, tour_date) )  )"
        txtSQL = txtSQL & " and datediff(day,   tour_date , convert(datetime, convert(varchar(12),a.detail_Date)))"
        txtSQL = txtSQL & " = datediff(day, convert(datetime, convert(varchar(12),"
        txtSQL = txtSQL & " (select min(detail_Date) from dbo.fit_trip_supplier_view (nolock) x where x.trip_id = a.trip_id and x.package_id = a.package_id and contract_id = 0 and supplier_id = 0 and x.trip_id IN (" & trip & ")))),"
        txtSQL = txtSQL & " convert(datetime, convert(varchar(12),a.detail_Date)))))"
        txtSQL = txtSQL & " WHERE a.trip_id IN (" & trip & ") "
        txtSQL = txtSQL & " AND a.supplier_type = " & cboType.ItemData(cboType.ListIndex) & " AND a.supplier_id = " & cboSupp.ItemData(cboSupp.ListIndex)
        txtSQL = txtSQL & " AND tour.tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND tour.group_id = " & cboDate.ItemData(cboDate.ListIndex)
        'Include service date check
        If chkDate.Value = vbChecked Then
            txtSQL = txtSQL & " AND a.detail_date >= '" & Format(DTPick(0).Value, gDateFmt) & "' AND a.detail_date < '" & Format(DateAdd("d", 1, DTPick(1).Value), gDateFmt) & "'"
        End If
        txtSQL = txtSQL & " GROUP BY a.trip_id"
        txtSQL = txtSQL & " ,  LTRIM(CONVERT(varchar(11), a.detail_date,106)), RTRIM(a.comments), quantity"
        txtSQL = txtSQL & " , a.cost, a.exchange, a.gst_net"
        txtSQL = txtSQL & " , a.currency_code, a.transaction_number, a.trip_id, convert(varchar(20), a.detail_date, 113), a.supplier_type"
        txtSQL = txtSQL & " , a.package_id, a.contract_id, a.supplier_id, a.guest_config_id, a.room_type_id, a.code1"
        txtSQL = txtSQL & " , a.brand_id, a.pckg_type, a.tour_market_id, a.tour_classification_id, CONVERT(varchar(8), a.detail_date, 112)"
        txtSQL = txtSQL & " ORDER BY a.trip_id, rtrim(a.comments), a.currency_code, a.transaction_number, convert(varchar(20), a.detail_date, 113), a.supplier_type , a.package_id, a.contract_id, a.supplier_id, a.guest_config_id, a.room_type_id, a.code1, a.brand_id, a.pckg_type, a.tour_market_id, a.tour_classification_id    "
    End If
    Call LoadGrid(grdTour, txtSQL, "x" & vbTab & "Res #" & vbTab & "Date" & vbTab & "Item" & vbTab & "Qty" & vbTab & "Est. Cost" & vbTab & "Actual Cost" & vbTab & "Cost Curr" & vbTab & "Res#" & vbTab & "Detail Date" & vbTab & "Supplier Type" & vbTab & "Pckg#" & vbTab & "Cont#" & vbTab & "Supplier#" & vbTab & "Guest Config" & vbTab & "Room Type" & vbTab & "Code1" & vbTab & "Brand" & vbTab & "PckgType" & vbTab & "TourMarket" & vbTab & "TourClass" & vbTab & "SortDate")
    ' Kevin Thomas - 23/11/2011 - Commented out, no longer used
'    lblEstTot = 0
'    For i = 1 To grdTour.Rows - 1
'        If grdTour.TextMatrix(i, 1) = "x" Then
'            lblEstTot = Val(lblEstTot) + Val(grdTour.TextMatrix(i, 6))
'        End If
'    Next i
'    lblEstTot.Caption = Format(lblEstTot.Caption, "###0.00;-###0.00")
    Call Tot_Pax_Res
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdTour_Click()
Dim txtSQL As String
Dim strMsg As String

    'Prevention of duplicate payables
    If Val(grdTour.TextMatrix(grdTour.row, 9)) > 0 Then
        txtSQL = "select 0 as type, transaction_number, transaction_date, creator_id, check_mco, round(exchange * net, 2) as foreign_amt, currency_code, net " & _
                    " from dbo.transaction_file (nolock) " & _
                    " where transaction_number = " & _
                    " isnull((select top 1 transaction_number from dbo.transaction_detail (nolock) where apply_to = 'T' and ref_number = '" & Val(grdTour.TextMatrix(grdTour.row, 9)) & "'), 0)" & _
                    " UNION ALL " & _
                    " select 1 as type, transaction_number, transaction_date, creator_id, check_mco, round(exchange * net, 2) as foreign_amt, currency_code, net " & _
                    " from dbo.transaction_file (nolock) " & _
                    " where transaction_number = " & Val(grdTour.TextMatrix(grdTour.row, 9)) & _
                    " order by type"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            strMsg = "Resource/Item already paid : " & vbCrLf
            Do Until RECSET(0).EOF
                If RECSET(0)("type") = 0 Then
                    strMsg = strMsg & vbCrLf & vbCrLf & "Disbursement Details : "
                ElseIf RECSET(0)("type") = 1 Then
                    strMsg = strMsg & vbCrLf & vbCrLf & "Payable Details : "
                End If
                strMsg = strMsg & vbCrLf & "Transaction# = " & CStr(RECSET(0)("transaction_number")) & _
                                vbCrLf & "Transaction Date = " & CStr(Format(RECSET(0)("transaction_date"), gDateFmt)) & _
                                vbCrLf & "Creator = " & RECSET(0)("creator_id") & _
                                vbCrLf & "Chq# = " & RECSET(0)("check_mco") & _
                                vbCrLf & "Foreign Currency Amount = " & RECSET(0)("foreign_amt") & " (" & RECSET(0)("currency_code") & ")" & _
                                vbCrLf & "Base Currency Amount = " & CStr(RECSET(0)("net")) & " (AUD)"
                RECSET(0).MoveNext
            Loop
            MsgBox strMsg, vbOKOnly, GetAppTitle
        End If
        Exit Sub
    Else
        If grdTour.col = 1 Then
            If grdTour.TextMatrix(grdTour.row, 1) = "x" Then
               grdTour.TextMatrix(grdTour.row, 1) = ""
               If Val(grdTour.TextMatrix(grdTour.row, 7)) > 0 Then 'iv
                  grdTour.TextMatrix(grdTour.row, 7) = Format(0, "###0.00;-###0.00")
               End If
            Else
               grdTour.TextMatrix(grdTour.row, 1) = "x"
            End If
            Call Res_Total
        End If
        grdTour_EnterCell
        Call Tot_Pax_Res
    End If
End Sub

Private Sub grdTour_EnterCell()

    If Loading Then Exit Sub

    If grdTour.col = 7 And grdTour.row > 0 Then
        txtGrid.Visible = True
        txtGrid.Left = grdTour.CellLeft + grdTour.Left
        txtGrid.height = grdTour.cellheight
        txtGrid.Top = grdTour.CellTop + grdTour.Top
        txtGrid.width = grdTour.cellwidth
        txtGrid.Text = grdTour.TextMatrix(grdTour.row, 7)
        txtGrid.ZOrder 0
        'txtGrid.SetFocus
    Else
        txtGrid.Visible = False
    End If
'
'
'    If grdTour.Col = 3 And grdTour.Row > 0 Then
'        txtGrid.Visible = True
'        txtGrid.Left = grdTour.CellLeft + grdTour.Left
'        txtGrid.Height = grdTour.CellHeight
'        txtGrid.Top = grdTour.CellTop + grdTour.Top
'        txtGrid.Width = grdTour.CellWidth
'        txtGrid.Text = grdTour.TextMatrix(grdTour.Row, 3)
'        txtGrid.SetFocus
'    Else
'        txtGrid.Visible = False
'    End If
End Sub

Private Sub grdTour_KeyDown(KeyCode As Integer, Shift As Integer)

    If grdTour.col = 1 Then
        If KeyCode = vbKeyReturn Then
            If grdTour.TextMatrix(grdTour.row, 1) = "x" Then
                    grdTour.TextMatrix(grdTour.row, 1) = ""
               If Val(grdTour.TextMatrix(grdTour.row, 7)) > 0 Then 'iv
                    grdTour.TextMatrix(grdTour.row, 7) = Format(0, "###0.00;-###0.00")
               End If
            Else
               grdTour.TextMatrix(grdTour.row, 1) = "x"
            End If
        End If
    End If
    'Call Tot_Pax_Res
    'Call Res_Total
    
End Sub

Private Sub grdTour_LeaveCell()

    If Loading Then Exit Sub
    
    If grdTour.col = 7 And grdTour.row > 0 Then
        grdTour.TextMatrix(grdTour.row, grdTour.col) = Format(grdTour.TextMatrix(grdTour.row, grdTour.col), "0.00")
        txtGrid.Visible = False
        Call Equal_Dist(3, 0)
        'txtGrid.Text = "0"
        'Call CalculateTotal
        'Call Res_Total 'iv
    End If
        
End Sub
Private Sub grdTour_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    txtDetail.Visible = False
End Sub
Private Sub grdTour_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim txtSQL$
    If Button = vbRightButton Then
        If Trim$(grdTour.TextMatrix(grdTour.row, 3)) <> "" Then
            txtSQL$ = "SELECT first_name + ' ' + last_name as name FROM dbo.pax_list (nolock) WHERE trip_id = " & Val(grdTour.TextMatrix(grdTour.row, 2)) & " ORDER BY pax_id"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtDetail.height = 200
                txtDetail.Text = "PASSENGER LIST (Res#" & CStr(grdTour.TextMatrix(grdTour.row, 2)) & ") :"
                Do Until RECSET(0).EOF
                    txtDetail.Text = txtDetail.Text & vbCrLf & Trim$(RECSET(0)("name"))
                    txtDetail.height = txtDetail.height + 200
                    RECSET(0).MoveNext
                Loop
                txtDetail.Visible = True
                txtDetail.width = 4000
                txtDetail.Left = x + grdTour.Left
                If grdTour.Top + y + txtDetail.height > grdTour.Top + grdTour.height Then
                    txtDetail.Top = grdTour.Top + y - txtDetail.height + 100
                Else
                    txtDetail.Top = grdTour.Top + y
                End If
                txtDetail.Visible = True
            End If
        End If
    Else
       ' If this is not row 0, do nothing.
        If grdTour.MouseRow <> 0 Then Exit Sub
    
        ' Sort by the clicked column.
        SortByColumn grdTour.MouseCol
    End If
    
End Sub

Private Sub opt_Click(Index As Integer)

'    If Index = 2 Then
'        txtCust_Supp.Enabled = True
'        cmd(2).Enabled = True
'        cboType.Enabled = False
'    Else
'        txtCust_Supp.Enabled = False
'        cmd(2).Enabled = False
'        txtCust_Supp.Text = ""
'        cboType.Enabled = True
'    End If
    
    
End Sub


Private Sub txtBal_Change()
    If IsNumeric(txtBal.Text) Then
        'lblBal(1).Caption = Format(txtBal.Text, "###0.00;-###0.00")
        Call CalculateTotal
        If grdTour.RowData(1) > 0 Then
            'cmd(1).Enabled = True
        End If
    End If
    
End Sub
Private Sub txtGrid_Change()

    grdTour.TextMatrix(grdTour.row, grdTour.col) = txtGrid.Text
    gCHANGE = True
    
End Sub

Private Sub txtGrid_GotFocus()

    'select text on focus
    txtGrid.SelStart = 0
    txtGrid.SelLength = Len(txtGrid)
    
End Sub

Private Sub txtGrid_KeyDown(KeyCode As Integer, Shift As Integer)

'    If KeyCode = vbKeyDown Then
'        If grdTour.row < grdTour.Rows - 1 Then
'            grdTour.row = grdTour.row + 1
'        End If
'    ElseIf KeyCode = vbKeyUp Then
'        If grdTour.row > grdTour.FixedRows Then
'            grdTour.row = grdTour.row - 1
'        End If
'    ElseIf KeyCode = vbKeyLeft And txtGrid.SelStart = 0 Then
'        grdTour.col = grdTour.col - 1
'        Call grdTour_EnterCell
'    End If
    
End Sub

Private Sub txtGrid_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        grdTour_LeaveCell
    End If
    
End Sub


Public Sub CalculateTotal()
Dim ctot    As Currency
Dim cQty    As Currency
Dim cInv    As Currency
Dim cAm     As Currency
Dim i As Integer

    'calculates balance of reservation_total and invoice total only
    'if user changes data in the grdTour manually

' Kevin Thomas - 23/11/2011 - Commented out, no longer used
'    If grdTour.col = 6 Then
'        cAm = 0
'        ctot = 0
'        If grdTour.RowData(1) > 0 Then
'            For i = 1 To grdTour.Rows - 1
'                If IsNumeric(grdTour.TextArray(i * grdTour.Cols + 5)) Then
'                    cAm = grdTour.TextArray(i * grdTour.Cols + 5)
'                    ctot = ctot + cAm
'                End If
'            Next i
'        End If
'        lblBal(0).Caption = Format(ctot, "###0.00;-###0.00")
'        If IsNumeric(txtBal.Text) Then
'            cInv = CCur(txtBal.Text)
'        Else
'            cInv = 0
'        End If
'        lblBal(1).Caption = Format(cInv, "###0.00;-###0.00")
'        lblBal(2).Caption = Format(ctot - cInv, "###0.00;-###0.00")
'    End If

    If grdTour.col = 6 Then
        cAm = 0
        ctot = 0
        If grdTour.RowData(1) > 0 Then
            For i = 1 To grdTour.Rows - 1
                If IsNumeric(grdTour.TextArray(i * grdTour.Cols + 5)) Then
                    cAm = grdTour.TextArray(i * grdTour.Cols + 5)
                    ctot = ctot + cAm
                End If
            Next i
        End If
        If IsNumeric(txtBal.Text) Then
            cInv = CCur(txtBal.Text)
        Else
            cInv = 0
        End If
    End If
End Sub

Public Sub Equal_Dist(mode As Integer, tot As Double)
Dim i As Integer
Dim iTotQt As Integer
Dim dShare As Double
Dim dTot As Double
Dim diff As Double
    
    iTotQt = 0
    dTot = 0
    For i = 1 To grdTour.Rows - 1   'find the total quantity
        If grdTour.TextMatrix(i, 1) = "x" Then
            iTotQt = iTotQt + 1
        End If
    Next i

    If iTotQt <= 0 Then Exit Sub
    
    dShare = tot / iTotQt 'find the amount for each row
   
    For i = 1 To grdTour.Rows - 1
        If grdTour.TextMatrix(i, 1) = "x" Then
            If mode = 1 Then
                'Actual Cost Column
                grdTour.TextMatrix(i, 7) = Format(dShare, "###0.00;-###0.00")
            ElseIf mode = 2 Then
                'Copy the Estimated Cost Column into the Actual Cost Column
                grdTour.TextMatrix(i, 7) = Format(grdTour.TextMatrix(i, 6), "###0.00;-###0.00")
            End If
            dTot = dTot + Val(grdTour.TextMatrix(i, 7))
        End If
    Next i
    
    'If the total actual cost <> total estimated cost (after distribution) then
    'adjust amount for the first item selected
'    If Val(dTot) <> Val(lblEstTot.Caption) Then
'        'Get difference between actual and estimated
'        diff = Val(dTot) - Val(lblEstTot.Caption)
'        'Adjust amount of first item in list
'        For i = 1 To grdTour.Rows - 1
'            If grdTour.TextMatrix(i, 1) = "x" Then
'                grdTour.TextMatrix(i, 7) = Format(Val(grdTour.TextMatrix(i, 7)) - Val(diff), "###0.00;-###0.00")
'                Exit For
'            End If
'        Next i
'
'        'Recalculate totals again
'        dTot = 0
'        For i = 1 To grdTour.Rows - 1
'            If grdTour.TextMatrix(i, 1) = "x" Then
'                dTot = dTot + Val(grdTour.TextMatrix(i, 7))
'            End If
'        Next i
'    End If
    
' Kevin Thomas - 23/11/2011 - Commented out, no longer used
'    lblBal(0).Caption = Format(dTot, "###0.00;-###0.00")
'    If mode = 2 Then
'        lblBal(1).Caption = lblBal(0).Caption
'    End If
'    lblBal(2).Caption = Format(Val(lblBal(0).Caption) - Val(lblBal(1).Caption), "###0.00;-###0.00")
    
'    If Val(lblBal(2).Caption) = 0 Then
        cmd(0).enabled = True
'    End If

    Call Tot_Pax_Res
    
End Sub

Public Sub Tot_Pax_Res()
'this procedure culculates total number of checked reservations and
'total number of pax in the grid to display in lbltot(0) and lbltot(1)

' Kevin Thomas - 23/11/2011 - Ralph asked me to change the format of the totals displayed on the
' bottom right hand side of the screen, the code commented out below was the original code

'Dim ires As Integer
'Dim iPax As Integer
'Dim i As Integer
'ires = 0
'iPax = 0
'For i = 1 To grdTour.Rows - 1
'    If grdTour.TextMatrix(i, 1) = "x" Then
'        ires = ires + 1
'        iPax = iPax + Val(grdTour.TextMatrix(i, 5))
'        lblTot(0).Caption = ires
'        lblTot(1).Caption = iPax
'    End If
'Next i

Dim vTotPax As Integer
Dim vSelPax As Integer
Dim vTotEstCost As Double
Dim vSelEstCost As Double
Dim vTotAmtPaid As Double
Dim vSelAmtPaid As Double
Dim vTotBalance As Double
Dim vSelBalance As Double
Dim i As Integer

vTotPax = 0
vSelPax = 0
vTotEstCost = 0
vSelEstCost = 0
vTotAmtPaid = 0
vSelAmtPaid = 0
vTotBalance = 0
vSelBalance = 0

For i = 1 To grdTour.Rows - 1
    vTotPax = vTotPax + Val(grdTour.TextMatrix(i, 5))
    vTotEstCost = vTotEstCost + Val(grdTour.TextMatrix(i, 6))
    vTotAmtPaid = vTotAmtPaid + Val(grdTour.TextMatrix(i, 7))
    vTotBalance = vTotBalance + Val(grdTour.TextMatrix(i, 6))
    
    If grdTour.TextMatrix(i, 1) = "x" Then
        vSelPax = vSelPax + Val(grdTour.TextMatrix(i, 5))
        vSelEstCost = vSelEstCost + Val(grdTour.TextMatrix(i, 6))
        vSelAmtPaid = vSelAmtPaid + Val(grdTour.TextMatrix(i, 7))
        vSelBalance = vSelBalance + Val(grdTour.TextMatrix(i, 6))
    End If
Next i
        
totPax.Caption = Format(vTotPax, "###0;-###0")
selPax.Caption = Format(vSelPax, "###0;-###0")
totEstCost.Caption = Format(vTotEstCost, "###0.00;-###0.00")
selEstCost.Caption = Format(vSelEstCost, "###0.00;-###0.00")
totAmtPaid.Caption = Format(vTotAmtPaid, "###0.00;-###0.00")
selAmtPaid.Caption = Format(vSelAmtPaid, "###0.00;-###0.00")
totBalance.Caption = Format(vTotBalance, "###0.00;-###0.00")
selBalance.Caption = Format(vSelBalance, "###0.00;-###0.00")

End Sub

Public Sub Res_Total()
'this procedure calculates total amount distributed to display in
'lblbal(0)

' Kevin Thomas - 23/11/2011 - Commented out, no longer used
'Dim dRes As Double
'Dim i As Integer
'    dRes = 0
'    lblEstTot = 0
'    lblBal(0).Caption = "0.00"
'    For i = 1 To grdTour.Rows - 1
'        If grdTour.TextMatrix(i, 1) = "x" Then
'            dRes = dRes + Val(grdTour.TextMatrix(i, 7))
'            lblBal(0).Caption = Format(dRes, "###0.00;-###0.00")
'            lblBal(2).Caption = Format(Val(dRes) - Val(lblBal(1).Caption), "###0.00;-###0.00")
'            If Val(lblBal(2).Caption) <> 0 Then
'                cmd(0).enabled = False
'            Else
'                cmd(0).enabled = True
'            End If
'            lblEstTot = Val(lblEstTot) + Val(grdTour.TextMatrix(i, 6))
'        End If
'    Next i
'    lblEstTot.Caption = Format(lblEstTot.Caption, "###0.00;-###0.00")

    Call Tot_Pax_Res
End Sub

Private Sub SortByColumn(ByVal sort_column As Integer)

    'Reset the sort column to the SortedDate column (YYYYMMDD)
    If sort_column = 3 Then
        sort_column = 23
    End If
    
    ' Hide the FlexGrid.
    grdTour.Visible = False
    grdTour.Refresh

    ' Sort using the clicked column.
    grdTour.col = sort_column
    grdTour.ColSel = sort_column
    grdTour.row = 0
    grdTour.rowsel = 0

    ' If this is a new sort column, sort ascending.
    ' Otherwise switch which sort order we use.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
        m_SortOrder = flexSortGenericAscending
    End If
    grdTour.sort = m_SortOrder

    ' Restore the previous sort column's name.
'    If m_SortColumn >= 0 Then
'        grdTour.TextMatrix(0, m_SortColumn) = _
'            mId$(grdTour.TextMatrix(0, m_SortColumn), 3)
'    End If
'
'    ' Display the new sort column's name.
    m_SortColumn = sort_column
'    If m_SortOrder = flexSortGenericAscending Then
'        grdTour.TextMatrix(0, m_SortColumn) = grdTour.TextMatrix(0, m_SortColumn)
'    Else
'        grdTour.TextMatrix(0, m_SortColumn) = grdTour.TextMatrix(0, m_SortColumn)
'    End If

    ' Display the FlexGrid.
    grdTour.Visible = True
End Sub


Private Sub txtGrid_LostFocus()
'    'Place the selected item into the Cell
'    grdTour.TextMatrix(currRow, currCol) = txtGrid.Text
    txtGrid.Visible = False
'    txtGrid.Text = ""
'    txtGrid.ZOrder (1)
End Sub
