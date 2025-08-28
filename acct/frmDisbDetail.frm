VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmDisbDetail 
   Caption         =   "Payment"
   ClientHeight    =   6915
   ClientLeft      =   1350
   ClientTop       =   2475
   ClientWidth     =   9360
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6915
   ScaleWidth      =   9360
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   9360
      TabIndex        =   37
      Top             =   6420
      Width           =   9360
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   8160
         TabIndex        =   35
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&OK"
         Height          =   375
         Index           =   0
         Left            =   6840
         TabIndex        =   34
         Top             =   120
         Width           =   975
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   0
         X1              =   0
         X2              =   9120
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H8000000E&
         Index           =   1
         X1              =   0
         X2              =   8400
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   4320
      MaxLength       =   30
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6120
      Width           =   1305
   End
   Begin VB.TextBox txtInfo 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H000000FF&
      Height          =   855
      Left            =   6600
      MultiLine       =   -1  'True
      TabIndex        =   36
      Top             =   5400
      Width           =   2415
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   1935
      Left            =   120
      TabIndex        =   25
      Top             =   3360
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   3413
      _Version        =   393216
   End
   Begin VB.Frame fraApply 
      Caption         =   "Apply To:"
      Height          =   1335
      Left            =   120
      TabIndex        =   19
      Top             =   0
      Width           =   2415
      Begin VB.OptionButton optApply 
         Caption         =   "Reservation"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   0
         Tag             =   "B"
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optApply 
         Caption         =   "Open Item"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Tag             =   "T"
         Top             =   600
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optApply 
         Caption         =   "Misc"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   2
         Tag             =   "M"
         Top             =   960
         Width           =   735
      End
   End
   Begin VB.Frame fraCost 
      Caption         =   "Cost Detail"
      Height          =   1695
      Left            =   120
      TabIndex        =   21
      Top             =   1560
      Width           =   9015
      Begin VB.ComboBox cmbBrand 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   600
         Width           =   3135
      End
      Begin VB.ComboBox cmbPckgType 
         Enabled         =   0   'False
         Height          =   315
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   600
         Width           =   3255
      End
      Begin VB.ComboBox cmbTourMarket 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   960
         Width           =   3135
      End
      Begin VB.ComboBox cmbTourClass 
         Enabled         =   0   'False
         Height          =   315
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   960
         Width           =   3255
      End
      Begin VB.ComboBox cmbContractType 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   240
         Width           =   3135
      End
      Begin VB.TextBox txtTour 
         Height          =   285
         Index           =   1
         Left            =   3480
         TabIndex        =   14
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox txtTour 
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   13
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Brand:"
         Height          =   195
         Index           =   9
         Left            =   720
         TabIndex        =   44
         Top             =   600
         Width           =   465
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Product Type:"
         Height          =   195
         Index           =   10
         Left            =   4560
         TabIndex        =   43
         Top             =   720
         Width           =   1005
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tour Market:"
         Height          =   195
         Index           =   11
         Left            =   360
         TabIndex        =   42
         Top             =   960
         Width           =   915
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tour Class:"
         Height          =   195
         Index           =   12
         Left            =   4560
         TabIndex        =   41
         Top             =   960
         Width           =   795
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Cost Type:"
         Height          =   195
         Index           =   13
         Left            =   405
         TabIndex        =   40
         Top             =   240
         Width           =   765
      End
      Begin VB.Label lbl 
         Caption         =   "Tour Group:"
         Height          =   255
         Index           =   6
         Left            =   2520
         TabIndex        =   23
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "Tour #:"
         Height          =   255
         Index           =   7
         Left            =   720
         TabIndex        =   22
         Top             =   1320
         Width           =   615
      End
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   1035
      MaxLength       =   50
      TabIndex        =   31
      Top             =   6120
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   7920
      MaxLength       =   50
      TabIndex        =   6
      Top             =   720
      Width           =   1185
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   1
      Left            =   8040
      MaxLength       =   50
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   0
      Width           =   1185
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   8160
      MaxLength       =   50
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   360
      Width           =   945
   End
   Begin VB.ComboBox cmbDesc 
      Height          =   315
      Left            =   1035
      TabIndex        =   29
      Tag             =   "description"
      Text            =   "cmbDesc"
      Top             =   5760
      Width           =   4575
   End
   Begin VB.CommandButton cmdAudit 
      Caption         =   "Auto &Fill"
      Height          =   255
      Left            =   8160
      TabIndex        =   7
      Top             =   1080
      Width           =   975
   End
   Begin VB.Frame fraBooking 
      Caption         =   "Effect on Res"
      Height          =   1335
      Left            =   3000
      TabIndex        =   20
      Top             =   0
      Width           =   2535
      Begin VB.OptionButton optBooking 
         Caption         =   "Refund"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   5
         Tag             =   "R"
         Top             =   960
         Width           =   855
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Cost"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Tag             =   "P"
         Top             =   240
         Value           =   -1  'True
         Width           =   735
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Notation"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Tag             =   "N"
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1035
      TabIndex        =   27
      Tag             =   "account_number"
      Text            =   "cmbAcct"
      Top             =   5400
      Width           =   4575
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   9120
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Line Line2 
      Index           =   0
      X1              =   0
      X2              =   7320
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   39
      Top             =   6120
      Width           =   375
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   38
      Top             =   6120
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Amount:"
      Height          =   255
      Index           =   8
      Left            =   3600
      TabIndex        =   32
      Top             =   6120
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Payment Number:"
      Height          =   255
      Index           =   0
      Left            =   6600
      TabIndex        =   15
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   26
      Top             =   5400
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Transaction:"
      Height          =   255
      Index           =   1
      Left            =   6960
      TabIndex        =   17
      Top             =   0
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Description:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   28
      Top             =   5760
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "A&mount:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   30
      Top             =   6120
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Trans #:"
      Height          =   255
      Index           =   2
      Left            =   7200
      TabIndex        =   24
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "frmDisbDetail"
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
Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    
    i = cmbAcct.Text
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl WHERE account_number LIKE '" & FixQuote(i) & "%' AND active=1 AND company_code=" & frmDisb.cmbComp.ItemData(frmDisb.cmbComp.ListIndex) & " ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    
End Sub

Private Sub LoadAcct()
Dim txtSQL$

    txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl where company_code  = " & frmDisb.cmbComp.ItemData(frmDisb.cmbComp.ListIndex) & "  AND active = 1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    If Len(gDSBOpen) > 0 And gMODIFYITEM = False Then
        Call ChooseText_wDash(cmbAcct, gDSBOpen)
    End If
    lblCur(0).Caption = lblCur(0).Tag
    lblCur(1).Caption = lblCur(1).Tag
End Sub
    
Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0:     'save
        If Validate_Data = True Then
            If optApply(0).Value = True Or optApply(1).Value = True Then
                If optApply(0).Value = True Then
                    If optBooking(0).Value = True Then
                        If trans_ref.cust_sup_id <= 0 And Val(txtItem(0).Text) = 1 And Val(grd.TextMatrix(grd.row, 5)) > 0 Then   'Split 1
'KC MOD90                            txtSQL$ = "SELECT supplier_id, bil_name, bil_address_1, bil_address_2, bil_address_3 FROM supplier WHERE supplier_id = " & grd.TextMatrix(grd.Row, 4)
                            txtSQL$ = "SELECT supplier_id, name, bil_address_1, bil_address_2, bil_address_3, bil_city + ', ' + loc_state + ' ' + bil_zip as bil_address_4 FROM supplier_view WHERE supplier_id = " & grd.TextMatrix(grd.row, 5)  'KC MOD90
                            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                                trans_ref.cust_sup = "S"
                                trans_ref.cust_sup_id = RECSET(0).fields(0).Value
                                trans_ref.Name = Format(RECSET(0).fields(1).Value)
                                frmAPTrans.txtRef.Text = trans_ref.Name
                                trans_ref.address_1 = Format(RECSET(0).fields(2).Value)
                                trans_ref.address_2 = Format(RECSET(0).fields(3).Value)
                                trans_ref.address_3 = Format(RECSET(0).fields(4).Value)
                                trans_ref.address_4 = Format(RECSET(0).fields(5).Value) 'KC MOD90
                            End If
                        End If
                    Else
                        fraCost.Tag = ""
                    End If
                ElseIf optApply(1).Value = True Then
                    '////////////////////////////////////////////////////////
                    'here a check whether app_us or app_local match the payable transaction
                    txtSQL$ = "SELECT app_us, app_local FROM transaction_detail"
                    txtSQL$ = txtSQL$ & " WHERE transaction_number = " & Val(Trim$(txtItem(2).Text)) & " AND leg_number = 0"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        If RECSET(0)("app_local") < Val(Trim$(txtItem(4).Text)) Then
                            If MsgBox("Amount of disbursement you entered for the foreign " & lblCur(0).Caption & " amount does not match the amount of payable transaction. Are you sure this is a right amount?", vbYesNo, GetAppTitle) = vbNo Then
                                Exit Sub
                            End If
                        End If
                        If RECSET(0)("app_us") < Val(Trim$(txtItem(5).Text)) Then
                            If MsgBox("Amount of disbursement you entered for the " & lblCur(0).Caption & " amount does not match the amount of payable transaction. Are you sure this is a right amount?", vbYesNo, GetAppTitle) = vbNo Then
                                Exit Sub
                            End If
                        End If
                    End If
                    '////////////////////////////////////////////////////////
                    If trans_ref.cust_sup_id <= 0 And Val(txtItem(0).Text) = 1 And Val(txtItem(2).Text) > 0 Then    'Split 1
                        txtSQL$ = "SELECT supplier_customer, supplier, customer, name, address_1, address_2, address_3, address_4 FROM transaction_file WHERE transaction_number = " & frmDisbDetail!txtItem(2).Text
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            trans_ref.cust_sup = RECSET(0)("supplier_customer")
                            If RECSET(0)("supplier_customer") = "C" Then
                               trans_ref.cust_sup_id = RECSET(0)("customer")
                            Else
                                trans_ref.cust_sup_id = RECSET(0)("supplier")
                            End If
                            trans_ref.Name = Trim$(Format(RECSET(0)("name")))
                            frmDisb.txtRef.Text = trans_ref.Name
                            trans_ref.address_1 = Trim$(Format(RECSET(0)("address_1")))
                            trans_ref.address_2 = Trim$(Format(RECSET(0)("address_2")))
                            trans_ref.address_3 = Trim$(Format(RECSET(0)("address_3")))
                            trans_ref.address_4 = Trim$(Format(RECSET(0)("address_4")))
                        End If
                    End If
                End If
            End If
            If cmbAcct.ListIndex = -1 Then
                Call MsgBox("You must enter an account number before recording.", vbExclamation, GetAppTitle)
                cmbAcct.SetFocus
                Exit Sub
            End If
            If Val(txtItem(0).Text) = 1 And Val(frmDisb.txtItem(2).Text) = 0 Then
                frmDisb.txtItem(7).Text = Val(txtItem(4).Text)
                frmDisb.txtItem(2).Text = Val(txtItem(5).Text)
            End If
        End If
        
        gCHANGEITEM = True
        Me.Hide
        
    Case 1:     'cancel
        gCHANGEITEM = False
        Unload Me
        
    End Select
    
End Sub

Private Sub cmbAcct_Click()
    
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        cmbAcct_LostFocus
    End If
    
End Sub

Private Sub cmbAcct_LostFocus()
    
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        SelectAcct
        cmbAcct.SetFocus
        SendKeys "{DOWN}"
    End If
    
End Sub

Private Sub cmbDesc_Change()

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub cmdAudit_Click()
Dim txtSQL$

    If Validate_Data = True Then
        If optApply(0).Value = True Then    'Reservation - check if the trip_id belongs to selected Company
            If optBooking(0).Value = True Then  'Cost
                txtSQL = "SELECT supplier_type, comments, quantity, cost, currency_code, supplier_id, brand_id, pckg_type, tour_market_id, tour_classification_id FROM fit_trip_supplier_view WHERE trip_id = " & Trim$(txtItem(2).Text)
                Call LoadGrid(grd, txtSQL$, "Reservation Items" & vbTab & "Qty" & vbTab & "Est Cost" & vbTab & "Currency" & vbTab & "supplier#" & vbTab & "brand" & vbTab & "pckgtype" & vbTab & "tour_market" & vbTab & "tour_class")
                If Trim$(txtItem(0).Text) = 1 Then     'If Leg = 1
                     If trans_ref.cust_sup_id <= 0 Then
                        txtSQL$ = "SELECT customer_id, name, address_1, address_2, address_3, city + ', ' + state + ' ' + zip AS address_4 FROM trip_header_view1 WHERE trip_id = " & Trim$(txtItem(2).Text)
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            trans_ref.cust_sup = "C"
                            trans_ref.cust_sup_id = RECSET(0)("customer_id")
                            trans_ref.Name = Trim$(Format(RECSET(0)("name")))
                            frmDisb.txtRef.Text = Trim$(Format(RECSET(0)("name")))
                            trans_ref.address_1 = Trim$(Format(RECSET(0)("address_1")))
                            trans_ref.address_2 = Trim$(Format(RECSET(0)("address_2")))
                            trans_ref.address_3 = Trim$(Format(RECSET(0)("address_3")))
                            trans_ref.address_4 = Trim$(Format(RECSET(0)("address_4")))
                        End If
                    End If
                 End If
                
            ElseIf optBooking(2).Value = True Then  'Refund
                cmbDesc.clear
                cmbDesc.AddItem "Refund"
                cmbDesc.ListIndex = 0
                If Trim$(txtItem(0).Text) = 1 Then     'If Leg = 1
                     If trans_ref.cust_sup_id <= 0 Then
                        txtSQL$ = "SELECT customer_id, name, address_1, address_2, address_3, city + ', ' + state + ' ' + zip AS address_4 FROM trip_header_view1 WHERE trip_id = " & frmDisbDetail!txtItem(2).Text
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            trans_ref.cust_sup = "C"
                            trans_ref.cust_sup_id = RECSET(0)("customer_id")
                            trans_ref.Name = Trim$(Format(RECSET(0)("name")))
                            frmDisb.txtRef.Text = Trim$(Format(RECSET(0)("name")))
                            trans_ref.address_1 = Trim$(Format(RECSET(0)("address_1")))
                            trans_ref.address_2 = Trim$(Format(RECSET(0)("address_2")))
                            trans_ref.address_3 = Trim$(Format(RECSET(0)("address_3")))
                            trans_ref.address_4 = Trim$(Format(RECSET(0)("address_4")))
                        End If
                    End If
                 End If
            End If
            
            If optApply(0).Value = True Then
                If Val(Trim$(txtItem(2).Text)) > 0 Then
                    txtSQL$ = "SELECT trip_id, group_name, status From trip_header_view1 Where trip_id = " & Trim$(txtItem(2).Text) & " AND company_code = " & frmDisb.cmbComp.ItemData(frmDisb.cmbComp.ListIndex)
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        txtInfo.Text = "Res #: " & RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & "   " & "Status: " & RECSET(0)("status") & " "
                    End If
                End If
            End If
        ElseIf optApply(1).Value = True Then    'Open Item
            If Val(txtItem(0).Text) = 1 Then     'If Leg = 1
                txtSQL$ = "SELECT supplier_customer, supplier, customer, name, address_1, address_2, address_3, address_4, currency_code, exchange FROM transaction_file WHERE transaction_number = " & Val(frmDisbDetail.txtItem(2).Text)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0)("currency_code") <> Trim$(Left$(frmDisb.cmbCurr.Text, InStr(frmDisb.cmbCurr.Text, "-") - 1)) Then
                        Call ChooseText_wDash(frmDisb.cmbCurr, RECSET(0)("currency_code"))
                        lblCur(1).Caption = RECSET(0)("currency_code")
                        lbl(3).Tag = RECSET(0)("exchange")
                        frmDisb.txtItem(4).Text = Format(RECSET(0)("exchange"), "#0.00000000")
                    ElseIf RECSET(0)("exchange") <> Val(frmDisb.txtItem(4).Text) Then
                        lbl(3).Tag = RECSET(0)("exchange")
                        frmDisb.txtItem(4).Text = Format(RECSET(0)("exchange"), "#0.00000000")
                    End If
                    
                    If trans_ref.cust_sup_id <= 0 Then
                        trans_ref.cust_sup = RECSET(0)("supplier_customer")
                        If RECSET(0)("supplier_customer") = "C" Then
                           trans_ref.cust_sup_id = RECSET(0)("customer")
                        Else
                            trans_ref.cust_sup_id = RECSET(0)("supplier")
                        End If
                        trans_ref.Name = Trim$(Format(RECSET(0)("name")))
                        frmDisb.txtRef.Text = Trim$(Format(RECSET(0)("name")))
                        trans_ref.address_1 = Trim$(Format(RECSET(0)("address_1")))
                        trans_ref.address_2 = Trim$(Format(RECSET(0)("address_2")))
                        trans_ref.address_3 = Trim$(Format(RECSET(0)("address_3")))
                        trans_ref.address_4 = Trim$(Format(RECSET(0)("address_4")))
                    End If
                End If
            Else
                txtSQL$ = "SELECT currency_code, exchange FROM transaction_file WHERE transaction_number = " & Val(frmDisbDetail.txtItem(2).Text)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0)("currency_code") <> Trim$(Left$(frmDisb.cmbCurr.Text, InStr(frmDisb.cmbCurr.Text, "-") - 1)) Then
                        MsgBox "Transaction # " & frmDisbDetail.txtItem(2).Text & " was created using " & RECSET(0)("currency_code") & " as the Currency.  The system cannot record multiple payables with different currencies into one disbursement.", vbOKOnly, GetAppTitle
                        txtItem(2).Text = ""
                        Call txtItem(2).SetFocus
                        Exit Sub
                    ElseIf RECSET(0)("exchange") <> Val(frmDisb.txtItem(4).Text) Then
                        MsgBox "Transaction # " & frmDisbDetail.txtItem(2).Text & " was created using " & Format(RECSET(0)("exchange"), "#0.00000000") & " as the Exchange Rate.  The system cannot record multiple payables with different exchange rates into one disbursement.  Please create separate disbursements.", vbOKOnly, GetAppTitle
                        txtItem(2).Text = ""
                        Call txtItem(2).SetFocus
                        Exit Sub
                        
                    End If
                End If
            End If
            
            txtSQL = "SELECT app_local, app_us, account_number, debit_credit, description, paid_amt "
            txtSQL = txtSQL & "FROM transaction_detail_view "
            txtSQL = txtSQL & "WHERE transaction_number = " & txtItem(2).Text & " "
            txtSQL = txtSQL & "AND leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(4).Text = Format(RECSET(0)("app_local") - (RECSET(0)("paid_amt") * Val(lbl(3).Tag)), "###0.00;-###0.00")
                txtItem(5).Text = Format(RECSET(0)("app_us") - RECSET(0)("paid_amt"), "###0.00;-###0.00")
                
                Call ChooseText_wDash(cmbAcct, Trim$(RECSET(0)("account_number")))
                If cmbAcct.Text = "" Then
                    MsgBox "This transaction does not belong to the company you have selected. Please enter different transaction number or press 'Cancel' and select another company", vbOKOnly, "Data entry error"
                    Exit Sub
                End If
    
                cmbDesc.Text = Format(RECSET(0)("description"))
                txtItem(1).enabled = True
                If RECSET(0).fields(2).Value = "D" Then
                    txtItem(1).Text = "Credit"
                    txtItem(1).Tag = "C"
                ElseIf RECSET(0).fields(2).Value = "C" Then
                    txtItem(1).Text = "Debit"
                    txtItem(1).Tag = "D"
                End If
                txtItem(1).enabled = False
            End If
        End If
    End If
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    If Loading Then
        If lbl(0).Tag = "Debit" Then
            txtItem(1).Text = "Credit"
            txtItem(1).Tag = "C"
        ElseIf lbl(0).Tag = "Credit" Then
            txtItem(1).Text = "Debit"
            txtItem(1).Tag = "D"
        End If
        '/////////////iv
        If optApply(0).Value = True Then
            If Val(Trim$(txtItem(2).Text)) > 0 Then
                txtSQL$ = "SELECT trip_id, group_name, status From trip_header_view1 Where trip_id = " & Trim$(txtItem(2).Text)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtInfo.Text = "Res #: " & RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & vbCrLf & "Status: " & RECSET(0)("status")
                End If
            End If
        End If
        '///////////
        lblCur(0).Caption = lblCur(0).Tag
        lblCur(1).Caption = lblCur(1).Tag
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim i&
Dim txtSQL$

    Loading = True
    For i& = 0 To 1
        txtItem(i&).enabled = False
    Next i&
    
    fraBooking.enabled = False
    For i = 0 To 2
        optBooking(i).enabled = False
    Next i
        
    fraCost.enabled = False
    cmbContractType.enabled = False
    
    'Load Contract Type combo box
    'Note : Hotel/Guide/Foreign Operator/Car Rental have been grouped into Land
    'Note : Cruise has been renamed to Sea
'    cmbContractType.AddItem ("Air")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 0
'    cmbContractType.AddItem ("Coach")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 1
'    cmbContractType.AddItem ("Land")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 2
'    cmbContractType.AddItem ("Miscellaneous")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 3
'    cmbContractType.AddItem ("Rail")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 4
'    cmbContractType.AddItem ("Sea")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 5
'    cmbContractType.AddItem ("Transfer")
'    cmbContractType.ItemData(cmbContractType.NewIndex) = 6
'    cmbContractType.ListIndex = 0

    'load cost type list
    txtSQL$ = "SELECT DISTINCT contract_type, cost_rev_desc FROM cost_revenue_allocation WHERE cost_rev_flag = 'C' AND misc_type =0 ORDER BY cost_rev_desc"
    Call LoadBox(cmbContractType, txtSQL, 0)

    'load brand list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(cmbBrand, txtSQL, 0, "[None]")
    
    'load product type list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'PACKAGE TYPE' order by description"
    Call LoadBox_wText(cmbPckgType, txtSQL, 0, "[None]")
    
    'load tour market list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR MARKET TYPE' order by description"
    Call LoadBox_wText(cmbTourMarket, txtSQL, 0, "[None]")
    
    'load tour classification list
    txtSQL$ = "select id, description from lookup where id > 0 and type = 'TOUR CLASSIFICATION TYPE' order by description"
    Call LoadBox_wText(cmbTourClass, txtSQL, 0, "[None]")
    
    cmbDesc.clear
    cmbDesc.Text = frmDisb.txtItem(5).Text
    LoadAcct
     With grd
        .Cols = 10
        .ColWidth(0) = 0
        .ColWidth(1) = 5500
        .ColAlignment(1) = flexAlignLeftCenter
        .ColWidth(2) = 400
        .ColWidth(3) = 1200
        .ColWidth(4) = 1200
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
   End With
    
   gCHANGEITEM = False
   
   Call InitForm(Me)
   
End Sub


Private Sub Form_Resize()

   Call ResizeMe(Me)
   
End Sub

Private Sub grd_Click()
Dim txtSQL As String
    If Trim$(grd.TextMatrix(grd.row, 1)) <> "" Then

        txtItem(4).Text = grd.TextMatrix(grd.row, 3)
        Call txtItem_LostFocus(4)
        
        'Select contract type
        txtSQL$ = "SELECT contract_type FROM cost_revenue_allocation WHERE cost_rev_flag = 'C' AND misc_type = 0 AND contract_type = " & grd.RowData(grd.row)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbContractType, RECSET(0)("contract_type"))
        Else
            Call ChooseItem(cmbContractType, 0)
        End If
    
        'select brand type
        If vb6IsNull(grd.TextMatrix(grd.row, 6)) Or grd.TextMatrix(grd.row, 6) = "" Then
            Call ChooseItem(cmbBrand, 0)
        Else
            Call ChooseItem(cmbBrand, grd.TextMatrix(grd.row, 6))
        End If
        'select package type
        If vb6IsNull(grd.TextMatrix(grd.row, 7)) Or grd.TextMatrix(grd.row, 7) = "" Then
            Call ChooseItem(cmbPckgType, 0)
        Else
            Call ChooseItem(cmbPckgType, grd.TextMatrix(grd.row, 7))
        End If
        'select tour market type
        If vb6IsNull(grd.TextMatrix(grd.row, 8)) Or grd.TextMatrix(grd.row, 8) = "" Then
            Call ChooseItem(cmbTourMarket, 0)
        Else
            Call ChooseItem(cmbTourMarket, grd.TextMatrix(grd.row, 8))
        End If
        'select tour classification type
        If vb6IsNull(grd.TextMatrix(grd.row, 9)) Or grd.TextMatrix(grd.row, 9) = "" Then
            Call ChooseItem(cmbTourClass, 0)
        Else
            Call ChooseItem(cmbTourClass, grd.TextMatrix(grd.row, 9))
        End If
        
        cmbDesc.Text = Trim$(grd.TextMatrix(grd.row, 1))
    End If
End Sub

Private Sub optApply_Click(Index As Integer)
Dim i As Integer

    If optApply(0).Value = True Then
        fraBooking.enabled = True
        For i = 0 To 2
            optBooking(i).enabled = True
        Next i
        
        fraCost.enabled = True
        cmbContractType.enabled = True
        
        lbl(2).Caption = "Res #:"
    Else
        fraBooking.enabled = False
        For i = 0 To 2
            optBooking(i).enabled = False
        Next i
        
        fraCost.enabled = False
        cmbContractType.enabled = False
        
        lbl(2).Caption = "Trans #:"
    End If
    
    If optApply(0).Value = True Then
        Call optBooking_Click(0)
    ElseIf optApply(1).Value = True Then
        If gDSBOpen <> "" And gMODIFYITEM = False Then
            Call ChooseText_wDash(cmbAcct, gDSBOpen)
        End If
    Else
        If Not Loading Then cmbAcct.ListIndex = -1
    End If
    
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub optBooking_Click(Index As Integer)
Dim i As Integer

    If Index = 1 Or Index = 2 Then
        fraCost.enabled = False
        cmbContractType.enabled = False
        'For i = 0 To 2
        '    optCost(i).Enabled = False
        'Next i
    Else
        fraCost.enabled = True
        cmbContractType.enabled = True
        'For i = 0 To 2
        '    optCost(i).Enabled = True
        'Next i
    End If
    
    If optApply(0).Value = True Then
        If optBooking(0).Value = True Then
            If gDSBCost <> "" And gMODIFYITEM = False Then
                Call ChooseText_wDash(cmbAcct, gDSBCost)
            End If
        ElseIf optBooking(1).Value = True Then
            If gDSBCost <> "" And gMODIFYITEM = False Then
                Call ChooseText_wDash(cmbAcct, gDSBCost)
            End If
        Else
            If gDSBRefund <> "" And gMODIFYITEM = False Then
                Call ChooseText_wDash(cmbAcct, gDSBRefund)
            End If
       End If
    End If
   
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case Index
    Case 2:     'Reference
        If KeyAscii = 13 Then
            Call cmdAudit_Click
            Exit Sub
        End If
        'Allow Backspace key
        If KeyAscii = 8 Then
            Exit Sub
        End If
        'Only allow numbers between 0 and 9
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
        
    Case 4:
        If KeyAscii = 13 Then
            txtItem_LostFocus (4)
        End If
    Case 5:
        KeyAscii = 0
    End Select
    
End Sub

Private Sub txtItem_LostFocus(Index As Integer)
Dim Amt As Double
Dim cur As Double
Dim txtSQL$

    If Index = 4 Then
        If Not IsNumeric(txtItem(4).Text) Then
            Exit Sub
        Else
            Amt = Val(txtItem(4).Text)
            cur = Val(lbl(3).Tag)
            txtItem(4).Text = Format(txtItem(4).Text, "###0.00;-###0.00")
            If cur > 0 Then
                txtItem(5).Text = Format(Amt / cur, "###0.00;-###0.00")
            End If
        End If
   End If
    
End Sub

Private Function Validate_Data()
Dim txtSQL$
    If txtItem(2).Text = "" And optApply(2).Value = False Then
        MsgBox "Please fill out the reference number ", vbOKOnly, GetAppTitle
    End If
    
    If optApply(0).Value = True Then    'Reservation - check if the trip_id belongs to selected Company
        txtSQL = "SELECT company_code, trip_id FROM trip_header_view1 WHERE trip_id = " & Trim$(txtItem(2).Text) & "  "
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("company_code") <> frmDisb.cmbComp.ItemData(frmDisb.cmbComp.ListIndex) Then
                MsgBox "Invalid Company", vbOKOnly, GetAppTitle
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
        Else
            MsgBox "Please check the Reservation Number", vbOKOnly, GetAppTitle
            Validate_Data = False
            Exit Function
        End If
    ElseIf optApply(1).Value = True Then    'Open Item
        txtSQL$ = "SELECT type, open_item, description, paid_amt, app_local, app_us FROM transaction_detail_view WHERE transaction_number = " & txtItem(2).Text & " AND leg_number = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Format(RECSET(0)("type")) <> "P" Then
                MsgBox ("This is not a valid payable transaction.")
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Exit Function
            End If
            If RECSET(0)("open_item") = 0 And Not gMODIFYITEM Then
                Call MsgBox("This transaction is Closed.")
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
            If RECSET(0)("app_local") = Val(txtItem(4).Text) And RECSET(0)("app_us") <> Val(txtItem(5).Text) Then
                If MsgBox("The " & lblCur(0).Caption & " Amount for Transaction [#" & txtItem(2).Text & "] is " & RECSET(0)("app_us") & "." & vbCrLf & "Would you like to change the " & lblCur(0).Caption & " amount?", vbYesNo, GetAppTitle) = vbYes Then
                    txtItem(5).Text = Format(RECSET(0)("app_us"), "###0.00;-###0.00")
                Else
                    Validate_Data = False
                    Exit Function
                End If
            End If
        Else
            MsgBox ("Transaction not found. Please try again.")
            txtItem(2).Text = ""
            txtItem(2).SetFocus
            Validate_Data = False
            Exit Function
        End If
    End If
    Validate_Data = True
    
End Function
