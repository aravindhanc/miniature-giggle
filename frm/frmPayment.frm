VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPayment 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Payment Assignments"
   ClientHeight    =   4605
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   8340
   ForeColor       =   &H80000008&
   Icon            =   "frmPayment.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4605
   ScaleWidth      =   8340
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txt 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   2280
      TabIndex        =   15
      Top             =   4200
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1200
      MaxLength       =   16
      TabIndex        =   5
      Tag             =   "begin_date"
      Top             =   840
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   3000
      MaxLength       =   16
      TabIndex        =   7
      Tag             =   "end_date"
      Top             =   840
      Width           =   1305
   End
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1320
      Width           =   3135
   End
   Begin VB.OptionButton optDay 
      Caption         =   "&Res. Numbers"
      Height          =   255
      Index           =   3
      Left            =   5280
      TabIndex        =   3
      Top             =   360
      Width           =   1335
   End
   Begin VB.ComboBox cmbPay 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmPayment.frx":000C
      Left            =   360
      List            =   "frmPayment.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   4200
      Width           =   1695
   End
   Begin VB.OptionButton optDay 
      Caption         =   "&Deposit Date"
      Height          =   255
      Index           =   2
      Left            =   3840
      TabIndex        =   2
      Top             =   360
      Width           =   1335
   End
   Begin VB.CommandButton btnops 
      Caption         =   "Se&arch"
      Height          =   255
      Index           =   1
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1080
      Width           =   1215
   End
   Begin VB.OptionButton optDay 
      Caption         =   "De&parture Date"
      Height          =   255
      Index           =   1
      Left            =   2160
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   2415
      Left            =   360
      TabIndex        =   11
      Top             =   1800
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   4260
      _Version        =   393216
      RowHeightMin    =   315
   End
   Begin VB.OptionButton optDay 
      Caption         =   "Cr&eation Date"
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   0
      Top             =   360
      Value           =   -1  'True
      Width           =   1455
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   2
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "From:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   4
      Tag             =   "1"
      Top             =   840
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Caption         =   "t&o"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   2640
      TabIndex        =   6
      Tag             =   "1"
      Top             =   840
      Width           =   255
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "S&tatus:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   8
      Tag             =   "1"
      Top             =   1320
      Width           =   735
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   8280
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   8280
      Y1              =   0
      Y2              =   0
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
Attribute VB_Name = "frmPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub btnops_Click(Index As Integer)
Dim txtSQL$
Dim rval&
Dim i As Integer

    Loading = True
    If optDay(3).Value = True Then
        For i = 0 To 1
            If Not IsNumeric(txtItem(i)) Then
                Call MsgBox("Enter valid numbers.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
    Else
        For i = 0 To 1
            If Not IsDate(txtItem(i)) Then
                Call MsgBox("Enter a valid date.", vbExclamation, GetAppTitle)
                txtItem(i).SetFocus
                Exit Sub
            End If
        Next i
    End If
                    
    grd.clear
    grd.TextArray(0) = ""
    grd.TextArray(1) = "Res #"
    grd.TextArray(2) = "Date"
    grd.TextArray(3) = "Lead Pax"
    grd.TextArray(4) = "Payment"
    grd.TextArray(5) = "Markup %"
    grd.TextArray(6) = "Total Price"
    For i = 0 To grd.Cols - 1
        grd.Row = 0
        grd.col = i
        grd.CellAlignment = flexAlignLeftCenter
    Next i
    grd.Row = 1
    grd.col = 1
    
    If optDay(3).Value = True Then
        txtSQL$ = "SELECT trip_id, start_date, group_name, market, operator_id, operator, status, payment_code, markup_code, totpricef FROM trip_header_view1 WHERE trip_id >= " & txtItem(0).Text & " AND trip_id <= " & txtItem(1).Text & " AND market_code <> 1"
    Else
        If optDay(0).Value = True Then
            txtSQL$ = "SELECT trip_id, date_entered, group_name, market, operator_id, operator, status, payment_code, markup_code, totpricef FROM trip_header_view1 WHERE date_entered >= '" & txtItem(0).Text & "' AND date_entered < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND market_code <> 1"
        ElseIf optDay(1).Value = True Then
            txtSQL$ = "SELECT trip_id, start_date, group_name, market, operator_id, operator, status, payment_code, markup_code, totpricef FROM trip_header_view1 WHERE start_date >= '" & txtItem(0).Text & "' AND start_date < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND market_code <> 1"
        Else
            txtSQL$ = "SELECT trip_id, option_date, group_name, market, operator_id, operator, status, payment_code, markup_code, totpricef FROM trip_header_view1 WHERE option_date >= '" & txtItem(0).Text & "' AND option_date < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND market_code <> 1"
        End If
    End If
    
    Select Case cmbStat.ListIndex
    Case 0:    'All
    Case 1:    'On Request
        txtSQL$ = txtSQL$ & " AND status1 = 'R'"
    Case 2:    'Quotation
        txtSQL$ = txtSQL$ & " AND status1 = 'Q'"
    Case 3:    'Operation
        txtSQL$ = txtSQL$ & " AND status1 = 'O'"
    Case 4:    'Canceled
        txtSQL$ = txtSQL$ & " AND status1 = 'X'"
    End Select
    
    rval& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rval& > 0 Then
        grd.Rows = rval& + 1
        i = 0
        Do Until RECSET(0).EOF
            i = i + 1
            grd.TextArray(i * grd.Cols + 1) = RECSET(0)("trip_id")
            If optDay(0).Value = True Then
                grd.TextArray(i * grd.Cols + 2) = Format(RECSET(0)("date_entered"), "mm/d/yyyy")
            ElseIf optDay(1).Value = True Or optDay(3).Value = True Then
                grd.TextArray(i * grd.Cols + 2) = Format(RECSET(0)("start_date"), "mm/d/yyyy")
            Else
                grd.TextArray(i * grd.Cols + 2) = Format(RECSET(0)("option_date"), "mm/d/yyyy")
            End If
            grd.TextArray(i * grd.Cols + 3) = RECSET(0)("group_name")
            If RECSET(0)("payment_code") = 1 Then
                cmbPay.ListIndex = 0
                grd.TextArray(i * grd.Cols + 4) = cmbPay.Text
            Else
                cmbPay.ListIndex = 1
                grd.TextArray(i * grd.Cols + 4) = cmbPay.Text
            End If
            If cmbPay.ListIndex > 0 Then
                grd.TextArray(i * grd.Cols + 5) = RECSET(0)("markup_code") * 100
            End If
            grd.TextArray(i * grd.Cols + 6) = Format(RECSET(0)("totpricef"), "0.00;-0.00")
            RECSET(0).MoveNext
        Loop
    End If
    
    Loading = False
            
End Sub

Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbPay_Click()
Dim i As Integer
Dim txtSQL$
Dim intRate As Single

    If Loading Then Exit Sub
    
    i = grd.Row
    If cmbPay.ListIndex = 1 Then
        txtSQL$ = "SELECT markup_code FROM trip_header WHERE trip_id = " & grd.TextArray(i * grd.Cols + 1)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            grd.TextArray(i * grd.Cols + 5) = RECSET(0)("markup_code") * 100
            intRate = RECSET(0)("markup_code")
        Else
            grd.TextArray(i * grd.Cols + 5) = 0
            intRate = 0
        End If
    Else
        intRate = Val(grd.TextArray(i * grd.Cols + 5)) / 100
        grd.TextArray(i * grd.Cols + 5) = ""
    End If
    If grd.TextArray(i * grd.Cols + 4) <> cmbPay.Text Then
        If cmbPay.ListIndex = 0 Then
            grd.TextArray(i * grd.Cols + 6) = Format(grd.TextArray(i * grd.Cols + 6) / (1 + intRate), "0.00; -0.00")
        Else
            grd.TextArray(i * grd.Cols + 6) = Format(grd.TextArray(i * grd.Cols + 6) * (1 + intRate), "0.00; -0.00")
        End If
    End If
    
    For i = grd.Row To grd.rowsel
        grd.TextArray(i * grd.Cols + grd.col) = cmbPay.Text
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    Next i
    
    Select Case cmbPay.ListIndex
    Case 0:
        cmbPay.Tag = "Cash"
    Case 1:
        cmbPay.Tag = "Credit Card"
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
    Select Case Index
    Case 0:     'Save
        Loading = True
        If optDay(3).Value = True Then
            For i = 0 To 1
                If Not IsNumeric(txtItem(i)) Then
                    Call MsgBox("Enter valid numbers.", vbExclamation, GetAppTitle)
                    txtItem(i).SetFocus
                    Exit Sub
                End If
            Next i
        Else
            For i = 0 To 1
                If Not IsDate(txtItem(i)) Then
                    Call MsgBox("Enter a valid date.", vbExclamation, GetAppTitle)
                    txtItem(i).SetFocus
                    Exit Sub
                End If
            Next i
        End If
        
        gDB.BeginTrans
        
        For i = 1 To grd.Rows - 1
            If grd.TextArray(i * grd.Cols + 4) = "Cash" Then
                txtSQL$ = "UPDATE trip_header SET payment_code = 1, totPricef = " & grd.TextArray(i * grd.Cols + 6) & " WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Loading = False
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Else
                If grd.TextArray(i * grd.Cols + 5) = "" Then
                    txtSQL$ = "UPDATE trip_header SET payment_code = 2, totPricef = " & grd.TextArray(i * grd.Cols + 6) & " WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                Else
                    txtSQL$ = "UPDATE trip_header SET payment_code = 2, markup_code = " & grd.TextArray(i * grd.Cols + 5) / 100 & ", totPricef = " & grd.TextArray(i * grd.Cols + 6) & " WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Loading = False
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
          
        gDB.CommitTrans
        Call MsgBox("Data has been successfully saved.", vbExclamation, GetAppTitle)
        Loading = False
        Unload Me
        
    Case 2:     'Close
    
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    Me.Tag = 0
        
    grd.Cols = 7
    grd.ColWidth(0) = 200
    grd.ColWidth(1) = 800
    grd.ColWidth(2) = 1000
    grd.ColWidth(3) = 1500
    grd.ColWidth(4) = 2000
    grd.ColWidth(5) = 1200
    grd.ColWidth(6) = 1000
    
    txtItem(0).Text = Format(Now, "mm/d/yyyy")
    txtItem(1).Text = Format(Now, "mm/d/yyyy")
    
    cmbPay.AddItem "Cash"
    cmbPay.AddItem "Credit Card"
    cmbPay.ListIndex = 0
    
    cmbStat.clear
    cmbStat.AddItem "All"
    cmbStat.AddItem "On Request"
    cmbStat.AddItem "Quotation"
    cmbStat.AddItem "Operation"
    cmbStat.AddItem "Canceled"
    
    cmbStat.ListIndex = 0
    
    cmbPay.Visible = False
    txt.Visible = False
    btnsel(0).enabled = False
    flemnu(0).enabled = False

    
End Sub


Private Sub grd_EnterCell()

    If Loading Then Exit Sub
    If grd.col = 5 And grd.Row > 0 Then
        txt.Visible = True
        cmbPay.Visible = False
        txt.Left = grd.CellLeft + grd.Left
        txt.height = grd.cellheight
        txt.Top = grd.CellTop + grd.Top
        txt.width = grd.cellwidth
        txt.Text = grd.Text
        txt.SetFocus
    ElseIf grd.col = 4 And grd.Row > 0 Then
        txt.Visible = False
        cmbPay.Left = grd.CellLeft + grd.Left
        'cmbStat.Height = grd.CellHeight
        cmbPay.Top = grd.CellTop + grd.Top
        cmbPay.width = grd.cellwidth
        cmbPay.Visible = True
        Call ChooseText(cmbPay, grd.Text)
    Else
        txt.Visible = False
        cmbPay.Visible = False
    End If
    
End Sub

Private Sub grd_LeaveCell()
Dim i As Integer
Dim totPricef As Single

    If grd.col = 5 And grd.Row > 0 Then
        For i = grd.Row To grd.rowsel
            If txt.Text <> "" Then
                If grd.TextArray(i * grd.Cols + 4) = "Credit Card" Then
                    totPricef = grd.TextArray(i * grd.Cols + 6) / (1 + (grd.TextArray(i * grd.Cols + 5) / 100))
                    grd.TextArray(i * grd.Cols + 6) = Format(totPricef * (1 + (Val(txt.Text) / 100)), "0.00;-0.00")
                End If
                flemnu(0).enabled = True
                btnsel(0).enabled = True
            End If
            grd.TextArray(i * grd.Cols + 5) = txt.Text
        Next i
    End If
    
End Sub

Private Sub grd_Scroll()
    
    cmbPay.Visible = False
           
End Sub

Private Sub optDay_Click(Index As Integer)
    
    If Index = 3 Then
        txtItem(0).Text = ""
        txtItem(1).Text = ""
    End If
End Sub

Private Sub txtitem_Change(Index As Integer)

    If optDay(3).Value = True Then
        If Index = 0 Then
            txtItem(1).Text = txtItem(0).Text
        End If
    End If
    
End Sub

Private Sub txtItem_LostFocus(Index As Integer)
    
    If optDay(3).Value = False Then
        txtItem(Index).Text = Format(txtItem(Index).Text, "mm/d/yyyy")
    End If
    
End Sub

Private Sub txt_GotFocus()

    txt.SelStart = 0
    txt.SelLength = Len(txt)
    
End Sub

Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyLeft Then
        If grd.col > grd.FixedCols Then
            grd.col = grd.col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grd.col < grd.Cols - 1 Then
            grd.col = grd.col + 1
        End If
    ElseIf KeyCode = vbKeyDown Then
        If grd.Row < grd.Rows - 1 Then
            grd.Row = grd.Row + 1
        End If
    ElseIf KeyCode = vbKeyUp Then
        If grd.Row > grd.FixedRows Then
            grd.Row = grd.Row - 1
        End If
    End If
    
End Sub

Private Sub txt_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        txt.Visible = False
        grd.rowsel = grd.Row
    End If
    
End Sub

