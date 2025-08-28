VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmOps 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Operator Assignments"
   ClientHeight    =   5220
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   8175
   ForeColor       =   &H80000008&
   Icon            =   "frmOps.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5220
   ScaleWidth      =   8175
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkOper 
      Alignment       =   1  'Right Justify
      Caption         =   "Only Reservations Without Operators"
      Height          =   255
      Left            =   5040
      TabIndex        =   10
      Top             =   1800
      Width           =   3015
   End
   Begin VB.Frame Frame1 
      Caption         =   "Search By:"
      Height          =   735
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   6495
      Begin VB.OptionButton optDay 
         Caption         =   "Cr&eation Date"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   24
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optDay 
         Caption         =   "De&parture Date"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   23
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optDay 
         Caption         =   "&Deposit Date"
         Height          =   255
         Index           =   2
         Left            =   3480
         TabIndex        =   22
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton optDay 
         Caption         =   "&Res. Numbers"
         Height          =   255
         Index           =   3
         Left            =   4920
         TabIndex        =   21
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdTime 
      Caption         =   "..."
      Height          =   300
      Index           =   1
      Left            =   3960
      TabIndex        =   19
      Top             =   1080
      Width           =   300
   End
   Begin VB.CommandButton cmdTime 
      Caption         =   "..."
      Height          =   300
      Index           =   0
      Left            =   2040
      TabIndex        =   18
      Top             =   1080
      Width           =   300
   End
   Begin VB.ComboBox cmbMrkt 
      Height          =   315
      Left            =   5160
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1440
      Width           =   2895
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   5160
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1035
      Width           =   2895
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   8175
      TabIndex        =   15
      Top             =   4605
      Width           =   8175
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5520
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   8280
         Y1              =   15
         Y2              =   15
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   8280
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   840
      MaxLength       =   16
      TabIndex        =   1
      Tag             =   "begin_date"
      Top             =   1080
      Width           =   1185
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   2760
      MaxLength       =   16
      TabIndex        =   3
      Tag             =   "end_date"
      Top             =   1080
      Width           =   1185
   End
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   840
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1440
      Width           =   3375
   End
   Begin VB.ComboBox cmbStatus 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmOps.frx":000C
      Left            =   2280
      List            =   "frmOps.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   3840
      Width           =   1695
   End
   Begin VB.CommandButton btnops 
      Caption         =   "Se&arch"
      Height          =   375
      Index           =   1
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   240
      Width           =   1215
   End
   Begin VB.ComboBox cmbOper 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmOps.frx":0010
      Left            =   360
      List            =   "frmOps.frx":0012
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   3840
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   2535
      Left            =   120
      TabIndex        =   12
      Top             =   2040
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   4471
      _Version        =   393216
      RowHeightMin    =   315
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Market:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   4320
      TabIndex        =   8
      Tag             =   "1"
      Top             =   1440
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Company:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   4320
      TabIndex        =   6
      Tag             =   "1"
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "From:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Tag             =   "1"
      Top             =   1080
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Caption         =   "t&o"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   2400
      TabIndex        =   2
      Tag             =   "1"
      Top             =   1080
      Width           =   255
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "S&tatus:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Tag             =   "1"
      Top             =   1440
      Width           =   615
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
Attribute VB_Name = "frmOps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnops_Click(Index As Integer)
Dim txtSQL$
Dim rval As Long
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
    grd.TextArray(4) = "Operator"
    grd.TextArray(5) = "Status"
    grd.TextArray(6) = "Market"
    grd.TextArray(7) = "Company"
    For i = 0 To grd.Cols - 1
        grd.Row = 0
        grd.col = i
        grd.CellAlignment = flexAlignLeftCenter
    Next i
    grd.Row = 1
    grd.col = 1
    
    If optDay(3).Value = True Then
        txtSQL$ = "SELECT trip_id, start_date, group_name, market, operator_id, operator, status, company_name FROM trip_header_view1 LEFT JOIN company ON trip_header_view1.company_code = company.company_code WHERE trip_id >= " & txtItem(0).Text & " AND trip_id <= " & txtItem(1).Text & " AND trip_source <> 1"
    Else
        If optDay(0).Value = True Then
            txtSQL$ = "SELECT trip_id, date_entered, group_name, market, operator_id, operator, status, company_name FROM trip_header_view1 LEFT JOIN company ON trip_header_view1.company_code = company.company_code WHERE date_entered >= '" & txtItem(0).Text & "' AND date_entered < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND trip_source <> 1"
        ElseIf optDay(1).Value = True Then
            txtSQL$ = "SELECT trip_id, start_date, group_name, market, operator_id, operator, status, company_name FROM trip_header_view1 LEFT JOIN company ON trip_header_view1.company_code = company.company_code WHERE start_date >= '" & txtItem(0).Text & "' AND start_date < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND trip_source <> 1"
        Else
            txtSQL$ = "SELECT trip_id, option_date, group_name, market, operator_id, operator, status, company_name FROM trip_header_view1 LEFT JOIN company ON trip_header_view1.company_code = company.company_code WHERE option_date >= '" & txtItem(0).Text & "' AND option_date < '" & DateAdd("d", 1, txtItem(1).Text) & "' AND trip_source <> 1"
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
    
    If cmbMrkt.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND market_code = " & cmbMrkt.ItemData(cmbMrkt.ListIndex)
    End If
    
    If cmbComp.ListIndex > 0 Then
        txtSQL$ = txtSQL$ & " AND trip_header_view1.company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    End If
    
    If chkOper.Value = 1 Then
        txtSQL$ = txtSQL$ & " AND (LEN(rtrim(operator)) <= 0 OR operator IS NULL)"
    End If
    
    rval = ATTEMPT(0, QUERY, txtSQL$, True)
    If rval > 0 Then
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
            If Not vb6IsNull(RECSET(0)("operator_id")) Then
                grd.TextArray(i * grd.Cols + 4) = RECSET(0)("operator") & " - " & RECSET(0)("operator_id")
            Else
                grd.RowData(i) = 0
            End If
            If Not vb6IsNull(RECSET(0)("status")) Then
                grd.TextArray(i * grd.Cols + 5) = RECSET(0)("status")
            End If
            If Not vb6IsNull(RECSET(0)("market")) Then
                grd.TextArray(i * grd.Cols + 6) = RECSET(0)("market")
            End If
            If Not vb6IsNull(RECSET(0)("company_name")) Then
                grd.TextArray(i * grd.Cols + 7) = RECSET(0)("company_name")
            End If
            RECSET(0).MoveNext
        Loop
    End If
    
    Loading = False
            
End Sub

Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbOper_click()

    Dim i As Integer

    If Loading Then Exit Sub
    
    For i = grd.Row To grd.rowsel
        grd.TextArray(i * grd.Cols + grd.col) = cmbOper.Text
        
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    Next i
    
End Sub

Private Sub cmbStatus_Click()
Dim i As Integer

    If Loading Then Exit Sub
    
    For i = grd.Row To grd.rowsel
        grd.TextArray(i * grd.Cols + grd.col) = cmbStatus.Text
        
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    Next i
    
    Select Case cmbStatus.ListIndex
    Case 0:
        cmbStatus.Tag = "R"
    Case 1:
        cmbStatus.Tag = "Q"
    Case 2:
        cmbStatus.Tag = "O"
    Case 3:
        cmbStatus.Tag = "C"
    End Select
End Sub

Private Sub cmdTime_Click(Index As Integer)
Dim txt$, tmpdate$

    If Index = 0 Then
        If IsDate(txtItem(0).Text) Then
            tmpdate$ = txtItem(0).Text
        Else
            tmpdate$ = Format(Now, gDateFmt)
        End If
        txt = fGetDate("Select a Begin Date", tmpdate$)
        If IsDate(txt) Then
            txtItem(0).Text = Format(txt, gDateFmt)
        End If
    Else
        If IsDate(txtItem(1).Text) Then
            tmpdate$ = txtItem(1).Text
        Else
            tmpdate$ = Format(Now, gDateFmt)
        End If
        txt = fGetDate("Select an End Date", tmpdate$)
        If IsDate(txt) Then
            txtItem(1).Text = Format(txt, gDateFmt)
        End If
    End If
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
            If Len(grd.TextArray(i * grd.Cols + 4)) > 0 Then
                Select Case grd.TextArray(i * grd.Cols + 5)
                Case "On Request":
                    txtSQL$ = "UPDATE trip_header SET operator_id = '" & Trim$(Left$(grd.TextArray(i * grd.Cols + 4), InStr(1, grd.TextArray(i * grd.Cols + 4), " - ") - 1)) & "', status1 = 'R' WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                Case "Quotation":
                    txtSQL$ = "UPDATE trip_header SET operator_id = '" & Trim$(Left$(grd.TextArray(i * grd.Cols + 4), InStr(1, grd.TextArray(i * grd.Cols + 4), " - ") - 1)) & "', status1 = 'Q' WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                Case "Operation"
                    txtSQL$ = "UPDATE trip_header SET operator_id = '" & Trim$(Left$(grd.TextArray(i * grd.Cols + 4), InStr(1, grd.TextArray(i * grd.Cols + 4), " - ") - 1)) & "', status1 = 'O' WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                Case "Canceled":
                    txtSQL$ = "UPDATE trip_header SET operator_id = '" & Trim$(Left$(grd.TextArray(i * grd.Cols + 4), InStr(1, grd.TextArray(i * grd.Cols + 4), " - ") - 1)) & "', status1 = 'C' WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                Case Else:
                    txtSQL$ = "UPDATE trip_header SET operator_id = '" & Trim$(Left$(grd.TextArray(i * grd.Cols + 4), InStr(1, grd.TextArray(i * grd.Cols + 4), " - ") - 1)) & "' WHERE trip_id = " & grd.TextArray((i) * grd.Cols + 1)
                    
                End Select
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
Private Sub Form_Activate()
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    grd.Cols = 8
    grd.ColWidth(0) = 200
    grd.ColWidth(1) = 800
    grd.ColWidth(2) = 1000
    grd.ColWidth(3) = 1500
    grd.ColWidth(4) = 2500
    grd.ColWidth(5) = 1000
    grd.ColWidth(6) = 1000
    grd.ColWidth(7) = 1000
    
    txtItem(0).Text = Format(Now, gDateFmt)
    txtItem(1).Text = Format(Now, gDateFmt)
        
    txtSQL$ = "SELECT 0, usr_id + ' - ' + usr_name FROM users WHERE usr_group = '7'"
    Call LoadBox(cmbOper, txtSQL$, 0)
    
    cmbStatus.AddItem "On Request"
    cmbStatus.AddItem "Quotation"
    cmbStatus.AddItem "Operation"
    cmbStatus.AddItem "Canceled"
    cmbStatus.ListIndex = 0
    
    cmbStat.clear
    cmbStat.AddItem "All"
    cmbStat.AddItem "On Request"
    cmbStat.AddItem "Quotation"
    cmbStat.AddItem "Operation"
    cmbStat.AddItem "Canceled"
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE id > 0 and type = 'MARKETING CODE'"
    Call LoadBox_wText(cmbMrkt, txtSQL$, 0, vALL)
    
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER BY company_code"
    Call LoadBox_wText(cmbComp, txtSQL$, 0, vALL)
    
    cmbStat.ListIndex = 0
    
    cmbOper.Visible = False
    cmbStatus.Visible = False
    btnsel(0).enabled = False
    flemnu(0).enabled = False

    
End Sub


Private Sub grd_EnterCell()

    If Loading Then Exit Sub
    If grd.col = 4 And grd.Row > 0 Then
        cmbOper.Left = grd.CellLeft + grd.Left
        'cmbStat.Height = grd.CellHeight
        cmbOper.Top = grd.CellTop + grd.Top
        cmbOper.width = grd.cellwidth
        cmbOper.Visible = True
        Call ChooseText(cmbOper, grd.Text)
    Else
        cmbOper.Visible = False
    End If
    If grd.col = 5 And grd.Row > 0 Then
        cmbStatus.Left = grd.CellLeft + grd.Left
        'cmbStat.Height = grd.CellHeight
        cmbStatus.Top = grd.CellTop + grd.Top
        cmbStatus.width = grd.cellwidth
        cmbStatus.Visible = True
        Call ChooseText(cmbStatus, grd.Text)
    Else
        cmbStatus.Visible = False
    End If
End Sub

Private Sub grd_Scroll()
    
    cmbOper.Visible = False
    cmbStatus.Visible = False
           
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
        txtItem(Index).Text = Format(txtItem(Index).Text, gDateFmt)
    End If
    
End Sub
