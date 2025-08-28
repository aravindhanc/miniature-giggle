VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddInv2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Allotment Details"
   ClientHeight    =   5040
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   6765
   ForeColor       =   &H80000008&
   Icon            =   "frmAddInv2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5040
   ScaleWidth      =   6765
   ShowInTaskbar   =   0   'False
   Begin VB.ComboBox cmbStat 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmAddInv2.frx":000C
      Left            =   1920
      List            =   "frmAddInv2.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   4680
      Width           =   1695
   End
   Begin VB.ComboBox cmbDate 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   1695
   End
   Begin VB.TextBox txt 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   120
      TabIndex        =   8
      Top             =   4680
      Width           =   1575
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   3375
      Left            =   240
      TabIndex        =   5
      Top             =   1320
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   5953
      _Version        =   393216
      Cols            =   3
      FixedCols       =   2
      RowHeightMin    =   315
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   5160
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   5160
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1560
      MaxLength       =   10
      TabIndex        =   1
      Tag             =   "allotment_id"
      Top             =   240
      Width           =   1665
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   2
      Tag             =   "1"
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Allotment Details:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Tag             =   "1"
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   7440
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   7440
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Allotment &Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   240
      Width           =   1335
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
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   1
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddInv2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer
Dim grd_id() As Long

Private Sub btnAdm_Click(Index As Integer)
    
    Call flemnu_Click(Index)

End Sub



Private Sub cmbStat_Click()
Dim i As Integer

    If Loading Then Exit Sub
    
    For i = grd.Row To grd.RowSel
        grd.TextArray(i * grd.Cols + grd.Col) = cmbStat.Text
        grd.RowData(i) = cmbStat.ListIndex
        flemnu(0).Enabled = True
        btnAdm(0).Enabled = True
    Next i
    
End Sub


Private Sub cmbDate_Click()
Dim i As Integer
Dim rval&
Dim Snap() As Recordset
Dim txtSQL$
Dim bDate As Date
Dim eDate As Date

    Screen.MousePointer = vbHourglass
    
    grd.Clear
    grd.TextArray(0) = "Date"
    grd.TextArray(1) = "Day"
    grd.TextArray(2) = "Orig."
    grd.TextArray(3) = "Sold"
    grd.TextArray(4) = "Curr."
    grd.TextArray(5) = "Status"
    For i = 0 To grd.Cols - 1
        grd.Row = 0
        grd.Col = i
        grd.CellAlignment = flexAlignLeftCenter
        grd.CellForeColor = QBColor(4)
    Next i
    grd.Row = 1
    grd.Col = 1
    '/////////////////
    If cmbDate.Tag = "M" Then
        bDate = cmbDate.Text
        eDate = DateAdd("m", 1, cmbDate.Text)
    Else
        If cmbDate.ListIndex = 0 Then
            bDate = frmInv.grdAllot.TextMatrix(frmInv.grdAllot.Row, 3)
        Else
            bDate = "12/31/" & cmbDate.Text
        End If
        If cmbDate.ListIndex = cmbDate.ListCount - 1 Then
            eDate = frmInv.grdAllot.TextMatrix(frmInv.grdAllot.Row, 4)
        Else
            eDate = "1/11/" & Val(cmbDate.Text) + 1
        End If
    End If
    '/////////////////
    'txtSQL$ = "SELECT allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status FROM inventory_detail WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date >= CONVERT(datetime, '" & cmbDate.Text & "') AND allotment_date < '" & DateAdd("m", 1, cmbDate.Text) & "'"
    txtSQL$ = "SELECT allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status FROM inventory_detail WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date >= '" & bDate & "' AND allotment_date < '" & eDate & "'"
    rval& = ATTEMPT(gDB(), Snap(), QUERY, txtSQL$)
    If rval& > 0 Then
        grd.Rows = rval& + 1
        i = 0
        Do Until Snap(0).EOF
            i = i + 1
            grd.TextArray(i * grd.Cols) = Format(Snap(0)("allotment_date"), "mmm d")
            grd.TextArray(i * grd.Cols + 1) = Format(Snap(0)("allotment_date"), "ddd")
            grd.TextArray(i * grd.Cols + 2) = Snap(0)("original_allotment")
            grd.TextArray(i * grd.Cols + 3) = Snap(0)("allotment_sold")
            grd.TextArray(i * grd.Cols + 4) = Snap(0)("current_allotment")
            If Not IsNull(Snap(0)("allotment_status")) Then
                If Snap(0)("allotment_status") = "C" Then
                    grd.TextArray(i * grd.Cols + 5) = "Closed"
                    grd.RowData(i) = 1
                ElseIf Snap(0)("allotment_status") = "F" Then
                    grd.TextArray(i * grd.Cols + 5) = "Free Sale"
                    grd.RowData(i) = 2
                ElseIf Snap(0)("allotment_status") = "W" Then
                    grd.TextArray(i * grd.Cols + 5) = "Wait List"
                    grd.RowData(i) = 3
                End If
            Else
                grd.RowData(i) = 0
            End If
            Snap(0).MoveNext
        Loop
    End If
    grd.Row = 1
    grd.Col = 1
    
    txtItem(0).Enabled = False
    flemnu(0).Enabled = False
    btnAdm(0).Enabled = False
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub flemnu_Click(Index As Integer)
Dim i, j As Integer
Dim Snap() As Recordset
Dim REC() As Recordset
Dim stat$
Dim txtSQL$

    Select Case Index
    Case 0:  'save
        Screen.MousePointer = vbHourglass
        
        For i = 1 To grd.Rows - 1
            For j = 1 To grd.Cols - 2
                If Len(Trim(grd.TextArray(i * grd.Cols + j))) < 1 Then
                    grd.TextArray(i * grd.Cols + j) = 0
                End If
            Next j
        Next i
        
        BeginTrans
        For i = 1 To grd.Rows - 1
            If grd.RowData(i) = 1 Then
                stat$ = "C"
            ElseIf grd.RowData(i) = 2 Then
                stat$ = "F"
            ElseIf grd.RowData(i) = 3 Then
                stat$ = "W"
            Else
                stat$ = ""
            End If
            txtSQL$ = "SELECT allotment_sold FROM inventory_detail WHERE allotment_id = '" & txtItem(0).Text & "' and allotment_date = '" & Format(grd.TextArray(i * grd.Cols) & " " & Year(cmbDate.Text), "m/d/yyyy") & "'"
            If ATTEMPT(gDB(), REC(), QUERY, txtSQL$) > 0 Then
                'If Int(grd.TextArray(i * grd.Cols + 4)) < REC(0)("allotment_sold") Then
                    'Call MsgBox("Your data cannot be saved because the Current Allotment is less than the Allotment Sold.", vbExclamation, "Warning ...")
                    'Rollback
                    'Screen.MousePointer = vbDefault
                    'Exit Sub
                'End If
                txtSQL$ = "UPDATE inventory_detail SET original_allotment = " & grd.TextArray(i * grd.Cols + 2) & ", allotment_sold = " & grd.TextArray(i * grd.Cols + 3) & ", current_allotment = " & grd.TextArray(i * grd.Cols + 4) & ", allotment_status = '" & stat$ & "' WHERE allotment_id = '" & txtItem(0).Text & "' and allotment_date = '" & Format(grd.TextArray(i * grd.Cols) & " " & Year(cmbDate.Text), "m/d/yyyy") & "'"
                If ATTEMPT(gDB(), Snap(), TRANSACTION, txtSQL$) < 0 Then
                    Rollback
                    Screen.MousePointer = vbDefault
                    Exit Sub
                End If
            End If
        Next i
        
        CommitTrans

        Call MsgBox("Your data has been successfully Saved.", vbExclamation, "Notice ...")
        gCHANGE = True
        'Me.Hide
        flemnu(0).Enabled = False
        btnAdm(0).Enabled = False
        
    Case 1:   'dash

    Case 2:   'cancel
        'do nothing; exiting anyway
         Unload Me
         
    End Select
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub Form_Activate()
Dim Snap() As Recordset
Dim txtSQL$, curDate$

    cmbDate.Clear
    
    txtSQL$ = "SELECT allotment_date FROM inventory_detail WHERE allotment_id = '" & txtItem(0).Text & "' ORDER BY allotment_date"
    If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then
        curDate$ = ""
        Do Until Snap(0).EOF
            If cmbDate.Tag = "M" Then
                If Format(Snap(0)("allotment_date"), "mmm yyyy") <> curDate$ Then
                    cmbDate.AddItem Format(Snap(0)("allotment_date"), "mmm yyyy")
                End If
                curDate$ = Format(Snap(0)("allotment_date"), "mmm yyyy")
                Snap(0).MoveNext
            Else
                If Year(Snap(0)("allotment_date")) <> curDate$ Then
                    cmbDate.AddItem Year(Snap(0)("allotment_date"))
                End If
                curDate$ = Year(Snap(0)("allotment_date"))
                Snap(0).MoveNext
            End If
        Loop
        If cmbDate.ListCount > 0 Then
            cmbDate.ListIndex = 0
        End If
    End If
    
    Call ChooseText(cmbDate, lbl(1).Tag)
    
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim Snap() As Recordset
Dim txtSQL$

    ReDim Snap(0)

    'center form on screen
    Call PositionForm(Me, Screen.ActiveForm, 800, 800)
    Loading = True
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    'setup menu/buttons
    flemnu(0).Enabled = False
    
    grd.Cols = 6
    grd.ColWidth(0) = 750
    grd.ColWidth(1) = 750
    grd.ColWidth(5) = 1600
    
    txt.Visible = False
    cmbStat.AddItem "[None]"
    cmbStat.AddItem "Close Allotment"
    cmbStat.AddItem "Free Sale"
    cmbStat.AddItem "Wait List"
    cmbStat.Visible = False
    
    
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim numData&
Dim Tmp&

    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub

Private Sub grd_EnterCell()

    If grd.Col > 3 And grd.Col < 5 And grd.Row > 0 Then
        txt.Visible = True
        cmbStat.Visible = False
        txt.Left = grd.CellLeft + grd.Left
        txt.Height = grd.CellHeight
        txt.Top = grd.CellTop + grd.Top
        txt.Width = grd.CellWidth
        txt.Text = grd.Text
        txt.SetFocus
    ElseIf grd.Col = 5 And grd.Row > 0 Then
        txt.Visible = False
        cmbStat.Left = grd.CellLeft + grd.Left
        'cmbStat.Height = grd.CellHeight
        cmbStat.Top = grd.CellTop + grd.Top
        cmbStat.Width = grd.CellWidth
        cmbStat.Visible = True
        Call ChooseText(cmbStat, grd.Text)
    Else
        txt.Visible = False
        cmbStat.Visible = False
    End If
    
End Sub

Private Sub grd_LeaveCell()

    If grd.Col > 3 And grd.Col < 5 And grd.Row > 0 Then
        grd.TextArray(grd.Row * grd.Cols + grd.Col) = txt.Text
        flemnu(0).Enabled = True
        btnAdm(0).Enabled = True
    End If
        
End Sub

Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub


Private Sub txt_GotFocus()

    txt.SelStart = 0
    txt.SelLength = Len(txt)
    
End Sub

Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyLeft Then
        If grd.Col > grd.FixedCols Then
            grd.Col = grd.Col - 1
        End If
    ElseIf KeyCode = vbKeyRight Then
        If grd.Col < grd.Cols - 1 Then
            grd.Col = grd.Col + 1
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
        grd.RowSel = grd.Row
    End If
    
End Sub

Private Sub txt_KeyUp(KeyCode As Integer, Shift As Integer)
Dim i As Integer

    For i = grd.Row To grd.RowSel
        grd.TextArray(i * grd.Cols + grd.Col) = txt.Text
    Next i
        
End Sub

Private Sub txtitem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub
    
    flemnu(0).Enabled = True

    If Index = 1 Then
        If Not gMODIFY Then
            txtItem(2).Text = txtItem(1).Text
        End If
    End If
    
End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

