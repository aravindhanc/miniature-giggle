VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmModInvDep 
   Caption         =   "Modify Coach Departure "
   ClientHeight    =   6930
   ClientLeft      =   720
   ClientTop       =   1320
   ClientWidth     =   11010
   LinkTopic       =   "Form1"
   ScaleHeight     =   6930
   ScaleWidth      =   11010
   Begin VB.CommandButton cmdNav 
      Caption         =   "Next  >>"
      Height          =   375
      Index           =   1
      Left            =   5760
      TabIndex        =   13
      Top             =   840
      Width           =   855
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "<<  Prev"
      Height          =   375
      Index           =   0
      Left            =   4680
      TabIndex        =   12
      Top             =   840
      Width           =   855
   End
   Begin VB.ComboBox cmbAllot 
      Height          =   315
      Left            =   1680
      TabIndex        =   11
      Text            =   "cmbAllot"
      Top             =   480
      Width           =   2895
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   8280
      TabIndex        =   10
      Top             =   6480
      Width           =   1335
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   6720
      TabIndex        =   9
      Top             =   6480
      Width           =   1335
   End
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   120
      TabIndex        =   8
      Text            =   "cmbStat"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   4680
      TabIndex        =   6
      Top             =   495
      Width           =   3855
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdDet 
      Height          =   4935
      Left            =   120
      TabIndex        =   5
      Top             =   1440
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   8705
      _Version        =   393216
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).GridLinesBand=   2
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.ComboBox cmbDate 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Text            =   "cmbDate"
      Top             =   840
      Width           =   2895
   End
   Begin VB.ComboBox cmbInvPool 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Text            =   "cmbInvPool"
      Top             =   120
      Width           =   2895
   End
   Begin VB.TextBox txtGrd 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   240
      TabIndex        =   7
      Top             =   3840
      Width           =   1455
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Departure (1st) Date:"
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   120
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
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Allotment"
      Index           =   1
      Begin VB.Menu allotmnu 
         Caption         =   "&Delete Allotment"
         Index           =   0
      End
      Begin VB.Menu allotmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu allotmnu 
         Caption         =   "&Notations"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmModInvDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'KC 17/9/01
'New Program to allow inventory to be updated on one screen
'for coach or other sequential inventory types.
Dim txtSQL$
Dim Loading As Integer

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub cmbDate_Click()
Dim max_day As String
Dim day As String
Dim i As Integer
Dim result As Integer

    If cmdMain(0).enabled = True Then
        result = MsgBox("The data has not been saved.  Do you want to Save Changes.", vbYesNo, "Warning")
        If result = vbYes Then
            Call flemnu_Click(0)
        End If
        cmdMain(0).enabled = False
    End If
    
    If cmbAllot.ListIndex > -1 And InStr(cmbAllot.List(cmbAllot.ListIndex), "-") And cmbDate.ListIndex > -1 Then  'if an allotment_id has been found
    
        txtSQL$ = "SELECT max(allotment_id)AS mday FROM inventory "
        txtSQL$ = txtSQL$ & "WHERE  allotment_id LIKE '" & FixQuote(Trim$(Left$(cmbAllot.List(cmbAllot.ListIndex), InStr(cmbAllot.List(cmbAllot.ListIndex), "-") - 1))) & "-%'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            max_day = Trim$(Right$(RECSET(0)("mday"), Len(RECSET(0)("mday")) - InStr(RECSET(0)("mday"), "-")))
        End If
    
        txtSQL$ = ""    'pgh 07.04.2006 - Create one query to SQL and use LoadGrid.
        For i = 1 To max_day  'for all allotments for this departure
            day = CStr(i)
            If day < 10 Then
                day = 0 & day   'needs to be '01' format
            End If
            txtSQL$ = txtSQL$ & " OR (ind.allotment_id = '" & Trim$(Left$(cmbAllot.List(cmbAllot.ListIndex), InStr(cmbAllot.List(cmbAllot.ListIndex), "-") - 1)) & "-" & day & "' AND ind.allotment_date = '" & Format(DateAdd("d", day - 1, cmbDate.List(cmbDate.ListIndex)), gDateFmt) & "')"
        Next i  'go to next allotment
        
        txtSQL$ = "SELECT inventory_status.status_id, ind.allotment_id, Convert(datetime, Convert(varchar(12), ind.allotment_date)) As allotment_date, Convert(varchar(3), Datename(Weekday, ind.allotment_date)) As allotment_day, original_allotment, current_allotment, groups_allotment, allotment_sold, on_waitlist, allotment_single, allotment_single_sold, single_waitlist, current_allotment - allotment_sold AS available, inventory_status.status_desc, max(isnull(note_id,0)) as note " & _
                    "FROM inventory_detail ind LEFT JOIN inventory_status ON ind.allotment_status = inventory_status.status_code " & _
                    "LEFT JOIN notes ON ind.allotment_id = notes.allotment_id AND ind.allotment_date = notes.allotment_date " & _
                    "WHERE " & Right(txtSQL$, Len(txtSQL$) - 3) & _
                    "GROUP BY ind.allotment_id, ind.allotment_date, original_allotment, current_allotment, allotment_sold , allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, status_desc, status_id, ind.groups_allotment ORDER BY ind.allotment_date"
        Call LoadHGrid(grdDet, txtSQL$, "ID" & vbTab & "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Groups" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status" & vbTab & "Note")
        If grdDet.Rows > 1 And grdDet.TextMatrix(1, 1) <> "" Then
            For i = 1 To grdDet.Rows - 1
                If grdDet.TextMatrix(i, 14) <> 0 Then
                    grdDet.col = 0
                    grdDet.row = i
                    grdDet.CellBackColor = vbBlue
                End If
            Next i
        End If
    Else    'no allotment_id found, clear grid
        Call CLEARHGrid(grdDet, "ID" & vbTab & "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Groups" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status")  'kc
        grdDet.Rows = 2
    End If
    grdDet.Redraw = True
    grdDet.row = 1  'position cursor
    grdDet.col = 1

End Sub
Private Sub cmbInvPool_Click()
Dim result As Integer

    If cmdMain(0).enabled = True Then
        result = MsgBox("The data has not been saved.  Do you want to Save Changes.", vbYesNo, "Warning")
        If result = vbYes Then
            Call flemnu_Click(0)
        End If
        cmdMain(0).enabled = False
    End If
    
    cmbAllot.clear
    cmbDate_Click
    txt(1).Text = ""
    txtSQL$ = "SELECT 0, allotment_id, description FROM inventory WHERE inventory_id = " & cmbInvPool.ItemData(cmbInvPool.ListIndex) & " AND allotment_id LIKE '%01'"
    Call LoadBox(cmbAllot, txtSQL$, 0)
End Sub

Private Sub cmdMain_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmdNav_Click(Index As Integer)
Dim result As Integer
    If cmdMain(0).enabled = True Then
        result = MsgBox("The data has not been saved.  Do you want to Save Changes.", vbYesNo, "Warning")
        If result = vbYes Then
            Call flemnu_Click(0)
        End If
    End If
    
    If cmdMain(0).enabled = False Then
        If Index = 0 Then   'Previous
            If cmbDate.ListIndex > 0 Then
                cmbDate.ListIndex = cmbDate.ListIndex - 1
            End If
        End If
        If Index = 1 Then   'Next
            If cmbDate.ListIndex > -1 And cmbDate.ListIndex < cmbDate.ListCount - 1 Then
                cmbDate.ListIndex = cmbDate.ListIndex + 1
            End If
        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim stat$
Dim i As Integer
Dim rcds&

    Select Case Index:
    Case 0:     'save
        If cmbInvPool.ListIndex < 0 Then
            Call MsgBox("You must select an Inventory Pool.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbAllot.ListIndex < 0 Then
            Call MsgBox("You must select an Allotment ID.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbDate.ListIndex < 0 Then
            Call MsgBox("You must select a valid Departure Group.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If grdDet.TextMatrix(1, 1) = "" Then
            Call MsgBox("There is not allotment to update.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If

        gDB.BeginTrans
        
         'KC Mod 2138, 13 Jun 2007
         'Check if allotment_sold is > current allotment in Grid
'         txtSQL$ = "SELECT 'Current Allotment exceeds Allotment Sold for '  as return_msg, allotment_date " & _
'                "FROM inventory_detail " & _
'                "JOIN nums ON n <= right('" & grdDet.TextMatrix(grdDet.Rows - 1, 1) & "', 2) " & _
'                "   AND n >= right('" & grdDet.TextMatrix(1, 1) & "', 2) " & _
'                "WHERE allotment_id = left('" & grdDet.TextMatrix(1, 1) & "', len('" & grdDet.TextMatrix(1, 1) & "')-2) + case when len(n) > 1 then convert(varchar(2), n) else convert(varchar(1), 0) + convert(varchar(1), n) end " & _
'                "AND allotment_date = dateadd(d, n-1, '" & grdDet.TextMatrix(1, 2) & "') " & _
'                "AND " & grdDet.TextMatrix(1, 5) & " < allotment_sold"
'        rcds& = ATTEMPT(0, QUERY, txtSQL$, False)
'        If rcds& > 0 Then
'            gDB.RollbackTrans
'            Call MsgBox(RECSET(0)("return_msg") & Format(RECSET(0)("allotment_date"), gDateFmt), vbOKOnly, "Warning")
'            Call cmbDate_Click
'            Exit Sub
'        End If
        
        For i = 1 To grdDet.Rows - 1
            If Val(grdDet.TextMatrix(i, 9)) > (grdDet.TextMatrix(i, 5)) Then 'if single allotment > current allotment
                Call MsgBox("Single Allotment is greater than Current Allotment.  Data cannot be saved.", vbOKOnly, GetAppTitle)
                gDB.RollbackTrans
                Exit Sub
            End If
            txtSQL$ = "SELECT allotment_sold, allotment_status FROM inventory_detail WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 2), gDateFmt) & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Int(grdDet.TextArray(i * grdDet.Cols + 5)) < RECSET(1)("allotment_sold") Then
                    Call MsgBox("Your data cannot be saved because the Current Allotment is less than the Allotment Sold.", vbExclamation, GetAppTitle)
                    gDB.RollbackTrans
                    Exit Sub
                End If
                'pgh 21.03.2006
                txtSQL$ = "SELECT status_code FROM inventory_status WHERE status_id = " & grdDet.RowData(i)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    stat$ = RECSET(0)("status_code")
                Else    'Theres an error retrieving the status code
                    gDB.RollbackTrans
                    Exit Sub
                End If
                
                'KC Mod 2138, 13 Jun 2007
                'Do not update allotment_sold column
                'txtSQL$ = "UPDATE inventory_detail SET original_allotment = " & grdDet.TextMatrix(i, 4) & ", groups_allotment = " & grdDet.TextMatrix(i, 6) & ", allotment_sold = " & grdDet.TextMatrix(i, 7) & ", current_allotment = " & grdDet.TextMatrix(i, 5) & ", on_waitlist = " & grdDet.TextMatrix(i, 8) & ", allotment_single = " & grdDet.TextMatrix(i, 9) & ", allotment_single_sold = " & grdDet.TextMatrix(i, 10) & ", single_waitlist = " & grdDet.TextMatrix(i, 11) & ", allotment_status = '" & stat$ & "' WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 2), gDateFmt) & "'"  'kc
                txtSQL$ = "UPDATE inventory_detail SET original_allotment = " & grdDet.TextMatrix(i, 4) & ", groups_allotment = " & grdDet.TextMatrix(i, 6) & ", current_allotment = " & grdDet.TextMatrix(i, 5) & ", allotment_single = " & grdDet.TextMatrix(i, 9) & ",  allotment_status = '" & stat$ & "' WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 2), gDateFmt) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
        
        gDB.CommitTrans
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        cmdMain(0).enabled = False
    Case 2:     'close
        Unload Me
    End Select
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Call InitForm(Me)
    Call PlaceForm(Me)
   'Allotment Details grid
   'suggest including a column with actual allotment_id in grid
   'as will be independent on every line
    grdDet.RowHeightMin = 285
    grdDet.Cols = 15                'Number of columns in table
    grdDet.ColWidth(0) = 200
    grdDet.ColWidth(1) = 2500       'allotment_id
    grdDet.ColWidth(2) = 1000       'date
    grdDet.ColAlignment(2) = flexAlignLeftCenter
    grdDet.ColWidth(3) = 450        'day
    grdDet.ColWidth(4) = 650        'original
    grdDet.ColWidth(5) = 600        'current
    grdDet.ColWidth(6) = 600        'groups - pgh mod1988 26.06.2006
    grdDet.ColWidth(7) = 400        'sold
    grdDet.ColWidth(8) = 600        'waitlist
    grdDet.ColWidth(9) = 550        'single         'kc
    grdDet.ColWidth(10) = 550       'single sold    'kc
    grdDet.ColWidth(11) = 800       'single waitlist       'kc
    grdDet.ColWidth(12) = 750       'available
    grdDet.ColWidth(13) = 1600      'status
    grdDet.ColWidth(14) = 0      'note
    
    Call ResizeGridCols(grdDet, 100, 500, 0, 1, 2, 13, 14)
    
    txtSQL$ = "SELECT status_id, status_desc FROM inventory_status"
    Call LoadBox(cmbStat, txtSQL$, 0)    'pgh 21.03.2006
    cmbStat.Visible = False
    cmdMain(0).enabled = False

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox_wText(cmbInvPool, txtSQL$, 0, "[None]")
    Loading = False
    
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
    Call ResizeGridCols(grdDet, 100, 500, 0, 1, 2, 13, 14)
End Sub

Private Sub grdDet_EnterCell()
Dim i As Integer
    
    If (grdDet.col = 5 Or grdDet.col = 6 Or grdDet.col = 9) And grdDet.row > 0 Then
        Loading = True
        cmdMain(2).enabled = True
' Overlay text box onto grdDet cell
        txtGrd.Visible = True
        cmbStat.Visible = False
        txtGrd.Left = grdDet.CellLeft + grdDet.Left
        txtGrd.height = grdDet.cellheight
        txtGrd.Top = grdDet.CellTop + grdDet.Top
        txtGrd.width = grdDet.cellwidth
        txtGrd.Text = grdDet.Text
        txtGrd.SetFocus

    ElseIf grdDet.col = 13 And grdDet.row > 0 Then
        txtGrd.Visible = False
        cmdMain(0).enabled = True
        cmbStat.Left = grdDet.CellLeft + grdDet.Left
        cmbStat.Top = grdDet.CellTop + grdDet.Top
        cmbStat.width = grdDet.cellwidth
        cmbStat.Visible = True
        Call ChooseText(cmbStat, grdDet.Text)
    Else
        txtGrd.Visible = False
        cmbStat.Visible = False
    End If
    
End Sub

Private Sub grdDet_GotFocus()
    Call grdDet_EnterCell
End Sub

Private Sub grdDet_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdDet.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub

Private Sub cmbStat_Click()
Dim i As Integer
    For i = grdDet.row To grdDet.rowsel
        grdDet.TextMatrix(i, grdDet.col) = cmbStat.Text
        grdDet.RowData(i) = cmbStat.ItemData(cmbStat.ListIndex)
    Next
    cmdMain(0).enabled = True
End Sub

Private Sub cmbAllot_Click()
    Dim tm      As Long
    Dim ty      As Long
    Dim lx      As Integer
    Dim i       As Integer
    Dim result  As Integer
    
    If cmdMain(0).enabled = True Then
        result = MsgBox("The data has not been saved.  Do you want to Save Changes.", vbYesNo, "Warning")
        If result = vbYes Then
            Call flemnu_Click(0)
        End If
        cmdMain(0).enabled = False
    End If
    
    txtSQL$ = "SELECT description FROM inventory WHERE inventory_id = " & cmbInvPool.ItemData(cmbInvPool.ListIndex) & " AND allotment_id = '" & cmbAllot.List(cmbAllot.ListIndex) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txt(1).Text = RECSET(0)("description")
    End If
    txtSQL$ = "SELECT DISTINCT 0, allotment_date " & _
        "FROM inventory_detail " & _
        "WHERE allotment_id = '" & cmbAllot.List(cmbAllot.ListIndex) & "'"
    Call LoadBox(cmbDate, txtSQL$, 0)
    tm = Month(Date)
    ty = Year(Date)
    lx = -1
    i = 0
    With Me.cmbDate
        Do Until lx > -1 Or i > .ListCount - 1
            If Month(CDate(.List(i))) = tm And Year(CDate(.List(i))) = ty Then
                lx = i
            Else
                i = i + 1
            End If
        Loop
        If lx > -1 Then .ListIndex = lx
    End With
End Sub

Private Sub ntemnu_Click(Index As Integer)

    Select Case Index:
    Case 0: 'Add
    Case 1: 'Delete
    Case 2: 'Modify
    End Select
End Sub

Private Sub txtGrd_Change()
Dim i As Integer

    If Loading Then Exit Sub
    
    grdDet.Redraw = False
    For i = grdDet.row To grdDet.rowsel
        If IsNumeric(txtGrd.Text) Then
            grdDet.TextMatrix(i, (grdDet.col)) = txtGrd.Text
            If grdDet.col = 5 Then
                grdDet.TextMatrix(i, 12) = Val(grdDet.TextMatrix(i, 5)) - Val(grdDet.TextMatrix(i, 7))
            End If
        End If
    Next i
   
    grdDet.Redraw = True
    cmdMain(0).enabled = True
    
End Sub
Private Sub txtgrd_GotFocus()
    txtGrd.SelStart = 0
    txtGrd.SelLength = Len(txtGrd)
End Sub
Private Sub txtgrd_KeyDown(KeyCode As Integer, Shift As Integer)

    Loading = False
    If KeyCode = vbKeyLeft Then
         If grdDet.col > grdDet.FixedCols + 1 Then
            txtGrd.Visible = False
            grdDet.col = grdDet.col - 1
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyRight Then
         If grdDet.col < grdDet.Cols - 1 Then
            txtGrd.Visible = False
            grdDet.col = grdDet.col + 1
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyDown Then
         If grdDet.row < grdDet.Rows - 1 Then
             grdDet.row = grdDet.row + 1
         End If
     ElseIf KeyCode = vbKeyUp Then
         If grdDet.row > grdDet.FixedRows Then
             grdDet.row = grdDet.row - 1
         End If
     End If
    
End Sub
Private Sub allotmnu_Click(Index As Integer)
Dim i As Integer
Dim dBeg_date As Date
Dim dEnd_date As Date
Dim bStr As String
Dim eStr As String
Dim delete_flag As Boolean

    Select Case Index
    Case 0:   'delete
        If Len(grdDet.TextArray(grdDet.row * grdDet.Cols + 1)) <= 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE the Allotment Date(s) From [" & grdDet.TextMatrix(grdDet.row, 1) & "] To [" & grdDet.TextMatrix(grdDet.rowsel, 1) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If

        If grdDet.row <= 0 Then Exit Sub

        gDB.BeginTrans
        For i = grdDet.row To grdDet.rowsel
            delete_flag = True
            'Do not allow delete if allotment has been sold.
             txtSQL$ = "Select allotment_id FROM dbo.inventory_detail where allotment_id = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 2) & "' AND (allotment_sold > 0 or allotment_single_sold > 0)"
             If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                 If Not RECSET(0).EOF Then
                    Call MsgBox("Allotment has been sold on this date " & grdDet.TextArray(i * grdDet.Cols + 2) & ".  This allotment cannot be deleted.", vbOKOnly, GetAppTitle)
                    delete_flag = False
                 End If
             End If
            
            If delete_flag = True Then
                txtSQL$ = "DELETE FROM dbo.inventory_detail WHERE allotment_id = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 2) & "';"
                txtSQL$ = txtSQL$ & " DELETE FROM dbo.notes WHERE allotment_id = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 2) & "';"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
        gDB.CommitTrans

        Call cmbDate_Click
        
    Case 1: 'dash
    
    Case 2: 'Notation
        If Len(grdDet.TextMatrix(grdDet.row, 1)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.tagData = grdDet.TextMatrix(grdDet.row, 1)
            frmNotation.lbl(1).Tag = "I"
            frmNotation.btnAdm.Tag = grdDet.TextMatrix(grdDet.row, 2)
            frmNotation.Caption = frmNotation.Caption & " for [Allotment " & grdDet.TextMatrix(grdDet.row, 1) & "-" & grdDet.TextMatrix(grdDet.row, 2) & "]"     'Title captions
    '        If prvModify Then
                frmNotation.Tag = "YYY"
    '        Else
    '            frmNotation.Tag = Me.Tag
    '        End If
            frmNotation.Show vbModal
        Else
            Call MsgBox("No Allotment has been selected", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If gCHANGE Then
            Call cmbDate_Click
            
        End If
    End Select
End Sub
