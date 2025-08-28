VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmInvPool 
   Caption         =   "Inventory Pool Maintenance"
   ClientHeight    =   3780
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3780
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   1005
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   3405
      Width           =   900
   End
   Begin VB.TextBox txt 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   90
      TabIndex        =   3
      Top             =   3405
      Width           =   855
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Save"
      Height          =   345
      Index           =   0
      Left            =   2370
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3405
      Width           =   1050
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   345
      Index           =   1
      Left            =   3585
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3405
      Width           =   1050
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   3345
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   4635
      _ExtentX        =   8176
      _ExtentY        =   5900
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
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
         Caption         =   "&Save"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmInvPool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'~~~ pgh 22.03.2006 ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
'This form allows the user to manage Inventory Pools.
'Called from frmInv.
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Option Explicit

Dim arrDelete()         As String   'Array to hold inventory_id's to be deleted.
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Const ROW_NORMAL        As Integer = 250    'Default row height
Const ROW_MODIFY        As Integer = 315    'Row height when modifying row
Const GRD_OFFSET        As Integer = 45
Const LINE_OFFSET       As Integer = 15

Const GWL_STYLE = (-16)
Const WS_HSCROLL = &H100000
Const WS_VSCROLL = &H200000

Const SM_CXVSCROLL = 2
Const SM_CYHSCROLL = 3

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long

'Use these functions instead of grd.ColIsVisible and grd.RowIsVisible as these will
'test if the WHOLE column is visible, not just part of it.
Private Function ColIsVisible(col As Integer) As Boolean
Dim nScrollOffset As Integer
Dim lStyle As Long

    'Test whether scrollbar is visible and if so get width of it so we can test whether
    'the whole colum is displayed on the screen
    lStyle = GetWindowLong(grd.hwnd, GWL_STYLE)
    If (lStyle And WS_VSCROLL) <> 0 Then
        nScrollOffset = GetSystemMetrics(SM_CXVSCROLL) * Screen.TwipsPerPixelX
    End If
    
    If grd.ColPos(col) >= 0 And (grd.ColPos(col) + GRD_OFFSET) < (grd.width - (grd.ColWidth(col) + nScrollOffset + LINE_OFFSET)) Then
        ColIsVisible = True
    Else
        ColIsVisible = False
    End If
End Function

Private Function RowIsVisible(row As Integer) As Boolean
Dim nScrollOffset As Integer
Dim lStyle As Long

    lStyle = GetWindowLong(grd.hwnd, GWL_STYLE)
    If (lStyle And WS_HSCROLL) <> 0 Then
        nScrollOffset = GetSystemMetrics(SM_CYHSCROLL) * Screen.TwipsPerPixelY
    End If

    If grd.RowPos(row) >= 0 And grd.RowPos(row) < (grd.height - (grd.RowHeight(row) + nScrollOffset + LINE_OFFSET)) Then
        RowIsVisible = True
    Else
        RowIsVisible = False
    End If
End Function

Private Sub cmdMain_Click(Index As Integer)
    Select Case Index
    Case 0:     'Save
        Call flemnu_Click(2)
    Case 1:     'Close
        Call flemnu_Click(3)
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i       As Integer
Dim txtSQL$, rcom$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim status  As String

    Select Case Index
    Case 0:     'Find
        With cib
            .BoxCaption = "Inventory Pool"
            .BoxPromptText = "Find an Inventory Pool:"
            .BoxDataType = ibxText
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If Len(Trim$(rcom$)) > 0 Then
                For i = 1 To grd.Rows - 1   'Search Inventory Pool descriptions for first one that starts with the search term
                    If UCase(Left(grd.TextMatrix(i, 1), Len(Trim$(rcom$)))) = UCase(Trim$(rcom$)) Then
                        grd.row = i
                        grd.TopRow = i
                        Exit For
                    End If
                Next
            End If
        End If
    
    Case 2:     'Save
        Call grd_Click  'Save if currently modifying or adding.
        For i = 0 To UBound(arrDelete) - 1
            gDB.BeginTrans
            txtSQL$ = "DELETE FROM inventory WHERE inventory_id = " & arrDelete(i) & " AND allotment_id = '0'"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
            Else
                gDB.CommitTrans
            End If
        Next
        For i = 1 To grd.Rows - 1
            If grd.RowData(i) = 1 Then    'Row has been updated
                If grd.TextMatrix(i, 2) = "Closed" Then
                    status = "C"
                Else
                    status = ""
                End If
                If Len(grd.TextMatrix(i, 0)) > 0 Then   'Modified row
                    gDB.BeginTrans
                    txtSQL$ = "UPDATE inventory SET description = '" & grd.TextMatrix(i, 1) & "', end_date = getdate(), inv_type = '" & status & _
                        "' WHERE inventory_id = " & grd.TextMatrix(i, 0) & " AND allotment_id = '0'"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                    Else
                        gDB.CommitTrans
                    End If
                Else    'Added row
                    txtSQL$ = "SELECT max(inventory_id) FROM inventory WHERE allotment_id = '0'" 'Get next available inventory_id
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        grd.TextMatrix(i, 0) = RECSET(0).Fields(0).Value + 1
                    Else
                        grd.TextMatrix(i, 0) = 0
                    End If
                    gDB.BeginTrans
                    txtSQL$ = "INSERT INTO inventory (inventory_id, description, allotment_id, cutoff_days, begin_date, end_date, creator_id, creation_date, inv_type) VALUES " & _
                        "(" & grd.TextMatrix(i, 0) & ", '" & grd.TextMatrix(i, 1) & "', 0, 0, getdate(), getdate(), '" & FixQuote(gUSRID) & "', getdate(), '" & status & "')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                    Else
                        gDB.CommitTrans
                    End If
                End If
            End If
        Next
        cmdMain(0).Tag = ""
        cmdMain(0).enabled = False
        
    Case 3:     'Close
        Call grd_Click
        If cmdMain(0).enabled Then
            m = MsgBox("Do you want save changes before exiting?", vbYesNoCancel)
            Select Case m
            Case vbYes:
                Call flemnu_Click(2)
            Case vbCancel:
                Exit Sub
            End Select
        End If
        Unload Me
        
    End Select
End Sub

Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL$, rcds&

    'Use permissions from inventory screen.
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not (prvModify Or prvDelete) Then
        Unload Me
        Exit Sub
    End If

    Call CLEARGrid(grd, "" & vbTab & "Pool Description" & vbTab & "Status")
    txtSQL$ = "SELECT DISTINCT inventory_id, description, inv_type FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        i = 0
        grd.Rows = rcds& + 1
        Do Until RECSET(0).EOF
            i = i + 1
            grd.TextMatrix(i, 0) = RECSET(0)("inventory_id")
            grd.TextMatrix(i, 1) = RECSET(0)("description")
            If RECSET(0)("inv_type") = "C" Then
                grd.TextMatrix(i, 2) = "Closed"
            Else
                grd.TextMatrix(i, 2) = "Open"
            End If
            RECSET(0).MoveNext
        Loop
    End If
End Sub

Private Sub Form_Load()
    grd.FixedCols = 0
    grd.FixedRows = 1
    grd.Cols = 3
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 2500      'Inventory Pool Description
    grd.ColWidth(2) = 1500      'Status Description
    grd.RowHeightMin = ROW_NORMAL
    
    ReDim arrDelete(0)
    
    txt.Visible = False
    Call cmbStat.AddItem("Open", 0)
    Call cmbStat.AddItem("Closed", 1)
    cmbStat.Visible = False
    cmdMain(0).enabled = False
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    grd.height = Me.height - 1125
    grd.width = Me.width - 165
    cmdMain(1).Top = Me.height - 1065
    cmdMain(1).Left = Me.width - 1215
    cmdMain(0).Top = Me.height - 1065
    cmdMain(0).Left = Me.width - 2430
    
    Call grd_Scroll     'Reposition input fields
End Sub

Private Sub grd_Click()
Dim i As Integer

    If Len(txt.Tag) Then  'Have been modifying row. Save changes.
        'If data has changed.
        If cmdMain(0).Tag <> "1" Then cmdMain(0).enabled = False
        
        If grd.TextMatrix(txt.Tag, 1) <> txt.Text Or grd.TextMatrix(txt.Tag, 2) <> cmbStat.Text Then
            'Check that this description doesn't exist already.
            For i = 1 To grd.Rows - 1
                If UCase(grd.TextMatrix(i, 1)) = UCase(FixQuote(Trim(txt.Text))) And i <> txt.Tag Then
                    Call MsgBox("Inventory Pool '" & FixQuote(Trim(txt.Text)) & "' already exists.")
                    Exit For
                End If
            Next
            If i = grd.Rows Then
                grd.TextMatrix(txt.Tag, 1) = FixQuote(Trim(txt.Text))
                grd.TextMatrix(txt.Tag, 2) = cmbStat.Text
                grd.RowData(txt.Tag) = 1
                cmdMain(0).Tag = "1"
                cmdMain(0).enabled = True
            End If
        End If
        grd.RowHeight(txt.Tag) = ROW_NORMAL
        txt.Tag = ""
        txt.Visible = False
        cmbStat.Visible = False
    End If
End Sub

Private Sub grd_DblClick()
    Call optmnu_Click(2)
End Sub

Private Sub grd_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
Dim i As Integer

    If Button = vbRightButton Then
'        '**pgh - This code is used to select the row the mouse is over if a right click occurs.
'        '**Problem is that it doesn't highlight the row.
'        grd.Row = grd.MouseRow
'        grd.col = 0
'        For i = 0 To grd.Cols - 1
'            grd.col = i
'            grd.CellBackColor = vbHighlight
'            grd.CellForeColor = vbHighlightText
'        Next
        If grd.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub

Private Sub grd_Scroll()
    txt.Visible = False
    cmbStat.Visible = False
    If Len(txt.Tag) > 0 Then    'If editing row.
        If RowIsVisible(grd.row) Then   'Determine what input fields should be visible
            If ColIsVisible(2) Then 'If Status Col is visible
                grd.col = 2
                cmbStat.Top = grd.RowPos(grd.row) + GRD_OFFSET
                cmbStat.Left = grd.ColPos(grd.col) + GRD_OFFSET
                cmbStat.width = grd.ColWidth(grd.col) - LINE_OFFSET
                cmbStat.Visible = True
            End If
            If ColIsVisible(1) Then 'If Description Col is visible
                grd.col = 1
                txt.Top = grd.RowPos(grd.row) + GRD_OFFSET
                txt.Left = grd.ColPos(grd.col) + GRD_OFFSET
                txt.height = grd.RowHeight(grd.row) - LINE_OFFSET
                txt.width = grd.ColWidth(grd.col) - LINE_OFFSET
                txt.Visible = True
            End If
        End If
    End If
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, rcds&
Dim strAllots As String

    Select Case Index
    Case 0:     'Add Pool
        If prvModify Then
            grd.Rows = grd.Rows + 1
            grd.row = grd.Rows - 1
            grd.TopRow = grd.row
            grd.TextMatrix(grd.row, 2) = "Open"
            Call optmnu_Click(2)    'Modify new row
            cmdMain(0).Tag = "1"
            cmdMain(0).enabled = True
        Else
            Call MsgBox("You do not have permission to Modify or Add Inventory Pools.", vbInformation)
        End If
    
    Case 1:     'Delete
        If prvDelete Then
            If MsgBox("Are you sure you want to delete the Inventory Pool '" & grd.TextMatrix(grd.row, 1) & "' ?", vbOKCancel) = vbOK Then
                Call grd_Click
                If Len(grd.TextMatrix(grd.row, 0)) > 0 Then  'Don't need to delete item if not yet in database
                    'Check that no allotments are in this inventory pool.
                    txtSQL$ = "SELECT DISTINCT description FROM inventory WHERE allotment_id <> '0' AND inventory_id = " & grd.TextMatrix(grd.row, 0) & " ORDER BY description"
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                    If rcds& > 0 Then
                        strAllots = ""
                        Do Until RECSET(0).EOF
                            strAllots = strAllots & RECSET(0).Fields(0).Value & ", "
                            RECSET(0).MoveNext
                        Loop
                        strAllots = Left(strAllots, Len(strAllots) - 2)
                        Call MsgBox("Cannot delete Inventory Pool while Allotments are associated with it." & vbCrLf & "The following Allotments are currently associated with this Inventory Pool:" & vbCrLf & vbCrLf & strAllots, vbCritical)
                        Exit Sub
                    End If
                    arrDelete(UBound(arrDelete)) = grd.TextMatrix(grd.row, 0)
                    ReDim Preserve arrDelete(UBound(arrDelete) + 1)
                End If
                grd.RemoveItem (grd.row)
                cmdMain(0).Tag = "1"
                cmdMain(0).enabled = True
            End If
        Else
            Call MsgBox("You do not have permission to Delete Inventory Pools.", vbInformation)
        End If
    
    Case 2:     'Modify
        If prvModify Then
            grd.RowHeight(grd.row) = ROW_MODIFY
            grd.col = 1
            'Calling these properties causes the cell to move into full view
            txt.Top = grd.CellTop
            txt.Left = grd.CellLeft
            
            If ColIsVisible(2) Then
                grd.col = 2
                cmbStat.Top = grd.RowPos(grd.row) + GRD_OFFSET
                cmbStat.Left = grd.ColPos(grd.col) + GRD_OFFSET
                cmbStat.width = grd.ColWidth(grd.col) - LINE_OFFSET
                cmbStat.Visible = True
            End If
            grd.col = 1
            txt.Top = grd.RowPos(grd.row) + GRD_OFFSET
            txt.Left = grd.ColPos(grd.col) + GRD_OFFSET
            txt.height = grd.RowHeight(grd.row) - LINE_OFFSET
            txt.width = grd.ColWidth(grd.col) - LINE_OFFSET
            txt.Visible = True
            
            Call ChooseText(cmbStat, grd.TextMatrix(grd.row, 2))
            txt.Text = grd.TextMatrix(grd.row, 1)
            txt.Tag = grd.row   'Save row for when lost focus.
            txt.SetFocus
            cmdMain(0).enabled = True
        Else
            Call MsgBox("You do not have permission to Modify or Add Inventory Pools.", vbInformation)
        End If
    End Select
End Sub

Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call grd_Click
    End If
End Sub
