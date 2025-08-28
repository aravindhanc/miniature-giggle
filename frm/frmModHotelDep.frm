VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmModHotelDep 
   Caption         =   "Modify Hotel Departure"
   ClientHeight    =   6855
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10005
   LinkTopic       =   "Form1"
   ScaleHeight     =   6855
   ScaleWidth      =   10005
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbSrch3 
      Height          =   315
      Left            =   8040
      TabIndex        =   15
      Text            =   "cmbSrch3"
      Top             =   480
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "View by"
      Height          =   975
      Left            =   120
      TabIndex        =   10
      Top             =   0
      Width           =   3015
      Begin VB.OptionButton opt 
         Caption         =   "Batch No."
         Height          =   255
         Index           =   3
         Left            =   1560
         TabIndex        =   14
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Group"
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton opt 
         Caption         =   "Tour"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Allotment Code"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.ComboBox cmbStat2 
      Height          =   315
      Left            =   2280
      TabIndex        =   9
      Text            =   "cmbStat2"
      Top             =   6360
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.ComboBox cmbSrch1 
      Height          =   315
      Left            =   4560
      TabIndex        =   5
      Text            =   "cmbSrch1"
      Top             =   120
      Width           =   2775
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   7560
      TabIndex        =   3
      Top             =   495
      Width           =   2295
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   6600
      TabIndex        =   2
      Top             =   6360
      Width           =   1335
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   8160
      TabIndex        =   1
      Top             =   6360
      Width           =   1335
   End
   Begin VB.ComboBox cmbSrch2 
      Height          =   315
      Left            =   4560
      TabIndex        =   0
      Text            =   "cmbSrch2"
      Top             =   480
      Width           =   2775
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdDet 
      Height          =   5175
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   9128
      _Version        =   393216
      Cols            =   15
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   15
      _Band(0).GridLinesBand=   2
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.TextBox txtGrd 
      Height          =   285
      Left            =   480
      TabIndex        =   8
      Top             =   2520
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label lbl 
      Caption         =   "Group:"
      Height          =   255
      Index           =   2
      Left            =   7440
      TabIndex        =   16
      Top             =   480
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Index           =   0
      Left            =   3240
      TabIndex        =   7
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment:"
      Height          =   255
      Index           =   1
      Left            =   3240
      TabIndex        =   6
      Top             =   480
      Width           =   1215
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
   End
   Begin VB.Menu mnu 
      Caption         =   "&Transfer"
      Index           =   2
      Begin VB.Menu tfrmnu 
         Caption         =   "&Upload"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmModHotelDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'KC 17/9/01
'New Program to allow inventory to be updated on one screen
'for hotel by departure inventory types.
Option Explicit
Dim txtSQL$
Dim Loading As Boolean
Dim change As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub FillGrid()
'build Display Grid
'find all allotments
Dim i As Integer

        If opt(3).Value = True Or cmbSrch2.ListIndex > -1 Then 'if an allotment_id has been found
            Call CLEARHGrid(grdDet, "ID" & vbTab & "Date" & vbTab & "Tour" & vbTab & "Group" & vbTab & "Day" & vbTab & "Req Allot" & vbTab & "Confirmed Allot" & vbTab & "Waitlist" & vbTab & "Prev Req" & vbTab & "Status")
            grdDet.Redraw = False
            grdDet.Rows = 1
            i = 0
                'need to insert opt values here!
                If opt(0).Value = True Then     'if view by allotment code
                    txtSQL$ = "SELECT DISTINCT allotment_id, allotment_date, tour.tour_id, description, tour.group_id, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed, batch_no FROM inventory_detail_group, tour WHERE allotment_id = '" & cmbSrch2.List(cmbSrch2.ListIndex) & "' AND tour.tour_id = inventory_detail_group.tour_id AND tour.group_id = inventory_detail_group.group_id ORDER BY allotment_date, tour.description, tour.group_id "
                ElseIf opt(1).Value = True Then 'if view by tour
                    txtSQL$ = "SELECT DISTINCT allotment_id, allotment_date, tour.tour_id, description, tour.group_id, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed, batch_no FROM inventory_detail_group, tour WHERE tour.tour_id = '" & cmbSrch2.ItemData(cmbSrch2.ListIndex) & "' AND tour.tour_id = inventory_detail_group.tour_id AND tour.group_id = inventory_detail_group.group_id  ORDER BY allotment_date, tour.description, tour.group_id "
                ElseIf opt(2).Value = True Then 'if view by group
                    txtSQL$ = "SELECT DISTINCT allotment_id, allotment_date, tour.tour_id, description, tour.group_id, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed, batch_no FROM inventory_detail_group, tour WHERE tour.tour_id = '" & cmbSrch2.ItemData(cmbSrch2.ListIndex) & "' AND tour.group_id = '" & cmbSrch3.ItemData(cmbSrch3.ListIndex) & "' AND tour.tour_id = inventory_detail_group.tour_id AND tour.group_id = inventory_detail_group.group_id ORDER BY allotment_date, tour.description, tour.group_id "
                ElseIf opt(3).Value = True Then 'if view by batch no.
                    txtSQL$ = "SELECT DISTINCT inventory_detail_group.allotment_id, inventory_detail_group.allotment_date, tour.tour_id, description, tour.group_id, group_desc, group_allotment, confirmed_allotment, group_waitlist, prev_requested, confirmed, inventory_detail_group.batch_no FROM batch_supplier_view,inventory_detail_group, tour WHERE inventory_detail_group.batch_no = '" & cmbSrch1.List(cmbSrch1.ListIndex) & "'  AND supplier_id = '" & cmbSrch2.ItemData(cmbSrch2.ListIndex) & "' AND tour.tour_id = inventory_detail_group.tour_id AND tour.group_id = inventory_detail_group.group_id AND tour.tour_id = batch_supplier_view.tour_id AND tour.group_id = batch_supplier_view.group_id AND inventory_detail_group.batch_no = batch_supplier_view.batch_no ORDER BY inventory_detail_group.allotment_date, tour.description, tour.group_id "
                End If
                
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    'group breakdown
                    Do While Not RECSET(1).EOF  'for all allotments for this departure
                        i = i + 1
                        grdDet.Rows = grdDet.Rows + 1
                        grdDet.row = i
                        grdDet.TextArray(i * grdDet.Cols + 1) = RECSET(1)("allotment_id")
                        grdDet.TextArray(i * grdDet.Cols + 2) = Format(RECSET(1)("allotment_date"), gDateFmt)
                        grdDet.TextArray(i * grdDet.Cols + 3) = RECSET(1)("description")
                        grdDet.TextArray(i * grdDet.Cols + 4) = RECSET(1)("group_desc")
                        grdDet.TextArray(i * grdDet.Cols + 5) = Format(RECSET(1)("allotment_date"), "ddd")
                        grdDet.TextArray(i * grdDet.Cols + 6) = RECSET(1)("group_allotment")
                        grdDet.TextArray(i * grdDet.Cols + 7) = RECSET(1)("confirmed_allotment")
                        grdDet.TextArray(i * grdDet.Cols + 8) = RECSET(1)("group_waitlist")
                        grdDet.TextArray(i * grdDet.Cols + 9) = RECSET(1)("prev_requested")
                        If Not vb6IsNull(RECSET(1)("confirmed")) Then
                            If Format(RECSET(1)("confirmed")) = 0 Then
                                grdDet.TextArray(i * grdDet.Cols + 10) = "Not confirmed"
                            ElseIf Format(RECSET(1)("confirmed")) = 1 Then
                                grdDet.TextArray(i * grdDet.Cols + 10) = "Confirmed"
                            ElseIf Format(RECSET(1)("confirmed")) = 2 Then
                                grdDet.TextArray(i * grdDet.Cols + 10) = "Cancelled"
                            End If
                            grdDet.RowData(i) = Format(RECSET(1)("confirmed"))
                        End If
                        grdDet.TextArray(i * grdDet.Cols + 11) = RECSET(1)("tour_id")
                        grdDet.TextArray(i * grdDet.Cols + 12) = RECSET(1)("group_id")
                        RECSET(1).MoveNext
                    Loop  'go to next allotment
                End If
        Else    'no allotment_id found, clear grid
            Call CLEARHGrid(grdDet, "ID" & vbTab & "Date" & vbTab & "Tour" & vbTab & "Group" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "G Current" & vbTab & "Sold" & vbTab & "Waitlist" & vbTab & "Single" & vbTab & "S Sold" & vbTab & "S Waitlist" & vbTab & "Available" & vbTab & "Status")
            grdDet.Rows = 2
        End If
        
    grdDet.Redraw = True
    If grdDet.Rows <= 1 Then
        grdDet.Rows = 2
    End If
    grdDet.row = 1  'position cursor
    grdDet.FixedRows = 1
    grdDet.col = 1

End Sub

Private Sub cmbSrch2_Click()
Dim i As Integer
    
    If opt(0).Value = True Then     'if view by allotment code
        txtSQL$ = "SELECT description FROM inventory WHERE inventory_id = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & " AND allotment_id = '" & cmbSrch2.List(cmbSrch2.ListIndex) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txt(1).Visible = True
            txt(1).Text = RECSET(0)("description")
        End If
    ElseIf opt(2).Value = True Then 'if view by group
            txt(1).Visible = False
            txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbSrch2.ItemData(cmbSrch2.ListIndex)
            Call LoadBox(cmbSrch3, txtSQL$, 0)
    Else
            txt(1).Visible = False
    End If
    
    Call FillGrid      'display grid
    
End Sub
Private Sub cmbSrch3_Click()
Dim i As Integer
    

    If opt(2).Value = True Then 'if view by group
        Call FillGrid      'display grid
    Else
        Exit Sub
    End If
    
    
End Sub

Private Sub cmbSrch1_Click()

'    cmbSrch2.clear
    
    txt(1).Text = ""
    
    If opt(0).Value = True Then     'if view by allotment code
        txtSQL$ = "SELECT DISTINCT 0, allotment_id, description FROM inventory WHERE inventory_id = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & " AND allotment_id <> '0' and allotment_id not like '%-%' ORDER BY allotment_id"
    ElseIf opt(1).Value = True Or opt(2).Value = True Then 'if view by tour
        txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & " ORDER BY description"
    ElseIf opt(3).Value = True Then 'if view by batch no.
        txtSQL$ = "SELECT DISTINCT supplier_id, name FROM batch_supplier_view WHERE batch_no = " & cmbSrch1.List(cmbSrch1.ListIndex) & " ORDER BY name"
    End If
    
    Call LoadBox(cmbSrch2, txtSQL$, 0)
    
End Sub

Private Sub cmbStat2_LostFocus()

    cmbStat2.Visible = False
    
End Sub

Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim stat$
Dim sAllot As String
Dim i As Integer
Dim reply&

    Select Case Index:
    Case 0:     'save
        If grdDet.TextMatrix(1, 1) = "" Then 'no allotment to update
            Exit Sub
        End If

        For i = 1 To grdDet.Rows - 1
            If CInt((grdDet.TextMatrix(i, 7)) + CInt(grdDet.TextMatrix(i, 8))) > CInt(grdDet.TextMatrix(i, 9)) Then
                reply& = MsgBox("Confirmed allotment + waitlist is greater than the Requested Inventory.  Do you wish to proceed?", vbOKCancel, GetAppTitle)
                If reply& = vbCancel Then Exit Sub
                Exit For
            End If
        Next i
        
        gDB.BeginTrans
        For i = 1 To grdDet.Rows - 1
            txtSQL$ = "UPDATE inventory_detail_group SET group_allotment = " & grdDet.TextMatrix(i, 6) & ", confirmed_allotment = " & grdDet.TextMatrix(i, 7) & ", group_waitlist = " & grdDet.TextMatrix(i, 8) & ", confirmed = " & grdDet.RowData(i) & " WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 2), gDateFmt) & "' AND tour_id = " & grdDet.TextMatrix(i, 11) & " AND group_id = " & grdDet.TextMatrix(i, 12)
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Next i
        
        gDB.CommitTrans
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        change = False
    Case 2:     'close
    
        Unload Me
    End Select
    
End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    Call PlaceForm(Me)
   'Allotment Details grid
   'suggest including a column with actual allotment_id in grid
   'as will be independent on every line
    grdDet.RowHeightMin = 285
    grdDet.Cols = 13                'Number of columns in table
    grdDet.ColWidth(0) = 200
    grdDet.ColWidth(1) = 1500       'allotment_id
    grdDet.ColWidth(2) = 1000       'tour_id
    grdDet.ColWidth(3) = 1000       'group_id
    grdDet.ColWidth(4) = 1000       'date
    grdDet.ColAlignment(4) = flexAlignLeftCenter
    grdDet.ColWidth(5) = 450        'day
    grdDet.ColWidth(6) = 700        'original
    grdDet.ColWidth(7) = 700        'current
    grdDet.ColWidth(8) = 500        'group allotment
    grdDet.ColWidth(9) = 500        'sold
    grdDet.ColWidth(10) = 1600      'status
    grdDet.ColWidth(11) = 0         'tour_id
    grdDet.ColWidth(12) = 0         'group_id
    grdDet.ColWidth(13) = 0         'note_id
    
    cmbStat2.clear
    cmbStat2.AddItem "Not Confirmed"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 0
    cmbStat2.AddItem "Confirmed"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 1
    cmbStat2.AddItem "Cancelled"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 2
    
    opt(0).Value = True
'    cmbSrch1.clear
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox_wText(cmbSrch1, txtSQL$, 0, "[None]")
    
    Loading = False
    
End Sub
Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdDet_EnterCell()
Dim i As Integer
    
    If (grdDet.col >= 6 And grdDet.col <= 8) And grdDet.row > 0 Then
        Loading = True
        cmdMain(2).enabled = True
' Overlay text box onto grdDet cell
        txtGrd.Visible = True
        cmbStat2.Visible = False
        txtGrd.Left = grdDet.CellLeft + grdDet.Left
        txtGrd.height = grdDet.cellheight
        txtGrd.Top = grdDet.CellTop + grdDet.Top
        txtGrd.width = grdDet.cellwidth
        txtGrd.Text = grdDet.Text
        txtGrd.SetFocus
    ElseIf grdDet.col = 10 And grdDet.row > 0 Then  'Status column
        txtGrd.Visible = False
        cmdMain(0).enabled = True
        cmbStat2.Left = grdDet.CellLeft + grdDet.Left
        cmbStat2.Top = grdDet.CellTop + grdDet.Top
        cmbStat2.width = grdDet.cellwidth
        cmbStat2.Visible = True
        Call ChooseText(cmbStat2, grdDet.Text)
    Else
        txtGrd.Visible = False
        cmbStat2.Visible = False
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


Private Sub cmbStat2_Click()
Dim i As Integer
    
    For i = grdDet.row To grdDet.rowsel
        grdDet.TextMatrix(i, grdDet.col) = cmbStat2.Text
        grdDet.RowData(i) = cmbStat2.ItemData(cmbStat2.ListIndex)
        If cmbStat2.ItemData(cmbStat2.ListIndex) = 1 Then
            grdDet.TextMatrix(i, 7) = grdDet.TextMatrix(i, 9) 'set confirmed = previous requested
        End If                                                'this value can be overridden manually
    Next
    cmdMain(0).enabled = True
    
End Sub

Private Sub ntemnu_Click(Index As Integer)
    Select Case Index
    Case 0:    'notations
        If cmbSrch2.ListIndex > 0 Then
            LoadVBForm frmNotation
            frmNotation.Tag = "YYY"
            frmNotation.tagData = "-1"
            frmNotation.lbl(1).Tag = "I"
            frmNotation.Caption = frmNotation.Caption & " for [Allotment" & cmbSrch2.List(cmbSrch2.ListIndex) & "]"     'Title captions
            frmNotation.Show vbModal
        Else
            LoadVBForm frmNotation
            frmNotation.Tag = "YYY"
            frmNotation.tagData = 0
            frmNotation.Show vbModal
        End If
    End Select
End Sub

Private Sub grdDet_Scroll()

    cmbStat2.Visible = False
    
End Sub

Private Sub opt_Click(Index As Integer)
Dim clp$
Dim reply&

    If change = True Then
        reply& = MsgBox("You must save before changing options.  Do you wish to save the data you have just entered.", vbYesNo, GetAppTitle)
        If reply& = vbYes Then
            Call flemnu_Click(0)

        End If
        change = False
    End If
        
    cmbSrch1.clear
    cmbSrch2.clear
    cmbSrch3.clear
    clp$ = "ID" & vbTab & "Date" & vbTab & "Group" & vbTab & "Day" & vbTab & "Req Allot" & vbTab & "Confirmed Allot" & vbTab & "Waitlist" & vbTab & "Prev Req" & vbTab & "Status"
    Call CLEARHGrid(grdDet, clp$)
    grdDet.Rows = 2
    grdDet.Redraw = True
    
    'Clear Grid
    'Change comboboxes
    Select Case Index
    Case 0: 'Allotment Code
        lbl(1).Visible = True
        txt(1).Visible = True
        cmbSrch2.Visible = True
        cmbSrch3.Visible = False
        lbl(2).Visible = False
        lbl(0).Caption = "Inventory Pool:"
        lbl(1).Caption = "Allotment Code:"
'        cmbSrch1.clear
        txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
        Call LoadBox_wText(cmbSrch1, txtSQL$, 0, "[None]")

        
    Case 1: 'Tour
        lbl(1).Visible = True
        txt(1).Visible = True
        cmbSrch2.Visible = True
        cmbSrch3.Visible = False
        lbl(2).Visible = False
        lbl(0).Caption = "Season:"
        lbl(1).Caption = "Tour:"
'        cmbSrch1.clear
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
        Call LoadBox(cmbSrch1, txtSQL$, 0)
    
    Case 2: 'Group
        lbl(1).Visible = True
        txt(1).Visible = False
        cmbSrch2.Visible = True
        cmbSrch3.Visible = True
        lbl(2).Visible = True
        lbl(0).Caption = "Season:"
        lbl(1).Caption = "Tour:"
        cmbSrch1.clear
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
        Call LoadBox(cmbSrch1, txtSQL$, 0)
    
    Case 3: 'Batch No.
        lbl(0).Caption = "Batch No:"
        lbl(1).Caption = "Supplier:"
        lbl(1).Visible = True
        txt(1).Visible = False
        cmbSrch3.Visible = False
        lbl(2).Visible = False
        cmbSrch2.Visible = True
        cmbSrch1.clear
        txtSQL$ = "SELECT DISTINCT 0, batch_no FROM inventory_detail_group"
        Call LoadBox(cmbSrch1, txtSQL$, 0)
    
    End Select
    
    
End Sub

Private Sub tfrmnu_Click(Index As Integer)
Dim i As Integer
Dim prev_date As Date, prev_allot As String
Dim total As Integer, Status As String

    Select Case Index:
    Case 0:     'upload inventory to inventory_detail
        gDB.BeginTrans
        If Len(grdDet.TextMatrix(1, 1)) = 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        For i = 1 To (grdDet.Rows - 1)
            If grdDet.TextMatrix(i, 2) <> prev_date Or grdDet.TextMatrix(i, 1) <> prev_allot Then
                prev_date = grdDet.TextMatrix(i, 2)
                prev_allot = grdDet.TextMatrix(i, 1)
                txtSQL$ = "SELECT sum(confirmed_allotment) as total FROM inventory_detail_group WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "' AND confirmed = 1"
                If ATTEMPT(0, QUERY, txtSQL$, True) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                If vb6IsNull(RECSET(0)("total")) Or RECSET(0)("total") = 0 Then
                    total = 0
                    Status = "C"
                Else
                    total = RECSET(0)("total")
                    Status = "W"
                End If
                txtSQL$ = "SELECT allotment_id FROM inventory_detail WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "'"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtSQL$ = "UPDATE inventory_detail SET current_allotment = " & total & ", original_allotment = " & total & ", allotment_status = '" & Status & "' WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "'"
                Else
                    txtSQL$ = "INSERT INTO inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, allotment_single, allotment_single_sold, on_waitlist) VALUES('" & grdDet.TextMatrix(i, 1) & "', '" & Format(grdDet.TextMatrix(i, 2)) & "', " & total & ", " & total & ",0,'" & Status & "',0,0,0)"
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 1 Then
                    gDB.RollbackTrans
                    Call MsgBox("Upload failed.", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            End If
        Next i
'kctest new loop
        gDB.CommitTrans
        Call flemnu_Click(0)
        Call MsgBox("Upload completed successfully.", vbOKOnly, GetAppTitle)
        
        
'    Case 1:     'cancel inventory
'        gDB.BeginTrans
'        If Len(grdDet.TextMatrix(1, 1)) = 0 Then
'            Exit Sub
'            gDB.RollbackTrans
'        End If
'        For i = grdDet.Row To (grdDet.Rows - 1)
'            If grdDet.RowData(i) = 2 Then   'if status is cancelled
''            txtSQL$ = "UPDATE inventory_detail SET current_allotment = current_allotment - " & grdDet.TextMatrix(i, 7) & ", allotment_status = 'C' WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "'"
'                txtSQL$ = "UPDATE inventory_detail SET current_allotment = (SELECT sum(group_allotment) FROM inventory_detail_group WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "' AND confirmed = 1) "
'                txtSQL$ = txtSQL$ & ", original_allotment = (SELECT sum(group_allotment) FROM inventory_detail_group WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "' AND confirmed = 1), allotment_status = 'C' WHERE allotment_id = '" & grdDet.TextMatrix(i, 1) & "' AND allotment_date = '" & grdDet.TextMatrix(i, 2) & "'"
'                If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 1 Then
'                    gDB.RollbackTrans
'                    Call MsgBox("Cancellation from Booking Inventory failed.", vbOKOnly, getapptitle)
'                    Exit Sub
'                End If
'            End If
'        Next i
'        gDB.CommitTrans
'        Call flemnu_Click(0)    'save screen
'        Call MsgBox("Cancellation completed successfully.", vbOKOnly, GetAppTitle)
        
    End Select
    
End Sub

Private Sub txtGrd_Change()
Dim i As Integer
Dim AllotRow As Integer
Dim total As Integer

    If Loading Then Exit Sub
    
    grdDet.Redraw = False
    For i = grdDet.row To grdDet.rowsel 'loop through selected rows
        If IsNumeric(txtGrd.Text) Then
        'if numeric entry and group row
            grdDet.TextMatrix(i, (grdDet.col)) = txtGrd.Text    'cell = input
        End If
    Next i  'go to next row
    
    change = True
    grdDet.Redraw = True
    cmdMain(0).enabled = True
    
End Sub

Private Sub txtgrd_GotFocus()
    
    'select text on focus
    txtGrd.SelStart = 0
    txtGrd.SelLength = Len(txtGrd)
        
End Sub

Private Sub txtgrd_KeyDown(KeyCode As Integer, Shift As Integer)

    Loading = False
    If KeyCode = vbKeyLeft Then
         If grdDet.col > grdDet.FixedCols + 1 Then
            txtGrd.Visible = False
            grdDet.col = 6  '?
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyRight Then
         If grdDet.col < grdDet.Cols - 1 Then
            txtGrd.Visible = False
            grdDet.col = 9  '?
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
Dim bStras As String
Dim eStr As String

    Select Case Index
        Case 0:   'delete
            If Len(grdDet.TextArray(grdDet.row * grdDet.Cols + 1)) <= 0 Then Exit Sub
            If MsgBox("Are you sure you want to DELETE the Allotment Date(s) From [" & grdDet.TextMatrix(grdDet.row, 1) & "] To [" & grdDet.TextMatrix(grdDet.rowsel, 1) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If

            If grdDet.row <= 0 Then Exit Sub

            gDB.BeginTrans
            For i = grdDet.row To grdDet.rowsel
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 2) & "' AND tour_id = " & grdDet.TextArray(i * grdDet.Cols + 11) & " AND group_id = " & grdDet.TextArray(i * grdDet.Cols + 12) & ""
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
            gDB.CommitTrans

            For i = grdDet.row To grdDet.rowsel
                If grdDet.Rows = grdDet.FixedRows + 1 Then
                    grdDet.Rows = grdDet.FixedRows + 2
                    grdDet.RemoveItem (grdDet.row)
                Else
                    grdDet.RemoveItem (grdDet.row)
                End If
            Next i
            grdDet.row = 1
            grdDet.col = 1
        
    End Select
End Sub


