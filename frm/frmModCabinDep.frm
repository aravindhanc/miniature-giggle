VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmModCabinDep 
   Caption         =   "View Cabin Allotments"
   ClientHeight    =   9225
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10950
   LinkTopic       =   "Form1"
   ScaleHeight     =   9225
   ScaleWidth      =   10950
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbSort 
      Height          =   315
      Left            =   3600
      TabIndex        =   17
      Text            =   "cmbSort"
      Top             =   1560
      Width           =   2055
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   315
      Left            =   5880
      TabIndex        =   16
      Top             =   1560
      Width           =   855
   End
   Begin VB.TextBox txt 
      Height          =   285
      Left            =   6960
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   645
      Width           =   2775
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   5400
      TabIndex        =   12
      Top             =   1080
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   75104259
      CurrentDate     =   39612
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   3600
      TabIndex        =   11
      Top             =   1080
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   75104259
      CurrentDate     =   39612
   End
   Begin VB.Frame Frame1 
      Caption         =   "View by"
      Height          =   975
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   2055
      Begin VB.OptionButton opt 
         Caption         =   "Ship"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton opt 
         Caption         =   "Allotment ID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.ComboBox cmbStat2 
      Height          =   315
      Left            =   2280
      TabIndex        =   7
      Text            =   "cmbStat2"
      Top             =   8760
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.ComboBox cmbSrch1 
      Height          =   315
      Left            =   3600
      TabIndex        =   4
      Text            =   "cmbSrch1"
      Top             =   150
      Width           =   2775
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   6600
      TabIndex        =   2
      Top             =   8760
      Width           =   1335
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   8160
      TabIndex        =   1
      Top             =   8760
      Width           =   1335
   End
   Begin VB.ComboBox cmbSrch2 
      Height          =   315
      Left            =   3600
      TabIndex        =   0
      Text            =   "cmbSrch2"
      Top             =   630
      Width           =   2775
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdDet 
      Height          =   6735
      Left            =   120
      TabIndex        =   3
      Top             =   1920
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   11880
      _Version        =   393216
      Cols            =   15
      AllowBigSelection=   0   'False
      AllowUserResizing=   3
      BandDisplay     =   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   15
      _Band(0).GridLinesBand=   2
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sort By:"
      Height          =   255
      Index           =   3
      Left            =   2280
      TabIndex        =   18
      Top             =   1590
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "To:"
      Height          =   255
      Left            =   5040
      TabIndex        =   14
      Top             =   1140
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Date Range:"
      Height          =   255
      Index           =   2
      Left            =   2520
      TabIndex        =   13
      Top             =   1140
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Index           =   0
      Left            =   2280
      TabIndex        =   6
      Top             =   180
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment:"
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   5
      Top             =   660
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
End
Attribute VB_Name = "frmModCabinDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$
Dim Loading As Boolean
Dim change As Boolean
' kt - 16082016 - APP-4181 Ships Cabin Selection table in inventory showing same ship twic
Const DISPLAYHEIGHT     As Integer = 3595
Const DISPLAYWIDTH      As Integer = 7575

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long


Private Sub FillGrid(OrderBy As Integer)
Dim i As Integer
Dim reply&

    If cmdMain(0).enabled = True Then
        reply& = MsgBox("Do you wish to save your changes?", vbYesNo, "Warning!")
        If reply& = vbYes Then
            Exit Sub
        End If
    End If
    
    If opt(3).Value = True Or cmbSrch2.ListIndex > -1 Then 'if an allotment_id has been found
        Call CLEARHGrid(grdDet, "Ship" & vbTab & "ID" & vbTab & "Date" & vbTab & "Day" & vbTab & "CabinID" & vbTab & "Cabin" & vbTab & "Guest" & vbTab & "GuestID" & vbTab & "Status" & vbTab & "StatusID" & vbTab & "Lock Out" & vbTab & "Res #")
        grdDet.Redraw = False
        grdDet.Rows = 1
        i = 0
        'need to insert opt values here!
        If opt(0).Value = True Then     'if view by allotment code
            txtSQL$ = "SELECT DISTINCT ShipName, " & _
                            "inventory_detail_cabin.allotment_id, " & _
                            "inventory_detail_cabin.allotment_date, " & _
                            "inventory_detail_cabin.CabinID, " & _
                            "Cabin.CabinName, " & _
                            "inventory_detail_cabin.statusID, " & _
                            "inventory_detail_cabin.GuestConfigOverride, " & _
                            "isnull(supplier_guest_config.guest_desc, '') as guest_Desc, " & _
                            "inventory_detail_cabin.trip_id, " & _
                            "case when Cabin.LockOut = 1 then 'Locked' else 'Unlocked' end as lockout " & _
                        "FROM inventory_detail_cabin " & _
                            "JOIN inventory ON inventory_detail_cabin.allotment_id = inventory.allotment_id " & _
                              " AND inventory.begin_date <= inventory_detail_cabin.allotment_date " & _
                              " AND inventory.end_date >= inventory_detail_cabin.allotment_date " & _
                            "JOIN Ship ON inventory.shipID = Ship.ShipID " & _
                            "JOIN Cabin ON inventory_detail_cabin.CabinID = Cabin.CabinID " & _
                            "LEFT JOIN supplier_guest_config ON inventory_detail_cabin.GuestConfigOverride = supplier_guest_config.guest_config_id " & _
                        "WHERE (inventory_detail_cabin.allotment_id = '" & cmbSrch2.List(cmbSrch2.ListIndex) & "' OR '" & cmbSrch2.List(cmbSrch2.ListIndex) & "' = '[All]')" & _
                        "AND inventory_detail_cabin.allotment_date >= '" & Format(DTPicker1.Value, gDateFmt) & "' " & _
                        "AND inventory_detail_cabin.allotment_date <= '" & Format(DTPicker2.Value, gDateFmt) & "' " & _
                        "AND inventory.inventory_id = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & _
                        " AND Ship.CabinSelection = 1" ' APP-4181
        ElseIf opt(3).Value = True Then 'if view by ship.
            txtSQL$ = "SELECT DISTINCT ShipName, " & _
                            "inventory_detail_cabin.allotment_id, " & _
                            "inventory_detail_cabin.allotment_date, " & _
                            "inventory_detail_cabin.CabinID, " & _
                            "Cabin.CabinName, " & _
                            "inventory_detail_cabin.statusID, " & _
                            "inventory_detail_cabin.GuestConfigOverride, " & _
                            "isnull(supplier_guest_config.guest_desc, '') as guest_Desc, " & _
                            "inventory_detail_cabin.trip_id, " & _
                            "case when Cabin.LockOut = 1 then 'Locked' else 'Unlocked' end as lockout " & _
                        "FROM inventory_detail_cabin " & _
                            "JOIN inventory ON inventory_detail_cabin.allotment_id = inventory.allotment_id " & _
                              " AND inventory.begin_date <= inventory_detail_cabin.allotment_date " & _
                              " AND inventory.end_date >= inventory_detail_cabin.allotment_date " & _
                            "JOIN Ship ON inventory.shipID = Ship.ShipID " & _
                            "JOIN Cabin ON inventory_detail_cabin.CabinID = Cabin.CabinID " & _
                            "LEFT JOIN supplier_guest_config ON inventory_detail_cabin.GuestConfigOverride = supplier_guest_config.guest_config_id " & _
                        "WHERE inventory.ShipID = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & _
                        " AND (inventory.CategoryID = " & cmbSrch2.ItemData(cmbSrch2.ListIndex) & " OR '" & FixQuote(cmbSrch2.List(cmbSrch2.ListIndex)) & "' = '[All]')" & _
                        " AND inventory_detail_cabin.allotment_date >= '" & Format(DTPicker1.Value, gDateFmt) & "' " & _
                        "AND inventory_detail_cabin.allotment_date <= '" & Format(DTPicker2.Value, gDateFmt) & "'" & _
                        " AND Ship.CabinSelection = 1" ' APP-4181
        End If
        Select Case OrderBy
        Case 1:
            txtSQL$ = txtSQL$ & "ORDER BY  ShipName, allotment_date, allotment_id, CabinName"
        Case 2:
            txtSQL$ = txtSQL$ & "ORDER BY  allotment_id, allotment_date, ShipName, CabinName"
        Case 3:
            txtSQL$ = txtSQL$ & "ORDER BY  allotment_date, allotment_id, ShipName, CabinName"
        Case 6:
            txtSQL$ = txtSQL$ & "ORDER BY  CabinName, allotment_date, allotment_id, ShipName "
        Case 8:
            txtSQL$ = txtSQL$ & "ORDER BY  guest_desc, allotment_date, allotment_id, ShipName, CabinName "
        Case 9:
            txtSQL$ = txtSQL$ & "ORDER BY  StatusID, allotment_date, allotment_id, ShipName, CabinName "
        Case 11:
            txtSQL$ = txtSQL$ & "ORDER BY  trip_id, allotment_date, allotment_id, ShipName, CabinName "
        End Select
        
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            'group breakdown
            Do While Not RECSET(1).EOF  'for all allotments for this departure
                i = i + 1
                grdDet.Rows = grdDet.Rows + 1
                grdDet.row = i
                grdDet.TextArray(i * grdDet.Cols + 1) = RECSET(1)("shipName")
                grdDet.TextArray(i * grdDet.Cols + 2) = RECSET(1)("allotment_id")
                grdDet.TextArray(i * grdDet.Cols + 3) = Format(RECSET(1)("allotment_date"), gDateFmt)
                grdDet.TextArray(i * grdDet.Cols + 4) = Format(RECSET(1)("allotment_date"), "ddd")
                grdDet.TextArray(i * grdDet.Cols + 5) = RECSET(1)("cabinID")
                grdDet.TextArray(i * grdDet.Cols + 6) = RECSET(1)("cabinName")
                grdDet.TextArray(i * grdDet.Cols + 7) = RECSET(1)("GuestConfigOverride")
                grdDet.TextArray(i * grdDet.Cols + 8) = RECSET(1)("guest_desc")
                grdDet.TextArray(i * grdDet.Cols + 9) = cmbStat2.List(RECSET(1)("statusID") - 1)
                grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(1)("statusID")
                grdDet.TextArray(i * grdDet.Cols + 11) = RECSET(1)("lockout")
                grdDet.TextArray(i * grdDet.Cols + 12) = RECSET(1)("trip_id")
                RECSET(1).MoveNext
            Loop  'go to next allotment
        End If
    Else    'no allotment_id found, clear grid
        Call CLEARHGrid(grdDet, "Ship" & vbTab & "ID" & vbTab & "Date" & vbTab & "Day" & vbTab & "CabinID" & vbTab & "Cabin" & vbTab & "Guest" & vbTab & "GuestID" & vbTab & "Status" & vbTab & "StatusID" & vbTab & "Lock Out" & vbTab & "Res #")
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
            Txt.Visible = True
            Txt.Text = RECSET(0)("description")
        End If
    Else
            Txt.Visible = False
    End If
    
    
End Sub

Public Sub cmbSrch1_Click()

    If opt(0).Value = True Then     'if view by allotment code
        txtSQL$ = "SELECT DISTINCT 0, allotment_id, description " & _
            "FROM inventory " & _
            "WHERE inventory_id = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & " AND allotment_id <> '0' and allotment_id not like '%-%' ORDER BY allotment_id"
    ElseIf opt(3).Value = True Then 'if view by ship.
        txtSQL$ = "SELECT DISTINCT CabinCategory.CabinCategoryID, CategoryName " & _
            "FROM ship " & _
            "JOIN deck on ship.ShipID = deck.ShipID " & _
            "JOIN cabin on deck.Deckid = cabin.DeckID " & _
            "JOIN CabinContract on Cabin.CabinID = CabinContract.CabinID " & _
            "JOIN CabinCategory on CabinContract.cabincategoryID = CabinCategory.CabinCategoryID " & _
            " WHERE ship.shipID = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & _
            " ORDER BY CategoryName"
    End If
    
    Call LoadBox_wText(cmbSrch2, txtSQL$, 0, "[All]")
    
End Sub

Private Sub cmbStat2_LostFocus()

    cmbStat2.Visible = False
    
End Sub

Private Sub cmdMain_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Public Sub cmdSearch_Click()
    
    If Loading Then Exit Sub
    Call FillGrid(cmbSort.ItemData(cmbSort.ListIndex))       'display grid

End Sub

Private Sub DTPicker1_Click()
    DTPicker2.Value = DTPicker1.Value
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
        
        gDB.BeginTrans
        For i = 1 To grdDet.Rows - 1
            txtSQL$ = "UPDATE inventory_detail_cabin " & _
                "SET statusID = " & grdDet.TextMatrix(i, 10) & _
                " WHERE allotment_id = '" & grdDet.TextMatrix(i, 2) & "' " & _
                " AND allotment_date = '" & Format(grdDet.TextMatrix(i, 3), gDateFmt) & "' " & _
                " AND cabinID = " & grdDet.TextMatrix(i, 5) & _
                " AND statusID NOT IN (2,3,4,5)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                Call MsgBox("Failed to update inventory. Possible illegal status change.  Please refresh screen", vbOKOnly, "Warning")
                gDB.RollbackTrans
                Exit Sub
            End If
        Next i
        
        gDB.CommitTrans
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        cmdMain(0).enabled = False
        Call FillGrid(cmbSort.ItemData(cmbSort.ListIndex))
        change = False
    Case 2:     'close
    
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()

    Call OKToAccessObject(308, prvRead, prvModify, prvDelete)
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
End Sub

Private Sub Form_Load()

    Loading = True
    Call InitForm(Me)
    Call PlaceForm(Me)
   'Allotment Details grid
   'suggest including a column with actual allotment_id in grid
   'as will be independent on every line
    grdDet.RowHeightMin = 285
    grdDet.Cols = 13              'Number of columns in table
    grdDet.ColWidth(0) = 200
    grdDet.ColWidth(1) = 1500       'ShipName
    grdDet.ColWidth(2) = 2500       'allotment_id
    grdDet.ColWidth(3) = 1200       'date
    grdDet.ColAlignment(4) = flexAlignLeftCenter 'Day
    grdDet.ColWidth(5) = 0        'CabinID
    grdDet.ColWidth(6) = 600        'CabinName
    grdDet.ColWidth(7) = 0        'GuestConfig
    grdDet.ColWidth(8) = 600        'Guest Description
    grdDet.ColWidth(9) = 1200        'status
    grdDet.ColWidth(10) = 0      'statusID
    grdDet.ColWidth(11) = 0   'Lockout
    grdDet.ColWidth(12) = 900      'trip id
    
    cmbSort.clear
    cmbSort.AddItem "Ship"
    cmbSort.ItemData(cmbSort.NewIndex) = 1
    cmbSort.AddItem "Allotment ID"
    cmbSort.ItemData(cmbSort.NewIndex) = 2
    cmbSort.AddItem "Date"
    cmbSort.ItemData(cmbSort.NewIndex) = 3
    cmbSort.AddItem "Cabin"
    cmbSort.ItemData(cmbSort.NewIndex) = 6
    cmbSort.AddItem "Guest Config"
    cmbSort.ItemData(cmbSort.NewIndex) = 8
    cmbSort.AddItem "Status"
    cmbSort.ItemData(cmbSort.NewIndex) = 9
    cmbSort.AddItem "Reservation #"
    cmbSort.ItemData(cmbSort.NewIndex) = 11
    cmbSort.ListIndex = 3
    
    cmbStat2.clear
    cmbStat2.AddItem "Available"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 1
    cmbStat2.AddItem "Processing"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 2
    cmbStat2.AddItem "Processing"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 3
    cmbStat2.AddItem "Booked"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 4
    cmbStat2.AddItem "Processing"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 5
    cmbStat2.AddItem "Blocked"
    cmbStat2.ItemData(cmbStat2.NewIndex) = 6
    
    opt(3).Value = True
        
    txtSQL$ = "SELECT DISTINCT ShipID, ShipName FROM Ship WHERE CabinSelection = 1 ORDER BY ShipName" ' APP-4181
    Call LoadBox_wText(cmbSrch1, txtSQL$, 0, "[None]")
    
    cmdMain(0).enabled = False
    Loading = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdDet_EnterCell()
Dim i As Integer

    If Loading Then Exit Sub
    If (Not prvModify And Not prvDelete) Then Exit Sub
    If Len(grdDet.TextMatrix(grdDet.row, 1)) = 0 Then Exit Sub
    If grdDet.col = 9 And grdDet.rowsel > 0 And (grdDet.TextMatrix(grdDet.row, 10) = 1 Or grdDet.TextMatrix(grdDet.row, 10) = 6) Then  'Status column
        cmbStat2.Left = grdDet.CellLeft + grdDet.Left
        cmbStat2.Top = grdDet.CellTop + grdDet.Top
        cmbStat2.width = grdDet.cellwidth
        cmbStat2.Visible = True
        Call ChooseText(cmbStat2, grdDet.Text)
    Else
        cmbStat2.Visible = False
    End If
    
End Sub

Private Sub grdDet_GotFocus()
    Call grdDet_EnterCell
End Sub

Private Sub grdDet_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        If grdDet.row >= 1 Then
            PopupMenu mnu(1)
        End If
    ElseIf Button = vbLeftButton Then
       'If grdDet.row = 1 Then
       '     Call FillGrid(grdDet.col)
       ' End If
    End If
End Sub

Private Sub cmbStat2_Click()
Dim i As Integer

    If (Not prvModify And Not prvDelete) Then Exit Sub
    
    For i = grdDet.row To grdDet.rowsel
        If (grdDet.TextMatrix(i, 10) = 1 And cmbStat2.ItemData(cmbStat2.ListIndex) = 6) _
            Or (grdDet.TextMatrix(i, 10) = 6 And cmbStat2.ItemData(cmbStat2.ListIndex) = 1) Then
            grdDet.TextMatrix(i, grdDet.col) = cmbStat2.Text
            grdDet.RowData(i) = cmbStat2.ItemData(cmbStat2.ListIndex)
            grdDet.TextMatrix(i, 10) = cmbStat2.ItemData(cmbStat2.ListIndex)
            cmdMain(0).enabled = True
        ElseIf grdDet.TextMatrix(i, 9) <> cmbStat2.Text Then
            Call MsgBox("Can not change status " & grdDet.TextMatrix(i, 9) & " to " & cmbStat2.Text & ".", vbOKOnly, "Warning")
            Exit Sub
        End If
    Next
        
End Sub



'Private Sub grdDet_Scroll()
'
'    cmbStat2.Visible = False
'
''        If grdDet.RowPos(grdDet.row) > 0 And grdDet.RowPos(grdDet.row) < DISPLAYHEIGHT Then
''            If grdDet.ColPos(grdDet.col) < DISPLAYWIDTH Then
''                cmbStat2.Left = grdDet.CellLeft + grdDet.Left
''                cmbStat2.Top = grdDet.CellTop + grdDet.Top
''                cmbStat2.Visible = True
''                cmbStat2.SetFocus
''            End If
''        End If
'
'
'End Sub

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
    clp$ = "Ship" & vbTab & "ID" & vbTab & "Date" & vbTab & "Day" & vbTab & "CabinID" & vbTab & "Cabin" & vbTab & "Guest" & vbTab & "GuestID" & vbTab & "Status" & vbTab & "StatusID" & vbTab & "Lock Out" & vbTab & "Res #"
    Call CLEARHGrid(grdDet, clp$)
    grdDet.Rows = 2
    grdDet.Redraw = True
    
    'Clear Grid
    'Change comboboxes
    Select Case Index
    Case 0: 'Allotment Code
        lbl(1).Visible = True
        cmbSrch2.Visible = True
        lbl(2).Visible = False
        lbl(0).Caption = "Inventory Pool:"
        lbl(1).Caption = "Allotment Code:"
'        cmbSrch1.clear
        txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
        Call LoadBox(cmbSrch1, txtSQL$, 0)
    
    Case 3: 'Ship
        lbl(0).Caption = "Ship:"
        lbl(1).Caption = "Category:"
        lbl(1).Visible = True
        cmbSrch2.Visible = True
        cmbSrch1.clear
        txtSQL$ = "SELECT DISTINCT ShipID, ShipName FROM Ship WHERE CabinSelection = 1 ORDER BY ShipName" ' APP-4181
        Call LoadBox(cmbSrch1, txtSQL$, 0)
    
    End Select
    
End Sub

Private Sub allotmnu_Click(Index As Integer)
Dim i As Integer
Dim dBeg_date As Date
Dim dEnd_date As Date
Dim bStras As String
Dim eStr As String
Dim smp As VB6MousePointer
Dim change As Boolean
    On Error GoTo AC_ERR

    Select Case Index
    Case 0:   'delete
 
        If (Not prvDelete) Then GoTo AC_END
        If Len(grdDet.TextArray(grdDet.row * grdDet.Cols + 1)) <= 0 Then GoTo AC_END
        If MsgBox("Are you sure you want to DELETE the Allotment Date(s) From [" & grdDet.TextMatrix(grdDet.row, 3) & "] To [" & grdDet.TextMatrix(grdDet.rowsel, 3) & "] and cabins " & grdDet.TextMatrix(grdDet.row, 6) & " to " & grdDet.TextMatrix(grdDet.rowsel, 6) & " ?", vbYesNo, GetAppTitle) = vbNo Then GoTo AC_END
        If grdDet.row <= 0 Then GoTo AC_END

        change = False
        smp = GetMousePointer
        SetMousePointer vb6Hourglass

        gDB.BeginTrans
        For i = grdDet.row To grdDet.rowsel
            If CLng(grdDet.TextMatrix(i, 12)) = 0 And CLng(grdDet.TextMatrix(i, 10)) = 1 Then
                txtSQL$ = "DELETE inventory_detail_cabin " & _
                    "WHERE allotment_id = '" & grdDet.TextArray(i * grdDet.Cols + 2) & "' " & _
                    "AND allotment_date = '" & Format(grdDet.TextArray(i * grdDet.Cols + 3), gDateFmt) & "' " & _
                    "AND cabinID = " & grdDet.TextArray(i * grdDet.Cols + 5) & _
                    "AND statusID NOT IN (2,3,4,5) " & _
                    "AND not exists (SELECT * FROM fit_Trip_detail_supplier ftds " & _
                        "WHERE ftds.CabinID = inventory_detail_cabin.CabinID " & _
                        "AND ftds.pool_code = inventory_detail_cabin.allotment_id " & _
                        "AND convert(datetime, convert(varchar(12), ftds.detail_Date)) <= inventory_detail_cabin.allotment_date " & _
                        "AND dateadd(d, no_days, convert(datetime, convert(varchar(12), ftds.detail_Date))) > inventory_detail_cabin.allotment_date)"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    GoTo AC_END
                End If
                change = True
            ElseIf CLng(grdDet.TextMatrix(i, 10)) = 2 Or CLng(grdDet.TextMatrix(i, 10)) = 3 Or CLng(grdDet.TextMatrix(i, 10)) = 5 Then
                Call MsgBox("Can not delete Cabin " & grdDet.TextMatrix(i, 6) & " for " & grdDet.TextMatrix(i, 2) & " on " & grdDet.TextMatrix(i, 3) & " as this Cabin is being processed.", vbOKOnly, "Warning")
            Else
                Call MsgBox("Can not delete Cabin " & grdDet.TextMatrix(i, 6) & " for " & grdDet.TextMatrix(i, 2) & " on " & grdDet.TextMatrix(i, 3) & "  as this Cabin has been booked", vbOKOnly, "Warning")
            End If
        Next i
        
        gDB.CommitTrans
        If change = True Then
            grdDet.row = 1
            grdDet.col = 1
            Call cmdSearch_Click
        End If

    End Select
    
AC_END:
    SetMousePointer smp
    Exit Sub
    
AC_ERR:
    GoTo AC_END
End Sub

