VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmTourPlan 
   Caption         =   "Tour Planning"
   ClientHeight    =   6570
   ClientLeft      =   1755
   ClientTop       =   1545
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   ScaleHeight     =   6570
   ScaleWidth      =   10425
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3480
      TabIndex        =   21
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Modify"
      Height          =   615
      Index           =   2
      Left            =   7200
      TabIndex        =   20
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Build"
      Height          =   615
      Index           =   1
      Left            =   6440
      TabIndex        =   19
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Modify"
      Height          =   615
      Index           =   5
      Left            =   5680
      TabIndex        =   17
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Build"
      Height          =   615
      Index           =   4
      Left            =   4920
      TabIndex        =   16
      Top             =   240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   0
      Left            =   8040
      Picture         =   "frmTourPlan.frx":0000
      TabIndex        =   14
      Top             =   240
      Width           =   615
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   5880
      TabIndex        =   13
      Tag             =   "# rows"
      Top             =   1680
      Width           =   2055
   End
   Begin VB.ComboBox cmbGroup 
      Height          =   315
      Left            =   1440
      TabIndex        =   12
      Text            =   "cmbGroup"
      Top             =   960
      Width           =   1935
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   1440
      TabIndex        =   11
      Text            =   "cmbSeason"
      Top             =   240
      Width           =   1935
   End
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   1440
      TabIndex        =   10
      Text            =   "cboTour"
      Top             =   600
      Width           =   1935
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   3
      Left            =   4080
      Picture         =   "frmTourPlan.frx":13E9EA
      Style           =   1  'Graphical
      TabIndex        =   6
      Tag             =   "Packages"
      Top             =   240
      Width           =   615
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   3
      Left            =   1440
      TabIndex        =   4
      Top             =   1320
      Width           =   1935
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdTourPlan 
      Height          =   4335
      Left            =   240
      TabIndex        =   1
      Top             =   2040
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7646
      _Version        =   393216
      Cols            =   7
      FixedCols       =   6
      BackColorFixed  =   -2147483629
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   7
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   1680
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   8493
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Plan"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Inventory"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Packages"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      Caption         =   "Coach Inventory"
      Height          =   495
      Left            =   6480
      TabIndex        =   18
      Top             =   990
      Width           =   1335
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      Caption         =   "Messages"
      Height          =   495
      Left            =   7920
      TabIndex        =   15
      Top             =   990
      Width           =   855
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Season"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      Caption         =   "Hotel Inventory"
      Height          =   495
      Left            =   4920
      TabIndex        =   8
      Top             =   990
      Width           =   1335
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Caption         =   "Packages"
      Height          =   495
      Left            =   3900
      TabIndex        =   7
      Top             =   990
      Width           =   975
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Package"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Group"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour Series"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Groups"
      Index           =   1
      Begin VB.Menu grpmnu 
         Caption         =   "&Add Group"
         Index           =   0
      End
      Begin VB.Menu grpmnu 
         Caption         =   "&Delete Group"
         Index           =   1
      End
      Begin VB.Menu grpmnu 
         Caption         =   "&Modify Group"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add Tour Series"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Tour Series"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Tour Series"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Notations"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Messages"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Inventory"
      Index           =   3
      Begin VB.Menu invmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu invmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu invmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
      Begin VB.Menu invmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu invmnu 
         Caption         =   "&Build "
         Index           =   4
         Begin VB.Menu buildmnu 
            Caption         =   "&Variation Inventory"
            Index           =   0
         End
         Begin VB.Menu buildmnu 
            Caption         =   "&Coach Inventory"
            Index           =   1
         End
         Begin VB.Menu buildmnu 
            Caption         =   "Supplier Inventory"
            Index           =   2
         End
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   4
   End
End
Attribute VB_Name = "frmTourPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    Dim txtSQL$
    Select Case Index
    Case 0:     'messages
    'bring up message form
    'message form to include option to send tour by:
    '   tour departure date
    '   specific date item
    LoadVBForm frmBooking
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(frmBooking.cmbSeason, txtSQL$, 0)
    frmBooking.cmbSeason.ListIndex = cmbSeason.ListIndex
    txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE season = " & cmbSeason.ListIndex & " ORDER BY description"
    Call LoadBox(frmBooking.lstTour, txtSQL$, 0)
    frmBooking.lstTour.ListIndex = cmbTour.ListIndex
    frmBooking.Show vbModal
    
    Case 1:     'add coach inventory
    
    frmAddInvDep.Show vbModal
    
    Case 2:     'modify coach inventory
    
    frmModInvDep.Show vbModal
        
    Case 3:     'packages
    LoadVBForm frmPackage
    frmPackage.Tag = Me.Tag
    'attempt to find all packages where package_id = tour.package_id
    frmPackage.Show vbModal
    
    Case 4:     'add hotelinventory
    
    frmAddHotelDep.Show vbModal
    'Load frmInv
    'attempt to find relevant inventory
    'frmInv.Show vbModal
    
    Case 5:     'modify hotel inventory
    
    frmModHotelDep.Show vbModal
    
    
    End Select
    
End Sub

Private Sub buildmnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'build variation inventory
        'new form to build variation
        'must have ability to create inventory items
        'across all packages in tour, by departure date
    Case 1:     'build coach inventory
        'new form to build coach inventory
        'must have ability to create inventory items
        'across all departure dates
    Case 2:     'build supplier inventory
        'new form to build supplier inventory
        'this should be an automated function which will
        'recognise the inventory in the tour and create
        'all associated inventory items.
        'should this function be run, it should delete
        'all existing inventory other than that created by
        'the build variation and build coach funtions
        'above and rebuild the entire inventory for the
        'tour.
        'the user will need to input the package id's,
        'default inventory for all vendors, departure dates
        'where these vary, and what the variation is.
        'Significant warning of this should be issued to
        'the user.
        'in building the inventory, it should update a new
        'departure date field in the inventory_detail
        'or inventory record - haven't decided which
    End Select
    
End Sub

Private Sub cmbGroup_Change()
    
    grdTourPlan.clear
    
End Sub

Private Sub cmbTour_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT distinct group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " ORDER BY group_desc"   'kc TP
    Call LoadBox(cmbGroup, txtSQL$, 0) 'kc TP
    
End Sub

Private Sub cmbSeason_Click()
    Dim txtSQL$
    txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & "  AND group_id > 0 ORDER BY description"   'kc TP
    Call LoadBox(cmbTour, txtSQL$, 0) 'kc TP

End Sub

Private Sub flemnu_Click(Index As Integer)
    Dim rcom$
    Dim cib         As New clsInputBox
    Dim m           As VbMsgBoxResult
    
    Select Case Index
    Case 0: 'open
    'need to clear all comboboxes and grid upon opening a new tour.
        With cib
            .BoxCaption = "Open Tour"
            .BoxPromptText = "Enter Tour Number:"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
            If m = vbCancel Then Exit Sub
        End With
        If Val(rcom$) <> "0" Then
            Call loadTours(Trim$(rcom$), 1)
        End If
        
    Case 1: 'find
        With cib
            .BoxCaption = "Find Tour"
            .BoxPromptText = "Enter Find Text:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
            If m = vbCancel Then Exit Sub
        End With
        If rcom$ <> "" Then
            Call loadTours(Trim$(rcom$), 2)
        End If
    Case 3: 'close
    End Select
    
End Sub
Private Sub Form_Activate()
    Loading = False
    On Error Resume Next
    
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.grpmnu(0).enabled = prvModify
    Me.grpmnu(2).enabled = prvModify
    Me.grpmnu(1).enabled = prvDelete
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(2).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.invmnu(0).enabled = prvModify
    Me.invmnu(1).enabled = prvDelete
    Me.invmnu(2).enabled = prvModify
    Me.invmnu(4).enabled = prvModify
    Me.btnsel(1).enabled = prvModify
    Me.btnsel(2).enabled = prvModify
    Me.btnsel(4).enabled = prvModify
    Me.btnsel(5).enabled = prvModify
    
End Sub
Private Sub Form_Load()
    Dim txtSQL$
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    grdTourPlan.FixedRows = 1
    grdTourPlan.FixedCols = 6
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grpmnu_Click(Index As Integer)

    Select Case Index
    Case 0: 'Add Group
    Case 1: 'Delete Group
    Case 2: 'Modify Group
    End Select

End Sub
Private Sub loadTours(ByVal findTxt$, ByVal srch_code As Integer)
Dim txtSQL$
    
    cmbTour.clear
    If srch_code = 1 Then   'Open
        txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description, season FROM tour WHERE tour_id = " & Val(findTxt$) 'kc TP
    Else        'Find
        txtSQL$ = "SELECT DISTINCT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description, season FROM tour WHERE description LIKE '%" & FixQuote(findTxt$) & "%' AND season = " & cmbSeason.ListIndex  'kc TP
    End If
    Call LoadBox(cmbTour, txtSQL$, 0)
   
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim rval%
Dim stDate As String, endDate As String
Dim txtSQL$, lstStr$, msgtype$, txtvar$
Dim txtSupplier$, txtName$, txtAddress$
Dim prevSup As Long
Dim msg As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim clp$
Dim rcom$

    Select Case Index
    Case 0:   'add tour series
        LoadVBForm frmTourDep
        frmTourDep.Tag = Me.Tag
        frmTourDep.Show vbModal
        Call loadTours(frmTourDep.txtItem.Text, 0)
        If gCHANGE = True Then
            grdTourPlan.Cols = 3
            grdTourPlan.Rows = 2
'            Fra.Refresh
        End If

        gCHANGE = False
        Unload frmTourDep
        txtSQL$ = "SELECT DISTINCT tour_id, tour_id as tr_id, description, creation_date, creator_id FROM tour WHERE tour_id = " & Me.tagData
'kctest        Fra.Refresh

     
     Case 1:   'Delete tour series
        If cmbTour.ListIndex < 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE this Tour [No " & Format(cmbTour.Text) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        txtSQL$ = "DELETE FROM tour WHERE tour_id = " & mId(Trim$(cmbTour.Text), 1, InStr(1, cmbTour.Text, "-") - 1)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        cmbTour.clear
        cmbGroup.clear
        'zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz
        'lstPack.ListItems.clear
     
    Case 2:   'Modify tour series
        If cmbTour.ListIndex < 0 Then Exit Sub
        gMODIFY = True
        LoadVBForm frmTourDep
        frmTourDep.Tag = Me.Tag
        Me.tagData = mId(cmbTour.ItemData(cmbTour.ListIndex), 1, InStr(1, cmbTour.List(cmbTour.ListIndex), "-") - 1)
        frmTourDep.txtID.Text = Me.tagData
        frmTourDep.txtItem.Text = mId(cmbTour.List(cmbTour.ListIndex), InStr(1, cmbTour.List(cmbTour.ListIndex), "-") + 2, Len(cmbTour.List(cmbTour.ListIndex)))
'kc TP        txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & CInt(me.tagdata)
        txtSQL$ = "SELECT DISTINCT group_id, group_desc, season FROM tour WHERE tour_id = " & CInt(Me.tagData)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'            If Not vb6IsNull(RECSET(0)("season")) Then frmTourDep.cmbSeason.ListIndex = RECSET(0)("season")   'kc TP
'            For i = 0 To RECSET(0).RecordCount - 1
'                frmTourDep.lstGroup.AddItem RECSET(0)("group_desc")
'                frmTourDep.lstGroup.ItemData(frmTourDep.lstGroup.NewIndex) = RECSET(0)("group_id")
'                RECSET(0).MoveNext
'            Next i
        End If
        frmTourDep.tagData = Trim$(Me.tagData)
        frmTourDep.Show vbModal
        gMODIFY = False
        Unload frmTourDep
        cmbTour_Click
                
    Case 4:    'notations
        If Len(Trim$(cmbTour.Text)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = cmbTour.ItemData(cmbTour.ListIndex)
            frmNotation.lbl(1).Tag = "T"
            frmNotation.Caption = frmNotation.Caption & " for [Tour #" & frmNotation.tagData & "]"     'Title captions
            frmNotation.Show vbModal
          Else
            LoadVBForm frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = 0
            frmNotation.Show vbModal
        End If

    Case 5:    'message
        LoadVBForm frmMessage
        'Tag with tour indicator and tour_id
        frmMessage.lbl(0).Tag = "T"
        frmMessage.tagData = cmbTour.ItemData(cmbTour.ListIndex)
        'kc  may also want to attach actual options to send
        '    specific letter types and update the message archive.
        'this may actually need to be a form
        'allow selection of any vendor
        'if a vendor is selected on this screen, populate
        'selection screen with the vendor details and
        'allotment and allotment dates with departure
        'date options.
        With cib
            .BoxCaption = "Find Supplier"
            .BoxPromptText = "Select rows to send messages for:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            frmMessage.Show vbModal
        End If
    End Select

End Sub

Private Sub TabStrip1_Click()
    Select Case TabStrip1.SelectedItem.Index
    Case 1:     'Tour Plan
        grdTourPlan.clear
        grdTourPlan.row = 1     'position cursor in upper
        grdTourPlan.col = 1     'left cell
        Call FillPlan
        
    Case 2:     'Tour Inventory
        grdTourPlan.clear
        grdTourPlan.row = 1     'position cursor in upper
        grdTourPlan.col = 1     'left cell
        Call FillInv

    Case 3:     'Tour Packages
        grdTourPlan.clear
        grdTourPlan.row = 1     'position cursor in upper
        grdTourPlan.col = 1     'left cell
        Call FillPack

    End Select
End Sub
Private Sub FillPack()
'  This subroutine will populate the grid with the Packages
'   in this Tour
Dim rcds&, clp$, txtSQL$
Dim i As Integer, j As Integer

    'setup grid headings

    grdTourPlan.Cols = 6   'set # columns in grid
    grdTourPlan.ColWidth(0) = 1000
    grdTourPlan.ColWidth(1) = 500
    grdTourPlan.ColWidth(2) = 850
    grdTourPlan.ColWidth(3) = 1200
    grdTourPlan.ColWidth(4) = 1000
    grdTourPlan.ColWidth(5) = 2500
    
    'Setup column headers for departure dates
    clp$ = "Package_ID" & vbTab & "Description" & vbTab & "Precursor"
    txtSQL$ = "SELECT distinct group_desc, group_id, tour_id FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND season = " & cmbSeason.ListIndex & " order by group_desc"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        i = grdTourPlan.Cols
        Do Until RECSET(0).EOF
            clp$ = clp$ & " " & vbTab & RECSET(0).fields(0).Value
            grdTourPlan.Cols = grdTourPlan.Cols + 1
            grdTourPlan.ColData(i) = RECSET(0).fields(1).Value
            RECSET(0).MoveNext
        Loop
    End If
    Call CLEARGrid(grdTourPlan, clp$)

    'SQL to retrieve relevant data
    
    txtSQL$ = "SELECT distinct package_id, pckg_description, precursor from tour_board_view WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex) & " AND season = " & cmbSeason.ListIndex & " ORDER BY precursor desc"
    'fill grid
    rcds& = ATTEMPT(0, QUERY, txtSQL, False)
    If rcds& <= 0 Then
        GoTo errLG
    End If
    RECSET(0).MoveFirst
    'resize grid rows
    grdTourPlan.Rows = rcds& + 1
    Text1.Text = grdTourPlan.Rows
    'load grid, the first value is an ID and entered into to RowData Property
    j = grdTourPlan.FixedRows
    Do Until RECSET(0).EOF      'Each record in the recordset represents a Row in the Grid
        'kc if day is not in day range as determined from tour table don't include in grid.....
        
        If Not vb6IsNull(RECSET(0).fields(0).Value) Then
            grdTourPlan.RowData(j) = RECSET(0).fields(0).Value
        Else
            grdTourPlan.RowData(j) = 0
        End If
        For i = 0 To RECSET(0).fields.count - 1         'Each field in the recordset represents a Col in the Grid
            If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                If RECSET(0).fields(i).Type = adDBTimeStamp Then
                    grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, gDateFmt)
                ElseIf RECSET(0).fields(i).Type = adCurrency Then
                    grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, "###0.00;-###0.00")
                ElseIf IsNumeric(RECSET(0).fields(i).Value) Then
                    grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                Else
                    grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                End If
            Else
                grdTourPlan.TextMatrix(j, i) = ""
            End If
        Next i
        RECSET(0).MoveNext
        j = j + 1
    Loop

errLG:
    'display first row
    grdTourPlan.TopRow = 1

    'make first data cell the active cell
    grdTourPlan.row = 1
    grdTourPlan.col = 1
    
End Sub
Private Sub FillInv()
'  This subroutine will populate the grid with the Tour Plan board
Dim rcds&, clp$, txtSQL$
Dim i As Integer, j As Integer

    'setup grid headings

    grdTourPlan.Cols = 8   'set # columns in grid
    grdTourPlan.FixedCols = grdTourPlan.Cols - 1
    'fixed columns
    grdTourPlan.ColWidth(0) = 600      'Actual Date
    grdTourPlan.ColWidth(1) = 800       'Time
    grdTourPlan.ColWidth(2) = 50         'Supplier ID
    grdTourPlan.ColWidth(3) = 1200      'Supplier type
    grdTourPlan.ColWidth(4) = 1000      'Pool/Allotment code
    grdTourPlan.ColWidth(5) = 2500      'Name
    grdTourPlan.ColWidth(6) = 1000      'Actual Date
    'Non fixed columns
    grdTourPlan.ColWidth(7) = 1000      'group column
    
    'Setup column headers for departure dates
    clp$ = "Day" & vbTab & "Time" & vbTab & "Supplier ID" & vbTab & "Supplier Type" & vbTab & "Allotment" & vbTab & "Name" & vbTab & "Actual Date"
    txtSQL$ = "SELECT distinct group_desc, group_id, tour_id FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND season = " & cmbSeason.ListIndex & " AND group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex) & "order by group_desc"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        i = grdTourPlan.Cols - 1
        Do Until RECSET(0).EOF
            clp$ = clp$ & " " & vbTab & RECSET(0).fields(0).Value
            grdTourPlan.Cols = grdTourPlan.Cols + 1
            grdTourPlan.ColData(i) = RECSET(0).fields(1).Value
            i = i + 1
            RECSET(0).MoveNext
        Loop
        If grdTourPlan.Cols > grdTourPlan.FixedCols + 1 Then
            grdTourPlan.Cols = grdTourPlan.Cols - 1
        End If
    End If
    Call CLEARGrid(grdTourPlan, clp$)
  
    'SQL to retrieve relevant data
    
    txtSQL$ = "SELECT distinct actual_day, start_time, supplier_id, supp_type_desc, pool_code, name, actual_date FROM tour_board_view WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex) & " AND season = " & cmbSeason.ListIndex & " ORDER BY actual_date, start_time, supp_type_desc"
    'fill grid
    rcds& = ATTEMPT(0, QUERY, txtSQL, False)
    If rcds& <= 0 Then
        GoTo errLG
    End If
    RECSET(0).MoveFirst
    'resize grid rows
    grdTourPlan.Rows = rcds& + 1
    Text1.Text = grdTourPlan.Rows
    'load grid, the first value is an ID and entered into to RowData Property
    j = grdTourPlan.FixedRows
    Do Until RECSET(0).EOF      'Each record in the recordset represents a Row in the Grid
        If Not vb6IsNull(RECSET(0).fields(0).Value) Then
            grdTourPlan.RowData(j) = RECSET(0).fields(0).Value
        Else
            grdTourPlan.RowData(j) = 0
        End If
        'Column Index = 0 is not skipped
        For i = 0 To RECSET(0).fields.count - 1         'Each field in the recordset represents a Col in the Grid
            If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                If RECSET(0).fields(i).Type = adDBTimeStamp Then
                    grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, gDateFmt)
                ElseIf RECSET(0).fields(i).Type = adCurrency Then
                    grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, "###0.00;-###0.00")
                ElseIf IsNumeric(RECSET(0).fields(i).Value) Then
                    grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                Else
                    grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                End If
            Else
                grdTourPlan.TextMatrix(j, i) = ""
            End If
        Next i
        RECSET(0).MoveNext
        j = j + 1
    Loop
    'new loop to populate non fixed columns.
    'each column represents a group
    'each group must give the inventory for that allotment on that day
    For i = grdTourPlan.FixedCols To grdTourPlan.Cols - 1    'loop through each group in tour
        For j = grdTourPlan.FixedRows To grdTourPlan.Rows - 1   'loop through each package layout item
        
        txtSQL$ = "SELECT current_allotment from inventory_view where allotment_id = '" & grdTourPlan.TextMatrix(j, 4) & "' AND allotment_date = '" & Format(grdTourPlan.TextMatrix(j, 6), gDateFmt) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                RECSET(0).MoveFirst
                Do Until RECSET(0).EOF
                    grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(0).Value
                    RECSET(0).MoveNext
                Loop
            End If
        Next j
    Next i
    
    'grd.Redraw = True
 
    'Loop to add individual row items

errLG:
    'display first row
    grdTourPlan.TopRow = 1

    'make first data cell the active cell
    grdTourPlan.row = 1
    grdTourPlan.col = 1

'kc
End Sub
Private Sub FillPlan()
'  This subroutine will populate the grid with the Tour Plan board
Dim rcds&, clp$, txtSQL$
Dim i As Integer, j As Integer, x As Integer

    'setup grid headings

    grdTourPlan.Cols = 6   'set # columns in grid
    grdTourPlan.ColWidth(0) = 1000      'Actual Date
    grdTourPlan.ColWidth(1) = 500       'Time
    grdTourPlan.ColWidth(2) = 850       'Supplier ID
    grdTourPlan.ColWidth(3) = 1200      'Supplier Type
    grdTourPlan.ColWidth(4) = 1000      'Allotment Code
    grdTourPlan.ColWidth(5) = 2500      'Name
    
    'Setup column headers for departure dates
    clp$ = "Date " & vbTab & "Time" & vbTab & "Supplier ID" & vbTab & "Supplier Type" & vbTab & "Allotment" & vbTab & "Name"
    txtSQL$ = "SELECT distinct tour.pckg_description, package_header.package_id, tour_id FROM tour, package_header WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND tour.season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " AND package_header.package_id = tour.package_id order by tour.pckg_description"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        i = grdTourPlan.Cols
        Do Until RECSET(0).EOF
            grdTourPlan.Cols = grdTourPlan.Cols + 1
            clp$ = clp$ & " " & vbTab & RECSET(0).fields(0).Value
            grdTourPlan.ColData(i) = RECSET(0).fields(1).Value
            i = i + 1
            RECSET(0).MoveNext
        Loop
    End If
    Call CLEARGrid(grdTourPlan, clp$)
  
    'SQL to retrieve relevant data
    
    txtSQL$ = "SELECT DISTINCT actual_date, start_time, supplier_id, supp_type_desc, pool_code, name, package_id from tour_board_view WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id = " & cmbGroup.ItemData(cmbGroup.ListIndex) & " AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " ORDER BY actual_date, start_time, supplier_id, package_id"
    'fill grid
    rcds& = ATTEMPT(0, QUERY, txtSQL, False)
    If rcds& <= 0 Then
        GoTo errLG
    End If
    RECSET(0).MoveFirst
    'resize grid rows
    grdTourPlan.Rows = rcds& + 1
    Text1.Text = grdTourPlan.Rows
    'load grid, the first value is an ID and entered into to RowData Property
    j = grdTourPlan.FixedRows
    x = grdTourPlan.FixedCols + 1
    Do Until RECSET(0).EOF      'Each record in the recordset represents a Row in the Grid
        If Format(RECSET(0).fields(0).Value, gDateFmt) = grdTourPlan.TextMatrix(j - 1, 0) And RECSET(0).fields(1).Value = grdTourPlan.TextMatrix(j - 1, 1) And RECSET(0).fields(2).Value = grdTourPlan.TextMatrix(j - 1, 2) And RECSET(0).fields(4).Value = grdTourPlan.TextMatrix(j - 1, 4) Then
            'need to be in the right column
            '*** needs to be further refined as this does not accurately reflect the correct tour.
            grdTourPlan.TextMatrix(j - 1, x) = "X"
            x = x + 1   'increment to next column
        Else
            x = grdTourPlan.FixedCols + 1  'reset pointer to group columns
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                grdTourPlan.RowData(j) = RECSET(0).fields(0).Value
            Else
                grdTourPlan.RowData(j) = 0
            End If
            'Column Index = 0 is always skipped
            For i = 0 To RECSET(0).fields.count - 2 'don't include package_id         'Each field in the recordset represents a Col in the Grid
                If grdTourPlan.ColSel > 5 Then
                    grdTourPlan.TextMatrix(j, i) = "X"
                Else
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        If RECSET(0).fields(i).Type = adDBTimeStamp Then
                            grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, gDateFmt)
                        ElseIf RECSET(0).fields(i).Type = adCurrency Then
                            grdTourPlan.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, "###0.00;-###0.00")
                        ElseIf IsNumeric(RECSET(0).fields(i).Value) Then
                            grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                        Else
                            grdTourPlan.TextMatrix(j, i) = RECSET(0).fields(i).Value
                        End If
                    Else
                        grdTourPlan.TextMatrix(j, i) = ""
                    End If
                End If
            Next i
            j = j + 1
        End If
        RECSET(0).MoveNext
    Loop
    'new loop to populate non fixed columns.
    'each column represents a group
    'each group must give the inventory for that allotment on that day
'    For i = grdTourPlan.FixedCols + 1 To grdTourPlan.Cols - 1    'loop through each group in tour
'        For j = grdTourPlan.FixedRows To grdTourPlan.Rows - 1   'loop through each package layout item
'           txtSQL$ = "SELECT package_header.package_id from package_header, package_detail_supplier where package_header.package_id = " & grdTourPlan.ColData(i) & " And package_detail_supplier.package_id = package_header.package_id"
'            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'                RECSET(0).MoveFirst
'                Do Until RECSET(0).EOF
'                    grdTourPlan.TextMatrix(j, i) = "X"
'                    RECSET(0).MoveNext
'                Loop
'            End If
'        Next j
'    Next i
    
    'grd.Redraw = True
 
    'Loop to add individual row items
'kc
   

errLG:
    'display first row
    grdTourPlan.TopRow = 1
    'make first data cell the active cell
    grdTourPlan.row = 1
    grdTourPlan.col = 1
End Sub

Sub CLEARGrid(grd As MSHFlexGrid, clp$)
    'Def: Clears the Contents of the Cells in a MSFlexGrid
    'Input
    'grd: Name of the MSHFlexGrid
    'clp$: Tab Delimited String used as a header string
Dim i As Integer

    grd.clear
    
    'Paste Headers into row 0
    grd.row = 0
    grd.rowsel = grd.Rows - 1
    grd.col = 0
    grd.ColSel = grd.Cols - 1
    grd.clip = clp$
    
    'Clear RowData property
    For i = 0 To grd.Rows - 1
        grd.RowData(i) = 0
    Next i
    
    'position on the first non-fixed cell
    grd.ColSel = grd.FixedCols
    grd.rowsel = grd.FixedRows
    
End Sub
