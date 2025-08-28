VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmItinChg 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itinerary Change"
   ClientHeight    =   9675
   ClientLeft      =   975
   ClientTop       =   615
   ClientWidth     =   12315
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "FrmItinChg.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9675
   ScaleWidth      =   12315
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtTourSeries 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   8280
      TabIndex        =   4
      Top             =   9240
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   1935
      Index           =   1
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   7200
      Width           =   12105
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   6615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12135
      _ExtentX        =   21405
      _ExtentY        =   11668
      _Version        =   393216
      SelectionMode   =   1
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   3
      Left            =   11040
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   9240
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   6840
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu ldrmnu 
         Caption         =   "&Add "
         Index           =   0
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu ldrmnu 
         Caption         =   "&Modify "
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Itinerary &List"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmItinChg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading         As Integer
Dim CountryNode     As MSComctlLib.Node
Dim CityNode        As MSComctlLib.Node
Dim ctrlState       As Boolean
Dim leftButtonState As Boolean

Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub edtmnu_Click(Index As Integer)
    
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If
    End Select

End Sub
Private Sub flemnu_Click(Index As Integer)
    Select Case Index
        Case 3:     'exit
            Unload Me
    End Select
End Sub

Private Sub Form_Activate()
Dim txtSQL As String
Dim rcds&

    If Not Loading Then Exit Sub
    
    grd.Cols = 5
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 600
    grd.ColAlignment(1) = flexAlignLeftTop
    grd.ColWidth(2) = 1200
    grd.ColAlignment(2) = flexAlignLeftTop
    grd.ColWidth(3) = 10000
    grd.ColAlignment(3) = flexAlignLeftTop
    grd.ColWidth(4) = 0     'pgh Flag for selecting multiple rows.
    
    grd.TextMatrix(0, 1) = "Day"
    grd.TextMatrix(0, 2) = "Departure Date"
    grd.TextMatrix(0, 3) = "Itinerary"

    Loading = False
    
    'Clear out any prior changes which have been logged
    txtSQL = "DELETE FROM dbo.package_detail_itin_changes " & _
            "WHERE package_id = " & Me.Tag & " AND usr_id = '" & FixQuote(gUSRID) & "'"
    rcds& = ATTEMPT(0, TRANSACTION, txtSQL$, True)
    
    'load travel leaders
    Call LoadIT

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    'ctrl-c key for copying
    If Shift = 2 Then  'ctrl key
        If KeyCode = 67 Then   'C character
            Call edtmnu_Click(0)
        End If
    End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

    If TypeOf Screen.ActiveControl Is TextBox Then
        KeyAscii = 0
    End If

End Sub

Private Sub Form_Load()
    Loading = True
    gCHANGE = False
    Call PlaceForm(Me)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    'Mass Update related tours?
    'Ask question if an item has changed and the package is part of a tour series
    If gCHANGE = True And CInt(txtTourSeries.Text) < 2 Then
        If MsgBox("Would you like to update related tours/variations?", vbYesNo, GetAppTitle) = vbYes Then
            Load frmPckgsUpdate
            frmPckgsUpdate.Tag = Me.Tag
            frmPckgsUpdate.txtModType.Text = "Manage Change Itinerary"
            frmPckgsUpdate.Show vbModal
        End If
    End If
End Sub

Private Sub grd_Click()
Dim txtSQL$
Dim currRow
Dim currRowSel
Dim i As Integer
Dim j As Integer

    If Len(grd.TextMatrix(grd.row, 1)) > 0 Then
        txtSQL$ = "SELECT itin_change"
        txtSQL$ = txtSQL$ & " FROM dbo.package_detail_change"
        txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & ""
        txtSQL$ = txtSQL$ & " AND day = " & grd.TextMatrix(grd.row, 1) & " AND start_date = '" & grd.TextMatrix(grd.row, 2) & "'"
        
        If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
            If Not vb6IsNull(RECSET(0)("itin_change")) Then
                txtItem(1).Text = RECSET(0)("itin_change")
            End If
        End If
    End If
    
    'pgh mod1795 22.02.2006 Select multiple layout items for deletion by holding ctrl key down
    If leftButtonState And ctrlState Then   'If ctrl is pressed
        'Alternate whether row is selected or not
        If Len(grd.TextMatrix(grd.row, 4)) > 0 Then
            grd.TextMatrix(grd.row, 4) = 1 - grd.TextMatrix(grd.row, 4)
        Else
            grd.TextMatrix(grd.row, 4) = 1
        End If
        If grd.TextMatrix(grd.row, 4) = 1 Then  'Highlight row if selected
            For i = 0 To grd.Cols - 1
                grd.col = i
                grd.CellBackColor = vbHighlight
                grd.CellForeColor = vbHighlightText
            Next i
        Else    'Unhighlight row
            For i = 0 To grd.Cols - 1
                grd.col = i
                grd.CellBackColor = vbWindowBackground
                grd.CellForeColor = vbWindowText
            Next i
        End If
    Else    'Unselect all rows except the one just clicked on
        currRow = grd.row
        currRowSel = grd.rowsel
        For j = 0 To grd.Rows - 1
            If Len(grd.TextMatrix(j, 4)) > 0 Then
                If grd.TextMatrix(j, 4) = 1 Then
                grd.TextMatrix(j, 4) = 0
                grd.row = j
                For i = 0 To grd.Cols - 1
                    grd.col = i
                    grd.CellBackColor = vbWindowBackground
                    grd.CellForeColor = vbWindowText
                Next i
                End If
            End If
        Next j
        If currRow > currRowSel Then    'If end of selection is before start of selection then swap
            grd.row = currRow
            currRow = currRowSel
            currRowSel = grd.row
        End If
        For j = currRow To currRowSel   'Allow for a shift key selection
            grd.row = j
            grd.TextMatrix(grd.row, 4) = 1
            For i = 0 To grd.Cols - 1
                grd.col = i
                grd.CellBackColor = vbHighlight
                grd.CellForeColor = vbHighlightText
            Next i
        Next j
    End If
End Sub

Private Sub grd_DblClick()

    Call ldrmnu_click(2)
    
End Sub

Private Sub grd_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
    
    'pgh mod1795 22.02.2006 Set control and mouse button states for selecting multiple items
    ctrlState = False
    leftButtonState = False
    If Shift = vbCtrlMask Then ctrlState = True
    If Button = vbLeftButton Then leftButtonState = True
    
End Sub
Private Sub ldrmnu_click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim iLoc$, rval$
Dim txtSQL$, itin$
Dim x&
Dim ToRow, FromRow
Dim txtDel

    gCHANGE = False
    
    Select Case Index
    Case 0:   'add
        gMODIFY = False
        LoadVBForm frmAddItinChg1
        frmAddItinChg1.Tag = Me.Tag
        frmAddItinChg1.Caption = "Add Itinerary Change"
        frmAddItinChg1.Show vbModal
        Unload frmAddItinChg1
        Set frmAddItinChg1 = Nothing
        If gCHANGE Then
            Call LoadIT
        End If
        
    Case 1: 'delete
        If Len(grd.TextMatrix(grd.row, 1)) <= 0 Then Exit Sub
        
        'Delete all selected itinerary changes
        txtDel = "Are you sure you want to delete these itineraries?"
        If MsgBox(txtDel, vbYesNo, GetAppTitle) = vbYes Then
            gCHANGE = True
            For i = 0 To grd.Rows - 1
                If Len(grd.TextMatrix(i, 4)) > 0 Then
                    If grd.TextMatrix(i, 4) = 1 Then
                        txtSQL$ = "INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                        txtSQL$ = txtSQL$ & " SELECT " & Me.Tag & ", 'D', '" & FixQuote(gUSRID) & "', getdate(), day, start_date, itin_change"
                        txtSQL$ = txtSQL$ & " FROM dbo.package_detail_change"
                        txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND day = " & grd.TextMatrix(i, 1)
                        txtSQL$ = txtSQL$ & " AND start_date = '" & grd.TextMatrix(i, 2) & "'"
                        txtSQL$ = txtSQL$ & "; DELETE FROM dbo.package_detail_change WHERE day = " & grd.TextMatrix(i, 1) & ""
                        txtSQL$ = txtSQL$ & " AND start_date = '" & grd.TextMatrix(i, 2) & "' AND package_id = '" & Me.Tag & "'"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                        End If
                    End If
                End If
            Next
        Else
            Exit Sub
        End If
        'Clear screen before loading in case last itinerary was deleted.
        Call CLEARGrid(grd, "Day" & vbTab & "Begin Date" & vbTab & "Itinerary")
        grd.Rows = 2
        txtItem(1).Text = ""
        Call LoadIT

    Case 2:   'modify
        If Len(grd.TextMatrix(grd.row, 1)) <= 0 Then Exit Sub
        gMODIFY = True
        LoadVBForm frmAddItinChg1
        frmAddItinChg1.Tag = Me.Tag
        frmAddItinChg1.Caption = "Modify Package Itinerary "
        If Len(grd.TextMatrix(grd.row, 2)) > 0 Then
            frmAddItinChg1.cmbDay.Tag = grd.TextMatrix(grd.row, 1)
            frmAddItinChg1.DTPick(0).Tag = grd.TextMatrix(grd.row, 2)
        End If
        frmAddItinChg1.Show vbModal
        Unload frmAddItinChg1
        Set frmAddItinChg1 = Nothing
        If gCHANGE Then
            Call LoadIT
        End If
    
    End Select

End Sub

Private Sub LoadIT()
Dim txtSQL$
Dim rval&
Dim tmpNode As Node
Dim iCountry_id As Integer
Dim iCity_id As Integer
Dim iDay As Integer


    txtSQL$ = "SELECT 0,day, start_date, itin_change"
    txtSQL$ = txtSQL$ & " FROM dbo.package_detail_change"
    txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & ""
    txtSQL$ = txtSQL$ & " ORDER BY start_date,  day"
    Call LoadGrid(grd, txtSQL$, "Day" & vbTab & "Begin Date" & vbTab & "Itinerary")

    Call grd_Click
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim sItin As String
Dim s As String
Dim iCnty As Integer
Dim iCity As Integer
Dim bFlag As Boolean
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
    frmTxt$ = ""
    frmGrpTxt = ""
    ReDim sort(0)
    ReDim subfrmTxt(0)
    ReDim param(0)
    
    If lbl(0).Tag = "C" Then
        frmTxt$ = "{contract_detail_itinerary.contract_id} = " & Me.Tag
        rptTitle = "Itinerary List for Contract # " & Me.Tag
        rptName = gRPTDIR & "itin_list_cnt.rpt"
    ElseIf lbl(0).Tag = "P" Then
        frmTxt$ = "{package_detail.package_id} = " & Me.Tag
        rptTitle = "Itinerary List for Package # " & Me.Tag
        rptName = gRPTDIR & "itin_list_pkg.rpt"
    End If
    
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Exit Sub

End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))

End Sub

