VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmItin1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itineraries"
   ClientHeight    =   9795
   ClientLeft      =   510
   ClientTop       =   1095
   ClientWidth     =   12885
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "FRMITIN1.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9795
   ScaleWidth      =   12885
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtTourSeries 
      BackColor       =   &H0000FFFF&
      Height          =   375
      Left            =   9960
      TabIndex        =   13
      Top             =   9000
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   7
      Left            =   3240
      MaxLength       =   50
      TabIndex        =   9
      Top             =   9480
      Width           =   3225
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   3015
      Index           =   1
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   5640
      Width           =   12585
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   5055
      Left            =   120
      TabIndex        =   0
      Top             =   105
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   8916
      _Version        =   393216
      Cols            =   9
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   3
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   9360
      Width           =   1215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   6
      Left            =   3240
      MaxLength       =   50
      TabIndex        =   7
      Top             =   9120
      Width           =   3225
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   5
      Left            =   4800
      TabIndex        =   5
      Top             =   8760
      Width           =   1065
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   4
      Left            =   3240
      TabIndex        =   4
      Top             =   8760
      Width           =   1065
   End
   Begin VB.Label lblContractType 
      BackColor       =   &H0000FFFF&
      Caption         =   "Contract Type"
      Height          =   375
      Left            =   8160
      TabIndex        =   12
      Top             =   9000
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "/"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   4320
      TabIndex        =   11
      Top             =   8760
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Remar&ks:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   2160
      TabIndex        =   8
      Top             =   9480
      Width           =   975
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
      Top             =   5280
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Max Mileage/D&uration:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   1440
      TabIndex        =   3
      Top             =   8760
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&WEB Page:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   2160
      TabIndex        =   6
      Top             =   9120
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
Attribute VB_Name = "frmItin1"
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
        
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 600
    grd.ColAlignment(1) = flexAlignLeftTop
    grd.ColWidth(2) = 3000
    grd.ColAlignment(2) = flexAlignLeftTop
    grd.ColWidth(3) = 1200
    grd.ColAlignment(3) = flexAlignLeftTop
    grd.ColWidth(4) = 1200
    grd.ColAlignment(4) = flexAlignLeftTop
    grd.ColWidth(5) = 1200
    grd.ColAlignment(5) = flexAlignLeftTop
    grd.ColWidth(6) = 1200
    grd.ColAlignment(6) = flexAlignLeftTop
    grd.ColWidth(7) = 3000
    grd.ColAlignment(7) = flexAlignLeftTop
    grd.ColWidth(8) = 0     'pgh Flag for selecting multiple rows.
    
    grd.TextMatrix(0, 1) = "Day"
    grd.TextMatrix(0, 2) = "Itinerary"
    grd.TextMatrix(0, 3) = "Begin Date"
    grd.TextMatrix(0, 4) = "End Date"
    grd.TextMatrix(0, 5) = "Days of Week"
    grd.TextMatrix(0, 6) = "Time"
    grd.TextMatrix(0, 7) = "City"
    Loading = False
    
    'Clear out any prior changes which have been logged
    txtSQL = "DELETE FROM dbo.package_pax_itin_changes " & _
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
    'position form on screen
    Call PlaceForm(Me)
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    'Mass Update related tours?
    'Ask question if an item has changed and the package is part of a tour series
    If gCHANGE = True And lbl(0).Tag = "P" And CInt(txtTourSeries.Text) < 2 Then      'From Packages
        If MsgBox("Would you like to update related tours/variations?", vbYesNo, GetAppTitle) = vbYes Then
            Load frmPckgsUpdate
            frmPckgsUpdate.Tag = Me.Tag
            frmPckgsUpdate.txtModType.Text = "Pax Itinerary"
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

    txtSQL$ = "SELECT max_mileage, total_time, web_page, description, remarks"
    txtSQL$ = txtSQL$ & " FROM itinerary_header"
    txtSQL$ = txtSQL$ & " WHERE itinerary_header.itinerary_id = '" & grd.TextMatrix(grd.row, 2) & "'"
    txtSQL$ = txtSQL$ & " AND trip_id = 0"
    
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        If Not vb6IsNull(RECSET(0)("description")) Then
            txtItem(1).Text = RECSET(0)("description")
        End If
        If Not vb6IsNull(RECSET(0)("max_mileage")) Then
            txtItem(4).Text = RECSET(0)("max_mileage")
        End If
        If Not vb6IsNull(RECSET(0)("total_time")) Then
            txtItem(5).Text = RECSET(0)("total_time")
        End If
        If Not vb6IsNull(RECSET(0)("web_page")) Then
            txtItem(6).Text = RECSET(0)("web_page")
        End If
        If Not vb6IsNull(RECSET(0)("remarks")) Then
            txtItem(7).Text = RECSET(0)("remarks")
        End If
    End If
    
    'pgh mod1795 22.02.2006 Select multiple layout items for deletion by holding ctrl key down
    If leftButtonState And ctrlState Then   'If ctrl is pressed
        'Alternate whether row is selected or not
        If Len(grd.TextMatrix(grd.row, 8)) > 0 Then
            grd.TextMatrix(grd.row, 8) = 1 - grd.TextMatrix(grd.row, 8)
        Else
            grd.TextMatrix(grd.row, 8) = 1
        End If
        If grd.TextMatrix(grd.row, 8) = 1 Then  'Highlight row if selected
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
            If Len(grd.TextMatrix(j, 8)) > 0 Then
                If grd.TextMatrix(j, 8) = 1 Then
                grd.TextMatrix(j, 8) = 0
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
            grd.TextMatrix(grd.row, 8) = 1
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
Dim FromRow, ToRow
Dim txtDel

    gCHANGE = False
    
    Select Case Index
    Case 0:   'add
        gMODIFY = False
        LoadVBForm frmAddItin1
        frmAddItin1.Tag = Me.Tag
        frmAddItin1.lbl(0).Tag = Me.lbl(0).Tag
        If frmAddItin1.lbl(0).Tag = "P" Then
            frmAddItin1.Caption = "Add Package Itinerary "
            frmAddItin1.txtHrs.Text = "10"
        Else
            frmAddItin1.Caption = "Add Contract Itinerary "
            Select Case Me.lblContractType.Tag
            Case "1":   'Hotel
                frmAddItin1.txtHrs.Text = "20"
            Case "10"   'cruise
                frmAddItin1.txtHrs.Text = "11"
            Case "5":   'Miscellaneous
                frmAddItin1.txtHrs.Text = "12"
            Case "2":   'Transfers
                frmAddItin1.txtHrs.Text = "11"
            Case "6", "12": 'Rail
                frmAddItin1.txtHrs.Text = "13"
            Case Else
                frmAddItin1.txtHrs.Text = "09"
            End Select
        End If
        frmAddItin1.Show vbModal
        Unload frmAddItin1
        Set frmAddItin1 = Nothing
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
                If Len(grd.TextMatrix(i, 8)) > 0 Then
                    If grd.TextMatrix(i, 8) = 1 Then
                        If lbl(0).Tag = "P" Then 'packages
                            'Record changes
                            txtSQL$ = "INSERT INTO dbo.package_pax_itin_changes (package_id, action_code, usr_id, creation_date, detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time)"
                            txtSQL$ = txtSQL$ & " SELECT package_id, 'D', '" & FixQuote(gUSRID) & "', getdate(), detail_day, itinerary_id, start_date, end_date, days_of_week, link_group, itinerary_time "
                            txtSQL$ = txtSQL$ & " FROM dbo.package_detail "
                            txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND itinerary_id = '" & grd.TextMatrix(i, 2) & "'"
                            txtSQL$ = txtSQL$ & " AND detail_day = " & grd.TextMatrix(i, 1) & ""
                            txtSQL$ = txtSQL$ & " AND start_date = '" & grd.TextMatrix(i, 3) & "' AND end_date = '" & grd.TextMatrix(i, 4) & "'"
                            txtSQL$ = txtSQL$ & "; DELETE FROM dbo.package_detail WHERE package_id = " & Me.Tag & " AND itinerary_id = '" & grd.TextMatrix(i, 2) & "'"
                            txtSQL$ = txtSQL$ & " AND detail_day = " & grd.TextMatrix(i, 1) & ""
                            txtSQL$ = txtSQL$ & " AND start_date = '" & grd.TextMatrix(i, 3) & "' AND end_date = '" & grd.TextMatrix(i, 4) & "'"
                            If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                            End If
                        Else 'contracts
                            txtSQL$ = "DELETE FROM contract_detail_itinerary WHERE contract_id = " & Me.Tag & " AND itinerary_id = '" & grd.TextMatrix(i, 2) & "'"
                            txtSQL$ = txtSQL$ & " AND detail_day = " & grd.TextMatrix(i, 1) & ""
                            txtSQL$ = txtSQL$ & " AND start_date = '" & grd.TextMatrix(i, 3) & "' AND end_date = '" & grd.TextMatrix(i, 4) & "'"
                            If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
                            End If
                        End If
                    End If
                End If
            Next
        Else
            Exit Sub
        End If
        'pgh - Clear screen before loading in case last itinerary was deleted.
        Call CLEARGrid(grd, "Day" & vbTab & "Itinerary" & vbTab & "Begin Date" & vbTab & "End Date" & vbTab & "Days of Week" & vbTab & "Time" & vbTab & "City")
        grd.Rows = 2
        txtItem(1).Text = ""
        txtItem(4).Text = ""
        txtItem(5).Text = ""
        txtItem(6).Text = ""
        txtItem(7).Text = ""
        Call LoadIT
        
    Case 2:   'modify
        If Len(grd.TextMatrix(grd.row, 1)) <= 0 Then Exit Sub
        gMODIFY = True
        LoadVBForm frmAddItin1
        frmAddItin1.Tag = Me.Tag
        If lbl(0).Tag = "P" Then
            frmAddItin1.Caption = "Modify Package Itinerary "
            If Len(grd.TextMatrix(grd.row, 2)) > 0 Then
                frmAddItin1.lbl(0).Tag = "P"
                frmAddItin1.cmb.Tag = grd.TextMatrix(grd.row, 2)
                frmAddItin1.cmbCity.Tag = grd.RowData(grd.row)
                frmAddItin1.cmbDay.Tag = grd.TextMatrix(grd.row, 1)
                frmAddItin1.DTPick(0).Tag = grd.TextMatrix(grd.row, 3)
                frmAddItin1.DTPick(1).Tag = grd.TextMatrix(grd.row, 4)
                frmAddItin1.chkDay(0).Tag = grd.TextMatrix(grd.row, 5)
                frmAddItin1.txtHrs.Text = Left(grd.TextMatrix(grd.row, 6), 2)
                frmAddItin1.txtMins.Text = mId(grd.TextMatrix(grd.row, 6), 4, 2)
                frmAddItin1.txtSecs.Text = mId(grd.TextMatrix(grd.row, 6), 7, 2)
            End If
        Else
            frmAddItin1.Caption = "Modify Contract Itinerary "
            If Len(grd.TextMatrix(grd.row, 2)) > 0 Then
                frmAddItin1.lbl(0).Tag = "C"
                frmAddItin1.cmb.Tag = grd.TextMatrix(grd.row, 2)
                frmAddItin1.cmbCity.Tag = grd.RowData(grd.row)
                frmAddItin1.txtItem(2).Tag = grd.TextMatrix(grd.row, 1)
                frmAddItin1.DTPick(0).Tag = grd.TextMatrix(grd.row, 3)
                frmAddItin1.DTPick(1).Tag = grd.TextMatrix(grd.row, 4)
                frmAddItin1.chkDay(0).Tag = grd.TextMatrix(grd.row, 5)
                frmAddItin1.txtHrs.Text = Left(grd.TextMatrix(grd.row, 6), 2)
                frmAddItin1.txtMins.Text = mId(grd.TextMatrix(grd.row, 6), 4, 2)
                frmAddItin1.txtSecs.Text = mId(grd.TextMatrix(grd.row, 6), 7, 2)
            End If
        End If
        frmAddItin1.Show vbModal
        Unload frmAddItin1
        Set frmAddItin1 = Nothing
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

    If lbl(0).Tag = "P" Then    'From Packages
        txtSQL$ = "SELECT city_id, package_detail.detail_day, package_detail.itinerary_id,"
        txtSQL$ = txtSQL$ & " package_detail.start_date, package_detail.end_date,"
        txtSQL$ = txtSQL$ & " package_detail.days_of_week, package_detail.itinerary_time, city_name"
        txtSQL$ = txtSQL$ & " FROM package_detail LEFT JOIN itinerary_view "
        txtSQL$ = txtSQL$ & " ON (itinerary_view.itinerary_id = package_detail.itinerary_id AND trip_id = 0)"
        txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & ""
        txtSQL$ = txtSQL$ & " ORDER BY detail_day, start_date"
        Call LoadGrid(grd, txtSQL$, "Day" & vbTab & "Itinerary" & vbTab & "Begin Date" & vbTab & "End Date" & vbTab & "Days of Week" & vbTab & "Time" & vbTab & "City")
    ElseIf lbl(0).Tag = "C" Then 'From Contracts
        txtSQL$ = "SELECT city_id, contract_detail_itinerary.detail_day, contract_detail_itinerary.itinerary_id,"
        txtSQL$ = txtSQL$ & " contract_detail_itinerary.start_date, contract_detail_itinerary.end_date,"
        txtSQL$ = txtSQL$ & " contract_detail_itinerary.days_of_week, contract_detail_itinerary.itinerary_time, city_name"
        txtSQL$ = txtSQL$ & " FROM itinerary_view INNER JOIN contract_detail_itinerary ON"
        txtSQL$ = txtSQL$ & " itinerary_view.itinerary_id = contract_detail_itinerary.itinerary_id"
        txtSQL$ = txtSQL$ & " WHERE itinerary_view.trip_id = 0 AND contract_id = " & Me.Tag & ""
        txtSQL$ = txtSQL$ & " ORDER BY detail_day, start_date"
        Call LoadGrid(grd, txtSQL$, "Day" & vbTab & "Itinerary" & vbTab & "Begin Date" & vbTab & "End Date" & vbTab & "Days of Week" & vbTab & "Time" & vbTab & "City")
    End If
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
    ReDim subfrmTxt(0)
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

