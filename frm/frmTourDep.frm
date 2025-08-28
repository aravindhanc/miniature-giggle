VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmTourDep 
   Caption         =   "Tour Series"
   ClientHeight    =   7680
   ClientLeft      =   960
   ClientTop       =   1485
   ClientWidth     =   13500
   Icon            =   "frmTourDep.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7680
   ScaleWidth      =   13500
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5040
      TabIndex        =   16
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbGroup 
      Height          =   315
      Left            =   8760
      TabIndex        =   14
      Text            =   "cmbGroup"
      Top             =   120
      Width           =   1935
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   11520
      TabIndex        =   8
      Top             =   120
      Width           =   1695
   End
   Begin VB.TextBox txtID 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   13500
      TabIndex        =   6
      Top             =   7110
      Width           =   13500
      Begin VB.CommandButton btnGrp 
         Caption         =   "Tour"
         Height          =   375
         Index           =   1
         Left            =   2040
         TabIndex        =   12
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnGrp 
         Caption         =   "Variation"
         Height          =   375
         Index           =   0
         Left            =   840
         TabIndex        =   11
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   10320
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnSel 
         Caption         =   "&Close"
         Height          =   375
         Index           =   2
         Left            =   12000
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Display:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   975
      End
   End
   Begin VB.Frame Fra 
      Caption         =   "Packa&ges / Departure Dates:"
      Height          =   6375
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   13275
      Begin MSFlexGridLib.MSFlexGrid grdPack 
         Height          =   6015
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   13035
         _ExtentX        =   22992
         _ExtentY        =   10610
         _Version        =   393216
         AllowUserResizing=   1
      End
      Begin VB.TextBox txtPack 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   960
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   1200
         Width           =   1455
      End
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Left            =   2880
      MaxLength       =   255
      TabIndex        =   3
      Top             =   120
      Width           =   4935
   End
   Begin VB.Label lbl 
      Caption         =   "Departure:"
      Height          =   255
      Index           =   1
      Left            =   7920
      TabIndex        =   15
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Season:"
      Height          =   255
      Index           =   0
      Left            =   10320
      TabIndex        =   9
      Top             =   120
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   3
      X1              =   0
      X2              =   13380
      Y1              =   6960
      Y2              =   6960
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   0
      X1              =   120
      X2              =   11280
      Y1              =   6960
      Y2              =   6960
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Tour # / Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   120
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   0
      X2              =   13380
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   11280
      Y1              =   15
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
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
         Begin VB.Menu optmnuAdd 
            Caption         =   "Package / Date &Range"
            Index           =   0
         End
         Begin VB.Menu optmnuAdd 
            Caption         =   "Package / &Departure Date"
            Index           =   1
         End
         Begin VB.Menu optmnuAdd 
            Caption         =   "-"
            Index           =   2
         End
         Begin VB.Menu optmnuAdd 
            Caption         =   "&Variation"
            Index           =   3
         End
         Begin VB.Menu optmnuAdd 
            Caption         =   "&Group/Departure Date"
            Index           =   4
         End
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Package"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Variation Details"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Remove Group"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify &Season"
         Index           =   8
      End
   End
End
Attribute VB_Name = "frmTourDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'************************************************************************
' dc-mod    APP-2511   2015-05-01       Modify the Tour Series Save Routine in Odyssey Admin
'************************************************************************

Dim Loading             As Boolean
Dim disp_type           As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim cib                 As New clsInputBox
Dim bSaved              As Boolean

Private Type tour_detail
    group_id As Integer
    group_desc As String
    tour_date As Date
    offset As Integer           'offset of tour (does not seem to be used)
    joining_day As Integer      'start day of package
    leaving_day As Integer      'end day of package
    joining_time As String      'start time of package
    leaving_time As String      'end time of package
    package_id As Long
    pckg_description As String
    precursor As Integer        'identify precursor package
    season As Integer           'identify correct season
    sale_status As Integer      'sale status of package
    disp_sale_status As String  'sale status to display
    primary_revenue_allocation As Integer ' dc-mod APP-2511
    combined As String          ' am-mod ASD-622 added combiled flag column to the grid
End Type

Private tour() As tour_detail

Dim bFlag As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    If Index = 0 And prvModify Then
        flemnu_Click Index
    Else
        If Index <> 0 Then flemnu_Click Index
    End If
End Sub
Private Sub cmbGroup_Click()
    If Loading = True Then Exit Sub
    Call fill_grid
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim intTour As Integer
Dim pckg() As Long
Dim RECS As Integer
Dim i As Integer, j As Integer, s As Integer
Dim x As Integer
Dim reply As Integer

    Select Case Index
    Case 0:     'Save
                
        'KC Error 400 - don't allow save if no tour details entered
        If Not gMODIFY And grdPack.Rows < 2 Then
            Call MsgBox("You can not save until tour details are entered.", vbOKOnly, GetAppTitle)
            txtItem.SetFocus
            Exit Sub
        End If
        
        gCHANGE = True
        If Len(Me.tagData) = 0 And Len(txtID.Text) = 0 And Len(txtItem.Text) = 0 Then
            Call MsgBox("You must enter a Tour name", vbOKOnly, GetAppTitle)
            txtItem.SetFocus
            Exit Sub
        End If
        
        'check whether the same tour description already exists in the database
        If Not gMODIFY = True Or bFlag = True Then
            txtSQL = "SELECT tour_id FROM dbo.tour WHERE description LIKE '" & Trim$(FixQuote(txtItem.Text)) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                If MsgBox("A Tour with the same name already exists in the database. Do you want to change the Tour Name you are trying to save?", vbYesNo, GetAppTitle) = vbYes Then
                    txtItem.SetFocus
                    Exit Sub
                End If
            End If
        End If

        gDB.BeginTrans
        If gMODIFY And Len(Me.tagData) > 0 Then
            txtSQL$ = "DELETE FROM dbo.tour WHERE tour_id = " & Val(Me.tagData) & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Else
            Me.tagData = GetId("TOUR")
            txtID.Text = Me.tagData
        End If
        
        'insert tour for group_id = 0 no packages
        txtSQL$ = "INSERT INTO dbo.tour (tour_id, group_id, package_id, description, tour_date, creator_id, creation_date, season)"
        txtSQL$ = txtSQL$ & " VALUES"
        txtSQL$ = txtSQL$ & "(" & Me.tagData & ", 0, 0, '" & Trim$(txtItem.Text) & "','" & Format(0, gDateFmt) & "', '" & FixQuote(gUSRID) & "', '" & Format(Now, gDateFmt) & "', " & cmbSeason.ItemData(cmbSeason.ListIndex) & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        
        If grdPack.Rows > 1 Then
            For i = 1 To UBound(tour)
                If tour(i).precursor Then
                    x = 1
                Else
                    x = 0
                End If
                ' dc-mod APP-2511
                txtSQL$ = "INSERT INTO dbo.tour"
                txtSQL$ = txtSQL$ & " (tour_id, season, group_id, package_id, description,"
                txtSQL$ = txtSQL$ & " tour_date, group_desc, pckg_description, creator_id, creation_date,"
                txtSQL$ = txtSQL$ & " precursor, joining_day, leaving_day, joining_time, leaving_time, sale_status, PrimaryRevenueAllocation)"
                txtSQL$ = txtSQL$ & " VALUES"
                txtSQL$ = txtSQL$ & "(" & Me.tagData & "," & cmbSeason.ItemData(cmbSeason.ListIndex) & ", " & tour(i).group_id & ","
                txtSQL$ = txtSQL$ & " " & tour(i).package_id & ", '" & FixQuote(Trim$(txtItem.Text)) & "',"
                txtSQL$ = txtSQL$ & "'" & Format(tour(i).tour_date, gDateFmt) & "',"
                txtSQL$ = txtSQL$ & "'" & FixQuote(tour(i).group_desc) & "',"
                txtSQL$ = txtSQL$ & "'" & FixQuote(tour(i).pckg_description) & "',"
                txtSQL$ = txtSQL$ & "'" & FixQuote(gUSRID) & "', '" & Format(Now, gDateFmt) & "',"
                txtSQL$ = txtSQL$ & x & "," & tour(i).joining_day & "," & tour(i).leaving_day & ",'" & tour(i).joining_time & "','" & tour(i).leaving_time & "', "
                txtSQL$ = txtSQL$ & tour(i).sale_status & "," & tour(i).primary_revenue_allocation & ")"
                ' end
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
        End If
        
        gDB.CommitTrans
        MsgBox "The Data is successfully saved [ Tour # " & Me.tagData & " ]", vbOKOnly, "Saved"
        bSaved = True
        frmTour.Tag = Me.tagData
        If bFlag = True Then
            frmTour.cboTour.Tag = "C" 'pass this tag only if txtItem(description) has been changed
        End If
        Me.Hide
    Case 1: 'Search packages
            
    Case 2:     'Close
        If gCHANGE Then
            reply = MsgBox("This action will not save the tour.  Do you wish to save changes you've made?", vbYesNoCancel + vbQuestion, GetAppTitle)
            If reply = vbYes Then
                Call flemnu_Click(0)
            ElseIf reply = vbCancel Then
                Exit Sub
            End If
        End If
        gCHANGE = False
        Unload Me
    End Select
         
End Sub
Private Sub Form_Activate()
    Dim txtSQL$
    
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(3).enabled = prvModify
    Me.optmnu(6).enabled = prvModify
    Me.optmnu(8).enabled = prvModify
    Me.flemnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(5).enabled = prvDelete
    
    If Val(Me.tagData) <= 0 Then
        gMODIFY = False
        optmnuAdd(1).enabled = False
        optmnuAdd(3).enabled = False
        optmnuAdd(4).enabled = False
    Else
        gMODIFY = True
        If Loading = False Then Exit Sub
        optmnuAdd(0).enabled = False
        cmbSeason.enabled = False
        txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM dbo.tour WHERE tour_id = " & Me.tagData & " AND group_id > 0 order by group_id"
        Call LoadBox(cmbGroup, txtSQL$, 0)
        Call ChooseItem(cmbGroup, 0)
        Call load_tour
    End If
        
    Loading = False
    bSaved = True
    bFlag = False 'public var used to check wheather changes in txtItem been made
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    flemnu(0).enabled = False
    txtItem.Text = ""
    
    grdPack.Cols = 13
    grdPack.ColWidth(0) = 0
    grdPack.ColWidth(1) = 700
    grdPack.ColWidth(2) = 1200
    grdPack.ColWidth(3) = 1100
    grdPack.ColWidth(4) = 500
    grdPack.ColWidth(5) = 500
    grdPack.ColWidth(6) = 500
    grdPack.ColWidth(7) = 500
    grdPack.ColWidth(8) = 700
    grdPack.ColWidth(9) = 4500
    grdPack.ColWidth(10) = 0
    grdPack.ColWidth(11) = 1800
    grdPack.ColWidth(12) = 900
    
    grdPack.Rows = 1
    grdPack.row = 0
    grdPack.col = 1
    grdPack.TextMatrix(0, 1) = "Group #"
    grdPack.TextMatrix(0, 2) = "Group Desc"
    grdPack.TextMatrix(0, 3) = "TourDate"
    grdPack.TextMatrix(0, 4) = "Start Day"
    grdPack.TextMatrix(0, 5) = "Leaving Day"
    grdPack.TextMatrix(0, 6) = "S Time"
    grdPack.TextMatrix(0, 7) = "L Time"
    grdPack.TextMatrix(0, 8) = "Pckg #"
    grdPack.TextMatrix(0, 9) = "Package Desc"
    grdPack.TextMatrix(0, 10) = "Hidden Pckg Sale Status"
    grdPack.TextMatrix(0, 11) = "Sale Status"
    grdPack.TextMatrix(0, 12) = "Combined" ' am-mod ASD-622
        
    txtSQL$ = "SELECT id, description FROM dbo.lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
        
    cmbGroup.clear

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdPack_Scroll()
    txtPack.ZOrder 1
End Sub
Private Sub lstDep_DblClick()
    If prvDelete Then Call optmnu_Click(1)
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Tmp As Integer
    If bSaved = False Then
        Tmp = MsgBox("You are attempting to close without saving.  Would you like to save this data to a database?", vbYesNoCancel + vbQuestion, GetAppTitle)
        Select Case Tmp
            Case vbYes:
                Call flemnu_Click(0)
            Case vbNo:
            Case vbCancel:
                Cancel = True
                Exit Sub
        End Select
    End If
End Sub
Private Sub grdPack_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, rcom$
Dim sgroup As String
Dim egroup As String
Dim i As Integer, j As Integer, k As Integer, x As Integer
Dim dte1 As Date, dte2 As Date
Dim selldat$
Dim m   As VbMsgBoxResult
Dim sOldGroup As String

    Select Case Index
        Case 1: ' remove package
            'include a warning as deleting items to
            'check if inventory attached
            If MsgBox("Remove Package from selected group only?", vbYesNo, GetAppTitle) = vbYes Then  'kc TP 8/10/01
                If Val(grdPack.TextMatrix(grdPack.row, 1)) > 0 Then
                    
                    'Do not allow deletion if bookings exist for this tour series package#
                    txtSQL$ = "SELECT TOP 1 trip_id FROM dbo.fit_trip_detail_supplier WHERE package_id = " & CLng(grdPack.TextMatrix(grdPack.row, 8)) & " and detail_date in (select distinct tour_date from tour where tour_id = " & CInt(Trim$(txtID.Text)) & " AND group_id = " & CInt(grdPack.TextMatrix(grdPack.row, 1)) & " and package_id = " & CLng(grdPack.TextMatrix(grdPack.row, 8)) & ") and supplier_type = 0"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        Call MsgBox("Reservations exist for this package. This tour series package# cannot be deleted.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                
                    If MsgBox("Are you sure you want to DELETE package # [" & grdPack.TextMatrix(grdPack.row, 8) & "] in Group " & grdPack.TextMatrix(grdPack.row, 1) & " ?", vbYesNo, GetAppTitle) = vbNo Then
                        Exit Sub
                    Else
                        j = 1
                        x = 0
                        For i = 1 To UBound(tour)
                            If (tour(i).group_id <> CInt(Trim$(grdPack.TextMatrix(grdPack.row, 1)))) Or (tour(i).group_id = CInt(Trim$(grdPack.TextMatrix(grdPack.row, 1))) And (tour(i).package_id <> CLng(Trim$(grdPack.TextMatrix(grdPack.row, 8))))) Then
                                tour(j).group_id = tour(i).group_id
                                tour(j).group_desc = tour(i).group_desc
                                tour(j).tour_date = tour(i).tour_date
                                tour(j).offset = tour(i).offset
                                tour(j).joining_day = tour(i).joining_day
                                tour(j).leaving_day = tour(i).leaving_day
                                tour(j).joining_time = tour(i).joining_time
                                tour(j).leaving_time = tour(i).leaving_time
                                tour(j).package_id = tour(i).package_id
                                tour(j).pckg_description = tour(i).pckg_description
                                tour(j).precursor = tour(i).precursor
                                tour(j).sale_status = tour(i).sale_status
                                tour(j).disp_sale_status = tour(i).disp_sale_status
                                ' dc-mod APP-2511
                                tour(j).primary_revenue_allocation = tour(i).primary_revenue_allocation
                                ' end
                                If i < UBound(tour) Then
                                    j = j + 1
                                End If
                                x = x + 1
                            Else
                                If i < UBound(tour) Then
                                    j = j
                                Else
                                End If
                            End If
                        Next i
                        ReDim Preserve tour(x)
                        Call BubbleSort
                        Call fill_grid
                        bSaved = False
                        gCHANGE = True
                    End If
                Else
                    Exit Sub
                End If
            Else    'deleting multiple groups
                With cib
                    .BoxCaption = "Delete Package from Groups"
                    .BoxPromptText = "Enter Start Group for Package Delete:"
                    .BoxDataType = ibxLongInteger
                    .ShowDataTypeDescription = False
                    .InputBoxValue "", sgroup, m
                    If m = vbCancel Then Exit Sub
                    .BoxPromptText = "Enter End Group for Package Delete:"
                    .InputBoxValue sgroup, egroup, m
                    If m = vbCancel Then Exit Sub
                End With
                'Do not allow deletion if bookings exist for this tour series package#
                txtSQL$ = "SELECT TOP 1 trip_id FROM dbo.fit_trip_detail_supplier WHERE package_id = " & CLng(grdPack.TextMatrix(grdPack.row, 8)) & " and detail_date in (select distinct tour_date from dbo.tour where tour_id = " & CInt(Trim$(txtID.Text)) & " AND group_id between " & CInt(sgroup) & " AND " & CInt(egroup) & " AND package_id = " & CLng(grdPack.TextMatrix(grdPack.row, 8)) & ") and supplier_type = 0"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    Call MsgBox("Reservations exist for one of these groups. This tour series group(s) cannot be deleted.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                
                For k = CInt(sgroup) To CInt(egroup)
                    If Val(grdPack.TextMatrix(grdPack.row, 1)) > 0 Then
                        'Do not allow deletion if bookings exist for this tour series package#
                        If MsgBox("Are you sure you want to DELETE package # [" & grdPack.TextMatrix(grdPack.row, 8) & "] in Group " & k & " ?", vbYesNo, GetAppTitle) = vbNo Then
                            Exit Sub
                        Else
                            'If Len(txtID.Text) > 0 Then 'if a tour code exists
                            'txtSQL$ = "SELECT * FROM dbo.inventory_detail_group WHERE tour_id = " & txtID.Text & " AND group_id = " & k
                            '    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            '        MsgBox "Inventory exists for this group.  Please delete Inventory before proceding with deletion of this Group.", vbOKOnly, GetAppTitle
                            '       Exit Sub
                            '    End If
                            'End If
                            j = 1
                            x = 0
                            For i = 1 To UBound(tour)
                                If (tour(i).group_id <> k) Or (tour(i).group_id = k And (tour(i).package_id <> CLng(Trim$(grdPack.TextMatrix(grdPack.row, 8))))) Then
                                    tour(j).group_id = tour(i).group_id
                                    tour(j).group_desc = tour(i).group_desc
                                    tour(j).tour_date = tour(i).tour_date
                                    tour(j).offset = tour(i).offset
                                    tour(j).joining_day = tour(i).joining_day
                                    tour(j).leaving_day = tour(i).leaving_day
                                    tour(j).joining_time = tour(i).joining_time
                                    tour(j).leaving_time = tour(i).leaving_time
                                    tour(j).package_id = tour(i).package_id
                                    tour(j).pckg_description = tour(i).pckg_description
                                    tour(j).precursor = tour(i).precursor
                                    tour(j).sale_status = tour(i).sale_status
                                    tour(j).disp_sale_status = tour(i).disp_sale_status
                                    ' dc-mod APP-2511
                                    tour(j).primary_revenue_allocation = tour(i).primary_revenue_allocation
                                    ' end
                                    If i < UBound(tour) Then
                                        j = j + 1
                                    End If
                                    x = x + 1
                                Else    'item not included in new array
                                    If i < UBound(tour) Then
                                        j = j
                                    Else
                                    End If
                                End If
                            Next i  'go to next row
                        End If
                    End If
                    ReDim Preserve tour(x)
                Next k  'go to next group
                Call BubbleSort
                Call fill_grid
                bSaved = False
                gCHANGE = True
            End If
                
        Case 3: 'Modify variation details
                With cib
                    .BoxCaption = "Modify Package from Groups"
                    .BoxPromptText = "Enter Start Group for Package Update:"
                    .BoxDataType = ibxLongInteger
                    .ShowDataTypeDescription = False
                    .InputBoxValue "", sgroup, m
                    If m = vbCancel Then Exit Sub
                    .BoxPromptText = "Enter End Group for Package Update:"
                    .InputBoxValue sgroup, egroup, m
                    If m = vbCancel Then Exit Sub
                End With
                LoadVBForm frmModTour
                frmModTour.Txt(0).Text = sgroup
                frmModTour.Txt(1).Text = egroup
                frmModTour.Txt(2).Text = grdPack.TextMatrix(grdPack.row, 4)
                frmModTour.Txt(4).Text = grdPack.TextMatrix(grdPack.row, 5)
                frmModTour.Txt(3).Text = grdPack.TextMatrix(grdPack.row, 6)
                frmModTour.Txt(5).Text = grdPack.TextMatrix(grdPack.row, 7)
                frmModTour.dtpTime(0).Value = frmModTour.Txt(3).Text
                frmModTour.dtpTime(1).Value = frmModTour.Txt(5).Text
                frmModTour.Show vbModal
                If frmModTour.Txt(0).Tag = 1 Then  'if a change was made
                    For k = CInt(sgroup) To CInt(egroup)
                        If Val(grdPack.TextMatrix(grdPack.row, 1)) > 0 Then
                            For i = 1 To UBound(tour)
                                If (tour(i).group_id = k And (tour(i).package_id = CLng(Trim$(grdPack.TextMatrix(grdPack.row, 8))))) Then
                                    tour(i).joining_day = CInt(frmModTour.Txt(2).Text)
                                    tour(i).leaving_day = CInt(frmModTour.Txt(4).Text)
                                    tour(i).joining_time = frmModTour.Txt(3).Text
                                    tour(i).leaving_time = frmModTour.Txt(5).Text
                                End If
                            Next i
                        End If
                    Next k
                End If
                Unload frmModTour
                Call BubbleSort
                Call fill_grid
                bSaved = False
                gCHANGE = True
        Case 5: 'Remove Group
        
            'Do not allow deletion if bookings exist for this tour series group
            txtSQL$ = "SELECT TOP 1 ftds.trip_id " & _
                        " FROM dbo.tour(nolock) " & _
                        " INNER JOIN dbo.fit_trip_detail_supplier (nolock) as ftds on tour.package_id = ftds.package_id " & _
                                                                            " and tour.tour_date = ftds.detail_date " & _
                                                                            " and ftds.package_id > 0 " & _
                                                                            " and ftds.supplier_type = 0 " & _
                        " WHERE tour.tour_id = " & CInt(txtID.Text) & _
                        " AND tour.group_id = " & CInt(Trim$(grdPack.TextMatrix(grdPack.row, 1)))
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Call MsgBox("Packages within this tour series group have been booked. This tour series group cannot be deleted.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            If MsgBox("Are you sure you want to DELETE Group [" & Trim$(grdPack.TextMatrix(grdPack.row, 1)) & " - " & Trim$(grdPack.TextMatrix(grdPack.row, 2)) & "]?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            Else
                'check if inventory attached before deleting
                'prompt if require all inventory to be deleted.
                'do not allow to delete until inventory has
                'been deleted.
                'txtSQL$ = "SELECT * FROM inventory_detail_group WHERE tour_id = " & txtID.text & " AND group_id = " & CInt(Trim$(grdPack.TextMatrix(grdPack.Row, 1)))
                'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                '    MsgBox "Inventory exists for this group.  Please delete Inventory before proceding with deletion of this Group.", vbOKOnly, getapptitle
                '    Exit Sub
                'End If
                j = 1
                x = 0
                For i = 1 To UBound(tour)
                    If tour(i).group_id <> CInt(Trim$(grdPack.TextMatrix(grdPack.row, 1))) Then
                        tour(j).group_id = tour(i).group_id
                        tour(j).group_desc = tour(i).group_desc
                        tour(j).tour_date = tour(i).tour_date
                        tour(j).package_id = tour(i).package_id
                        tour(j).pckg_description = tour(i).pckg_description
                        tour(j).precursor = tour(i).precursor
                        tour(j).offset = tour(i).offset
                        tour(j).joining_day = tour(i).joining_day
                        tour(j).leaving_day = tour(i).leaving_day
                        tour(j).joining_time = tour(i).joining_time
                        tour(j).leaving_time = tour(i).leaving_time
                        tour(j).sale_status = tour(i).sale_status
                        tour(j).disp_sale_status = tour(i).disp_sale_status
                        ' dc-mod APP-2511
                        tour(j).primary_revenue_allocation = tour(i).primary_revenue_allocation
                        ' end
                                
                        If i < UBound(tour) Then
                            j = j + 1
                        End If
                        x = x + 1
                    Else
                        If i < UBound(tour) Then
                            j = j
                        Else
                        End If
                    End If
                Next i
                ReDim Preserve tour(x)
                
                Call BubbleSort
                Call fill_grid
                gCHANGE = True
                bSaved = False
            End If
        
        'pgh mod1944 - Remove the option to change group name as it always needs to be the departure date.
'        Case 6: 'change group name
'            sOldGroup = Trim$(grdPack.TextMatrix(grdPack.Row, 2))
'            With cib
'                .BoxCaption = "Modify Group Name"
'                .BoxPromptText = "Please Enter New Group Name:"
'                .BoxDataType = ibxText
'                .ShowDataTypeDescription = False
'                .InputBoxValue sOldGroup, rcom$, m
'                If m = vbCancel Then Exit Sub
'            End With
'            If rcom$ <> "" Then
'                For i = 1 To UBound(tour)
'                    If tour(i).group_id = CInt(Trim$(grdPack.TextMatrix(grdPack.Row, 1))) Then
'                        tour(i).group_desc = rcom$
'                    End If
'                Next i
'                Call BubbleSort
'                Call fill_grid
'            End If
'            gMODIFY = True
'            bSaved = False
'            gCHANGE = True
        Case 8: 'modify season kc
            'bring up a form containing the cmbseason box with me.tagdata with tour_id
            cmbSeason.enabled = True
            cmbSeason.SetFocus
    End Select
End Sub
Private Sub loadDates()
Dim txtSQL$
Dim rcds&

    txtSQL$ = "SELECT DISTINCT tour_date, description FROM dbo.tour WHERE tour_id = " & Me.tagData & " ORDER BY tour_date"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        txtItem.Text = RECSET(0)("description")
        Do Until RECSET(0).EOF
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub
Private Sub optmnuAdd_Click(Index As Integer)
Dim i As Integer, j As Integer
Dim flag As Boolean
Dim txtSQL$
Dim precursor_index As Integer
Dim rcds As Long

    Select Case Index
        Case 0: ' add package / DateRange
            LoadVBForm frmTourAuto
            frmTourAuto.Caption = frmTourAuto.Caption & "  [" & txtID.Text & "-" & txtItem.Text & "]"
            frmTourAuto.tagData = txtID.Text
            frmTourAuto.Tag = Me.Tag
            frmTourAuto.Show vbModal
            If gCHANGE = False Then Exit Sub
            Call create_tour(CLng(btnSel(0).Tag), btnSel(2).Tag, grdPack.Tag, Line1(0).Tag, Line1(1).Tag, Line1(2).Tag, Line1(3).Tag, txtID.Tag, txtItem.Tag)
        
        Case 1: 'Add Group per package
            LoadVBForm frmTourSrch
            frmTourSrch.txtGroup(2).Visible = False
            frmTourSrch.lbl(5).Visible = False
            frmTourSrch.lbl(6).Visible = False

            If grdPack.Rows > 1 Then
                frmTourSrch.txtGroup(0).Text = grdPack.TextMatrix(grdPack.row, 1)
                frmTourSrch.txtGroup(1).Text = grdPack.TextMatrix(grdPack.row, 2)
            Else
                frmTourSrch.txtGroup(0).Text = "1"
                frmTourSrch.txtGroup(1).Text = "Group 1"
            End If
            frmTourSrch.Tag = Me.tagData
            frmTourSrch.Show vbModal
            If gCHANGE = False Then Exit Sub
'            If grdPack.Rows > 1 Then
'                ReDim Preserve tour(UBound(tour) + 1)
'            Else
'                ReDim tour(1)
'            End If
'            tour(UBound(tour)).group_id = txtID.Tag
'            tour(UBound(tour)).group_desc = txtItem.Tag
'            tour(UBound(tour)).package_id = grdPack.Tag
'            tour(UBound(tour)).pckg_description = btnsel(0).Tag
'            tour(UBound(tour)).tour_date = btnsel(2).Tag
'            If Line1(0) = 0 Then
'                tour(UBound(tour)).precursor = 1
'            Else
'                tour(UBound(tour)).precursor = 0
'            End If
'            tour(UBound(tour)).joining_day = Line1(2).Tag
'            tour(UBound(tour)).leaving_day = Line1(3).Tag
'            tour(UBound(tour)).joining_time = Line1(1).Tag
'            tour(UBound(tour)).leaving_time = fra(1).Tag
'            'tour(UBound(tour)).sale_status =
'            Call BubbleSort
            
'            Call fill_grid
'            gMODIFY = True
'            gCHANGE = True
'            bSaved = False

            For i = txtID.Tag To txtID.Tag 'first group to last group
            'if i is a nonexistent group, do not create item
                'maybe scroll through tour rather than the
                'rows.  find group and precursor.  need to
                'keep the date of the precursor to determine
                'added variation tour_date.
                flag = False    'initialise flag
                'KC 29/10/02 Allow precursor only in tour
                If grdPack.Rows <= 1 Then
                    ReDim tour(1)
                End If
                For j = 0 To UBound(tour)
                    If i = tour(j).group_id And tour(j).precursor = 1 Then
                        precursor_index = j
                        flag = True
                        Exit For
                    End If
                Next j
                If flag = True Or (flag = False And Line1(0) = 1) Then
                    'verify departure date exists for given package.
                    txtSQL$ = "SELECT DISTINCT package_price.package_id, package_price.start_date, package_header.pckg_description, sale_status, lookup.description as disp_sale_status"
                    txtSQL$ = txtSQL$ & " FROM dbo.lookup, dbo.package_price, dbo.package_header "
                    txtSQL$ = txtSQL$ & " WHERE package_price.package_id = " & grdPack.Tag & ""
                    txtSQL$ = txtSQL$ & " AND lookup.id = sale_status and lookup.type = 'PACKAGE SALE STATUS'"
                    txtSQL$ = txtSQL$ & " AND package_price.start_date = '" & Format(DateAdd("d", (lbl(2).Tag - Line1(2).Tag + 1), tour(j).tour_date), gDateFmt) & "'"
                    txtSQL$ = txtSQL$ & " AND package_price.package_id = package_header.package_id"
                    rcds = ATTEMPT(1, QUERY, txtSQL$, False)
                    If rcds < 0 Then
                        Exit Sub
                    Else
                        If rcds > 0 Then
                            ReDim Preserve tour(UBound(tour) + 1)
                            tour(UBound(tour)).group_id = i
                            tour(UBound(tour)).package_id = grdPack.Tag
                            tour(UBound(tour)).pckg_description = btnSel(0).Tag
                            tour(UBound(tour)).tour_date = Format(DateAdd("d", (lbl(2).Tag - Line1(2).Tag + 1), tour(j).tour_date), gDateFmt)
                            If Line1(0).Tag = 0 Then
                                tour(UBound(tour)).precursor = 1
                            Else
                                tour(UBound(tour)).precursor = 0
                            End If
                            tour(UBound(tour)).group_desc = tour(j).group_desc
                            tour(UBound(tour)).joining_day = Line1(2).Tag
                            tour(UBound(tour)).leaving_day = Line1(3).Tag
                            tour(UBound(tour)).joining_time = Line1(1).Tag
                            tour(UBound(tour)).leaving_time = Fra(1).Tag
                            tour(UBound(tour)).sale_status = RECSET(1)("sale_status")
                            tour(UBound(tour)).disp_sale_status = RECSET(1)("disp_sale_status")
                        End If
                    End If
                End If
            Next i
            Call BubbleSort
            Call fill_grid
            gMODIFY = True
            gCHANGE = True
            bSaved = False
        
        Case 2: ' dash
        
        Case 3: ' add variation
            LoadVBForm frmTourSrch
            If grdPack.Rows > 1 Then
                frmTourSrch.txtGroup(0).Text = grdPack.TextMatrix(grdPack.row, 1)
            Else
                frmTourSrch.txtGroup(0).Text = "1"
                frmTourSrch.txtGroup(1).Text = "Group 1"
            End If
            frmTourSrch.txtGroup(1).Visible = False
            frmTourSrch.txtGroup(2).Visible = True
            frmTourSrch.lbl(1).Visible = False
            frmTourSrch.lbl(4).Visible = False
            frmTourSrch.lbl(5).Visible = True
            frmTourSrch.lbl(6).Visible = True
            frmTourSrch.opt(0).Value = False
            frmTourSrch.opt(1).Value = True
            frmTourSrch.Frame1.enabled = False
            frmTourSrch.lstDateSrch.Visible = False
            frmTourSrch.Tag = Me.tagData
            frmTourSrch.Show vbModal
            If gCHANGE = False Then Exit Sub
            For i = txtID.Tag To lbl(0).Tag 'first group to last group
            'if i is a nonexistent group, do not create item
                'maybe scroll through tour rather than the
                'rows.  find group and precursor.  need to
                'keep the date of the precursor to determine
                'added variation tour_date.
                flag = False    'initialise flag
                'KC 29/10/02 Allow precursor only in tour
                If grdPack.Rows <= 1 Then
                    ReDim tour(1)
                End If
                For j = 0 To UBound(tour)
                    If i = tour(j).group_id And tour(j).precursor = 1 Then
                        precursor_index = j
                        flag = True
                        Exit For
                    End If
                Next j
                If flag = True Then
                    'verify departure date exists for given package.
                    txtSQL$ = "SELECT DISTINCT package_price.package_id, package_price.start_date, package_header.pckg_description, sale_status, lookup.description as disp_sale_status"
                    txtSQL$ = txtSQL$ & " FROM dbo.lookup, dbo.package_price, dbo.package_header "
                    txtSQL$ = txtSQL$ & " WHERE package_price.package_id = " & grdPack.Tag & ""
                    txtSQL$ = txtSQL$ & " AND lookup.id = sale_status and lookup.type = 'PACKAGE SALE STATUS'"
                    txtSQL$ = txtSQL$ & " AND package_price.start_date = '" & Format(DateAdd("d", (lbl(2).Tag - Line1(2).Tag + 1), tour(j).tour_date), gDateFmt) & "'"
                    txtSQL$ = txtSQL$ & " AND package_price.package_id = package_header.package_id"
                    rcds = ATTEMPT(1, QUERY, txtSQL$, False)
                    If rcds < 0 Then
                        Exit Sub
                    Else
                        If rcds > 0 Then
                            ReDim Preserve tour(UBound(tour) + 1)
                            tour(UBound(tour)).group_id = i
                            tour(UBound(tour)).package_id = grdPack.Tag
                            tour(UBound(tour)).pckg_description = btnSel(0).Tag
                            tour(UBound(tour)).tour_date = Format(DateAdd("d", (lbl(2).Tag - Line1(2).Tag + 1), tour(j).tour_date), gDateFmt)
                            If Line1(0).Tag = 0 Then
                                tour(UBound(tour)).precursor = 1
                            Else
                                tour(UBound(tour)).precursor = 0
                            End If
                            tour(UBound(tour)).group_desc = tour(j).group_desc
                            tour(UBound(tour)).joining_day = Line1(2).Tag
                            tour(UBound(tour)).leaving_day = Line1(3).Tag
                            tour(UBound(tour)).joining_time = Line1(1).Tag
                            tour(UBound(tour)).leaving_time = Fra(1).Tag
                            tour(UBound(tour)).sale_status = RECSET(1)("sale_status")
                            tour(UBound(tour)).disp_sale_status = RECSET(1)("disp_sale_status")
                       End If
                    End If
                End If
            Next i
            Call BubbleSort
            Call fill_grid
            gMODIFY = True
            gCHANGE = True
            bSaved = False
        
        Case 4: ' add group 'kc TP 8/10/01
            'need to invoke tourauto and only allow for
            'one date based on precursor tour date
            ' on tour auto, if called from here,
            'setup a tag to indicate blank out
            'date range and include precursor tour date
            'when launching precursor tour.
            LoadVBForm frmTourAuto
            frmTourAuto.Caption = frmTourAuto.Caption & "  [" & txtID.Text & "-" & txtItem.Text & "]"
            frmTourAuto.Tag = txtID.Text
            frmTourAuto.btnSel(0).Tag = "1"    'indicate this is a group add only
            frmTourAuto.Show vbModal
            If gCHANGE = False Then Exit Sub
            'add new group to tour
            gMODIFY = False 'ensure group doesn't overwrite
                            'any existing groups
            Call create_tour(CLng(btnSel(0).Tag), btnSel(2).Tag, grdPack.Tag, Line1(0).Tag, Line1(1).Tag, Line1(2).Tag, Line1(3).Tag, txtID.Tag, txtItem.Tag)
                
    End Select
End Sub
Private Sub txtitem_Change()
    If Loading = False Then
        bFlag = True
    End If
End Sub
Public Sub load_tour()
Dim i As Integer, j As Integer
Dim txtSQL$
Dim rcds&
    ' am-mod ASD-622
    txtSQL = "SELECT t.*, combined = CASE h.isActive WHEN 1 THEN 'Yes' ELSE 'No' END  FROM ("
    ' dc-mod APP-2511
    txtSQL = txtSQL & "SELECT DISTINCT season, group_id as id, group_id, group_desc, tour_date, package_id, pckg_description, joining_day, leaving_day, joining_time, leaving_time, precursor, sale_status, lookup.description as disp_sale_status, PrimaryRevenueAllocation as primary_revenue_allocation FROM dbo.tour, dbo.lookup WHERE tour_id = " & CInt(Me.tagData) & " AND group_id > 0 AND lookup.id = sale_status AND lookup.type = 'PACKAGE SALE STATUS'"
    ' dc-mod APP-2511 end
    txtSQL = txtSQL & ") t LEFT JOIN dbo.package_combined_header h on t.package_id = h.package_id"
    txtSQL = txtSQL & " ORDER BY group_id, tour_date, pckg_description"
    
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        Call ChooseItem(cmbSeason, RECSET(0)("season"))
        ReDim tour(rcds&)
        For i = 1 To rcds&
            tour(i).group_id = RECSET(0)("group_id")
            tour(i).group_desc = RECSET(0)("group_desc")
            tour(i).tour_date = RECSET(0)("tour_date")
            tour(i).package_id = RECSET(0)("package_id")
            tour(i).pckg_description = RECSET(0)("pckg_description")
            tour(i).joining_day = RECSET(0)("joining_day")
            tour(i).leaving_day = RECSET(0)("leaving_day")
            tour(i).joining_time = RECSET(0)("joining_time")
            tour(i).leaving_time = RECSET(0)("leaving_time")
            tour(i).precursor = RECSET(0)("precursor")
            tour(i).sale_status = RECSET(0)("sale_status")
            tour(i).disp_sale_status = RECSET(0)("disp_sale_status")
            ' dc-mod APP-2511
            tour(i).primary_revenue_allocation = RECSET(0)("primary_revenue_allocation")
            ' end
            tour(i).combined = RECSET(0)("combined")
            RECSET(0).MoveNext
        Next i
        Call fill_grid
    End If
End Sub
Public Sub load_variation(group As Integer)
Dim i As Integer, j As Integer
Dim txtSQL$
Dim rcds&
Dim tour_date As Date

    ' dc-mod APP-2511
    txtSQL = "SELECT DISTINCT season, group_id as id, group_id, group_desc, tour_date, package_id, pckg_description, joining_day, leaving_day, joining_time, leaving_time, precursor, sale_status, lookup.description as disp_sale_status, PrimaryRevenueAllocation as primary_revenue_allocation FROM dbo.tour, dbo.lookup WHERE tour_id = " & CInt(Me.tagData) & " AND group_id = " & group & " AND lookup.id = sale_status AND lookup.type = 'PACKAGE SALE STATUS'  ORDER BY group_id"
    ' end
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            Call ChooseItem(cmbSeason, RECSET(0)("season"))
            ReDim tour(rcds&)
            For i = 1 To rcds&
                tour(i).group_id = RECSET(0)("group_id")
                tour(i).group_desc = RECSET(0)("group_desc")
                tour(i).tour_date = RECSET(0)("tour_date")
                tour(i).package_id = RECSET(0)("package_id")
                tour(i).pckg_description = RECSET(0)("pckg_description")
                tour(i).joining_day = RECSET(0)("joining_day")
                tour(i).leaving_day = RECSET(0)("leaving_day")
                tour(i).joining_time = RECSET(0)("joining_time")
                tour(i).leaving_time = RECSET(0)("leaving_time")
                tour(i).precursor = RECSET(0)("precursor")
                tour(i).sale_status = RECSET(0)("sale_status")
                tour(i).disp_sale_status = RECSET(0)("disp_sale_status")
                ' dc-mod APP-2511
                tour(i).primary_revenue_allocation = RECSET(0)("primary_revenue_allocation")
                ' end
            
                RECSET(0).MoveNext
            Next i
            Call fill_grid
        End If
        
End Sub
Public Sub read_tour()
    Dim i   As Integer
    ReDim tour(1)
    For i = 1 To grdPack.Rows
        grdPack.TextMatrix(i, 1) = tour(i).group_id
        grdPack.TextMatrix(i, 2) = tour(i).group_desc
        grdPack.TextMatrix(i, 3) = tour(i).tour_date
        grdPack.TextMatrix(i, 8) = tour(i).package_id
        grdPack.TextMatrix(i, 9) = tour(i).pckg_description
    Next i
End Sub
Public Sub fill_grid()
Dim i       As Integer
Dim j       As Integer
Dim k       As Integer
Dim colour  As Long

    grdPack.clear
    grdPack.Rows = 2
    grdPack.TextMatrix(0, 1) = "Group #"
    grdPack.TextMatrix(0, 2) = "Group Desc"
    grdPack.TextMatrix(0, 3) = "TourDate"
    grdPack.TextMatrix(0, 4) = "Start"
    grdPack.TextMatrix(0, 5) = "Leave"
    grdPack.TextMatrix(0, 6) = "S Time"
    grdPack.TextMatrix(0, 7) = "L Time"
    grdPack.TextMatrix(0, 8) = "Pckg #"
    grdPack.TextMatrix(0, 9) = "Package Desc"
    grdPack.TextMatrix(0, 10) = "Hidden Pckg Sale Status"
    grdPack.TextMatrix(0, 11) = "Sale Status"
    grdPack.TextMatrix(0, 12) = "Combined"
    grdPack.row = 1
    j = 1
    For i = 1 To UBound(tour)
        'KC 10/10/2002 - Improve screen efficiency
        'Only display 1 variation at a time
        If tour(i).group_id = cmbGroup.ItemData(cmbGroup.ListIndex) Then
            grdPack.TextMatrix(j, 1) = tour(i).group_id
            grdPack.ColAlignment(1) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 2) = tour(i).group_desc
            grdPack.ColAlignment(2) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 3) = Format(tour(i).tour_date, gDateFmt)
            grdPack.ColAlignment(3) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 4) = tour(i).joining_day
            grdPack.ColAlignment(4) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 5) = tour(i).leaving_day
            grdPack.ColAlignment(5) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 6) = tour(i).joining_time
            grdPack.ColAlignment(6) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 7) = tour(i).leaving_time
            grdPack.ColAlignment(7) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 8) = tour(i).package_id
            grdPack.ColAlignment(8) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 9) = tour(i).pckg_description
            grdPack.ColAlignment(9) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 10) = tour(i).sale_status
            grdPack.TextMatrix(j, 11) = tour(i).disp_sale_status
            grdPack.ColAlignment(11) = flexAlignLeftCenter
            grdPack.TextMatrix(j, 12) = tour(i).combined
            grdPack.ColAlignment(12) = flexAlignLeftCenter
            j = j + 1
    
            'highlight alternating groups
            If tour(i).precursor Then
                If colour = vbBlue Then
                    colour = vbBlack
                Else
                    colour = vbBlue
                End If
            Else
                colour = vbBlack
            End If
            For k = 1 To grdPack.Cols - 1
                grdPack.col = k
                grdPack.CellForeColor = colour
            Next k

            If i < UBound(tour) Then
                grdPack.Rows = grdPack.Rows + 1
                grdPack.row = grdPack.row + 1
            End If
        End If
    Next i
    grdPack.row = 1
End Sub

Public Sub create_tour(inMain As Long, inAlt As String, inNum As String, inBDay As String, inEDay As String, inBTime As String, inETime As String, inDate1 As Date, Optional inDate2 As Date)  'kc change inNum from integer to string
Dim txtSQL$
Dim i As Integer, j As Integer, iGrp  As Integer
Dim sGrp As String
Dim fNum As Integer, fAlt As Long, fBDay As Integer, fEDay As Integer   'new fields to allow offset per package.
Dim gNum As String, gAlt As String, gBDay As String, gEDay As String, gBTime As String
Dim gETime As String, fBTime As String, fETime As String  'new fields to allow offset per package.
Dim pass As Boolean

    If Len(Me.tagData) <= 0 Or gMODIFY Then 'if new or modified tour
        ReDim tour(0)
        iGrp = 1
    Else 'must be adding new items to existing tour.
        txtSQL$ = "SELECT Max(group_id) From dbo.tour WHERE tour_id = " & Me.tagData & ""
        If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
            Exit Sub
        Else
            iGrp = RECSET(0).fields(0).Value + 1
        End If
            
    End If

    'Get all departure dates for the precursor tour
    txtSQL$ = "SELECT DISTINCT package_price.package_id, package_price.start_date,"
    txtSQL$ = txtSQL$ & " package_header.pckg_description, no_days, sale_status, lookup.description as disp_sale_status"
    txtSQL$ = txtSQL$ & " FROM dbo.lookup, dbo.package_header INNER JOIN dbo.package_price ON"
    txtSQL$ = txtSQL$ & " package_header.package_id = package_price.package_id"
    txtSQL$ = txtSQL$ & " WHERE lookup.id = sale_status AND lookup.type = 'PACKAGE SALE STATUS'"
    txtSQL$ = txtSQL$ & " AND package_price.package_id = " & inMain & " "
    txtSQL$ = txtSQL$ & " AND package_price.start_date >= '" & Format(inDate1, gDateFmt) & "' AND package_price.start_date <= '" & Format(inDate2, gDateFmt) & "' ORDER BY package_price.start_date"
    If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
        Exit Sub
    Else
        If RECSET(0).EOF Then
            Call MsgBox("Precursor Tour records not found.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        RECSET(0).MoveFirst  'GROUP
        
            For i = 0 To RECSET(0).RecordCount - 1
                cmbGroup.AddItem Fra(1).Tag & Format(RECSET(0)("start_date"), "ddMMMyy")
                cmbGroup.ItemData(cmbGroup.NewIndex) = iGrp
                If gMODIFY And Not pass Then
                    ReDim tour(1)
                    pass = True
                Else
                    ReDim Preserve tour(UBound(tour) + 1)
                End If
                tour(UBound(tour)).group_id = iGrp
                tour(UBound(tour)).group_desc = Fra(1).Tag & Format(RECSET(0)("start_date"), "ddMMMyy")
                tour(UBound(tour)).tour_date = RECSET(0)("start_date")
                tour(UBound(tour)).package_id = RECSET(0)("package_id")
                tour(UBound(tour)).pckg_description = RECSET(0)("pckg_description")
                tour(UBound(tour)).precursor = True
                tour(UBound(tour)).joining_day = 1
                tour(UBound(tour)).leaving_day = RECSET(0)("no_days")
                tour(UBound(tour)).joining_time = "06:00"
                tour(UBound(tour)).leaving_time = "22:00"
                tour(UBound(tour)).sale_status = RECSET(0)("sale_status")
                tour(UBound(tour)).disp_sale_status = RECSET(0)("disp_sale_status")
                'get real begin and end times
                txtSQL$ = "select min(start_time) as s_time from dbo.package_detail_supplier where start_day = 1 and package_id = " & inMain
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(1)("s_time")) Then
                        tour(UBound(tour)).joining_time = Format(RECSET(1)("s_time"), "hh:mm")
                    Else
                        tour(UBound(tour)).joining_time = "08:00"
                    End If
                End If
                txtSQL$ = "select  max(start_time) as e_time from dbo.package_detail_supplier, dbo.package_header where start_day = package_header.no_days and package_detail_supplier.package_id = package_header.package_id and package_header.package_id = " & inMain
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(1)("e_time")) Then
                        tour(UBound(tour)).leaving_time = Format(RECSET(1)("e_time"), "hh:mm")
                    Else
                        tour(UBound(tour)).leaving_time = "18:00"
                    End If
                End If
 
                'check if any variations listed
                If Len(inAlt) > 0 Then
                    gNum = inNum
                    gAlt = inAlt
                    gBDay = inBDay
                    gEDay = inEDay
                    gBTime = inBTime
                    gETime = inETime
                    If InStr(gAlt, ",") > 0 Then
                        fNum = Trim$(Left$(inNum, InStr(inNum, ",") - 1))
                        fAlt = Trim$(Left$(inAlt, InStr(inAlt, ",") - 1))
                        fBDay = Trim$(Left$(inBDay, InStr(inBDay, ",") - 1))
                        fEDay = Trim$(Left$(inEDay, InStr(inEDay, ",") - 1))
                        fBTime = Trim$(Left$(inBTime, InStr(inBTime, ",") - 1))
                        fETime = Trim$(Left$(inETime, InStr(inETime, ",") - 1))
                    Else
                        fNum = gNum
                        fAlt = gAlt
                        fBDay = gBDay
                        fEDay = gEDay
                        fBTime = gBTime
                        fETime = gETime
                    End If
                    Do While Not gAlt = ""
                        txtSQL$ = "SELECT DISTINCT package_price.package_id, package_price.start_date, package_header.pckg_description, sale_status, lookup.description as disp_sale_status"
                        txtSQL$ = txtSQL$ & " FROM dbo.lookup, dbo.package_header INNER JOIN dbo.package_price ON"
                        txtSQL$ = txtSQL$ & " package_header.package_id = package_price.package_id"
                        txtSQL$ = txtSQL$ & " WHERE package_price.package_id = " & fAlt & ""
                        txtSQL$ = txtSQL$ & " AND lookup.id = sale_status AND lookup.type = 'PACKAGE SALE STATUS'"
                        txtSQL$ = txtSQL$ & " AND package_price.start_date = '" & Format(DateAdd("d", (fNum - fBDay + 1), RECSET(0)("start_Date")), gDateFmt) & "'"
                        txtSQL$ = txtSQL$ & " ORDER BY package_price.package_id, package_price.start_date"
                        If ATTEMPT(1, QUERY, txtSQL$, False) < 0 Then
                            Exit Sub
                        Else
                            If Not RECSET(1).EOF Then
                                Do While Not RECSET(1).EOF
                                    ReDim Preserve tour(UBound(tour) + 1)
                                    tour(UBound(tour)).group_id = iGrp
                                    tour(UBound(tour)).group_desc = Fra(1).Tag & Format(RECSET(0)("start_date"), "ddMMMyy")
                                    tour(UBound(tour)).tour_date = RECSET(1)("start_date")
                                    tour(UBound(tour)).package_id = RECSET(1)("package_id")
                                    tour(UBound(tour)).pckg_description = RECSET(1)("pckg_description")
                                    tour(UBound(tour)).joining_day = fBDay
                                    tour(UBound(tour)).leaving_day = fEDay
                                    tour(UBound(tour)).joining_time = fBTime
                                    tour(UBound(tour)).leaving_time = fETime
                                    tour(UBound(tour)).sale_status = RECSET(1)("sale_status")
                                    tour(UBound(tour)).disp_sale_status = RECSET(1)("disp_sale_status")
                                    tour(UBound(tour)).precursor = False
                                    If Not RECSET(1).EOF Then
                                        RECSET(1).MoveNext
                                    End If
                                Loop
                            End If
                        End If
                        If InStr(gAlt, ",") > 0 Then
                            gAlt = mId(gAlt, InStr(gAlt, ",") + 1, Len(gAlt) - InStr(gAlt, ","))
                            If InStr(gAlt, ",") > 0 Then
                                fAlt = Trim$(Left$(gAlt, InStr(gAlt, ",") - 1))
                            Else
                                fAlt = gAlt
                            End If
                        Else
                            gAlt = ""
                        End If
                        If InStr(gNum, ",") > 0 Then
                            gNum = mId(gNum, InStr(gNum, ",") + 1, Len(gNum) - InStr(gNum, ","))
                            If InStr(gNum, ",") > 0 Then
                                fNum = Trim$(Left$(gNum, InStr(gNum, ",") - 1))
                            Else
                                fNum = gNum
                            End If
                        Else
                            gNum = ""
                        End If
                        If InStr(gBDay, ",") > 0 Then
                            gBDay = mId(gBDay, InStr(gBDay, ",") + 1, Len(gBDay) - InStr(gBDay, ","))
                            If InStr(gBDay, ",") > 0 Then
                                fBDay = Trim$(Left$(gBDay, InStr(gBDay, ",") - 1))
                            Else
                                fBDay = gBDay
                            End If
                        Else
                            gBDay = ""
                        End If
                        If InStr(gEDay, ",") > 0 Then
                            gEDay = mId(gEDay, InStr(gEDay, ",") + 1, Len(gEDay) - InStr(gEDay, ","))
                            If InStr(gEDay, ",") > 0 Then
                                fEDay = Trim$(Left$(gEDay, InStr(gEDay, ",") - 1))
                            Else
                                fEDay = gEDay
                            End If
                        Else
                            gEDay = ""
                        End If
                        If InStr(gBTime, ",") > 0 Then
                            gBTime = mId(gBTime, InStr(gBTime, ",") + 1, Len(gBTime) - InStr(gBTime, ","))
                            If InStr(gBTime, ",") > 0 Then
                                fBTime = Trim$(Left$(gBTime, InStr(gBTime, ",") - 1))
                            Else
                                fBTime = gBTime
                            End If
                        Else
                            gBTime = ""
                        End If
                        If InStr(gETime, ",") > 0 Then
                            gETime = mId(gETime, InStr(gETime, ",") + 1, Len(gETime) - InStr(gETime, ","))
                            If InStr(gETime, ",") > 0 Then
                               fETime = Trim$(Left$(gETime, InStr(gETime, ",") - 1))
                            Else
                                fETime = gETime
                            End If
                        Else
                            gETime = ""
                        End If
                    Loop
                End If
                If Not RECSET(0).EOF Then
                    RECSET(0).MoveNext
                End If

                iGrp = iGrp + 1
            Next i
            Call ChooseItem(cmbGroup, iGrp - 1)
            
    End If
    gMODIFY = True
    Call BubbleSort
    Call fill_grid
End Sub

Private Sub BubbleSort()
Dim i As Integer, j As Integer
Dim hold As tour_detail
 
    For i = 1 To UBound(tour)
        For j = 1 To UBound(tour) - 1
            If tour(j).group_id > tour(j + 1).group_id Then
                hold.group_id = tour(j).group_id
                hold.group_desc = tour(j).group_desc
                hold.tour_date = tour(j).tour_date
                hold.offset = tour(j).offset
                hold.joining_day = tour(j).joining_day
                hold.leaving_day = tour(j).leaving_day
                hold.joining_time = tour(j).joining_time
                hold.leaving_time = tour(j).leaving_time
                hold.package_id = tour(j).package_id
                hold.pckg_description = tour(j).pckg_description
                hold.precursor = tour(j).precursor
                hold.sale_status = tour(j).sale_status
                hold.disp_sale_status = tour(j).disp_sale_status
                ' dc-mod APP-2511
                hold.primary_revenue_allocation = tour(j).primary_revenue_allocation
                ' end
                
                tour(j).group_id = tour(j + 1).group_id
                tour(j).group_desc = tour(j + 1).group_desc
                tour(j).tour_date = tour(j + 1).tour_date
                tour(j).offset = tour(j + 1).offset
                tour(j).joining_day = tour(j + 1).joining_day
                tour(j).leaving_day = tour(j + 1).leaving_day
                tour(j).joining_time = tour(j + 1).joining_time
                tour(j).leaving_time = tour(j + 1).leaving_time
                tour(j).package_id = tour(j + 1).package_id
                tour(j).pckg_description = tour(j + 1).pckg_description
                tour(j).precursor = tour(j + 1).precursor
                tour(j).sale_status = tour(j + 1).sale_status
                tour(j).disp_sale_status = tour(j + 1).disp_sale_status
                ' dc-mod APP-2511
                tour(j).primary_revenue_allocation = tour(j + 1).primary_revenue_allocation
                ' end
                
                tour(j + 1).group_id = hold.group_id
                tour(j + 1).group_desc = hold.group_desc
                tour(j + 1).tour_date = hold.tour_date
                tour(j + 1).offset = hold.offset
                tour(j + 1).joining_day = hold.joining_day
                tour(j + 1).leaving_day = hold.leaving_day
                tour(j + 1).joining_time = hold.joining_time
                tour(j + 1).leaving_time = hold.leaving_time
                tour(j + 1).package_id = hold.package_id
                tour(j + 1).pckg_description = hold.pckg_description
                tour(j + 1).precursor = hold.precursor
                tour(j + 1).sale_status = hold.sale_status
                tour(j + 1).disp_sale_status = hold.disp_sale_status
                ' dc-mod APP-2511
                tour(j + 1).primary_revenue_allocation = hold.primary_revenue_allocation
                ' end
                
            ElseIf (tour(j).group_id = tour(j + 1).group_id) And (tour(j).tour_date >= tour(j + 1).tour_date) Then 'kc change from "<=" to "="
                hold.group_id = tour(j).group_id
                hold.group_desc = tour(j).group_desc
                hold.tour_date = tour(j).tour_date
                hold.offset = tour(j).offset
                hold.joining_day = tour(j).joining_day
                hold.leaving_day = tour(j).leaving_day
                hold.joining_time = tour(j).joining_time
                hold.leaving_time = tour(j).leaving_time
                hold.package_id = tour(j).package_id
                hold.pckg_description = tour(j).pckg_description
                hold.precursor = tour(j).precursor
                hold.sale_status = tour(j).sale_status
                hold.disp_sale_status = tour(j).disp_sale_status
                ' dc-mod APP-2511
                hold.primary_revenue_allocation = tour(j).primary_revenue_allocation
                ' end

                tour(j).group_id = tour(j + 1).group_id
                tour(j).group_desc = tour(j + 1).group_desc
                tour(j).tour_date = tour(j + 1).tour_date
                tour(j).offset = tour(j + 1).offset
                tour(j).joining_day = tour(j + 1).joining_day
                tour(j).leaving_day = tour(j + 1).leaving_day
                tour(j).joining_time = tour(j + 1).joining_time
                tour(j).leaving_time = tour(j + 1).leaving_time
                tour(j).package_id = tour(j + 1).package_id
                tour(j).pckg_description = tour(j + 1).pckg_description
                tour(j).precursor = tour(j + 1).precursor
                tour(j).sale_status = tour(j + 1).sale_status
                tour(j).disp_sale_status = tour(j + 1).disp_sale_status
                ' dc-mod APP-2511
                tour(j).primary_revenue_allocation = tour(j + 1).primary_revenue_allocation
                ' end

                tour(j + 1).group_id = hold.group_id
                tour(j + 1).group_desc = hold.group_desc
                tour(j + 1).tour_date = hold.tour_date
                tour(j + 1).offset = hold.offset
                tour(j + 1).joining_day = hold.joining_day
                tour(j + 1).leaving_day = hold.leaving_day
                tour(j + 1).joining_time = hold.joining_time
                tour(j + 1).leaving_time = hold.leaving_time
                tour(j + 1).package_id = hold.package_id
                tour(j + 1).pckg_description = hold.pckg_description
                tour(j + 1).precursor = hold.precursor
                tour(j + 1).sale_status = hold.sale_status
                tour(j + 1).disp_sale_status = hold.disp_sale_status
                ' dc-mod APP-2511
                tour(j + 1).primary_revenue_allocation = hold.primary_revenue_allocation
                ' end
                
            End If
        Next j
    Next i

End Sub
