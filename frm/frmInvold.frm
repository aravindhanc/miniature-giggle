VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmInv 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Inventory Control"
   ClientHeight    =   5985
   ClientLeft      =   120
   ClientTop       =   675
   ClientWidth     =   11190
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmInv.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5985
   ScaleWidth      =   11190
   Tag             =   "Company"
   Begin VB.TextBox txtInv 
      Height          =   285
      Left            =   9480
      TabIndex        =   14
      Top             =   90
      Width           =   1575
   End
   Begin VB.TextBox txt 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   120
      TabIndex        =   13
      Top             =   5520
      Width           =   1575
   End
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   5520
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   3375
      _ExtentX        =   5953
      _ExtentY        =   3836
      _Version        =   393216
      Rows            =   1
      Cols            =   3
      FixedRows       =   0
      FixedCols       =   0
      BackColorBkg    =   16777215
      GridColorFixed  =   16777215
      GridLines       =   0
      GridLinesFixed  =   0
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Save"
      Height          =   375
      Index           =   1
      Left            =   8040
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5520
      Width           =   1455
   End
   Begin VB.OptionButton opt 
      Caption         =   "By Year"
      Height          =   375
      Index           =   1
      Left            =   1320
      TabIndex        =   11
      Top             =   4920
      Width           =   1095
   End
   Begin VB.OptionButton opt 
      Caption         =   "By Month"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   4920
      Width           =   1095
   End
   Begin VB.ListBox lstDate 
      Height          =   2010
      Left            =   120
      TabIndex        =   5
      Top             =   2880
      Width           =   2895
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   0
      Left            =   9600
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5520
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid grdAllot 
      Height          =   1215
      Left            =   3720
      TabIndex        =   3
      Top             =   360
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   2143
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin MSFlexGridLib.MSFlexGrid grdDet 
      Height          =   3375
      Left            =   3720
      TabIndex        =   8
      Top             =   1920
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   5953
      _Version        =   393216
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Left            =   8160
      TabIndex        =   15
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Allotments List:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2175
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Allotment :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   4680
      TabIndex        =   2
      Top             =   120
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   5
      X1              =   0
      X2              =   11040
      Y1              =   5415
      Y2              =   5415
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   4
      X1              =   0
      X2              =   11040
      Y1              =   5400
      Y2              =   5400
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Dates A&vailable:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   4
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Allotment Details:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   4680
      TabIndex        =   7
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   11040
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   11040
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open Allotment..."
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Find &Allotment"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Find Allotment in Pool..."
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Allotment Release Report"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "Recalculate Allotment &Sold"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "Available Waitlist Items"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Allotment"
      Index           =   1
      Begin VB.Menu allotmnu 
         Caption         =   "&Add"
         Index           =   0
         Begin VB.Menu addmnu 
            Caption         =   "&New Allotment..."
            Index           =   0
         End
         Begin VB.Menu addmnu 
            Caption         =   "&Add Release Dates..."
            Index           =   1
         End
      End
      Begin VB.Menu allotmnu 
         Caption         =   "&Delete"
         Index           =   1
         Begin VB.Menu delmnu 
            Caption         =   "&Allotment && Details"
            Index           =   0
         End
         Begin VB.Menu delmnu 
            Caption         =   "&Release Date(s)"
            Index           =   1
         End
      End
      Begin VB.Menu allotmnu 
         Caption         =   "&Modify..."
         Index           =   2
      End
      Begin VB.Menu allotmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu allotmnu 
         Caption         =   "&Rename Allotment"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Details"
      Index           =   2
      Begin VB.Menu detmnu 
         Caption         =   "&Add Allotment Details "
         Index           =   0
      End
      Begin VB.Menu detmnu 
         Caption         =   "&Delete Allotment Details"
         Index           =   1
      End
      Begin VB.Menu detmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu detmnu 
         Caption         =   "Notations"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Inventory &Pool"
      Index           =   3
      Begin VB.Menu poolmnu 
         Caption         =   "&Add Inventory Pool"
         Index           =   0
      End
      Begin VB.Menu poolmnu 
         Caption         =   "&Delete Inventory Pool"
         Index           =   1
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Inventory"
      Index           =   4
      Begin VB.Menu specmnu 
         Caption         =   "&Build Departure Date(s)"
         Index           =   0
      End
      Begin VB.Menu specmnu 
         Caption         =   "&Modify Departure Date"
         Index           =   1
      End
      Begin VB.Menu specmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu specmnu 
         Caption         =   "Build &Hotel Departures"
         Index           =   3
      End
      Begin VB.Menu specmnu 
         Caption         =   "Modify Hotel &Departures"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   5
      Begin VB.Menu rptmnu 
         Caption         =   "&Inventory Status Report..."
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Allotment  Reservations by Date"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Allotment &Passenger List by Date"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Notes"
      Index           =   6
   End
End
Attribute VB_Name = "frmInv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim saveFindTxt         As String
Dim Loading             As Integer
Dim delete_flag         As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Const title             As String = "Inventory Control"

Private Sub addmnu_Click(Index As Integer)
Dim i As Integer, allot_found As Integer
Dim txtSQL$

    Select Case Index
    Case 0: 'add new allotment
        gCHANGE = False
        gMODIFY = False
        LoadVBForm frmAddInv
        frmAddInv.Caption = "Add " & frmAddInv.Caption
        frmAddInv.Show vbModal
        If gCHANGE Then
            If grd.Rows > 1 Then
                grd.Rows = grd.Rows + 1
            Else
                addmnu(1).enabled = prvDelete
                delmnu(0).enabled = prvDelete
                delmnu(1).enabled = prvDelete
                allotmnu(1).enabled = prvDelete
                allotmnu(2).enabled = prvModify
                detmnu(0).enabled = prvModify
                detmnu(1).enabled = prvDelete
                poolmnu(0).enabled = prvModify
                poolmnu(1).enabled = prvDelete
            End If
            grd.TextMatrix(grd.Rows - 1, 0) = frmAddInv.txtItem(0).Text
            grd.TextMatrix(grd.Rows - 1, 1) = frmAddInv.txtItem(0).Text
            grd.TextMatrix(grd.Rows - 1, 2) = frmAddInv.txtItem(3).Text
            grd.TextMatrix(grd.Rows - 1, 3) = frmAddInv.cmbInv.ItemData(frmAddInv.cmbInv.ListIndex)

            grd.Row = grd.Rows - 1
            Call grd_Click
            Unload frmAddInv
            Set frmAddInv = Nothing
        End If
        
    Case 1: 'add dates to existing allotment
        If Len(grd.TextMatrix(grd.Row, 1)) <= 0 Then Exit Sub
        
        gCHANGE = False
        gMODIFY = False
        frmAddInv.Tag = "D"
        LoadVBForm frmAddInv
        frmAddInv.Caption = "Add " & frmAddInv.Caption
        frmAddInv.txtItem(0).Text = grd.TextMatrix(grd.Row, 1)
        frmAddInv.txtItem(3).Text = grd.TextMatrix(grd.Row, 2)
        frmAddInv.DTPick(0).Value = grdAllot.TextMatrix(grdAllot.Row, 1)
        frmAddInv.DTPick(1).Value = grdAllot.TextMatrix(grdAllot.Row, 2)
        Call ChooseItem(frmAddInv.cmbInv, grd.TextMatrix(grd.Row, 3))
        
        Select Case grdAllot.TextMatrix(grdAllot.Row, 3)
        Case "A"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(0).Value = True
        Case "AR"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(1).Value = True
        Case "AQ"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(2).Value = True
        Case "F"
            frmAddInv.optInv(1).Value = True
            frmAddInv.optInv1(0).Value = True
        Case "FR"
            frmAddInv.optInv(1).Value = True
            frmAddInv.optInv1(1).Value = True
        End Select
        frmAddInv.Fra(0).enabled = False    'Disable
        frmAddInv.Fra(1).enabled = False
        frmAddInv.cmbInv.enabled = False
        frmAddInv.txtItem(3).enabled = False
        
        frmAddInv.Show vbModal
        If gCHANGE Then
            allot_found = 0
            For i = 0 To grdAllot.Rows - 1
                allot_found = 1
                txtSQL$ = "SELECT 0, inventory.begin_date, inventory.end_date, inventory.cutoff_days, " & _
                    "inventory.release_begin_date, inventory.release_end_date, inventory.creator_id, " & _
                    "inventory.creation_date, a.description as descA " & _
                    "FROM inventory, inventory AS a " & _
                    "WHERE inventory.allotment_id = '" & _
                    frmAddInv.txtItem(0).Text & _
                    "' AND inventory.inventory_id = a.inventory_id " & _
                    "AND a.allotment_id = '0' " & _
                    "ORDER BY inventory.allotment_id, inventory.begin_date"
                Call grd_Click
                Exit For
            Next i
            Unload frmAddInv
            Set frmAddInv = Nothing
        End If
    End Select
    
End Sub
Private Sub allotmnu_Click(Index As Integer)
Dim i As Integer
Dim allot_found As Integer
Dim inv_pool As Integer
Dim rcds As Integer
Dim txtSQL$, lstStr$, rcom$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 2:     'Modify
        gCHANGE = False
        gMODIFY = True
        If grdAllot.TextMatrix(grdAllot.Row, 1) <> "" Then
            LoadVBForm frmAddInv
            frmAddInv.Caption = "Modify " & frmAddInv.Caption
            frmAddInv.txtItem(0).Text = grd.TextMatrix(grd.Row, 1)
            frmAddInv.txtItem(3).Text = grd.TextMatrix(grd.Row, 2)
            frmAddInv.DTPick(0).Value = grdAllot.TextMatrix(grdAllot.Row, 1)
            frmAddInv.DTPick(1).Value = grdAllot.TextMatrix(grdAllot.Row, 2)
            frmAddInv.txtItem(1).Text = Val(grdAllot.TextMatrix(grdAllot.Row, 4))
            Call ChooseItem(frmAddInv.cmbInv, grd.TextMatrix(grd.Row, 3))
            
            frmAddInv.Show vbModal
            If gCHANGE Then
                txtSQL$ = "SELECT 0,inventory.begin_date, inventory.end_date, inventory.cutoff_days, inventory.release_begin_date, inventory.release_end_date, inventory.creator_id, inventory.creation_date, a.description as descA FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & frmInv.Tag & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' ORDER BY inventory.allotment_id, inventory.begin_date" 'iv
                Call LoadGrid(grdAllot, txtSQL$, "Allotment" & vbTab & "Description" & vbTab & "Begin Date" & vbTab & "End Date" & vbTab & "Cutoff Days" & vbTab & "Release Begin" & vbTab & "Release End" & vbTab & "Creator" & vbTab & "Creation Date" & vbTab & "Inv. Pool") 'iv
                Unload frmAddInv
                Set frmAddInv = Nothing
                Call grd_Click
            End If
        Else
            Exit Sub
        End If
     cmdMain(1).Tag = "A"
        
    Case 4:     'Rename Allotment
        If grd.TextMatrix(grd.Row, 1) <> "" Then
            With cib
                .BoxCaption = "Rename Allotment"
                .BoxPromptText = "Enter New Allotment Code"
                .BoxDataType = ibxText
                .ConvertUppercase = True
                .InputBoxValue grd.TextMatrix(grd.Row, 1), rcom$, m
            End With
            If m <> vbCancel Then
                If Len(rcom$) > 0 And rcom$ <> grd.TextMatrix(grd.Row, 1) Then
                    txtSQL$ = "UPDATE inventory_detail_group SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"  'kc TP
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub 'kc TP
                    
                    txtSQL$ = "UPDATE inventory_detail SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub
                    
                    txtSQL$ = "UPDATE inventory SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub
                     
                    grd.TextMatrix(grd.Row, 1) = rcom$
                End If
            End If
        End If
    End Select
    
End Sub
Private Sub cmbStat_Click()
Dim i As Integer
    
    For i = grdDet.Row To grdDet.rowsel
        grdDet.TextMatrix(i, grdDet.col) = cmbStat.Text
        If cmbStat.ListIndex > -1 Then
            grdDet.RowData(i) = cmbStat.ItemData(cmbStat.ListIndex)
        End If
    Next
    cmdMain(1).Tag = "D"
    cmdMain(1).enabled = True
    
End Sub
Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim stat$
Dim txtSQL$
Dim reply As Integer

    Select Case Index
    Case 0:   'close
        Call flemnu_Click(8)
        
    Case 1:   'save
        For i = 1 To grdDet.Rows - 1
            For j = 1 To grdDet.Cols - 2
                If Len(Trim$(grdDet.TextArray(i * grdDet.Cols + j))) < 1 Then
                    grdDet.TextArray(i * grdDet.Cols + j) = 0
                End If
            Next j
        Next i
        
        gDB.BeginTrans
        For i = 1 To grdDet.Rows - 1
            txtSQL$ = "SELECT allotment_sold, allotment_status FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 1), gDateFmt) & "'"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                If Int(grdDet.TextArray(i * grdDet.Cols + 4)) < RECSET(1)("allotment_sold") Then
                    Call MsgBox("Your data cannot be saved because the Current Allotment is less than the Allotment Sold.", vbExclamation, GetAppTitle)
                    gDB.RollbackTrans
                    Exit Sub
                End If
                If grdDet.RowData(i) = 1 Then
                    stat$ = "O"
                ElseIf grdDet.RowData(i) = 2 Then
                    stat$ = "C"
                ElseIf grdDet.RowData(i) = 3 Then
                    stat$ = "W"
                ElseIf grdDet.RowData(i) = 4 Then
                    stat$ = "R"
                Else
                    stat$ = RECSET(1)("allotment_status")
                End If
                txtSQL$ = "UPDATE inventory_detail SET original_allotment = " & grdDet.TextMatrix(i, 3) & ", allotment_sold = " & grdDet.TextMatrix(i, 5) & ", current_allotment = " & grdDet.TextMatrix(i, 4) & ", on_waitlist = " & grdDet.TextMatrix(i, 6) & ", allotment_single = " & grdDet.TextMatrix(i, 7) & ", allotment_single_sold = " & grdDet.TextMatrix(i, 8) & ", single_waitlist = " & grdDet.TextMatrix(i, 9) & ", allotment_status = '" & stat$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 1), gDateFmt) & "'"  'kc
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
        
        gDB.CommitTrans

        MsgBox "Your data has been successfully Saved.", vbExclamation, GetAppTitle
        gCHANGE = True
        grd.enabled = True
        grdAllot.enabled = True
        lstDate.enabled = True
        For i = 0 To 5
            If i = 4 Then
                If prvModify Then
                    mnu(i).enabled = True
                End If
            Else
                mnu(i).enabled = True
            End If
        Next i

        cmdMain(1).enabled = False
    
    End Select
    
End Sub
Private Sub delmnu_Click(Index As Integer)
Dim txtSQL$
Dim bFlag As Boolean
Dim reply&
    
    bFlag = False
    Select Case Index
        Case 0: 'delete allotment and detail
            grdAllot.col = 1
            If Len(grdAllot.Text) <= 0 Then Exit Sub
    
            If MsgBox("Are you sure you want to DELETE Allotment [" & grd.TextMatrix(grd.Row, 1) & "]", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
        
            'KC MOD 482 - Do not allow delete if allotment has been sold.
             txtSQL$ = "Select allotment_id, allotment_date, allotment_sold FROM inventory_detail where allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND allotment_sold > 0"
             If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                 If Not RECSET(0).EOF Then
                     Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                     Exit Sub
                 End If
             End If
            
            gDB.BeginTrans
                'KC Error 309 - Delete inventory_detail_group as well
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            gDB.CommitTrans
            delete_flag = True
                    
            If grd.Rows = grd.FixedRows + 1 Then
                grd.Rows = grd.FixedRows + 2
                grd.RemoveItem (grd.Row)
            Else
                grd.RemoveItem (grd.Row)
            End If
          
            
            If grdAllot.Rows = grdAllot.FixedRows + 1 Then
                grdAllot.Rows = grdAllot.FixedRows + 2
                grdAllot.RemoveItem (grdAllot.Row)
            Else
                grdAllot.RemoveItem (grdAllot.Row)
            End If
    
            grdAllot.Row = 1
            grdAllot.col = 1
            Call grd_Click
        
        Case 1: 'delete dates only
            grdAllot.col = 1
            If Len(grdAllot.Text) <= 0 Then Exit Sub
           'KC Error 309 - Ensure we are deleting a Release Date Range, not entire allotment
           ' If MsgBox("Are you sure you want to DELETE Allotment Block For [" & grdAllot.TextMatrix(grdAllot.Row, 1) & "] To [" & grdAllot.TextMatrix(grdAllot.Row, 2) & "]", vbYesNo, GetAppTitle) = vbNo Then
            If MsgBox("Are you sure you want to DELETE Release Dates For [" & grdAllot.TextMatrix(grdAllot.Row, 7) & "] To [" & grdAllot.TextMatrix(grdAllot.Row, 8) & "]", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
    
            gDB.BeginTrans
            If grdAllot.Rows <= grdAllot.FixedRows + 1 Then  'if only one date range for particular allotment_id
                'KC Error 309 - Delete inventory_detail_group as well
                reply& = MsgBox("This action will delete all allotment details.  Are you sure you wish to continue?", vbYesNo, GetAppTitle)
                If reply& = vbNo Then Exit Sub
                
                'KC MOD 482 - Do not allow delete if allotment has been sold.
                 txtSQL$ = "Select allotment_id, allotment_date, allotment_sold FROM inventory_detail where allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND allotment_sold > 0"
                 If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                     If Not RECSET(0).EOF Then
                         Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                         gDB.RollbackTrans
                         Exit Sub
                     End If
                 End If
            
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                delete_flag = True
                bFlag = True
            Else
                'KC Error 309 - Delete Release Date Range, not all inventory
'                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND begin_date >= '" & grdAllot.TextMatrix(grdAllot.Row, 1) & "' AND end_date <= '" & grdAllot.TextMatrix(grdAllot.Row, 2) & "'"
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND release_begin_date = '" & grdAllot.TextMatrix(grdAllot.Row, 7) & "' AND release_end_date = '" & grdAllot.TextMatrix(grdAllot.Row, 8) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                delete_flag = True
            End If
    
            gDB.CommitTrans
            If bFlag = True Then
                If grd.Rows = grd.FixedRows + 1 Then
                    grd.Rows = grd.FixedRows + 2
                    grd.RemoveItem (grd.Row)
                Else
                    grd.RemoveItem (grd.Row)
                End If
            End If
            
            If grdAllot.Rows = grdAllot.FixedRows + 1 Then
                grdAllot.Rows = grdAllot.FixedRows + 2
                grdAllot.RemoveItem (grdAllot.Row)
            Else
                grdAllot.RemoveItem (grdAllot.Row)
            End If
            
            grdAllot.Row = 1
            grdAllot.col = 1
            Call grd_Click
    End Select
End Sub

Private Sub detmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
Dim dBeg_date As Date
Dim dEnd_date As Date
Dim bStr As String
Dim eStr As String
Dim minrow As Integer
Dim maxrow As Integer

    Select Case Index
        Case 0:   'add details
            gCHANGE = False
            gMODIFY = False
            txtSQL$ = "SELECT Min(inventory.begin_date) as min_date, max(inventory.end_date) as max_date FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.Row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' "
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                dBeg_date = RECSET(0)("min_date")
                dEnd_date = RECSET(0)("max_date")
            End If
            LoadVBForm frmAddInv1
            frmAddInv1.Caption = "Add " & frmAddInv1.Caption
            frmAddInv1.txtItem(0).Text = Trim$(grd.TextMatrix(grd.Row, 1))
            frmAddInv1.DTPick(0).Value = dBeg_date
            frmAddInv1.DTPick(0).Tag = dBeg_date
            frmAddInv1.DTPick(1).Value = dEnd_date
            frmAddInv1.DTPick(1).Tag = dEnd_date
            frmAddInv1.Show vbModal
            If gCHANGE Then
                Call grd_Click

                Unload frmAddInv1
                Set frmAddInv1 = Nothing
            End If

        Case 1:   'delete
            If Len(grdDet.TextArray(grdDet.Row * grdDet.Cols + 1)) <= 0 Then Exit Sub
            If MsgBox("THIS ACTION WILL PERMANENTLY DELETE INVENTORY.  Are you sure you want to DELETE the Allotment Date(s) From [" & grdDet.TextMatrix(grdDet.Row, 1) & "] To [" & grdDet.TextMatrix(grdDet.rowsel, 1) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If

            If grdDet.Row <= 0 Then Exit Sub

            'KC MOD 482 - Do not allow delete if allotment has been sold.
            If grdDet.Row > grdDet.rowsel Then
                maxrow = grdDet.Row
                minrow = grdDet.rowsel
            Else
                minrow = grdDet.Row
                maxrow = grdDet.rowsel
            End If
            For i = minrow To maxrow
                If grdDet.TextMatrix(i, 5) > 0 Then
                    Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                    Exit Sub
                End If
            Next i
            
            gDB.BeginTrans
            For i = grdDet.Row To grdDet.rowsel
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            Next i
            delete_flag = True
            gDB.CommitTrans

            For i = grdDet.Row To grdDet.rowsel
                If grdDet.Rows = grdDet.FixedRows + 1 Then
                    grdDet.Rows = grdDet.FixedRows + 2
                    grdDet.RemoveItem (grdDet.Row)
                Else
                    grdDet.RemoveItem (grdDet.Row)
                End If
            Next i
            grdDet.Row = 1
            grdDet.col = 1
        Case 3:
            Call mnu_Click(6)
    End Select
    cmdMain(1).Tag = "D"
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim rcom$
Dim txtSQL$
Dim txtDesc As String
Dim i As Integer
Dim rcds&
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    
    Case 0: 'Open Allotment
        grd.clear
        grdAllot.clear  'kc
        grdDet.clear    'kc
        lstDate.clear   'kc
        If Len(grd.Tag) > 0 Then
            rcom$ = UCase$(grd.Tag)
        Else
            With cib
                .BoxCaption = "Allotment"
                .BoxPromptText = "Open an Allotment Code:"
                .BoxDataType = ibxText
                .ConvertUppercase = True
                .InputBoxValue "", rcom$, m
            End With
            If m <> vbCancel Then
                If Len(Trim$(rcom$)) > 0 Then
                    txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id FROM inventory WHERE inventory.allotment_id LIKE '" & rcom$ & "%' ORDER BY inventory.allotment_id"      'kc
                    rcds& = LoadGrid(grd, txtSQL$, "")
                    If rcds& > 0 Then
                        grd.Row = 0
                        Call grd_Click
                    Else
                        grd.Rows = 2
                        Exit Sub
                    End If
                    grd.Tag = ""
                End If
                delmnu(0).enabled = prvDelete
                delmnu(1).enabled = prvDelete
                allotmnu(1).enabled = prvDelete
                allotmnu(2).enabled = prvModify
                detmnu(0).enabled = prvModify
                detmnu(1).enabled = prvDelete
            End If
        End If
    Case 1: 'Find Allotment
        gCHANGEITEM = False
        frmInvSearch1.Show vbModal
        If gCHANGEITEM = True Then
            grd.Rows = 2
            rcds& = LoadGrid(grd, frmInv.grdAllot.Tag, "")
            If rcds& > 0 Then
                grd.Row = 0
                Call grd_Click
            Else
                grd.Rows = 2
                Exit Sub
            End If
        End If
        delmnu(0).enabled = prvDelete
        delmnu(1).enabled = prvDelete
        allotmnu(1).enabled = prvDelete
        allotmnu(2).enabled = prvModify
        detmnu(0).enabled = prvModify
        detmnu(1).enabled = prvDelete
        
    Case 2: 'Find Allotment in Pool
        gCHANGEITEM = False
        frmInvSearch.Show vbModal
        If gCHANGEITEM = True Then
            grd.Rows = 2
            rcds& = LoadGrid(grd, frmInv.grdAllot.Tag, "")
            If rcds& > 0 Then
                grd.Row = 0
                Call grd_Click
            Else
                grd.Rows = 2
                Exit Sub
            End If
        End If
        delmnu(0).enabled = prvDelete
        delmnu(1).enabled = prvDelete
        allotmnu(1).enabled = prvDelete
        allotmnu(2).enabled = prvModify
        detmnu(0).enabled = prvModify
        detmnu(1).enabled = prvDelete
        
    Case 4:     'Release Allotments
        LoadVBForm frmInv1
        frmInv1.Tag = "R"
        frmInv1.Show vbModal
        
    Case 5:     'recalculate allotment sold
        If Len(grd.TextMatrix(grd.Row, 1)) <= 0 Then Exit Sub
        
        If MsgBox("This Function will Recalculate the Allotment Sold for Allotment [" & grd.TextMatrix(grd.Row, 1) & "], " & lstDate.List(lstDate.ListIndex) & ".  Are you sure you want to Continue?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
        If InStr(Trim(txtInv), "FIT") > 0 Then
            txtSQL$ = "exec usp_allot_sold_FIT '" & Trim(grd.TextMatrix(grd.Row, 1)) & "', '1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex)) & "', '" & DateAdd("m", 1, "1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex))) & "'"
        Else
            '_nonFIT
            txtSQL$ = "exec usp_allot_sold '" & Trim(grd.TextMatrix(grd.Row, 1)) & "', '1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex)) & "', '" & DateAdd("m", 1, "1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex))) & "'"
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) >= 0 Then
            Call lstDate_Click
            Call MsgBox("Allotment Sold successfully recalculated.", vbOKOnly, GetAppTitle)
        Else
            Call MsgBox("Allotment Sold could not be successfully recalculated.", vbOKOnly, GetAppTitle)
        End If
        
    Case 8:     'Close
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
    
    Me.allotmnu(0).enabled = prvModify
    Me.allotmnu(1).enabled = prvDelete
    Me.allotmnu(2).enabled = prvModify
    Me.allotmnu(4).enabled = prvModify
    Me.detmnu(0).enabled = prvModify
    Me.detmnu(1).enabled = prvDelete
    Me.poolmnu(0).enabled = prvModify
    Me.poolmnu(1).enabled = prvDelete
    Me.mnu(4).enabled = prvModify
    Me.flemnu(4).enabled = prvModify
    Me.flemnu(5).enabled = prvModify
    
End Sub
Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer
    
    Me.Tag = 0
    grd.FixedCols = 0
    grd.FixedRows = 0
    
    grd.Cols = 4            'kc
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 2500      'Allotment ID
    grd.ColWidth(2) = 2800      'Allotment Description    grd.ColWidth(3) = 0         'Store Inventory_ID
    grd.ColAlignment(1) = flexAlignLeftCenter
    grd.ColAlignment(2) = flexAlignLeftCenter

    grdAllot.Cols = 12
    grdAllot.ColWidth(0) = 200
    grdAllot.ColWidth(1) = 1050
    grdAllot.ColWidth(2) = 1000
    grdAllot.ColWidth(3) = 500
    grdAllot.ColWidth(4) = 500
    grdAllot.ColWidth(5) = 1000
    grdAllot.ColWidth(6) = 1000
    grdAllot.ColWidth(7) = 1200
    grdAllot.ColWidth(8) = 1000
    grdAllot.ColWidth(9) = 800
    grdAllot.ColWidth(10) = 1200
    grdAllot.ColWidth(11) = 1000
    
    
    'Allotment Details grid
    grdDet.RowHeightMin = 315
    grdDet.Cols = 12                'Number of columns in table
    grdDet.ColWidth(0) = 200
    grdDet.ColWidth(1) = 1000       'date
    grd.ColAlignment(1) = flexAlignLeftCenter
    grdDet.ColWidth(2) = 450        'day
    grdDet.ColWidth(3) = 600        'original
    grdDet.ColWidth(4) = 600        'current
    grdDet.ColWidth(5) = 500        'sold
    grdDet.ColWidth(6) = 500        'waitlist
    'KC added columns for single, single sold, waitlist
    grdDet.ColWidth(7) = 500        'single         'kc
    grdDet.ColWidth(8) = 500        'single sold    'kc
    grdDet.ColWidth(9) = 500        'single waitlist       'kc
    grdDet.ColWidth(10) = 500        'available
    grdDet.ColWidth(11) = 1600      'status
       
    cmdMain(1).enabled = False
    opt(0).Value = True
    txt.Visible = False
    
    delmnu(0).enabled = False
    delmnu(1).enabled = False
    allotmnu(1).enabled = False
    allotmnu(2).enabled = False
    For i = 0 To 1
        detmnu(i).enabled = False
    Next i
   
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If cmdMain(1).enabled = True Then
        If MsgBox("You've made changes without SAVING.  Would you like to save before Closing ?", vbYesNo, GetAppTitle) = vbYes Then Call cmdMain_Click(1)
    End If
End Sub
Private Sub grd_Click()

Dim ty      As Long
Dim tm      As Long
Dim td      As Date
Dim lx      As Integer
Dim txtSQL$, curDate$, curYear$
 
    ty = Year(Date) 'This year and month
    tm = Month(Date)
    lx = 0
     
    txtSQL$ = "SELECT 0, inventory.begin_date, inventory.end_date, inventory.inv_type, inventory.cutoff_days, str(inventory.release_no * 100) + inventory.release_type, inventory.release_action, inventory.release_begin_date, inventory.release_end_date, inventory.creator_id, inventory.creation_date, a.description as descA FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.Row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' ORDER BY inventory.allotment_id, inventory.begin_date"
    
    Call LoadGrid(grdAllot, txtSQL$, "Begin Date" & vbTab & "End Date" & vbTab & "Type" & vbTab & "Cutoff Days" & vbTab & "Release #/%" & vbTab & "Rel Action" & vbTab & "Release Begin" & vbTab & "Release End" & vbTab & "Creator" & vbTab & "Creation Date" & vbTab & "Inv. Pool")
    Call grdAllot_Click
    
'KC 17/07/01  Populate Inventory Pool textbox
    txtSQL$ = "SELECT a.description as descA FROM inventory, inventory AS a WHERE inventory.inventory_id = '" & Trim$(grd.TextMatrix(grd.Row, 3)) & "' AND inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.Row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' "    'kc
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'kc
        txtInv.Text = RECSET(0)("descA")            'kc
    End If                                          'kc
        
    lstDate.clear
    txtSQL$ = "SELECT allotment_date FROM inventory_detail WHERE allotment_id = '" & Trim$(grd.TextMatrix(grd.Row, 1)) & "' ORDER BY allotment_date"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        curDate$ = ""
        curYear$ = ""
        Do Until RECSET(0).EOF
            td = RECSET(0)("allotment_date")
            If opt(0).Value = True Then 'by month
                If Format(RECSET(0)("allotment_date"), "mmm yyyy") <> curDate$ Then
                    lstDate.AddItem Format(RECSET(0)("allotment_date"), "mmm yyyy")
                    If Month(td) = tm And Year(td) = ty Then
                        lx = lstDate.ListCount - 1
                    End If
                End If
                curDate$ = Format(RECSET(0)("allotment_date"), "mmm yyyy")
                RECSET(0).MoveNext
            Else 'by year
                If Format(RECSET(0)("allotment_date"), "mmm yyyy") <> curDate$ Then
                    If Year(RECSET(0)("allotment_date")) <> curYear$ Then
                        lstDate.AddItem Year(RECSET(0)("allotment_date"))
                        If Year(td) = ty Then
                            lx = lstDate.ListCount - 1
                        End If
                    End If
                End If
                curDate$ = Format(RECSET(0)("allotment_date"), "mmm yyyy")
                curYear$ = Year(RECSET(0)("allotment_date"))
                RECSET(0).MoveNext
            End If
        Loop
        If lstDate.ListCount > 0 Then
            If lx > 0 Then
                lstDate.ListIndex = lx
            Else
                lstDate.ListIndex = 0
            End If
        End If
    Else
        Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status")
        grdDet.Rows = 2
    End If

End Sub
Private Sub grdAllot_Click()

    cmbStat.clear
    If Left$(grdAllot.TextMatrix(grdAllot.Row, 3), 1) = "A" Then
        cmbStat.AddItem "Open for Sale"
        cmbStat.ItemData(cmbStat.NewIndex) = 1
        cmbStat.AddItem "Closed for Sale"
        cmbStat.ItemData(cmbStat.NewIndex) = 2
        cmbStat.AddItem "Open for Wait List"
        cmbStat.ItemData(cmbStat.NewIndex) = 3
        cmbStat.AddItem "Must Request"
        cmbStat.ItemData(cmbStat.NewIndex) = 4
    ElseIf Left$(grdAllot.TextMatrix(grdAllot.Row, 3), 1) = "F" Then
        cmbStat.AddItem "Open for Sale"
        cmbStat.ItemData(cmbStat.NewIndex) = 1
        cmbStat.AddItem "Closed for Sale"
        cmbStat.ItemData(cmbStat.NewIndex) = 2
        cmbStat.AddItem "Open for Wait List"
        cmbStat.ItemData(cmbStat.NewIndex) = 3
    End If
    cmbStat.Visible = False
    
End Sub
Private Sub grdAllot_DblClick()
    If prvModify Then Call allotmnu_Click(2)
End Sub
Private Sub grdAllot_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdAllot.Row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub
Private Sub grdDet_EnterCell()
Dim i As Integer
    If Not prvModify And Not prvDelete Then Exit Sub
    If (grdDet.col = 4 Or grdDet.col = 7) And grdDet.Row > 0 Then  'kc
        Loading = True
        grd.enabled = False
        grdAllot.enabled = False
        lstDate.enabled = False
        For i = 0 To 5
            mnu(i).enabled = False
        Next i
' Overlay text box onto grdDet cell
        txt.Visible = True
        cmbStat.Visible = False
        txt.Left = grdDet.CellLeft + grdDet.Left
        txt.height = grdDet.cellheight
        txt.Top = grdDet.CellTop + grdDet.Top
        txt.width = grdDet.cellwidth
        txt.Text = grdDet.Text
        txt.SetFocus
    ElseIf grdDet.col = 11 And grdDet.Row > 0 Then  'kc
        grd.enabled = False
        grdAllot.enabled = False
        lstDate.enabled = False
        txt.Visible = False
        For i = 0 To 5
            mnu(i).enabled = False
        Next i
        cmbStat.Left = grdDet.CellLeft + grdDet.Left
        cmbStat.Top = grdDet.CellTop + grdDet.Top
        cmbStat.width = grdDet.cellwidth
        cmbStat.Visible = True
        Call ChooseText(cmbStat, grdDet.Text)
    Else
        grd.enabled = True
        grdAllot.enabled = True
        lstDate.enabled = True
        txt.Visible = False
        cmbStat.Visible = False
        For i = 0 To 5
            If i = 4 Then
                If prvModify Then
                    mnu(i).enabled = True
                End If
            Else
                mnu(i).enabled = True
            End If
        Next i
    End If
End Sub
Private Sub grdDet_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdAllot.Row > 0 Then
            PopupMenu mnu(2)
        End If
    End If
End Sub
Private Sub grdDet_Scroll()
Dim i As Integer

    grd.enabled = True
    grdAllot.enabled = True
    lstDate.enabled = True
    txt.Visible = False
    cmbStat.Visible = False
    For i = 0 To 5
        If i = 4 Then
            If prvModify Then
                mnu(i).enabled = True
            End If
        Else
            mnu(i).enabled = True
        End If
    Next i
    If grdDet.col = 4 Or grdDet.col = 7 Then
        txt.Visible = True
        txt.SetFocus
    ElseIf grdDet.col = 11 Then
        cmbStat.Visible = True
        cmbStat.SetFocus
    End If

End Sub
Private Sub lstDate_Click()
Dim txtSQL$
Dim bDate As Date
Dim EDate As Date
Dim i As Integer, j As Integer
Dim rcds&, reply&
    
    If cmdMain(1).enabled = True Then
        Call MsgBox("Changes were not saved!", vbOKOnly, GetAppTitle)
    End If
    cmdMain(1).enabled = False
    If opt(0).Value = True Then
        bDate = lstDate.Text
        EDate = DateAdd("m", 1, lstDate.Text)
    Else
        bDate = "1 JAN " & lstDate.Text
        EDate = "1 JAN " & Val(lstDate.Text) + 1
    End If
'kathrine 20/4/01 Include Singles, single sold, and waitlist in view, ensure date formats correct
'    txtSQL$ = "SELECT allotment_date, original_allotment, current_allotment, allotment_sold, current_allotment - allotment_sold AS available, allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND allotment_date >= '" & Format(bDate, gDateFmt) & "' AND allotment_date < '" & Format(eDate, gDateFmt) & "'"  'kc
    txtSQL$ = "SELECT inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold, current_allotment - allotment_sold AS available, allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, max(note_id) as note FROM inventory_detail left join notes on inventory_detail.allotment_id = notes.allotment_id AND inventory_detail.allotment_date = notes.allotment_date WHERE inventory_detail.allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND inventory_detail.allotment_date >= '" & Format(bDate, gDateFmt) & "' AND inventory_detail.allotment_date < '" & Format(EDate, gDateFmt) & "' GROUP BY inventory_detail.allotment_id, inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist ORDER BY inventory_detail.allotment_date"  'kc
    Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status" & vbTab & "Notes")  'kc
    
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        grdDet.Redraw = False
        grdDet.Rows = rcds& + 1
        i = 0
        Do Until RECSET(0).EOF
            i = i + 1
            grdDet.TextArray(i * grdDet.Cols + 1) = Format(RECSET(0)("allotment_date"), gDateFmt)
            grdDet.TextArray(i * grdDet.Cols + 2) = Format(RECSET(0)("allotment_date"), "ddd")
            grdDet.TextArray(i * grdDet.Cols + 3) = RECSET(0)("original_allotment")
            grdDet.TextArray(i * grdDet.Cols + 4) = RECSET(0)("current_allotment")
            grdDet.TextArray(i * grdDet.Cols + 5) = RECSET(0)("allotment_sold")
            grdDet.TextArray(i * grdDet.Cols + 6) = RECSET(0)("on_waitlist")
'kathrine 20/4/01 add extra columns for guaranteed singles and waitlist counter
            grdDet.TextArray(i * grdDet.Cols + 7) = RECSET(0)("allotment_single")  'kc
            grdDet.TextArray(i * grdDet.Cols + 8) = RECSET(0)("allotment_single_sold")  'kc
            grdDet.TextArray(i * grdDet.Cols + 9) = RECSET(0)("single_waitlist")  'kc
            If Not vb6IsNull(RECSET(0)("allotment_status")) Then
                If Format(RECSET(0)("allotment_status")) = "C" Then
                    grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("available") 'kc 6-9
                    grdDet.TextArray(i * grdDet.Cols + 11) = "Closed for Sale"      'kc 7-10
                ElseIf Format(RECSET(0)("allotment_status")) = "W" Then
                    grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("available")  'kc
                    grdDet.TextArray(i * grdDet.Cols + 11) = "Open for Wait List"   'kc
                ElseIf Format(RECSET(0)("allotment_status")) = "R" Then
                    grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("available")  'kc
                    grdDet.TextArray(i * grdDet.Cols + 11) = "Must Request"         'kc
                ElseIf Format(RECSET(0)("allotment_status")) = "O" Then
                    grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("available")  'kc
                    grdDet.TextArray(i * grdDet.Cols + 11) = "Open for Sale"        'kc
                End If
            Else
                grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("available")  'kc
            End If
            grdDet.Row = i
            If Not vb6IsNull(RECSET(0)("note")) Then
               grdDet.col = 0
                grdDet.CellBackColor = vbBlue
            End If
            RECSET(0).MoveNext
        Loop
        grdDet.Redraw = True
        grdDet.Row = 1
        grdDet.col = 1
    Else
        grdDet.Rows = 2
    End If
    
End Sub
Private Sub mnu_Click(Index As Integer)
    Select Case Index
    Case 6:
        'send over allotment_id as parameter
        If Len(grd.TextMatrix(grd.Row, 1)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.tagData = grd.TextMatrix(grd.Row, 1)
            frmNotation.lbl(1).Tag = "I"
            frmNotation.btnAdm.Tag = grdDet.TextMatrix(grdDet.Row, 1)
            frmNotation.Caption = frmNotation.Caption & " for [Allotment " & grd.TextMatrix(grd.Row, 1) & "-" & grdDet.TextMatrix(grdDet.Row, 1) & "]"     'Title captions
            If prvModify Then
                frmNotation.Tag = "YYY"
            Else
                frmNotation.Tag = Me.Tag
            End If
            frmNotation.Show vbModal
        Else
            Call MsgBox("No Allotment has been selected", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If gCHANGE Then
            lstDate_Click
        End If
    End Select
End Sub
Private Sub opt_Click(Index As Integer)
Dim r As VbMsgBoxResult

    If cmdMain(1).enabled = True Then
        r = MsgBox("You must save changes before reselecting date.  Do you wish to save the changes you've made?", vbYesNo + vbQuestion, GetAppTitle)
        If r = vbYes Then
            Call cmdMain_Click(1)
        End If
    End If
    
    Select Case Index
    Case 0:
        flemnu(4).enabled = prvModify
    Case 1:
        flemnu(4).enabled = False
    End Select
    
    Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Sold" & vbTab & "Waitlist" & vbTab & "Single" & vbTab & "Single Sold" & vbTab & "S Waitlist" & vbTab & "Available" & vbTab & "Status")  'kc
    grdDet.Rows = 2
    Call grd_Click
    
End Sub
Private Sub poolmnu_Click(Index As Integer)
Dim inv_pool As Integer
Dim txtSQL$, rcom$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
   
    Select Case Index
        Case 0: 'Add Inventory Pool
            With cib
                .BoxCaption = "Inventory Pool"
                .BoxPromptText = "Add an Inventory Pool:"
                .BoxDataType = ibxText
                .InputBoxValue "", rcom$, m
            End With
            If m <> vbCancel Then
                If rcom$ <> "" Then  'if an inventory pool has been entered
                    txtSQL$ = "select inventory_id " & _
                        "from inventory " & _
                        "where allotment_id='0' and " & _
                        "description = '" & rcom$ & "'"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        MsgBox "Inventory pool code: '" & rcom$ & _
                            "' already exists.", vbInformation, GetAppTitle
                    Else
                        txtSQL$ = "SELECT max(inventory_id) FROM inventory " & _
                            "WHERE allotment_id = '0'" ' get next available inventory_id
                        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                            inv_pool = RECSET(0).Fields(0).Value + 1
                        Else
                            inv_pool = 0
                        End If
                        gDB.BeginTrans
                        txtSQL$ = "INSERT INTO inventory (inventory_id, description, allotment_id, cutoff_days,"
                        txtSQL$ = txtSQL$ & " begin_date, end_date, creator_id, creation_date) VALUES "
                        txtSQL$ = txtSQL$ & "(" & inv_pool & ", '" & rcom$ & "', 0, 0,"
                        txtSQL$ = txtSQL$ & "getdate(), getdate(),'" & FixQuote(gUSRID) & "', '" & Format(Now, gDateFmt) & "')"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        gDB.CommitTrans
                    End If
                End If
            End If
        Case 1: 'Delete Inventory Pool
            LoadVBForm frmCmbSelect
            frmCmbSelect.Caption = "Inventory Pool"
            frmCmbSelect.lbl(0).Caption = "Select an Inventory Pool"
            
            txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY inventory_id"
            frmCmbSelect.cmb.Tag = txtSQL$
            frmCmbSelect.Show vbModal
        
            If Val(frmCmbSelect.Tag) = 1 And frmCmbSelect.cmb.ListIndex >= 0 Then
                If MsgBox("Do you want to Delete all Allotments associated with inventory pool '" & frmCmbSelect.cmb.Text & "' ?", vbYesNo) = vbYes Then
                    txtSQL$ = "DELETE FROM inventory WHERE inventory_id = " & frmCmbSelect.cmb.ItemData(frmCmbSelect.cmb.ListIndex)
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        Exit Sub
                    End If
                Else 'vbNo for allotments
                    gDB.BeginTrans
                    txtSQL$ = "UPDATE inventory SET inventory_id = 0 WHERE inventory_id = " & frmCmbSelect.cmb.ItemData(frmCmbSelect.cmb.ListIndex) & ""
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    txtSQL$ = "DELETE FROM inventory WHERE inventory_id = " & frmCmbSelect.cmb.ItemData(frmCmbSelect.cmb.ListIndex) & " AND allotment_id = '0'"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    gDB.CommitTrans
                End If
                delete_flag = True
            End If
            Unload frmCmbSelect
            Set frmCmbSelect = Nothing
    End Select
End Sub
Private Sub rptmnu_Click(Index As Integer)

Dim frmGrpTxt       As String
Dim frmTxt          As String
Dim rptName         As String
Dim rptTitle        As String
Dim param()         As String
Dim sort()          As String
Dim subfrmTxt()     As String

    Select Case Index
    Case 0:     'Inventory Status Report
        LoadVBForm frmInv1
        frmInv1.Tag = ""
        frmInv1.Caption = "Inventory Status Report"
        frmInv1.lbl(3).Caption = "From:"
        frmInv1.btnAdm(2).Visible = False
        frmInv1.flemnu(2).Visible = False
        frmInv1.flemnu(3).Visible = False
        frmInv1.Show vbModal
    
    Case 1:
        If grdDet.Row < 1 Or Len(grdDet.TextMatrix(grdDet.Row, 1)) = 0 Then
            Call MsgBox("Please select an allotment and date.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(2)
        param(1) = CStr(grd.TextMatrix(grd.Row, 1))
        param(2) = CStr(Format(grdDet.TextMatrix(grdDet.Row, 1), "dd MMM yyyy"))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptName = gRPTDIR & "allotment_report.rpt"
        rptTitle = "Allotment Report"
        frmTxt = ""
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt)
    
    Case 2:
        If grdDet.Row < 1 Or Len(grdDet.TextMatrix(grdDet.Row, 1)) = 0 Then
            Call MsgBox("Please select an allotment and date.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(2)
        param(1) = CStr(grd.TextMatrix(grd.Row, 1))
        param(2) = CStr(Format(grdDet.TextMatrix(grdDet.Row, 1), "dd MMM yyyy"))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptName = gRPTDIR & "allotment_pax_list.rpt"
        rptTitle = "Allotment Passenger List"
        frmTxt = ""
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt)
        
    End Select
    
End Sub
Private Sub specmnu_Click(Index As Integer)

'kc MoD TP 1/8/01
'Option to create special coach or variation inventories
'These options create both inventory and inventory_detail
'records.

    Select Case Index
    Case 0: 'Build inventory by departure dates
        frmAddInvDep.Show vbModal
    Case 1: 'Modify inventory by departure dates
        frmModInvDep.Show vbModal
    Case 3: 'Build Hotel Departures
        frmAddHotelDep.Show vbModal
    Case 4: 'Modify Hotel Departures
        frmModHotelDep.Show vbModal
    End Select
End Sub
Private Sub txt_Change()
Dim i As Integer

    If Not Loading Then
        For i = grdDet.Row To grdDet.rowsel
            grdDet.TextMatrix(i, (grdDet.col)) = txt.Text   'kc
            If grdDet.col = 4 Then  'kc
                grdDet.TextMatrix(i, 10) = Val(grdDet.TextMatrix(i, 4)) - Val(grdDet.TextMatrix(i, 5)) 'kc 6- 10
            End If                  'kc
        Next i
        cmdMain(1).Tag = "D"
        cmdMain(1).enabled = True
    End If
End Sub
Private Sub txt_GotFocus()
    txt.SelStart = 0
    txt.SelLength = Len(txt)
End Sub
Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)
    Loading = False
    If KeyCode = vbKeyLeft Then
         If grdDet.col > grdDet.FixedCols + 1 Then
            txt.Visible = False
            grdDet.col = 3
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyRight Then
         If grdDet.col < grdDet.Cols - 1 Then
            txt.Visible = False
            grdDet.col = 5
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyDown Then
         If grdDet.Row < grdDet.Rows - 1 Then
             grdDet.Row = grdDet.Row + 1
         End If
     ElseIf KeyCode = vbKeyUp Then
         If grdDet.Row > grdDet.FixedRows Then
             grdDet.Row = grdDet.Row - 1
         End If
     End If
End Sub
