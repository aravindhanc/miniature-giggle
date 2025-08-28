VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmInv 
   Caption         =   "Inventory Control"
   ClientHeight    =   9840
   ClientLeft      =   135
   ClientTop       =   690
   ClientWidth     =   13710
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmInv.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9840
   ScaleWidth      =   13710
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.Frame fme 
      BorderStyle     =   0  'None
      Height          =   345
      Left            =   4485
      TabIndex        =   18
      Top             =   2310
      Width           =   2310
      Begin VB.OptionButton optDet 
         Caption         =   "By Date"
         Height          =   210
         Index           =   0
         Left            =   45
         TabIndex        =   20
         Top             =   105
         Width           =   945
      End
      Begin VB.OptionButton optDet 
         Caption         =   "By Allotments"
         Height          =   210
         Index           =   1
         Left            =   990
         TabIndex        =   19
         Top             =   105
         Width           =   1380
      End
   End
   Begin VB.CheckBox chkSOA 
      Alignment       =   1  'Right Justify
      Caption         =   "Show Sold Over Allotment:"
      Height          =   210
      Left            =   11280
      TabIndex        =   17
      Top             =   2400
      Value           =   1  'Checked
      Width           =   2235
   End
   Begin VB.TextBox txtInv 
      Height          =   285
      Left            =   10305
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   315
      Width           =   3200
   End
   Begin VB.TextBox txt 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   120
      TabIndex        =   13
      Text            =   "hello"
      Top             =   7455
      Width           =   1575
   End
   Begin VB.ComboBox cmbStat 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   7455
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grd 
      Height          =   2820
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4974
      _Version        =   393216
      Rows            =   1
      Cols            =   3
      FixedRows       =   0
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
      Left            =   9960
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   7440
      Width           =   1455
   End
   Begin VB.OptionButton opt 
      Caption         =   "By Year"
      Height          =   375
      Index           =   1
      Left            =   1320
      TabIndex        =   11
      Top             =   6720
      Width           =   1095
   End
   Begin VB.OptionButton opt 
      Caption         =   "By Month"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   6720
      Width           =   1095
   End
   Begin VB.ListBox lstDate 
      Height          =   2790
      Left            =   120
      TabIndex        =   5
      Top             =   3720
      Width           =   2600
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "&Close"
      Height          =   375
      Index           =   0
      Left            =   12120
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   7455
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid grdAllot 
      Height          =   1575
      Left            =   2805
      TabIndex        =   3
      Top             =   600
      Width           =   10770
      _ExtentX        =   18997
      _ExtentY        =   2778
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin MSFlexGridLib.MSFlexGrid grdDet 
      Height          =   4560
      Left            =   2805
      TabIndex        =   8
      Top             =   2640
      Width           =   10770
      _ExtentX        =   18997
      _ExtentY        =   8043
      _Version        =   393216
      ForeColor       =   0
      AllowUserResizing=   1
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
   Begin MSComCtl2.DTPicker dtpicker 
      Height          =   315
      Left            =   6810
      TabIndex        =   21
      Top             =   2325
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   80543745
      CurrentDate     =   2
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6765
      TabIndex        =   16
      Top             =   90
      Width           =   5010
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Left            =   9000
      TabIndex        =   15
      Top             =   330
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
      Left            =   120
      TabIndex        =   0
      Top             =   95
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
      Left            =   2925
      TabIndex        =   2
      Top             =   375
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   5
      X1              =   0
      X2              =   13560
      Y1              =   7320
      Y2              =   7320
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   4
      X1              =   0
      X2              =   11640
      Y1              =   7320
      Y2              =   7320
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
      Top             =   3360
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
      Left            =   2925
      TabIndex        =   7
      Top             =   2415
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   -20
      X2              =   13685
      Y1              =   20
      Y2              =   20
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   13680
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
         Caption         =   "Final Release &Unsold Report"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "Recalculate Allotment &Sold"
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
      Begin VB.Menu allotmnu 
         Caption         =   "&Copy Allotment"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Dates"
      Index           =   2
      Begin VB.Menu detmnu 
         Caption         =   "&Add Allotment Dates"
         Index           =   0
      End
      Begin VB.Menu detmnu 
         Caption         =   "&Delete Allotment Dates"
         Index           =   1
      End
      Begin VB.Menu detmnu 
         Caption         =   "Add Cabins"
         Index           =   2
      End
      Begin VB.Menu detmnu 
         Caption         =   "&Import Allotment Dates"
         Index           =   3
      End
      Begin VB.Menu detmnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu detmnu 
         Caption         =   "Notations"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "Inventory &Pool"
      Index           =   3
      Begin VB.Menu poolmnu 
         Caption         =   "Modify Inventory Pool Description"
         Index           =   0
      End
      Begin VB.Menu poolmnu 
         Caption         =   "Change assigned Inventory Pool"
         Index           =   1
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Inventory"
      Index           =   4
      Begin VB.Menu specmnu 
         Caption         =   "&Build Coach Departure Date(s)"
         Index           =   0
      End
      Begin VB.Menu specmnu 
         Caption         =   "&Modify Coach Departure Date(s)"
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
      Begin VB.Menu specmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu specmnu 
         Caption         =   "View Cabin Allotments"
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   5
      Begin VB.Menu rptmnu 
         Caption         =   "&Inventory Status Reports..."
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
      Begin VB.Menu rptmnu 
         Caption         =   "Allotments in Contracts and Packages"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Notes"
      Index           =   6
      Begin VB.Menu ntemnu 
         Caption         =   "Notations"
         Index           =   1
      End
      Begin VB.Menu ntemnu 
         Caption         =   "Res Instructions"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmInv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1250 2013-08-20 Inventory - when expanding, show 7 rows of Releases.
' kt-mod APP-5760 2017-11-05 Yield department (id 8 )Access to Amend Inventory
Option Explicit

Dim colouring           As Boolean
Dim saveFindTxt         As String
Dim Editing             As Boolean
Dim Loading             As Boolean
Dim dontRefresh         As Boolean  'ph Stops the save function refreshing grids
Dim delete_flag         As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Const title             As String = "Inventory Control"
Const vALL              As String = "[All]"
'pgh - These are the visible area of grdDet, used to determine if
'text/comboboxes should be shown or hidden while scrolling.
'If grdDet size is changed these will need to be adjusted.
Const DISPLAYHEIGHT     As Integer = 2800
Const DISPLAYWIDTH      As Integer = 5850

Private Sub EnableControls(Value As Boolean)
    Dim i As Integer
    
    'pgh mod1914 13.12.2005 - Added View by Date or Allotment, created this
    'module to keep the display of controls constant.
    grdAllot.enabled = Value
    optDet(0).enabled = Value
    optDet(1).enabled = Value
    
    If optDet(0).Value Then  'By Date
        opt(0).enabled = Value
        opt(1).enabled = Value
        grd.enabled = Value
        lstDate.enabled = Value
        dtpicker.enabled = False
    ElseIf optDet(1).Value Then  'By Allotment
        opt(0).enabled = False
        opt(1).enabled = False
        grd.enabled = False
        lstDate.enabled = False
        dtpicker.enabled = Value
    End If
    
    If grd.enabled Then
        grd.ForeColor = &H80000008
    Else
        grd.ForeColor = &H80000011
    End If
    
    For i = 0 To 5
        mnu(i).enabled = Value
    Next i
    If Not prvModify Then
        mnu(4).enabled = False
    End If

End Sub

Private Sub loadDetails()
Dim txtSQL$
Dim datStart As Date
Dim datEnd As Date
Dim i As Integer, j As Integer, k As Integer
Dim r As VbMsgBoxResult
Dim rcds&
Dim strtemp As String
Dim lngCount As Long
Dim strDateStamp As String
Dim colour As Long
    
    'pgh Mod1644 11.03.2005 Add a save changes prompt when details are refreshed.
    If cmdMain(1).enabled = True Then
         r = MsgBox("Do you want to save changes?", vbYesNo + vbQuestion, GetAppTitle)
         If r = vbYes Then
            dontRefresh = True
            Call cmdMain_Click(1)
            dontRefresh = False
        End If
    End If
    cmdMain(1).enabled = False
    
    'store datetimestamp in format "YYYYMMDD HH:MM:SS"
    strDateStamp = CStr(Year(Now)) + Lpad(Month(Now), "0", 2) + Lpad(day(Now), "0", 2) + " " + Lpad(Hour(Now), "0", 2) + ":" + Lpad(Minute(Now), "0", 2) + ":" + Lpad(Second(Now), "0", 2)
    
    'pgh mod1914 13.12.2005 - This now gets called from lstDate_click() and dtpicker_change()
    If optDet(0).Value Then
                
        If opt(0).Value = True Then
            datStart = lstDate.Text
            datEnd = DateAdd("m", 1, lstDate.Text)
        Else
            datStart = "1 JAN " & lstDate.Text
            datEnd = "1 JAN " & Val(lstDate.Text) + 1
        End If
                    
        Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Groups" & vbTab & "Blocked" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "SOver" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status" & vbTab & "Notes" & vbTab & "Final" & vbTab & "Report" & vbTab & "Cabins")  'kc
        'pgh mod1917 12.12.2005 - Add Sold Over Allotment field.
        'pgh 30.01.2006 - Only calculate sold over if it's ticked as it slows speed greatly.
        'pgh 01.03.2006 - Always calculate sold over as it is used to calulate available for kwa inventory
        'If chkSOA.Value = 1 Then
            gDB.BeginTrans
            txtSQL$ = "INSERT INTO temp_allot SELECT '" & FixQuote(gUSRID) & "', '" & strDateStamp & "', allotment_id, allotment_date" & _
                " FROM inventory_detail WHERE inventory_detail.allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND inventory_detail.allotment_date >= '" & Format(datStart, gDateFmt) & "' AND inventory_detail.allotment_date < '" & Format(datEnd, gDateFmt) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
        
            txtSQL$ = "EXEC usp_get_sold_over '" & FixQuote(gUSRID) & "', '" & strDateStamp & "'"
        'Else
        '    txtSQL$ = "SELECT inventory_detail.allotment_id, inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold, current_allotment - allotment_sold AS available, allotment_status, isnull(status_desc, '') As status_desc, isnull(status_id, 0) As status_id, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, max(note_id) as note, '0' AS sold_over" & _
        '        " FROM inventory_detail LEFT JOIN notes ON inventory_detail.allotment_id = notes.allotment_id AND inventory_detail.allotment_date = notes.allotment_date LEFT JOIN inventory_status ON inventory_detail.allotment_status = inventory_status.status_code" & _
        '        " WHERE inventory_detail.allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND inventory_detail.allotment_date >= '" & Format(datStart, gDateFmt) & "' AND inventory_detail.allotment_date < '" & Format(datEnd, gDateFmt) & "'" & _
        '        " GROUP BY inventory_detail.allotment_id, inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold , allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, status_desc, status_id ORDER BY inventory_detail.allotment_date"
        'End If
    Else
        
        For i = 0 To grd.Rows - 2
            If Len(grd.TextMatrix(i, 1)) > 0 Then
                strtemp = strtemp & "'" & grd.TextMatrix(i, 1) & "',"
            End If
        Next i
        
        If Len(strtemp) <= 0 Then Exit Sub
        
        Call CLEARGrid(grdDet, "Date" & vbTab & "Allot Code" & vbTab & "Original" & vbTab & "Current" & vbTab & "Groups" & vbTab & "Blocked" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "SOver" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status" & vbTab & "Notes" & vbTab & "Final" & vbTab & "Report")  'kc
        
        'If chkSOA.Value = 1 Then
            gDB.BeginTrans
            txtSQL$ = "INSERT INTO temp_allot SELECT '" & FixQuote(gUSRID) & "', '" & strDateStamp & "', allotment_id, allotment_date" & _
                " FROM inventory_detail WHERE inventory_detail.allotment_id IN (" & Left(strtemp, Len(strtemp) - 1) & ") AND inventory_detail.allotment_date = '" & Format(dtpicker.Value, gDateFmt) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
        
            txtSQL$ = "EXEC usp_get_sold_over '" & FixQuote(gUSRID) & "', '" & strDateStamp & "'"
        'Else
        '    txtSQL$ = "SELECT inventory_detail.allotment_id, inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold, current_allotment - allotment_sold AS available, allotment_status, isnull(status_desc, '') As status_desc, isnull(status_id, 0) As status_id, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, max(note_id) as note, '0' AS sold_over" & _
        '        " FROM inventory_detail left join notes on inventory_detail.allotment_id = notes.allotment_id AND inventory_detail.allotment_date = notes.allotment_date LEFT JOIN inventory_status ON inventory_detail.allotment_status = inventory_status.status_code" & _
        '        " WHERE inventory_detail.allotment_id IN (" & Left(strTemp, Len(strTemp) - 1) & ") AND inventory_detail.allotment_date = '" & Format(dtpicker.Value, gDateFmt) & "'" & _
        '        " GROUP BY inventory_detail.allotment_id, inventory_detail.allotment_date, original_allotment, current_allotment, allotment_sold , allotment_status, allotment_single, allotment_single_sold, on_waitlist, single_waitlist, status_desc, status_id ORDER BY inventory_detail.allotment_id"
        'End If
    End If
        
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        grdDet.Redraw = False
        grdDet.Rows = rcds& + 1
        i = 0
        Do Until RECSET(0).EOF
            i = i + 1
            If optDet(0).Value Then
                grdDet.TextArray(i * grdDet.Cols + 1) = Format(RECSET(0)("allotment_date"), gDateFmt)
                grdDet.TextArray(i * grdDet.Cols + 2) = Format(RECSET(0)("allotment_date"), "ddd")
            Else
                grdDet.TextArray(i * grdDet.Cols + 1) = Format(RECSET(0)("allotment_date"), gDateFmt)
                grdDet.TextArray(i * grdDet.Cols + 2) = RECSET(0)("allotment_id")
            End If
            grdDet.TextArray(i * grdDet.Cols + 3) = RECSET(0)("original_allotment")
            grdDet.TextArray(i * grdDet.Cols + 4) = RECSET(0)("current_allotment")
            grdDet.TextArray(i * grdDet.Cols + 5) = RECSET(0)("groups_allotment")
            grdDet.TextArray(i * grdDet.Cols + 6) = CInt(RECSET(0)("blocked_cabins"))
            grdDet.TextArray(i * grdDet.Cols + 7) = RECSET(0)("allotment_sold")
            grdDet.TextArray(i * grdDet.Cols + 8) = RECSET(0)("on_waitlist")
            grdDet.TextArray(i * grdDet.Cols + 9) = RECSET(0)("sold_over")    'pgh mod1914 12.12.2005
'kathrine 20/4/01 add extra columns for guaranteed singles and waitlist counter
            grdDet.TextArray(i * grdDet.Cols + 10) = RECSET(0)("allotment_single")  'kc
            grdDet.TextArray(i * grdDet.Cols + 11) = RECSET(0)("allotment_single_sold")  'kc
            grdDet.TextArray(i * grdDet.Cols + 12) = RECSET(0)("single_waitlist")  'kc
            grdDet.TextArray(i * grdDet.Cols + 13) = RECSET(0)("available")
            grdDet.TextArray(i * grdDet.Cols + 14) = RECSET(0)("status_desc")
            grdDet.TextArray(i * grdDet.Cols + 16) = RECSET(0)("final_release")
            grdDet.TextArray(i * grdDet.Cols + 17) = RECSET(0)("rep_release")
            grdDet.TextArray(i * grdDet.Cols + 18) = RECSET(0)("cabins")
            grdDet.RowData(i) = RECSET(0)("status_id")
            grdDet.row = i
            If Not vb6IsNull(RECSET(0)("note")) Then
                grdDet.col = 0
                grdDet.CellBackColor = vbBlue
            End If
            If RECSET(0)("cabins") > 0 Then
                colour = CLng(&H80&)
            Else
                colour = vbBlack
            End If
            colouring = True
            For k = 1 To grdDet.Cols - 1
                grdDet.col = k
                grdDet.CellForeColor = colour
            Next k
            colouring = False
            RECSET(0).MoveNext
        Loop
        
        If optDet(1).Value Then
            'pgh mod1914 13.12.2005 - Add Total Row to by Allotment grid.
             grdDet.Rows = grdDet.Rows + 1
        
             grdDet.TextMatrix(grdDet.Rows - 1, 1) = grdDet.TextMatrix(grdDet.Rows - 2, 1)
             grdDet.TextMatrix(grdDet.Rows - 1, 2) = "TOTAL:"
        
             grdDet.row = grdDet.Rows - 1
             grdDet.col = 2
             grdDet.CellFontBold = True
             For j = 3 To 13
                 lngCount = 0
                 For i = 1 To grdDet.Rows - 2
                     If IsNumeric(grdDet.TextMatrix(i, j)) Then
                         lngCount = lngCount + CInt(grdDet.TextMatrix(i, j))
                     End If
                 Next i
                 grdDet.TextMatrix(grdDet.Rows - 1, j) = lngCount
                 grdDet.col = j
                 grdDet.CellFontBold = True
             Next j
        End If
        
        Call ColorAlternateCols
        grdDet.Redraw = True
        grdDet.row = 1
        grdDet.col = 1
    Else
        grdDet.Rows = 2
    End If
    
End Sub

Private Sub ColorAlternateCols()
    Dim i As Integer, j As Integer
    Dim blnAlternate As Boolean
    Dim intHoldCol As Integer, intHoldRow As Integer

    'pgh - Alternate background colour of rows for better readability
    Loading = True  'Stops the grdDet_EnterCell from being fired
    grdDet.Redraw = False
    intHoldCol = grdDet.col
    intHoldRow = grdDet.row
    For i = 1 To grdDet.Rows - 1
        grdDet.row = i
        blnAlternate = False
        For j = 1 To grdDet.Cols - 1
            If grdDet.ColWidth(j) > 0 Then
                grdDet.col = j
                If blnAlternate Then
                    grdDet.CellBackColor = &HEEEEEE
                Else
                    grdDet.CellBackColor = &HFFFFFF
                End If
                blnAlternate = Not blnAlternate
            End If
        Next j
    Next i
    grdDet.col = intHoldCol
    grdDet.row = intHoldRow
    grdDet.Redraw = True
    Loading = False
End Sub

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
            If grd.Rows <= 1 Then
                addmnu(1).enabled = prvDelete
                delmnu(0).enabled = prvDelete
                delmnu(1).enabled = prvDelete
                allotmnu(1).enabled = prvDelete
                allotmnu(2).enabled = prvModify
                detmnu(0).enabled = prvModify
                detmnu(1).enabled = prvDelete
            End If
            grd.Rows = grd.Rows + 1
            'pgh 13.12.2005 - Need to (- 2) as the last row is blank in grd because it has no header.
            grd.TextMatrix(grd.Rows - 2, 0) = frmAddInv.txtItem(0).Text
            grd.TextMatrix(grd.Rows - 2, 1) = frmAddInv.txtItem(0).Text
            grd.TextMatrix(grd.Rows - 2, 2) = frmAddInv.txtItem(3).Text
            grd.TextMatrix(grd.Rows - 2, 3) = frmAddInv.cmbInv.ItemData(frmAddInv.cmbInv.ListIndex)

            grd.row = grd.Rows - 2
            Call grd_Click
            Unload frmAddInv
            Set frmAddInv = Nothing
        End If
        
    Case 1: 'add dates to existing allotment
        If Len(grd.TextMatrix(grd.row, 1)) <= 0 Then Exit Sub
        
        gCHANGE = False
        gMODIFY = False
        frmAddInv.Tag = "D"
        LoadVBForm frmAddInv
        frmAddInv.Caption = "Add " & frmAddInv.Caption
        frmAddInv.txtItem(0).Text = grd.TextMatrix(grd.row, 1)
        frmAddInv.txtItem(3).Text = grd.TextMatrix(grd.row, 2)
        frmAddInv.DTPick(0).Value = grdAllot.TextMatrix(grdAllot.row, 1)
        frmAddInv.DTPick(1).Value = grdAllot.TextMatrix(grdAllot.row, 2)
        frmAddInv.txtItem(1).Tag = Val(grdAllot.TextMatrix(grdAllot.row, 4))
        Call ChooseItem(frmAddInv.cmbInv, grd.TextMatrix(grd.row, 3))
        
        Select Case grdAllot.TextMatrix(grdAllot.row, 3)
        Case "A"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(0).Value = True
            frmAddInv.chkRep.enabled = False
        Case "AR"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(1).Value = True
            frmAddInv.chkRep.enabled = False
        Case "AQ"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(2).Value = True
            frmAddInv.chkRep.enabled = False
        Case "AF"
            frmAddInv.optInv(0).Value = True
            frmAddInv.optInv1(3).Value = True
            frmAddInv.chkRep.enabled = True
        Case "F"
            frmAddInv.optInv(1).Value = True
            frmAddInv.optInv1(0).Value = True
            frmAddInv.chkRep.enabled = False
        Case "FR"
            frmAddInv.optInv(1).Value = True
            frmAddInv.optInv1(1).Value = True
            frmAddInv.chkRep.enabled = True
        End Select
        frmAddInv.fra(0).enabled = False    'Disable
        frmAddInv.fra(1).enabled = False
        frmAddInv.cmbInv.enabled = False
        frmAddInv.txtItem(3).enabled = False
        
        frmAddInv.lbl(7).Tag = grdAllot.TextMatrix(grdAllot.row, 13)
        txtSQL$ = "SELECT '(' + convert(varchar(10), s.supplier_id) + ') ' + s.name as name, isnull('(' + convert(varchar(10), t.supplier_id) + ') ' + t.name, '') as third_party, s.city_id, c.city_name FROM supplier s LEFT JOIN city c ON s.city_id = c.city_id LEFT JOIN supplier t ON s.third_party_id = t.supplier_id WHERE s.supplier_id = " & grdAllot.TextMatrix(grdAllot.row, 13)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            frmAddInv.txtItem(4).Text = RECSET(0)("name") & ", " & RECSET(0)("city_name")
            frmAddInv.txtItem(5).Text = RECSET(0)("third_party")
        End If
        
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
Dim shipId As Integer
Dim categoryId As Integer
Dim cabins As Boolean
Dim inventoryId As Integer
Dim allowCopy As Boolean
Dim tmpstr$
Dim offset As Integer
    
    Select Case Index
    Case 2:     'Modify
        gCHANGE = False
        gMODIFY = True
        If grdAllot.TextMatrix(grdAllot.row, 1) <> "" Then
            LoadVBForm frmAddInv
            frmAddInv.Caption = "Modify " & frmAddInv.Caption
            frmAddInv.txtItem(0).Text = grd.TextMatrix(grd.row, 1)
            frmAddInv.txtItem(3).Text = grd.TextMatrix(grd.row, 2)
            frmAddInv.DTPick(0).Value = grdAllot.TextMatrix(grdAllot.row, 1)
            frmAddInv.DTPick(1).Value = grdAllot.TextMatrix(grdAllot.row, 2)
            frmAddInv.txtItem(1).Text = Val(grdAllot.TextMatrix(grdAllot.row, 4))
            Call ChooseItem(frmAddInv.cmbInv, grd.TextMatrix(grd.row, 3))
            
            frmAddInv.Show vbModal
            If gCHANGE Then
                Unload frmAddInv
                Set frmAddInv = Nothing
                Call grd_Click
            End If
        Else
            Exit Sub
        End If
        cmdMain(1).Tag = "A"
        
    Case 4:     'Rename Allotment
        If grd.TextMatrix(grd.row, 1) <> "" Then
            With cib
                .BoxCaption = "Rename Allotment"
                .BoxPromptText = "Enter New Allotment Code"
                .BoxDataType = ibxText
                .ConvertUppercase = True
                .TextLengthMax = 20
                .UseTextLengthRange = True
                .InputBoxValue grd.TextMatrix(grd.row, 1), rcom$, m
            End With
            If m <> vbCancel Then
                If Len(rcom$) > 0 And rcom$ <> grd.TextMatrix(grd.row, 1) Then
                    txtSQL$ = "UPDATE dbo.inventory_detail_group SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"  'kc TP
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub 'kc TP
                    
                    txtSQL$ = "UPDATE dbo.inventory_detail SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub
                    
                    txtSQL$ = "UPDATE dbo.inventory SET allotment_id = '" & rcom$ & "' WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then Exit Sub
                     
                    grd.TextMatrix(grd.row, 1) = rcom$
                End If
            End If
        End If
    Case 5:     'Copy Allotment
        If grd.TextMatrix(grd.row, 1) <> "" Then
            With cib
                .BoxCaption = "Copy Allotment"
                .BoxPromptText = "Enter New Allotment Code"
                .BoxDataType = ibxText
                .ConvertUppercase = True
                .TextLengthMax = 20
                .UseTextLengthRange = True
                .InputBoxValue grd.TextMatrix(grd.row, 1), rcom$, m
            End With
            If m <> vbCancel Then
                'KC F327, 26 Jun 2010
                'Verify that allotment code doesn't already exist
                allowCopy = False
                txtSQL$ = "SELECT count(*) as row_count FROM dbo.inventory (nolock) WHERE allotment_id = '" & rcom$ & "'"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(1)("row_count") = 0 Then
                        allowCopy = True
                    End If
                End If
                If Len(rcom$) > 0 And rcom$ <> grd.TextMatrix(grd.row, 1) And allowCopy Then
                    'if cabin inventory, copy cabins?
                    m = vbNo
                    cabins = False
                    txtSQL$ = "SELECT top 1 allotment_id FROM dbo.inventory_detail_Cabin (nolock) WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_date >= '" & grdAllot.TextMatrix(grdAllot.row, 1) & "' AND allotment_date <= '" & grdAllot.TextMatrix(grdAllot.row, 2) & "'"
                    If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    ElseIf Not RECSET(0).EOF Then
                        cabins = True
                    End If
                    
                    If cabins = True Then
                        'prompt user to choose a ship or none.
                        LoadVBForm frmShipCategory
                        Call ChooseItem(frmShipCategory.cmbShip, shipId)
                        Call ChooseItem(frmShipCategory.cmbCat, categoryId)
                        frmShipCategory.Show vbModal
                        If gCANCEL Then
                            Call MsgBox("You have chosen to cancel the Copy Allotment process", vbOKOnly, "Notice")
                            gCANCEL = False
                            Unload frmShipCategory
                            Exit Sub
                        End If
                        shipId = frmShipCategory.cmbShip.ItemData(frmShipCategory.cmbShip.ListIndex)
                        categoryId = frmShipCategory.cmbCat.ItemData(frmShipCategory.cmbCat.ListIndex)
                        Unload frmShipCategory
                    Else
                         shipId = 0
                         categoryId = 0
                    End If
                    
                    'bring up list box with inv pools.
                    inventoryId = grd.TextMatrix(grd.row, 3)
                    load frmAddInvPool
                    Call ChooseItem(frmAddInvPool.cmbInvPool, grd.TextMatrix(grd.row, 3))
                    frmAddInvPool.Show vbModal
                    If gMODIFY = True Then
                        inventoryId = frmAddInvPool.cmbInvPool.ItemData(frmAddInvPool.cmbInvPool.ListIndex)
                    End If
                    gMODIFY = False
                    Unload frmAddInvPool

                    offset = 0
                    With cib
                        .BoxCaption = "Offset Dates?"
                        .BoxPromptText = "Enter the offset of the new dates you are copying :"
                        .BoxDataType = ibxLongInteger
                        .ShowDataTypeDescription = False
                        .InputBoxValue "0", tmpstr$, m
                    End With
                    If m <> vbCancel Then
                        offset = Val(tmpstr$)
                    Else
                        Exit Sub
                    End If
                    If Trim(offset) = "" Then
                        offset = 0
                    End If

                    gDB.BeginTrans
                    txtSQL$ = "INSERT INTO dbo.inventory (inventory_id, description, allotment_id, begin_date, end_date, cutoff_days, release_begin_date, release_end_date, creator_id, creation_date, release_no, release_action, inv_type, supplier_id, release_type, cutoff_type, office_id, department_id, print_rel, rep_release, shipID, categoryID, threshold, book_cabin) "
                    txtSQL$ = txtSQL$ & "SELECT " & inventoryId & ", description, '" & rcom$ & "', dateadd(d, " & offset & ", begin_date), dateadd(d, " & offset & ", end_date), cutoff_days, dateadd(d, " & offset & ", release_begin_date), dateadd(d, " & offset & ", release_end_date), '" & FixQuote(gUSRID) & "', getdate(), release_no, release_action, inv_type, supplier_id, release_type, cutoff_type, office_id, department_id, print_rel, rep_release, " & shipId & ", " & categoryId & ", case when " & shipId & " = 0 then 0 else threshold end, case when " & shipId & " = 0 then 0 else book_cabin end FROM dbo.inventory WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'; "
                    txtSQL$ = txtSQL$ & "INSERT INTO dbo.inventory_detail (allotment_id , allotment_date, original_allotment, current_allotment, allotment_sold, on_waitlist, allotment_status, allotment_single, allotment_single_sold, single_waitlist, final_release, groups_allotment, rep_release) "
                    txtSQL$ = txtSQL$ & "SELECT '" & rcom$ & "', dateadd(d, " & offset & ", allotment_date), original_allotment, 0, 0, 0, allotment_status, 0, 0, 0, 0, 0, 0 FROM dbo.inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'; "
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    gDB.CommitTrans

                    'reload new allotment
                    txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id FROM dbo.inventory (nolock) WHERE inventory.allotment_id  = '" & FixQuote(rcom$) & "'"
                    rcds = LoadGrid(grd, txtSQL$, "")
                    If rcds > 0 Then
                        grd.row = 0
                        Call grd_Click
                    Else
                        grd.Rows = 2
                        Exit Sub
                    End If
                    grd.Tag = ""
                    grd.col = grd.Cols - 1
                    grd.ColSel = 1
                Else
                    Call MsgBox("Cannot copy to an existing allotment.", vbOKOnly, "Error")
                End If
            End If
        End If
    End Select
    
End Sub

Private Sub chkSOA_Click()
    'pgh mod1914 09.12.2005 Add option to show Sold Over Allotment
    If chkSOA.Value = 1 Then
        grdDet.ColWidth(9) = 550
        Call ResizeGridCols(grdDet, 400, 500, 0, 1, 2, 4, 14, 15, 18)
        'Call loadDetails
    Else
        grdDet.ColWidth(9) = 0
        Call ResizeGridCols(grdDet, 400, 500, 0, 1, 2, 4, 9, 14, 15, 18)
    End If
    Call ColorAlternateCols
    'Reposition Text/Combo Boxes on grid.
    Call grdDet_EnterCell
End Sub

Private Sub cmbStat_Click()
Dim i As Integer
        
    For i = grdDet.row To grdDet.rowsel
        'pgh mod1914 - If on 'by allotment' check that it's not the TOTAL row.
        If optDet(1).Value <> True Or i <> (grdDet.Rows - 1) Then
            'ph Test if data has changed before allowing a save
            If grdDet.TextMatrix(i, grdDet.col) <> cmbStat.Text Then
                grdDet.TextMatrix(i, grdDet.col) = cmbStat.Text
                If cmbStat.ListIndex > -1 Then
                    grdDet.RowData(i) = cmbStat.ItemData(cmbStat.ListIndex)
                    'KC 10/8/4 Mod 1513
                    'pgh mod1914 - Record allotment id
                    If optDet(0).Value = True Then
                        grdDet.TextMatrix(i, 15) = "U:" & grd.TextMatrix(grd.row, 1)   'show row has been updated
                    Else
                        grdDet.TextMatrix(i, 15) = "U:" & grdDet.TextMatrix(i, 2)
                    End If
                    cmdMain(1).Tag = "D"
                    cmdMain(1).enabled = True
                End If
            End If
        End If
    Next
    
End Sub
Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim txtSQL$
Dim reply As Integer
Dim update_flag As Boolean

    Select Case Index
    Case 0:   'close
        Call flemnu_Click(8)
        
    Case 1:   'save
        update_flag = False
        For i = 1 To grdDet.Rows - 1
            For j = 1 To grdDet.Cols - 2
                If Len(Trim$(grdDet.TextArray(i * grdDet.Cols + j))) < 1 Then
                    grdDet.TextArray(i * grdDet.Cols + j) = 0
                End If
            Next j
        Next i
        
        gDB.BeginTrans
        For i = 1 To grdDet.Rows - 1
            'KC 10/8/4 Mod 1513
            'Only update changed rows
            If Left(grdDet.TextMatrix(i, 15), 1) = "U" Then
                txtSQL$ = "SELECT allotment_sold, allotment_status, allotment_single_sold, " & _
                    "(select count(cabinID) from inventory_detail_cabin " & _
                    " Where inventory_detail.allotment_id = inventory_detail_cabin.allotment_id " & _
                    " AND inventory_detail.allotment_date = inventory_detail_cabin.allotment_date " & _
                    " ) as cabins FROM inventory_detail WHERE allotment_id = '" & Right(grdDet.TextMatrix(i, 15), Len(grdDet.TextMatrix(i, 15)) - 2) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 1), gDateFmt) & "'"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If Int(grdDet.TextArray(i * grdDet.Cols + 4)) < RECSET(1)("allotment_sold") Then
                        gDB.RollbackTrans
                        Call MsgBox("Your data cannot be saved because the Current Allotment is less than the Allotment Sold.", vbExclamation, GetAppTitle)
                        Exit Sub
                    'ph Mod1724 05.04.2005 Check for single allotment less than single allotment sold
                    ElseIf Int(grdDet.TextArray(i * grdDet.Cols + 10)) < RECSET(1)("allotment_single_sold") Then
                        gDB.RollbackTrans
                        Call MsgBox("Your data cannot be saved because the Current Single Allotment is less than the Single Allotment Sold.", vbExclamation, GetAppTitle)
                        Exit Sub
                    ElseIf Int(grdDet.TextArray(i * grdDet.Cols + 4)) < RECSET(1)("cabins") Then
                        gDB.RollbackTrans
                        Call MsgBox("Your data cannot be saved because the Current Allotment is not equal to the number of Cabins held for this allotment.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                    'KC 10/8/4 Mod 1513
                    'pgh 31.01.2006 - Added lookup table inventory_status for the status code.
                    txtSQL$ = "UPDATE inventory_detail SET original_allotment = " & grdDet.TextMatrix(i, 3) & ", current_allotment = " & grdDet.TextMatrix(i, 4) & _
                        ", allotment_single = " & grdDet.TextMatrix(i, 10) & ", groups_allotment = " & grdDet.TextMatrix(i, 5) & ", allotment_status = (SELECT status_code FROM inventory_status WHERE status_id = " & grdDet.RowData(i) & _
                        ") WHERE allotment_id = '" & Right(grdDet.TextMatrix(i, 15), Len(grdDet.TextMatrix(i, 15)) - 2) & "' and allotment_date = '" & Format(grdDet.TextMatrix(i, 1), gDateFmt) & "'"  'kc
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    'KC 10/8/4 Mod 1513
                    Else
                        update_flag = True
                    End If
                End If
            End If
        Next i
        
        gDB.CommitTrans
        'KC 10/8/4 Mod 1513
        'check if any item updated
        If update_flag Then
            MsgBox "Your data has been successfully Saved.", vbExclamation, GetAppTitle
            gCHANGE = True
            'pgh mod1914 13.12.2005 - Disable / Enable Controls
            Call EnableControls(True)
        Else
            MsgBox "No updated data to save.", vbExclamation, GetAppTitle
        End If
        cmdMain(1).enabled = False
        If Not dontRefresh Then
            Call loadDetails
        End If
        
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
    
            If MsgBox("Are you sure you want to DELETE Allotment [" & grd.TextMatrix(grd.row, 1) & "]", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
        
            'KC MOD 482 - Do not allow delete if allotment has been sold.
             txtSQL$ = "Select allotment_id, allotment_date, allotment_sold FROM inventory_detail where allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_sold > 0"
             If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                 If Not RECSET(0).EOF Then
                     Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                     Exit Sub
                 End If
             End If
            
            gDB.BeginTrans
                'KC Error 309 - Delete inventory_detail_group as well
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail_cabin WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            gDB.CommitTrans
            delete_flag = True
                    
            If grd.Rows = grd.FixedRows + 1 Then
                grd.Rows = grd.FixedRows + 2
                grd.RemoveItem (grd.row)
            Else
                grd.RemoveItem (grd.row)
            End If
          
            
            If grdAllot.Rows = grdAllot.FixedRows + 1 Then
                grdAllot.Rows = grdAllot.FixedRows + 2
                grdAllot.RemoveItem (grdAllot.row)
            Else
                grdAllot.RemoveItem (grdAllot.row)
            End If
    
            grdAllot.row = 1
            grdAllot.col = 1
            Call grd_Click
        
        Case 1: 'delete dates only
            grdAllot.col = 1
            If Len(grdAllot.Text) <= 0 Then Exit Sub
           'KC Error 309 - Ensure we are deleting a Release Date Range, not entire allotment
           ' If MsgBox("Are you sure you want to DELETE Allotment Block For [" & grdAllot.TextMatrix(grdAllot.Row, 1) & "] To [" & grdAllot.TextMatrix(grdAllot.Row, 2) & "]", vbYesNo, GetAppTitle) = vbNo Then
            If MsgBox("Are you sure you want to DELETE Release Dates For [" & grdAllot.TextMatrix(grdAllot.row, 7) & "] To [" & grdAllot.TextMatrix(grdAllot.row, 8) & "]", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If
    
            gDB.BeginTrans
            If grdAllot.Rows <= grdAllot.FixedRows + 1 Then  'if only one date range for particular allotment_id
                'KC Error 309 - Delete inventory_detail_group as well
                reply& = MsgBox("This action will delete all allotment details.  Are you sure you wish to continue?", vbYesNo, GetAppTitle)
                If reply& = vbNo Then Exit Sub
                
                'KC MOD 482 - Do not allow delete if allotment has been sold.
                 txtSQL$ = "Select allotment_id, allotment_date, allotment_sold FROM inventory_detail where allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_sold > 0"
                 If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                     If Not RECSET(0).EOF Then
                         gDB.RollbackTrans
                         Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                         Exit Sub
                     End If
                 End If
            
                txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                delete_flag = True
                bFlag = True
            Else
                'KC Error 309 - Delete Release Date Range, not all inventory
'                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.Row, 1) & "' AND begin_date >= '" & grdAllot.TextMatrix(grdAllot.Row, 1) & "' AND end_date <= '" & grdAllot.TextMatrix(grdAllot.Row, 2) & "'"
                txtSQL$ = "DELETE FROM inventory WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND release_begin_date = '" & grdAllot.TextMatrix(grdAllot.row, 7) & "' AND release_end_date = '" & grdAllot.TextMatrix(grdAllot.row, 8) & "'"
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
                    grd.RemoveItem (grd.row)
                Else
                    grd.RemoveItem (grd.row)
                End If
            End If
            
            If grdAllot.Rows = grdAllot.FixedRows + 1 Then
                grdAllot.Rows = grdAllot.FixedRows + 2
                grdAllot.RemoveItem (grdAllot.row)
            Else
                grdAllot.RemoveItem (grdAllot.row)
            End If
            
            grdAllot.row = 1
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
    If Trim$(grd.TextMatrix(grd.row, 1)) <> "" Then
        Select Case Index
            Case 0, 2, 3:   'add/import details
                gCHANGE = False
                gMODIFY = False
                txtSQL$ = "SELECT Min(inventory.begin_date) as min_date, max(inventory.end_date) as max_date FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' "
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    dBeg_date = grdAllot.TextMatrix(grdAllot.row, 1) 'RECSET(0)("min_date")
                    dEnd_date = grdAllot.TextMatrix(grdAllot.row, 2) 'RECSET(0)("max_date")
                End If
                LoadVBForm frmAddInv1
                If Index = 0 Then   'Add Dates
                    frmAddInv1.Caption = "Add " & frmAddInv1.Caption
                    frmAddInv1.Tag = "1"
                ElseIf Index = 2 Then   'Add Cabins
                    frmAddInv1.Caption = "Add Cabin " & frmAddInv1.Caption
                    frmAddInv1.Tag = "2"
                ElseIf Index = 3 Then   'Import Dates
                    frmAddInv1.Caption = "Import Allotment Dates " & frmAddInv1.Caption
                    frmAddInv1.Tag = "3"
                End If
                frmAddInv1.txtItem(0).Text = Trim$(grd.TextMatrix(grd.row, 1))
                frmAddInv1.DTPick(0).Value = dBeg_date
                frmAddInv1.DTPick(0).Tag = dBeg_date
                frmAddInv1.DTPick(1).Value = dEnd_date
                frmAddInv1.DTPick(1).Tag = dEnd_date
                If Index = 2 Then
                    frmAddInv1.txtItem(1).Visible = False
                    frmAddInv1.txtItem(3).Visible = False
                    frmAddInv1.txtItem(7).Visible = False
                    frmAddInv1.lbl(1).Visible = False
                    frmAddInv1.lbl(5).Visible = False
                    frmAddInv1.lbl(6).Visible = False
                    frmAddInv1.lbl(12).Visible = False
                    frmAddInv1.cmbStat.Visible = False
                ElseIf Index = 3 Then
                    frmAddInv1.cmdCopy.Visible = False
                    frmAddInv1.lbl(0).Caption = "From Alotment Code"
                    frmAddInv1.txtItem(0).Text = ""
                    frmAddInv1.txtItem(0).enabled = True
                    frmAddInv1.lbl(7).Visible = True
                    frmAddInv1.txtItem(2).Visible = True
                    frmAddInv1.txtItem(2).enabled = False
                    frmAddInv1.txtItem(2).Text = Trim$(grd.TextMatrix(grd.row, 1))
                    frmAddInv1.opt(0).enabled = False
                    frmAddInv1.opt(1).enabled = False
                    frmAddInv1.opt(2).enabled = False
                    frmAddInv1.txtDay.enabled = False
                    For i = 0 To 6
                        frmAddInv1.chk(i).enabled = False
                    Next i
                    frmAddInv1.optCabin(0).Value = True
                Else
                    frmAddInv1.cmdCopy.Visible = False
                End If
                frmAddInv1.Show vbModal
                If gCHANGE Then
                    Call grd_Click
                    Unload frmAddInv1
                    Set frmAddInv1 = Nothing
                End If
    
            Case 1:   'delete
                If Len(grdDet.TextArray(grdDet.row * grdDet.Cols + 1)) <= 0 Then Exit Sub
                If MsgBox("THIS ACTION WILL PERMANENTLY DELETE INVENTORY FOR " & grd.TextMatrix(grd.row, 1) & vbCrLf & "Are you sure you want to DELETE the Allotment Date(s) From [" & grdDet.TextMatrix(grdDet.row, 1) & "] To [" & grdDet.TextMatrix(grdDet.rowsel, 1) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
                    Exit Sub
                End If
    
                If grdDet.row <= 0 Then Exit Sub
    
                'KC MOD 482 - Do not allow delete if allotment has been sold.
                If grdDet.row > grdDet.rowsel Then
                    maxrow = grdDet.row
                    minrow = grdDet.rowsel
                Else
                    minrow = grdDet.row
                    maxrow = grdDet.rowsel
                End If
                For i = minrow To maxrow
                    If grdDet.TextMatrix(i, 7) > 0 Then
                        Call MsgBox("Allotment has been sold for this inventory.  You can not delete this inventory", vbOKOnly, GetAppTitle)
                        Exit Sub
                    End If
                Next i
                
                gDB.BeginTrans
                For i = grdDet.row To grdDet.rowsel
                    txtSQL$ = "DELETE FROM inventory_detail_group WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    txtSQL$ = "DELETE FROM inventory_detail WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    txtSQL$ = "DELETE FROM inventory_detail_cabin WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "' AND allotment_date = '" & grdDet.TextArray(i * grdDet.Cols + 1) & "'"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                Next i
                delete_flag = True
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
                Call grd_Click
            Case 5:
                Call ntemnu_Click(1)
        End Select
        cmdMain(1).Tag = "D"
    End If
End Sub

Private Sub dtpicker_Change()
    grdDet.Rows = 2     'pgh - Resets the scrollbars to the top.
    Call loadDetails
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
                .UseTextLengthRange = True
                .TextLengthMax = 20
                .InputBoxValue "", rcom$, m
            End With
            If m <> vbCancel Then
                If Len(Trim$(rcom$)) > 0 Then
                    optDet(0).Value = True
                    txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id FROM inventory WHERE inventory.allotment_id LIKE '" & FixQuote(rcom$) & "%' ORDER BY inventory.allotment_id"      'kc
                    rcds& = LoadGrid(grd, txtSQL$, "")
                    If rcds& > 0 Then
                        grd.row = 0
                        Call grd_Click
                    Else
                        grd.Rows = 2
                        Exit Sub
                    End If
                    grd.Tag = ""
                    grd.col = grd.Cols - 1
                    grd.ColSel = 1
                    
                End If
                delmnu(0).enabled = prvDelete
                delmnu(1).enabled = prvDelete
                allotmnu(1).enabled = prvDelete
                allotmnu(2).enabled = prvModify
                detmnu(0).enabled = prvModify
                detmnu(1).enabled = prvDelete
                If detmnu(2).enabled = True Then
                    detmnu(2).enabled = prvModify
                End If
            End If
        End If
        
    Case 1: 'Find Allotment
        gCHANGEITEM = False
        frmInvSearch1.Show vbModal
        If gCHANGEITEM = True Then
            optDet(0).Value = True
            grd.Rows = 2
            rcds& = LoadGrid(grd, frmInv.grdAllot.Tag, "")
            If rcds& > 0 Then
                grd.row = 0
                Call grd_Click
            Else
                grd.Rows = 2
                Exit Sub
            End If
            grd.col = grd.Cols - 1
            grd.ColSel = 1
                    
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
            optDet(0).Value = True
            grd.Rows = 2
            rcds& = LoadGrid(grd, frmInv.grdAllot.Tag, "")
            If rcds& > 0 Then
                grd.row = 0
                Call grd_Click
            Else
                grd.Rows = 2
                Exit Sub
            End If
            grd.col = grd.Cols - 1
            grd.ColSel = 1
            
        End If
        delmnu(0).enabled = prvDelete
        delmnu(1).enabled = prvDelete
        allotmnu(1).enabled = prvDelete
        allotmnu(2).enabled = prvModify
        detmnu(0).enabled = prvModify
        detmnu(1).enabled = prvDelete
        
    Case 4:     'Release Allotment Report
        LoadVBForm frmInv1
        frmInv1.Tag = "R"
        frmInv1.Show vbModal
        
    Case 5:     'Final Release Unsold Report
        LoadVBForm frmInv2
        frmInv2.Tag = "R"
        frmInv2.Show vbModal
        
    Case 6:     'recalculate allotment sold
        If Len(grd.TextMatrix(grd.row, 1)) <= 0 Then Exit Sub
        
        If MsgBox("This Function will Recalculate the Allotment Sold for Allotment [" & grd.TextMatrix(grd.row, 1) & "], " & lstDate.List(lstDate.ListIndex) & ".  Are you sure you want to Continue?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
'        If InStr(Trim(txtInv), "FIT") > 0 Then
'            txtSQL$ = "exec usp_allot_sold_FIT '" & Trim(grd.TextMatrix(grd.Row, 1)) & "', '1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex)) & "', '" & DateAdd("m", 1, "1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex))) & "'"
'        Else
'            '_nonFIT
           txtSQL$ = "exec usp_allot_sold '" & Trim(grd.TextMatrix(grd.row, 1)) & "', '1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex)) & "', '" & DateAdd("m", 1, "1/" & Month(lstDate.List(lstDate.ListIndex)) & "/" & Year(lstDate.List(lstDate.ListIndex))) & "'"
'        End If
        If ATTEMPT(0, STOREDPROC, txtSQL$, True) >= 0 Then
            Call loadDetails
            Call MsgBox("Allotment Sold successfully recalculated.", vbOKOnly, GetAppTitle)
        Else
            Call MsgBox("Allotment Sold could not be successfully recalculated.", vbOKOnly, GetAppTitle)
        End If
        
    Case 8:     'Close
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim rcds&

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
    Me.allotmnu(5).enabled = prvModify
    Me.detmnu(0).enabled = prvModify
    Me.detmnu(1).enabled = prvDelete
    If detmnu(2).enabled = True Then
        Me.detmnu(2).enabled = prvModify
    End If
    Me.mnu(4).enabled = prvModify
    Me.flemnu(4).enabled = prvModify
    Me.flemnu(5).enabled = prvModify
    Me.poolmnu(1).enabled = prvModify
    
    If Len(Txt.Tag) > 0 Then
        txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id FROM inventory WHERE inventory.allotment_id LIKE '" & FixQuote(Txt.Tag) & "%' ORDER BY inventory.allotment_id"       'kc
        rcds& = LoadGrid(grd, txtSQL$, "")
        If rcds& > 0 Then
            grd.row = 0
            Call grd_Click
        End If
        grd.Tag = ""
    End If
    
    Loading = False
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer
    
    Loading = True
    
    grd.FixedCols = 1
    grd.FixedRows = 0
    
    grd.Cols = 4
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 2500      'Allotment ID
    grd.ColWidth(2) = 2500      'Allotment Description
    grd.ColWidth(3) = 2500      'Store Inventory_ID
    grd.ColAlignment(1) = flexAlignLeftCenter
    grd.ColAlignment(2) = flexAlignLeftCenter
    grd.ColAlignment(3) = flexAlignLeftCenter

    grdAllot.Cols = 15
    grdAllot.ColWidth(0) = 200
    grdAllot.ColWidth(1) = 1050
    grdAllot.ColWidth(2) = 1000
    grdAllot.ColWidth(3) = 500
    grdAllot.ColWidth(4) = 950
    grdAllot.ColWidth(5) = 1000
    grdAllot.ColWidth(6) = 900
    grdAllot.ColWidth(7) = 1200
    grdAllot.ColWidth(8) = 1000
    grdAllot.ColWidth(9) = 800
    grdAllot.ColWidth(10) = 1060
    grdAllot.ColWidth(11) = 1000
    grdAllot.ColWidth(12) = 1000
    grdAllot.ColWidth(13) = 0
    grdAllot.ColWidth(14) = 0   'ShipID
 
    
    'Allotment Details grid
    grdDet.RowHeightMin = 270       'dc-mod #1250
    grdDet.Cols = 19                'Number of columns in table
    grdDet.ColWidth(0) = 200
    grdDet.ColWidth(1) = 1100       'date
    grdDet.ColAlignment(1) = flexAlignLeftCenter
    grdDet.ColWidth(2) = 450        'day
    grdDet.ColWidth(3) = 600        'original
    grdDet.ColWidth(4) = 600        'current
    grdDet.ColWidth(5) = 500        'groups
    grdDet.ColWidth(6) = 500        'blocked
    grdDet.ColWidth(7) = 500        'sold
    grdDet.ColWidth(8) = 500        'waitlist
    grdDet.ColWidth(9) = 0          'sold over allotment - pgh mod1914
    'KC added columns for single, single sold, waitlist
    grdDet.ColWidth(10) = 500        'single         'kc
    grdDet.ColWidth(11) = 550        'single sold    'kc
    grdDet.ColWidth(12) = 500       'single waitlist       'kc
    grdDet.ColWidth(13) = 500       'available
    grdDet.ColWidth(14) = 1600      'status
    'KC 10/8/4 Mod 1513
    grdDet.ColWidth(15) = 0         'hidden - update status
    grdDet.ColWidth(16) = 200       'final release status
    grdDet.ColWidth(17) = 300       'report release status
    grdDet.ColWidth(18) = 0         'cabins flag
       
    cmdMain(1).enabled = False
    opt(0).Value = True
    Txt.Visible = False
    optDet(0).Value = True
    dtpicker.enabled = False
    
    dontRefresh = False
    delmnu(0).enabled = False
    delmnu(1).enabled = False
    allotmnu(1).enabled = False
    allotmnu(2).enabled = False
    For i = 0 To 2
        detmnu(i).enabled = False
    Next i
   
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If cmdMain(1).enabled = True Then
        If MsgBox("You've made changes without SAVING.  Would you like to save before Closing ?", vbYesNo, GetAppTitle) = vbYes Then Call cmdMain_Click(1)
    End If
End Sub

Private Sub Form_Resize()
Dim intHeight As Integer

    ' dc-mod #1250
    On Error Resume Next
    'Move items horizontally
    grdAllot.width = Me.width - 3055
    grdDet.width = Me.width - 3055
    Label2.Left = Max(Me.width - 5265, lbl(1).Left + lbl(1).width)
    Label1.Left = Max(Me.width - 4750, lbl(0).Left + lbl(0).width)
    txtInv.Left = Label1.Left + Label1.width + 50
    chkSOA.Left = Max(Me.width - 2490, dtpicker.Left + dtpicker.width)
    cmdMain(1).Left = Me.width - 3210
    cmdMain(0).Left = Me.width - 1710
    Line1(0).x2 = Me.width - 270
    Line1(1).x2 = Me.width - 270
    Line1(4).x2 = Me.width - 270
    Line1(5).x2 = Me.width - 270
    If chkSOA.Value = 1 Then
        Call ResizeGridCols(grdDet, 400, 500, 0, 1, 2, 4, 14, 15, 18)
    Else
        Call ResizeGridCols(grdDet, 400, 500, 0, 1, 2, 4, 9, 14, 15, 18)
    End If
    
    'Move items vertically
    intHeight = Max(Me.height - 250, grdDet.Top + 1680)
    grdDet.height = intHeight - 4000
    opt(0).Top = intHeight - 1755
    opt(1).Top = intHeight - 1755
    cmdMain(1).Top = intHeight - 1155
    cmdMain(0).Top = intHeight - 1155
    cmbStat.Top = intHeight - 1155
    Line1(4).y1 = intHeight - 1275
    Line1(4).y2 = intHeight - 1275
    Line1(5).y1 = intHeight - 1260
    Line1(5).y2 = intHeight - 1260
    grd.height = (intHeight - 2490) \ 2
    lbl(9).Top = grd.Top + grd.height + 105
    lstDate.Top = grd.Top + grd.height + 345
    lstDate.height = (intHeight - 2490) \ 2
    On Error GoTo 0
    ' end
    
End Sub

Private Sub grd_Click()

Dim td      As Date
Dim lx      As Integer
Dim txtSQL$, curDate$, curYear$
Dim i As Integer
Dim x As Integer

    grdAllot.clear
    lstDate.clear
    grdDet.clear
    lx = 0
    grd.col = grd.Cols - 1
    grd.ColSel = 1
    
    If Len(grd.TextMatrix(grd.row, 1)) = 0 Then Exit Sub
    txtSQL$ = "SELECT 0, inventory.begin_date, inventory.end_date, inventory.inv_type, cutoff_days = case when inventory.cutoff_type = 1 then rtrim(convert(varchar(5), inventory.cutoff_days)) + ' (F)' else rtrim(convert(varchar(5), inventory.cutoff_days)) + ' (P)' end, str(inventory.release_no * 100) + inventory.release_type, inventory.release_action, inventory.release_begin_date, inventory.release_end_date, inventory.creator_id, inventory.creation_date, a.description as descA, inventory.comments as inv_comments, inventory.supplier_id, inventory.shipID FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' ORDER BY inventory.allotment_id, inventory.begin_date"
    
    Call LoadGrid(grdAllot, txtSQL$, "Begin Date" & vbTab & "End Date" & vbTab & "Type" & vbTab & "Cutoff Days" & vbTab & "Release #/%" & vbTab & "Rel Action" & vbTab & "Release Begin" & vbTab & "Release End" & vbTab & "Creator" & vbTab & "Creation Date" & vbTab & "Inv. Pool" & vbTab & "Comments" & vbTab & "Supplier#" & vbTab & "Ship#")
    'Loop through grid control and highlight any allotments which have comments
    For x = 1 To grdAllot.Rows - 1
        If Trim(grdAllot.TextMatrix(x, 12)) <> "" Then
            grdAllot.row = x
            grdAllot.col = 0
            grdAllot.CellBackColor = vbBlue
        End If
    Next x
    
    grdAllot.col = 1
    grdAllot.row = grdAllot.Rows - 1
    'grdAllot.rowsel = grdAllot.Rows - 1
    
    Call grdAllot_Click
    
'KC 17/07/01  Populate Inventory Pool textbox
'ph 10.03.2005  Display Supplier Name
    txtSQL$ = "SELECT a.description as descA, isnull(supplier.name, '') + isnull(' (' + convert(varchar(10), supplier.supplier_id) + ')', '') as name FROM inventory AS a, inventory LEFT JOIN supplier ON inventory.supplier_id = supplier.supplier_id WHERE inventory.inventory_id = '" & Trim$(grd.TextMatrix(grd.row, 3)) & "' AND inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0'"    'kc
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'kc
        txtInv.Text = RECSET(0)("descA")            'kc
        Label2.Caption = RECSET(0)("name")          'ph
    End If                                          'kc
        
    lstDate.clear
    txtSQL$ = "SELECT allotment_date FROM inventory_detail WHERE allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' ORDER BY allotment_date"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        curDate$ = ""
        curYear$ = ""
        Do Until RECSET(0).EOF
            td = RECSET(0)("allotment_date")
            If opt(0).Value = True Then 'by month
                If Format(RECSET(0)("allotment_date"), "mmm yyyy") <> curDate$ Then
                    lstDate.AddItem Format(RECSET(0)("allotment_date"), "mmm yyyy")
                End If
                curDate$ = Format(RECSET(0)("allotment_date"), "mmm yyyy")
                RECSET(0).MoveNext
            Else 'by year
                If Format(RECSET(0)("allotment_date"), "mmm yyyy") <> curDate$ Then
                    If Year(RECSET(0)("allotment_date")) <> curYear$ Then
                        lstDate.AddItem Year(RECSET(0)("allotment_date"))
                    End If
                End If
                curDate$ = Format(RECSET(0)("allotment_date"), "mmm yyyy")
                curYear$ = Year(RECSET(0)("allotment_date"))
                RECSET(0).MoveNext
            End If
        Loop
        
        'Select the item the list closest to the current date
        For i = 0 To lstDate.ListCount - 1
           If CDbl(Year(lstDate.List(i)) & Format(Month(lstDate.List(i)), "00") <= CDbl(Year(Now) & Format(Month(Now), "00"))) Then
                lx = i
            End If
        Next i
        If lstDate.ListCount > 0 Then
            If lx > 0 Then
                lstDate.ListIndex = lx
            Else
                lstDate.ListIndex = 0
            End If
        Else
            lstDate.ListIndex = 0
        End If
    Else
        Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Groups" & vbTab & "Blocked" & vbTab & "Sold" & vbTab & "W/L" & vbTab & "SOver" & vbTab & "Single" & vbTab & "SSold" & vbTab & "SW/L" & vbTab & "Avail" & vbTab & "Status" & vbTab & "Notes" & vbTab & "Final" & vbTab & "Report" & vbTab & "Cabins")
        grdDet.Rows = 2
    End If

    If Loading Then Exit Sub
    
    If grdAllot.row > 0 Then
        If grdAllot.TextMatrix(grdAllot.row, 14) > 0 And lstDate.ListCount > 0 Then
            detmnu(2).enabled = True
        Else
            detmnu(2).enabled = False
        End If
    End If
    
End Sub

Private Sub grdAllot_Click()
Dim txtSQL$

    cmbStat.clear
    'pgh 31.01.2006 - Fill cmbStat from inventory_status lookup table.
    If Len(grdAllot.TextMatrix(grdAllot.row, 1)) = 0 Then Exit Sub
    If Left$(grdAllot.TextMatrix(grdAllot.row, 3), 1) = "A" Then
        txtSQL$ = "SELECT status_id, status_desc FROM inventory_status"
        Call LoadBox(cmbStat, txtSQL$, -1)
    ElseIf Left$(grdAllot.TextMatrix(grdAllot.row, 3), 1) = "F" Then
        txtSQL$ = "SELECT status_id, status_desc FROM inventory_status WHERE status_code <> 'R'"
        Call LoadBox(cmbStat, txtSQL$, -1)
    End If
    cmbStat.Visible = False
    
    If Loading Then Exit Sub
    
    If grdAllot.row > 0 Then
        If grdAllot.TextMatrix(grdAllot.row, 14) > 0 And lstDate.ListCount > 0 Then
            detmnu(2).enabled = True
        Else
            detmnu(2).enabled = False
        End If
    End If
    
End Sub
Private Sub grdAllot_DblClick()
    If prvModify Then Call allotmnu_Click(2)
End Sub
Private Sub grdAllot_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        If grdAllot.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub

Private Sub grdDet_DblClick()
Dim i As Integer

    If Len(grdDet.TextMatrix(grdDet.row, 1)) = 0 Then Exit Sub
    If grdDet.TextMatrix(grdDet.row, 18) > 0 Then
        load frmModCabinDep
        'populte inv type, allotment, and date boxes
        frmModCabinDep.opt(0).Value = True
        Call ChooseItem(frmModCabinDep.cmbSrch1, Trim$(grd.TextMatrix(grd.rowsel, 3)))
        Call frmModCabinDep.cmbSrch1_Click
        For i = 0 To frmModCabinDep.cmbSrch2.ListCount - 1
            Call ChooseText(frmModCabinDep.cmbSrch2, Trim(grd.TextMatrix(grd.row, 1)))
            Exit For
        Next
        frmModCabinDep.DTPicker1.Value = grdDet.TextMatrix(grdDet.row, 1)
        frmModCabinDep.DTPicker2.Value = grdDet.TextMatrix(grdDet.row, 1)
        frmModCabinDep.cmdSearch_Click
        frmModCabinDep.Show vbModal
        Call lstDate_Click
    End If
    
End Sub

Private Sub grdDet_EnterCell()
Dim i As Integer
    
    If Not Loading Then
        If (Not prvModify And Not prvDelete) Or colouring Then Exit Sub
        'pgh - Don't show edit boxes on 'Total' Row in By Allotment mode.
        If grdDet.row = 0 Then Exit Sub
        If Len(grdDet.TextMatrix(grdDet.row, 6)) = 0 Then Exit Sub
        ' APP-5760 Start
        If ((grdDet.col = 3 And gOffID = 1 And (gDeptID = 17 Or gDeptID = 8)) Or grdDet.col = 4 Or (grdDet.col = 5 And grdDet.TextMatrix(grdDet.row, 6) = 0) Or grdDet.col = 10) And grdDet.row > 0 And (optDet(0).Value = True Or grdDet.row <> grdDet.Rows - 1) Then
        ' APP-5760 End
            Editing = True
            Call EnableControls(False)  'pgh
            ' Overlay text box onto grdDet cell
            Txt.Visible = True
            cmbStat.Visible = False
            Txt.Left = grdDet.CellLeft + grdDet.Left
            Txt.height = grdDet.cellheight
            Txt.Top = grdDet.CellTop + grdDet.Top
            Txt.width = grdDet.cellwidth
            Txt.Text = grdDet.Text
            Txt.Visible = True
            Txt.SetFocus
        ElseIf grdDet.col = 14 And grdDet.row > 0 And (optDet(0).Value = True Or grdDet.row <> grdDet.Rows - 1) Then  'kc
            Call EnableControls(False)  'pgh
            Txt.Visible = False
            cmbStat.Left = grdDet.CellLeft + grdDet.Left
            cmbStat.Top = grdDet.CellTop + grdDet.Top
            cmbStat.width = grdDet.cellwidth
            cmbStat.Visible = True
            Call ChooseText(cmbStat, grdDet.Text)
        Else
            Call EnableControls(True)  'pgh
            Txt.Visible = False
            cmbStat.Visible = False
        End If
    End If
End Sub
Private Sub grdDet_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
Dim i As Integer
Dim j As Integer
Dim txtSQL$
    
    If optDet(0).Value = True Or grdDet.row <> grdDet.Rows - 1 Then
    
        If Button = vbRightButton Then
            If grdAllot.row > 0 Then
                PopupMenu mnu(2)
            End If
        ElseIf optDet(1).Value Then 'pgh - Select correct allotment in allotments list.
            For i = 0 To grd.Rows - 2
                If grd.TextMatrix(i, 1) = grdDet.TextMatrix(grdDet.row, 2) Then
                    grd.row = i
                    grd.col = grd.Cols - 1
                    grd.ColSel = 1
                    txtSQL$ = "SELECT 0, inventory.begin_date, inventory.end_date, inventory.inv_type, cutoff_days = case when inventory.cutoff_type = 1 then rtrim(convert(varchar(5), inventory.cutoff_days)) + ' (F)' else rtrim(convert(varchar(5), inventory.cutoff_days)) + ' (P)' end, str(inventory.release_no * 100) + inventory.release_type, inventory.release_action, inventory.release_begin_date, inventory.release_end_date, inventory.creator_id, inventory.creation_date, a.description as descA, inventory.comments as inv_comments, inventory.supplier_id, inventory.shipID FROM inventory, inventory AS a WHERE inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0' ORDER BY inventory.allotment_id, inventory.begin_date"
                    Call LoadGrid(grdAllot, txtSQL$, "Begin Date" & vbTab & "End Date" & vbTab & "Type" & vbTab & "Cutoff Days" & vbTab & "Release #/%" & vbTab & "Rel Action" & vbTab & "Release Begin" & vbTab & "Release End" & vbTab & "Creator" & vbTab & "Creation Date" & vbTab & "Inv. Pool" & vbTab & "Comments" & vbTab & "Supplier#" & vbTab & "Ship#")
                    'Loop through grid control and highlight any allotments which have comments
                    For j = 1 To grdAllot.Rows - 1
                        If Trim(grdAllot.TextMatrix(j, 12)) <> "" Then
                            grdAllot.row = j
                            grdAllot.col = 0
                            grdAllot.CellBackColor = vbBlue
                        End If
                    Next j
                    grdAllot.col = 1
                    grdAllot.row = grdAllot.Rows - 1
                    'grdAllot.rowsel = grdAllot.Rows - 1

                    txtSQL$ = "SELECT a.description as descA, isnull(supplier.name, '') + isnull(' (' + convert(varchar(10), supplier.supplier_id) + ')', '') as name FROM inventory AS a, inventory LEFT JOIN supplier ON inventory.supplier_id = supplier.supplier_id WHERE inventory.inventory_id = '" & Trim$(grd.TextMatrix(grd.row, 3)) & "' AND inventory.allotment_id = '" & Trim$(grd.TextMatrix(grd.row, 1)) & "' AND inventory.inventory_id = a.inventory_id AND a.allotment_id = '0'"    'kc
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        txtInv.Text = RECSET(0)("descA")
                        Label2.Caption = RECSET(0)("name")
                    End If
                End If
            Next i
        End If
        
    End If
End Sub
Private Sub grdDet_Scroll()
Dim i As Integer
    
    Call EnableControls(True)  'pgh
    Txt.Visible = False
    cmbStat.Visible = False
    If grdDet.col = 4 Or grdDet.col = 5 Or grdDet.col = 10 Then
        If grdDet.RowPos(grdDet.row) > 0 And grdDet.RowPos(grdDet.row) < DISPLAYHEIGHT Then
            Txt.Left = grdDet.CellLeft + grdDet.Left
            Txt.Top = grdDet.CellTop + grdDet.Top
            Txt.Visible = True
            Txt.SetFocus
        End If
    ElseIf grdDet.col = 14 Then
        If grdDet.RowPos(grdDet.row) > 0 And grdDet.RowPos(grdDet.row) < DISPLAYHEIGHT Then
            If grdDet.ColPos(grdDet.col) < DISPLAYWIDTH Then
                cmbStat.Left = grdDet.CellLeft + grdDet.Left
                cmbStat.Top = grdDet.CellTop + grdDet.Top
                cmbStat.Visible = True
                cmbStat.SetFocus
            End If
        End If
    End If

End Sub



Private Sub lstDate_Click()
        
    If Len(lstDate.Text) > 0 Then
        'KC Mod 2442, 26 Sep 2007
        'Remove this reset as removes rows before data can be saved.
        'grdDet.Rows = 2     'pgh - Resets the scrollbars to the top.
        Call loadDetails
    End If
    
      
End Sub

'Private Sub mnu_Click(Index As Integer)
'    Select Case Index
'    Case 3:
'        'pgh mod1949 22.03.2006
'        If prvModify Or prvDelete Then
'            LoadVBForm frmInvPool
'            frmInvPool.Tag = Me.Tag
'            frmInvPool.Show vbModal
'            Unload frmInvPool
'            Set frmInvPool = Nothing
'        Else
'            Call MsgBox("You do not have permission to view this screen.", vbInformation)
'        End If
'    End Select
'End Sub

Private Sub ntemnu_Click(Index As Integer)
    Select Case Index
    Case 1:     'Notations
        'send over allotment_id as parameter
        If Len(grd.TextMatrix(grd.row, 1)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.tagData = grd.TextMatrix(grd.row, 1)
            frmNotation.lbl(1).Tag = "I"
            frmNotation.btnAdm.Tag = grdDet.TextMatrix(grdDet.row, 1)
            frmNotation.Caption = frmNotation.Caption & " for [Allotment " & grd.TextMatrix(grd.row, 1) & "-" & grdDet.TextMatrix(grdDet.row, 1) & "]"     'Title captions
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
            Call loadDetails
        End If
        
    Case 2:
        If Len(grd.TextMatrix(grd.row, 1)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.tagData = grd.TextMatrix(grd.row, 1)
            frmNotation.lbl(1).Tag = "R"
            frmNotation.btnAdm.Tag = grdDet.TextMatrix(grdDet.row, 1)
            frmNotation.Caption = "Res Instructions for [Allotment " & grd.TextMatrix(grd.row, 1) & "]"     'Title captions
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
    
    End Select
End Sub

Private Sub opt_Click(Index As Integer)
Dim r As VbMsgBoxResult

    'ph Mod1644 11.03.2005 This prompt is called in lstDate_Click()
    'If cmdMain(1).enabled = True Then
        'r = MsgBox("You must save changes before reselecting date.  Do you wish to save the changes you've made?", vbYesNo + vbQuestion, GetAppTitle)
        'If r = vbYes Then
            'dontRefresh = True
            'Call cmdMain_Click(1)
            'dontRefresh = False
        'End If
    'End If
    
    Select Case Index
    Case 0:
        flemnu(4).enabled = prvModify
    Case 1:
        flemnu(4).enabled = False
    End Select
    
    'ph Mod1644 11.03.2005 Grid is cleared after being saved in lstDate_Click()
    'Call CLEARGrid(grdDet, "Date" & vbTab & "Day" & vbTab & "Original" & vbTab & "Current" & vbTab & "Sold" & vbTab & "Waitlist" & vbTab & "Single" & vbTab & "Single Sold" & vbTab & "S Waitlist" & vbTab & "Available" & vbTab & "Status")  'kc
    'grdDet.Rows = 2
    Call grd_Click
    
End Sub

Private Sub optDet_Click(Index As Integer)
Dim strDate As String
    
    If Not Loading Then
       
        Select Case Index
            Case 0  'By Date
                opt(0).enabled = True
                opt(1).enabled = True
                grd.enabled = True
                grd.ForeColor = &H80000008
                lstDate.enabled = True
                dtpicker.enabled = False
                grdDet.ColWidth(1) = 1100
                grdDet.ColWidth(2) = 600
                
                If Len(lstDate.Text) > 0 Then
                    'Call loadDetails
                    Call grd_Click
                End If
                
            Case 1  'By Allotment
                opt(0).enabled = False
                opt(1).enabled = False
                grd.enabled = False
                grd.ForeColor = &H80000011
                lstDate.enabled = False
                dtpicker.enabled = True
                grdDet.ColWidth(1) = 0
                grdDet.ColWidth(2) = 1700
                
                If grdDet.row > 0 Then  'pgh - Check that there are details loaded.
                    strDate = grdDet.TextMatrix(grdDet.row, 1)
                    If Len(strDate) > 0 Then
                        dtpicker.Value = CDate(strDate)
                        Call loadDetails
                    End If
                End If
                
        End Select
        
    End If
End Sub

Private Sub poolmnu_Click(Index As Integer)
Dim txtSQL$
Dim inventoryId As Integer

    Select Case Index
    Case 0:
        'pgh mod1949 22.03.2006
        If prvModify Or prvDelete Then
            LoadVBForm frmInvPool
            frmInvPool.Tag = Me.Tag
            frmInvPool.Show vbModal
            Unload frmInvPool
            Set frmInvPool = Nothing
        Else
            Call MsgBox("You do not have permission to view this screen.", vbInformation)
        End If
    Case 1:
        'bring up list box with inv pools.
        If grd.TextMatrix(grd.row, 3) = "" Then Exit Sub
        inventoryId = grd.TextMatrix(grd.row, 3)
        load frmAddInvPool
        Call ChooseItem(frmAddInvPool.cmbInvPool, grd.TextMatrix(grd.row, 3))
        frmAddInvPool.Show vbModal
        If gMODIFY = True Then
            inventoryId = frmAddInvPool.cmbInvPool.ItemData(frmAddInvPool.cmbInvPool.ListIndex)
        Else
            Exit Sub
        End If
        gMODIFY = False
        txtSQL$ = "UPDATE inventory SET inventory_id = " & inventoryId & " WHERE allotment_id = '" & grd.TextMatrix(grd.row, 1) & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            grd.TextMatrix(grd.row, 3) = inventoryId
            Call grd_Click
            Call MsgBox("Inventory Pool updated successfully", vbOKOnly, "Success")
        Else
            Call MsgBox("Failed to update Inventory Pool", vbOKOnly, "Error")
        End If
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
        frmInv1.Tag = "S"
        frmInv1.Caption = "Inventory Status Reports"
        frmInv1.lbl(3).Caption = "From:"
        frmInv1.btnAdm(2).Visible = False
        frmInv1.flemnu(2).Visible = False
        frmInv1.flemnu(3).Visible = False
        frmInv1.Show vbModal
    
    Case 1:
        If grdDet.row < 1 Or Len(grdDet.TextMatrix(grdDet.row, 1)) = 0 Then
            Call MsgBox("Please select an allotment and date.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(2)
        param(1) = CStr(grd.TextMatrix(grd.row, 1))
        param(2) = CStr(Format(grdDet.TextMatrix(grdDet.row, 1), "dd MMM yyyy"))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptName = gRPTDIR & "allotment_report.rpt"
        rptTitle = "Allotment Report"
        frmTxt = ""
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt)
    
    Case 2:
        If grdDet.row < 1 Or Len(grdDet.TextMatrix(grdDet.row, 1)) = 0 Then
            Call MsgBox("Please select an allotment and date.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(2)
        param(1) = CStr(grd.TextMatrix(grd.row, 1))
        param(2) = CStr(Format(grdDet.TextMatrix(grdDet.row, 1), "dd MMM yyyy"))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptName = gRPTDIR & "allotment_pax_list.rpt"
        rptTitle = "Allotment Passenger List"
        frmTxt = ""
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt)
        
    Case 3:
        If grdDet.row < 1 Then
            Call MsgBox("Please select an allotment.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(1)
        param(1) = CStr(grd.TextMatrix(grd.row, 1))
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        rptName = gRPTDIR & "allotmentcntpckg.rpt"
        rptTitle = "Allotments in Contracts And Packages"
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
    Case 6: 'Modify Hotel Departures
        frmModCabinDep.Show vbModal
        Call lstDate_Click
    End Select
End Sub
Private Sub txt_Change()
Dim i As Integer
Dim cntr As Integer

    If Not Editing Then
        For i = grdDet.row To grdDet.rowsel
            'pgh mod1914 - If on 'by allotment' check that it's not the TOTAL row.
            If optDet(1).Value <> True Or i <> (grdDet.Rows - 1) Then
                grdDet.TextMatrix(i, grdDet.col) = Txt.Text   'kc
                If grdDet.col = 4 Then  'kc
                    'grdDet.TextMatrix(i, 11) = Val(grdDet.TextMatrix(i, 4)) - Val(grdDet.TextMatrix(i, 6)) 'kc 6- 10
                    grdDet.TextMatrix(i, 13) = Val(grdDet.TextMatrix(i, 4)) - Val(grdDet.TextMatrix(i, 7)) 'kc 6- 10
                End If                  'kc
                'KC 10/8/4 Mod 1513
                'pgh mod1914 - Record allotment id
                If optDet(0).Value = True Then
                    grdDet.TextMatrix(i, 15) = "U:" & grd.TextMatrix(grd.row, 1)   'show row has been updated
                Else
                    grdDet.TextMatrix(i, 15) = "U:" & grdDet.TextMatrix(i, 2)
                End If
            End If
        Next i
        If optDet(1).Value = True Then
        'pgh - Update Total row.
            cntr = 0
            For i = 1 To grdDet.Rows - 2
                If IsNumeric(grdDet.TextMatrix(i, grdDet.col)) Then
                    cntr = cntr + CInt(grdDet.TextMatrix(i, grdDet.col))
                End If
            Next i
            grdDet.TextMatrix(grdDet.Rows - 1, grdDet.col) = cntr
        End If
        cmdMain(1).Tag = "D"
        cmdMain(1).enabled = True
    End If
End Sub
Private Sub txt_GotFocus()
    Txt.SelStart = 0
    Txt.SelLength = Len(Txt)
End Sub
Private Sub txt_KeyDown(KeyCode As Integer, Shift As Integer)
    Editing = False
    If KeyCode = vbKeyLeft Then
         If grdDet.col > grdDet.FixedCols + 1 Then
            Txt.Visible = False
            grdDet.col = grdDet.col - 1
            grdDet.SetFocus
         End If
     ElseIf KeyCode = vbKeyRight Then
         If grdDet.col < grdDet.Cols - 1 Then
            Txt.Visible = False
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
