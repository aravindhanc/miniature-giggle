VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmTour 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tour"
   ClientHeight    =   7845
   ClientLeft      =   120
   ClientTop       =   675
   ClientWidth     =   9150
   ClipControls    =   0   'False
   FillColor       =   &H00000040&
   ForeColor       =   &H80000008&
   Icon            =   "frmTour.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7845
   ScaleWidth      =   9150
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.CheckBox chkPastDates 
      Caption         =   "Include Past Tour Series"
      Height          =   375
      Left            =   1680
      TabIndex        =   20
      Top             =   720
      Width           =   2055
   End
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   7680
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cboTour 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   360
      Width           =   3615
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1455
      Width           =   3615
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   9150
      TabIndex        =   12
      Top             =   7230
      Width           =   9150
      Begin VB.CheckBox Chk 
         Caption         =   "Cancelled Option"
         Height          =   375
         Index           =   4
         Left            =   5880
         TabIndex        =   19
         Tag             =   "'XU'"
         Top             =   120
         Width           =   1575
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Option"
         Height          =   255
         Index           =   3
         Left            =   4920
         TabIndex        =   18
         Tag             =   "'U'"
         Top             =   180
         Width           =   975
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Confirmed"
         Height          =   375
         Index           =   0
         Left            =   2760
         TabIndex        =   7
         Tag             =   "'Q'"
         Top             =   120
         Width           =   1095
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Operation"
         Height          =   375
         Index           =   1
         Left            =   1680
         TabIndex        =   6
         Tag             =   "'O'"
         Top             =   120
         Width           =   1095
      End
      Begin VB.CheckBox Chk 
         Caption         =   "Cancelled"
         Height          =   375
         Index           =   2
         Left            =   3840
         TabIndex        =   8
         Tag             =   "'X'"
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdMain 
         Caption         =   "Close"
         Height          =   375
         Index           =   1
         Left            =   7560
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Reservation Status:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   5
         Top             =   200
         Width           =   1455
      End
   End
   Begin VB.ComboBox cboGroup 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2040
      Width           =   3615
   End
   Begin MSFlexGridLib.MSFlexGrid grdTour 
      Height          =   3855
      Left            =   120
      TabIndex        =   4
      Top             =   3120
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   6800
      _Version        =   393216
      WordWrap        =   -1  'True
      MergeCells      =   1
      AllowUserResizing=   3
   End
   Begin MSComctlLib.TabStrip Tab1 
      Height          =   3495
      Left            =   120
      TabIndex        =   11
      Top             =   2760
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   6165
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImgLst1 
      Left            =   8640
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":030A
            Key             =   "P"
            Object.Tag             =   "P"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":099A
            Key             =   "Y"
            Object.Tag             =   "Y"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":102A
            Key             =   "B"
            Object.Tag             =   "B"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":16BA
            Key             =   "G"
            Object.Tag             =   "G"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":1D4A
            Key             =   "O"
            Object.Tag             =   "O"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":23DA
            Key             =   "M"
            Object.Tag             =   "M"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":2A6A
            Key             =   "DB"
            Object.Tag             =   "DB"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":30FA
            Key             =   "V"
            Object.Tag             =   "V"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTour.frx":378A
            Key             =   "Gr"
            Object.Tag             =   "Gr"
         EndProperty
      EndProperty
   End
   Begin VB.Frame Fra 
      BorderStyle     =   0  'None
      Caption         =   "fra"
      Height          =   3615
      Left            =   240
      TabIndex        =   10
      Top             =   2520
      Width           =   1935
   End
   Begin MSComctlLib.ListView lstPack 
      Height          =   2175
      Left            =   3840
      TabIndex        =   15
      Top             =   240
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   3836
      View            =   2
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImgLst1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Label Label1 
      Caption         =   "Season:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   1185
      Width           =   1455
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tour Packages/Departure Dates:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   3840
      TabIndex        =   3
      Top             =   0
      Width           =   2415
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tour Groups:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   1
      Top             =   1770
      Width           =   1815
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tour Series:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1815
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
         Caption         =   "&Close"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Tour Series ..."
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
         Caption         =   "Manage &Tour Staff ..."
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Notations"
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Messages"
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "Tour &Plan"
         Index           =   8
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Status"
      Index           =   2
      Begin VB.Menu statmnu 
         Caption         =   "&Open for Sale"
         Enabled         =   0   'False
         Index           =   0
         Shortcut        =   ^O
      End
      Begin VB.Menu statmnu 
         Caption         =   "&Close for Sale"
         Enabled         =   0   'False
         Index           =   1
         Shortcut        =   ^C
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "Tour &List Report"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour Activity Reports"
         Index           =   2
         Begin VB.Menu rptActmnu 
            Caption         =   "&Package"
            Index           =   0
            Begin VB.Menu rptActmnuPkg 
               Caption         =   "&Single Group"
               Index           =   0
            End
            Begin VB.Menu rptActmnuPkg 
               Caption         =   "&Group Range"
               Index           =   1
            End
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Hotel"
            Index           =   1
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Transfer (Pick Up)"
            Index           =   2
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "Transfer (&Drop Off)"
            Index           =   3
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Guide"
            Enabled         =   0   'False
            Index           =   4
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Bus"
            Enabled         =   0   'False
            Index           =   5
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Misc"
            Enabled         =   0   'False
            Index           =   6
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Air"
            Index           =   7
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "C&ruise"
            Enabled         =   0   'False
            Index           =   8
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Car"
            Enabled         =   0   'False
            Index           =   9
         End
         Begin VB.Menu rptActmnu 
            Caption         =   "&Rail"
            Enabled         =   0   'False
            Index           =   10
         End
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour &Profit and Loss Report"
         Enabled         =   0   'False
         Index           =   4
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour Vouchers"
         Index           =   6
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour Voucher Logs"
         Index           =   7
      End
      Begin VB.Menu rptmnu 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour Passenger List"
         Index           =   9
      End
      Begin VB.Menu rptmnu 
         Caption         =   "Tour Series Duplication"
         Index           =   10
      End
   End
End
Attribute VB_Name = "frmTour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit

Dim saveFindTxt As String

Const title             As String = "Tour Series"

Private Type manType
    package_id          As Long
    contract_id         As Long
    supplier_id         As Long
    supplier_type       As Integer
End Type

Dim Loading             As Boolean
Dim item_id()           As manType
Dim sel_id()            As manType
Dim sPackDate           As String
Dim sPackRpt            As String
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        loadTours sKeyword, Empty
    End If
End Sub
' end

Private Sub cboGroup_Click()
Dim txtSQL$
Dim i As Integer, j As Integer
Dim s1 As String, s2 As String
Dim s3 As String, s4 As String
    
    s1 = "(convert(datetime, convert(varchar(12),detail_date)) = "
    s2 = " AND fit_trip_supplier_view.package_id = "
    s3 = "({fit_trip_supplier_view.detail_date} = "
    s4 = " AND {fit_trip_supplier_view.package_id} = "
    lstPack.ListItems.clear
    txtSQL$ = "SELECT DISTINCT package_id, tour_date, group_desc, pckg_description FROM tour"
    txtSQL$ = txtSQL$ & " WHERE tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        i = 1
        lstPack.view = lvwReport
        lstPack.ColumnHeaders.clear
        lstPack.ColumnHeaders.Add , , , 250
        lstPack.ColumnHeaders.Add , , , 3500
        lstPack.ColumnHeaders.Add , , , 1200
        Do Until RECSET(0).EOF
            If i > 8 Then
                i = i - 8
            Else
                j = i
            End If
            lstPack.ListItems.Add , , , , i
            lstPack.ListItems(lstPack.ListItems.count).subItems(1) = Format(RECSET(0)("package_id")) & " - " & RECSET(0)("pckg_description")
            lstPack.ListItems(lstPack.ListItems.count).subItems(2) = Format(RECSET(0)("tour_date"), gDateFmt)
             
            If j = 1 Then
                sPackDate = "(" & s1 & "'" & Format(RECSET(0)("tour_date"), gDateFmt) & "'" & s2 & RECSET(0)("package_id") & ")"
                sPackRpt = "(" & s3 & "Date(" & Year(RECSET(0)("tour_date")) & "," & Month(RECSET(0)("tour_date")) & "," & day(RECSET(0)("tour_date")) & ")" & s4 & RECSET(0)("package_id") & ")"
            Else
                sPackDate = sPackDate & " OR " & s1 & "'" & Format(RECSET(0)("tour_date"), gDateFmt) & "'" & s2 & RECSET(0)("package_id") & ")"
                sPackRpt = sPackRpt & " OR " & s3 & "Date(" & Year(RECSET(0)("tour_date")) & "," & Month(RECSET(0)("tour_date")) & "," & day(RECSET(0)("tour_date")) & ")" & s4 & RECSET(0)("package_id") & ")"
            End If
            
            i = i + 1
            RECSET(0).MoveNext
        Loop
        sPackDate = sPackDate & ")"
        sPackRpt = sPackRpt & ")"
        For i = 1 To lstPack.ListItems.count
            lstPack.ListItems(i).checked = True
        Next i
    End If
    
    Call loadTabs
    
End Sub
Private Sub cboTour_Click()
Dim txtSQL$
Dim i As Integer
    
    cboGroup.clear
    lstPack.ListItems.clear
    Tab1.tabs.clear
    lstPack.ListItems.clear
    grdTour.clear
    grdTour.FixedCols = 1
    grdTour.row = 0
    grdTour.clear
    For i = 0 To grdTour.Rows - 1
        grdTour.RowData(i) = 0
    Next i
    grdTour.Cols = 3
    grdTour.Rows = 2
    
    If Len(cboTour.List(cboTour.ListIndex)) > 0 Then
        txtSQL$ = "SELECT DISTINCT group_id, ltrim(convert(varchar(5), group_id)) + ' - ' + group_desc as group_desc FROM tour WHERE tour_id = " & cboTour.ItemData(cboTour.ListIndex) & " AND group_id > 0 order by group_id"
        Call LoadBox(cboGroup, txtSQL, 0)
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
        Call LoadBox(cmbSeason, txtSQL$, 0)
        txtSQL$ = "SELECT DISTINCT season FROM tour WHERE group_id <> 0 AND tour_id =  " & cboTour.ItemData(cboTour.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbSeason, RECSET(0)("season"))
        End If
    End If
    rptmnu(2).enabled = True
    
End Sub



Private Sub cmdMain_Click(Index As Integer)

    If cboTour.Text = "" And Index <> 1 Then Exit Sub
    If Index = 0 Then   'print
        PopupMenu mnu(2), vbPopupMenuRightAlign
    ElseIf Index = 1 Then 'close
        Call flemnu_Click(3)
    End If
End Sub
Private Sub flemnu_Click(Index As Integer)
Dim rcom$
Dim txtSQL$, msgtype$, txtAddress$
Dim txtName$, txtvar$, txtSupp$
Dim txtDesc As String, msg As String
Dim i As Integer, j As Integer
Dim prevSup As Long, prevShare As Long
Dim prevRoom As Long
Dim prevTrip As Long
Dim txtGuest$
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox

    Select Case Index
    Case 0: 'open
        With cib
            .BoxCaption = "Open Tour"
            .BoxPromptText = "Enter Tour Number:"
            .BoxDataType = ibxLongInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
        End With
        If m = vbCancel Then Exit Sub
        If rcom$ <> "" Then
            Call loadTours(Trim$(rcom$), 1)
        End If
        
    Case 1: 'find
        With cib
            .BoxCaption = "Find Tour"
            .BoxPromptText = "Enter Find Text:"
            .BoxDataType = ibxText
            .ShowDataTypeDescription = False
            .InputBoxValue "", rcom$, m
        End With
        If m = vbCancel Then Exit Sub
        If Len(rcom$) > 0 Then
            Call loadTours(Trim$(rcom$), 2)
        End If
    
    Case 3:   'close
        Unload Me
    
    End Select
    
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    Loading = False
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    Me.mnu(2).enabled = prvModify
    Me.mnu(1).enabled = prvModify
End Sub
Private Sub Form_Load()
Dim txtSQL$
Dim sAccess1$
Dim i As Integer

    Loading = True
    Me.tagData = 0
    Call InitForm(Me)
    Call PlaceForm(Me)
    ReDim item_id(0)
    ReDim sel_id(0)
    
    grdTour.Cols = 8
    grdTour.ColWidth(0) = 200
    grdTour.ColWidth(1) = 1000
    grdTour.ColWidth(2) = 2000
    grdTour.ColWidth(3) = 600
    grdTour.ColWidth(4) = 600
    grdTour.ColWidth(5) = 600
    grdTour.ColWidth(6) = 600
    grdTour.ColWidth(6) = 500
    
    optmnu(4).enabled = False
    chk(0).Value = vbChecked
    chk(1).Value = vbChecked
    chk(3).Value = vbChecked
    rptmnu(2).enabled = False
    
End Sub
Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub
Private Sub grdTour_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub
Private Sub grdTour_RowColChange()
    grdTour.ToolTipText = grdTour.TextMatrix(grdTour.row, grdTour.col)
End Sub
Private Sub lstPack_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim rval%
Dim stDate As String, EndDate As String
Dim txtSQL$, lstStr$, msgtype$, txtvar$
Dim txtSupplier$, txtName$, txtAddress$
Dim prevSup As Long
Dim msg As String
Dim clp$

    Select Case Index
    Case 0:   'add tour series
        LoadVBForm frmTourDep
        frmTourDep.Tag = Me.Tag
        frmTourDep.Show vbModal
        If gCHANGE = False Then Exit Sub
        Call loadTours(frmTourDep.txtItem.Text, 0)
        If gCHANGE = True Then
            grdTour.Cols = 3
            grdTour.Rows = 2

        End If

        gCHANGE = False
        Unload frmTourDep
        txtSQL$ = "SELECT DISTINCT tour_id, tour_id as tr_id, description, creation_date, creator_id FROM tour WHERE tour_id = " & Me.tagData
     
     Case 1:   'Delete tour series
        If cboTour.ListIndex < 0 Then Exit Sub
        
        'Do not allow deletion if bookings exist for this tour series
        txtSQL$ = "SELECT TOP 1 trip_id FROM fit_trip_detail_supplier WHERE package_id IN (select distinct package_id from tour where tour_id = " & CInt(mId(Trim$(cboTour.Text), 1, InStr(1, cboTour.Text, "-") - 1)) & " and package_id > 0) and detail_date in (select distinct tour_date from tour where tour_id = " & CInt(mId(Trim$(cboTour.Text), 1, InStr(1, cboTour.Text, "-") - 1)) & " and package_id > 0) and supplier_type = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("Packages within this tour series have been booked. This tour series cannot be deleted.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If MsgBox("Are you sure you want to DELETE this Tour [No " & Format(cboTour.Text) & "] ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        txtSQL$ = "DELETE FROM tour WHERE tour_id = " & mId(Trim$(cboTour.Text), 1, InStr(1, cboTour.Text, "-") - 1)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        cboTour.clear
        cboGroup.clear
        cmbSeason.clear
        lstPack.ListItems.clear
     
    Case 2:   'Modify tour series
        If cboTour.ListIndex < 0 Then Exit Sub
        gMODIFY = True
        LoadVBForm frmTourDep
        frmTourDep.Tag = Me.Tag
        Me.tagData = mId(cboTour.List(cboTour.ListIndex), 1, InStr(1, cboTour.List(cboTour.ListIndex), "-") - 1)
        frmTourDep.txtId.Text = Me.tagData
        frmTourDep.txtItem.Text = mId(cboTour.List(cboTour.ListIndex), InStr(1, cboTour.List(cboTour.ListIndex), "-") + 2, Len(cboTour.List(cboTour.ListIndex)))
        frmTourDep.tagData = Trim$(Me.tagData)
        frmTourDep.Show vbModal
        Unload frmTourDep
        If gMODIFY Then
            If cboTour.Tag = "C" Then 'if changes in description on frmTourDep has been made
                txtSQL$ = "SELECT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE tour_id = " & Me.tagData & " AND package_id = 0"
                Call LoadBox(cboTour, txtSQL$, 0)
            End If
            cboTour_Click
        End If
        gMODIFY = False
        
    Case 4:    'tour staff
'        LoadVBForm frmTourStaff
'        frmTourStaff.Tag = grdTour.RowData(grdTour.Row)
'        frmTourStaff.lbl(0).Tag = item_id(1).package_id
'        frmTourStaff.Show vbModal

    Case 6:    'notations
        If Len(Trim$(cboTour.Text)) > 0 Then
            LoadVBForm frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = cboTour.ItemData(cboTour.ListIndex)
            frmNotation.lbl(1).Tag = "T"
            frmNotation.Caption = frmNotation.Caption & " for [Tour #" & frmNotation.tagData & "]"     'Title captions
            frmNotation.Show vbModal
          Else
            LoadVBForm frmNotation
            frmNotation.Tag = Me.Tag
            frmNotation.tagData = 0
            frmNotation.Show vbModal
        End If

    Case 7:    'message
        LoadVBForm frmMessage
        frmMessage.lbl(0).Tag = "T"
        If Len(Trim$(cboTour.Text)) > 0 Then
            frmMessage.tagData = cboTour.ItemData(cboTour.ListIndex)
        Else
            frmMessage.tagData = 0
        End If
        frmMessage.Show vbModal
        
    Case 8:
        LoadVBForm frmTourPlan
        frmTourPlan.Tag = Me.Tag
        frmTourPlan.Show vbModal
        
    End Select

End Sub



Private Sub Fill_Packages()
Dim txtSQL$
Dim s As String, s1 As String
Dim sDesc As String, sstat As String, sMnth As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim r As Integer, x As Integer, itrip As Long
Dim q As Integer, qTot As Integer
Dim qTotQv As Integer, qTotOp As Integer
Dim start_col As Integer, last_col As Integer
Dim iCode As Integer

grdTour.Redraw = False
    grdTour.clear
    grdTour.FixedCols = 1
    grdTour.row = 0
    grdTour.clear
    For i = 0 To grdTour.Rows - 1
        grdTour.RowData(i) = 0
    Next i
    grdTour.Cols = 3
    grdTour.Rows = 2


    'this function fills the grdTour for packages
    grdTour.Redraw = False
    grdTour.MergeCells = flexMergeNever
    grdTour.Cols = 3
    grdTour.FixedCols = 2
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
        j = 1
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0

    grdTour.Refresh

'    txtSQL$ = "SELECT fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date,"
'    txtSQL$ = txtSQL$ & " trip_header.group_name, fit_trip_supplier_view.package_id, fit_trip_supplier_view.quantity,"
'    txtSQL$ = txtSQL$ & " lookup.description, fit_trip_supplier_view.code1, trip_header.status1,"
'    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
'    txtSQL$ = txtSQL$ & " FROM fit_trip_supplier_view"
'    txtSQL$ = txtSQL$ & " INNER JOIN trip_header ON (trip_header.trip_id = fit_trip_supplier_view.trip_id)"
'    txtSQL$ = txtSQL$ & " INNER JOIN lookup ON (fit_trip_supplier_view.code1=lookup.id)"
'    txtSQL$ = txtSQL$ & " WHERE"
'    txtSQL$ = txtSQL$ & " trip_header.status1 IN " & sstat & ""
'    txtSQL$ = txtSQL$ & " AND lookup.type = 'FIT PRICE CATEGORY' AND"
'    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.supplier_type = 0 AND"
'    txtSQL$ = txtSQL$ & sPackDate
'    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.detail_date, fit_trip_supplier_view.trip_id,"
'    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.code1"

    txtSQL$ = "SELECT a.detail_date, DATEADD(day, no_days - 1, detail_date) AS end_date, trip_header.group_name, a.package_id, count(a.room_id) as quantity, lookup.description, a.code1, trip_header.status1, a.no_days , trip_header.trip_id " & _
                "From tour " & _
                "INNER JOIN  fit_trip_detail_supplier a  on a.package_id = tour.package_id " & _
                "    and tour.tour_date = a.detail_Date " & _
                "      AND a.supplier_type = 0 " & _
                "INNER JOIN trip_header ON (trip_header.trip_id = a.trip_id) " & _
                "            and trip_header.status1 IN ('Q','O','U') " & _
                "INNER JOIN lookup ON (a.code1=lookup.id) " & _
                "            AND lookup.type = 'FIT PRICE CATEGORY' " & _
                "Where tour_id = " & cboTour.ItemData(cboTour.ListIndex) & _
                "      and tour.group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & _
                "      and tour.package_id <> 0 " & _
                "group by a.package_id, trip_header.trip_id, tour.pckg_description, a.detail_Date, trip_header.group_name, lookup.description,  a.code1,  trip_header.status1, a.no_days , trip_header.trip_id  " & _
                "order by a.detail_date, trip_header.trip_id, a.code1"
       
    
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        '//////get min_date and max_date and gridcols
        min_date = RECSET(0)("detail_date")
        max_date = RECSET(0)("end_date")
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = RECSET(0)("detail_date")
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = RECSET(0)("end_date")
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        '///////////////////////////////////////
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 4000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 600
        
        For j = 2 To grdTour.Cols - 1
            'abbriviate month name
            sMnth = Left$(MonthName(Month(cur_date), True), 3)
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date)) & " " & sMnth
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 0
        'fill grdtour
        itrip = RECSET(0)("trip_id")
        s = ""
        iCode = RECSET(0)("code1")
        Do Until RECSET(0).EOF
            If itrip <> RECSET(0)("trip_id") Then
                s = s & q & " " & sDesc & ","
                qTot = qTot + q
 
                RECSET(0).MovePrevious
                x = x + 1   'Get new Row
                grdTour.Rows = x + 1
                'Put code to write onto grid
                s = mId(s, 1, Len(s) - 1)
                s1 = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " (" & s & ") - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s1
                'set quantity variables and any concatenated string variables = nothing
                q = 0
                s = ""
                s1 = ""
                iCode = 0
                cur_date = min_date
                    For j = 2 To grdTour.Cols - 1
                        If Format(RECSET(0)("detail_date"), "m/d/yy") = Format(cur_date, "m/d/yy") Then
                            start_col = j
                                last_col = j + RECSET(0)("no_days")
                            cur_date = cur_date + 1
                        Else
                            cur_date = cur_date + 1
                        End If
                    Next j
                grdTour.col = start_col
                grdTour.row = x
                For r = start_col To last_col - 1
                    grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = qTot
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                start_col = 0
                last_col = 0
                qTot = 0
                qTotQv = 0
                qTotOp = 0
                iCode = RECSET(0)("code1")
                RECSET(0).MoveNext 'IV
            Else
                If iCode <> RECSET(0)("code1") Then
                    s = s & q & " " & sDesc & ","
                    qTot = qTot + q
                    q = 0
                End If
            End If
            'q = q +  'iv
            
            
            'concatenate string
            q = q + RECSET(0)("quantity")
            itrip = RECSET(0)("trip_id")
            sDesc = RECSET(0)("description")
            iCode = RECSET(0)("code1")
            RECSET(0).MoveNext
        Loop
        'You'll still have the last record to write to the grid
        s = s & q & " " & sDesc & ","
        qTot = qTot + q
                RECSET(0).MovePrevious
                x = x + 1   'Get new Row
                grdTour.Rows = x + 1
                'Put code to write onto grid
                s = mId(s, 1, Len(s) - 1)
                s1 = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " (" & s & ") - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s1
                'set quantity variables and any concatenated string variables = nothing
                q = 0
                s = ""
                s1 = ""
                iCode = 0
                cur_date = min_date
                    For j = 2 To grdTour.Cols - 1
                        If Format(RECSET(0)("detail_date"), "m/d/yy") = Format(cur_date, "m/d/yy") Then
                            start_col = j
                            last_col = j + RECSET(0)("no_days")
                            cur_date = cur_date + 1
                        Else
                            cur_date = cur_date + 1
                        End If
                    Next j
                grdTour.col = start_col
                grdTour.row = x
                For r = start_col To last_col - 1
                    grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = qTot
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                start_col = 0
                last_col = 0
                iCode = RECSET(0)("code1")
                qTot = 0
                RECSET(0).MoveNext
            'get total row
            j = 0
            q = 0
            x = grdTour.Rows
            r = 0
            grdTour.Rows = x + 1
            grdTour.CellFontBold = True
            grdTour.TextMatrix(x, 1) = "TOTAL PAX:"
            For i = 2 To grdTour.Cols - 1
                grdTour.col = i
                For j = 1 To grdTour.Rows - 1
                    grdTour.row = j
                    If Not grdTour.TextMatrix(j, i) = "" Then
                        r = r + CInt(grdTour.TextMatrix(j, i))
                    End If
                Next j
                grdTour.TextMatrix(x, i) = r
                r = 0
            Next i
Else
    grdTour.clear
    For i = 0 To grdTour.Rows - 1
        grdTour.RowData(i) = 0
    Next i
    grdTour.Cols = 2
    grdTour.Rows = 2
End If

grdTour.Redraw = True
fra.Refresh
End Sub
Private Function Day_Name(sDay As Integer) As String
Dim sName As String
    If sDay = 1 Then
        sName = "Sun"
    ElseIf sDay = 2 Then
        sName = "Mon"
    ElseIf sDay = 3 Then
        sName = "Tue"
    ElseIf sDay = 4 Then
        sName = "Wed"
    ElseIf sDay = 5 Then
        sName = "Thu"
    ElseIf sDay = 6 Then
        sName = "Fri"
    ElseIf sDay = 7 Then
        sName = "Sat"
    End If
    Day_Name = sName
End Function
Private Sub Fill_Air()
Dim txtSQL$
Dim s As String, s1 As String, sstat As String, sDesc As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer, x As Integer, q As Integer, qTot As Integer, ipax_type As Integer

grdTour.Redraw = False
    grdTour.MergeCells = flexMergeNever

    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
        j = 1
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
   
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    j = 0
    i = 0
    
    grdTour.Refresh
    txtSQL$ = "SELECT DISTINCT trip_air_view1.*"
    txtSQL$ = txtSQL$ & " FROM trip_air_view1"
    txtSQL$ = txtSQL$ & " INNER JOIN trip_header ON trip_header.trip_id = trip_air_view1.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND trip_air_view1.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour"
    txtSQL$ = txtSQL$ & " WHERE fit_trip_detail_supplier.detail_date = tour.tour_date"
    txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.package_id = tour.package_id"
    txtSQL$ = txtSQL$ & " AND tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_detail_supplier.supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY departure_date, trip_air_view1.supplier_id,"
    txtSQL$ = txtSQL$ & " flight_no, trip_air_view1.trip_id"
   
    Debug.Print txtSQL$
    
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            '///////////////////////////////////////get min_date and max_date and gridcols
            min_date = Format(RECSET(0)("departure_date"), gDateFmt)
            max_date = Format(RECSET(0)("departure_date"), gDateFmt)
            RECSET(0).MoveNext
            Do While RECSET(0).EOF = False
                If RECSET(0)("departure_date") < min_date Then
                    min_date = Format(RECSET(0)("departure_date"), gDateFmt)
                End If
                If RECSET(0)("departure_date") > max_date Then
                    max_date = Format(RECSET(0)("departure_date"), gDateFmt)
                End If
                RECSET(0).MoveNext
            Loop
            grdTour.Cols = DateDiff("d", min_date, max_date + 4)
            '///////////////////////////////////////
            'RECSET(0).MoveLast
            'grdTour.Cols = DateDiff("d", cboTime(0).Text, RECSET(0)("departure_date") + 1) + 2
            RECSET(0).MoveFirst
            'fill grid header
            grdTour.ColWidth(0) = 200
            grdTour.ColWidth(1) = 2000
            grdTour.ColAlignment(1) = flexAlignLeftCenter
            cur_date = CDate(min_date)
            grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(cur_date))
            grdTour.RowHeight(0) = 500
            For j = 2 To grdTour.Cols - 1
                grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
                grdTour.ColWidth(j) = 450
                grdTour.ColAlignment(j) = flexAlignCenterCenter
                cur_date = cur_date + 1
            Next j
            x = 1
            grdTour.Rows = x + 1
            grdTour.row = 1
            x = 1
            Do While Not RECSET(0).EOF
            cur_date = min_date
                'add tour_id which are already written to the string
                If air_check_trip(RECSET(0)("trip_id")) = 0 Then
                    grdTour.TextMatrix(x, Air_Depart_Date(CDate(cur_date), RECSET(0)("departure_date"))) = RECSET(0)("airline_code") & " Flt:" & RECSET(0)("flight_no") & "  Dep:" & Format(RECSET(0)("departure_date"), gDateFmt) & " " & RECSET(0)("departure_time") & " " & RECSET(0)("dep_air") & "   Arr:" & Format(RECSET(0)("arrival_date"), gDateFmt) & " " & RECSET(0)("arrival_time") & " " & Trim$(RECSET(0)("arr_name")) & " (PNR:" & RECSET(0)("pnr") & ")"
                    grdTour.RowData(x) = RECSET(0)("trip_id")
                    'pull data for a first column
                    txtSQL$ = "SELECT trip_header.group_name, lookup.Description,"
                    txtSQL$ = txtSQL$ & " trip_header.status1, trip_header.trip_id,"
                    txtSQL$ = txtSQL$ & " pax_list.*"
                    txtSQL$ = txtSQL$ & " FROM (trip_header INNER JOIN pax_list ON trip_header.trip_id = pax_list.trip_id)"
                    txtSQL$ = txtSQL$ & " INNER JOIN lookup ON pax_list.pax_type =lookup.id"
                    txtSQL$ = txtSQL$ & " WHERE trip_header.trip_id = " & RECSET(0)("trip_id") & " and lookup.type = 'FIT PRICE CATEGORY' AND"
                    txtSQL$ = txtSQL$ & " (pax_list.pnr = '" & RECSET(0)("pnr") & "' OR pax_list.pnr2 = '" & RECSET(0)("pnr") & "')"
                    txtSQL$ = txtSQL$ & " Order by pax_type"
                        If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
                            s = ""
                            s1 = ""
                            q = 0
                            sDesc = RECSET(1)("description")
                            ipax_type = RECSET(1)("pax_type")
                            s = RECSET(1)("trip_id") & " - " & RECSET(1)("group_name")
                            'RECSET(1).MoveNext
                            Do Until RECSET(1).EOF
                                If ipax_type = RECSET(1)("pax_type") Then
                                    q = q + 1
                                Else
                                    s1 = s1 & q & " " & sDesc & ","
                                    q = 1
                                    sDesc = RECSET(1)("description")
                                End If
                                ipax_type = RECSET(1)("pax_type")
                                RECSET(1).MoveNext
                            Loop
                            q = q + 1
                            s1 = s1 & q & sDesc & ","
                            s1 = mId(s1, 1, Len(s1) - 1)
                            s = s & " (" & s1 & ")"
                            grdTour.TextMatrix(x, 1) = s
                         End If

                    RECSET(0).MoveNext
                    x = x + 1
                    grdTour.Rows = x + 1
                    grdTour.row = x
                Else
                    grdTour.row = air_check_trip(RECSET(0)("trip_id"))
                    grdTour.TextMatrix(grdTour.row, Air_Depart_Date(CDate(cur_date), RECSET(0)("departure_date"))) = RECSET(0)("airline_code") & " Flt:" & RECSET(0)("flight_no") & " " & "Dep:" & Format(RECSET(0)("departure_date"), gDateFmt) & " " & RECSET(0)("departure_time") & " " & RECSET(0)("dep_air") & "   Arr:" & Format(RECSET(0)("arrival_date"), gDateFmt) & " " & RECSET(0)("arrival_time") & " " & RECSET(0)("arr_name") & " (PNR:" & RECSET(0)("pnr") & ")"
                    RECSET(0).MoveNext
                End If
            Loop
        Else
            grdTour.clear
            For i = 0 To grdTour.Rows - 1
                grdTour.RowData(i) = 0
            Next i
            grdTour.Cols = 2
            grdTour.Rows = 2
        End If
        
grdTour.Redraw = True
fra.Refresh
End Sub
Private Function Get_Stat(s As String) As String
    If s = "Q" Then
        s = "Quote"
    ElseIf s = "O" Then
        s = "Operation"
    ElseIf s = "X" Then
        s = "Cancelled"
    Else
        s = ""
    End If
    Get_Stat = s
End Function
Private Function pack_color(iIndex As Integer) As Long
Dim lRGB As Long
'iIhdex - item's index in lstPack
'returns long value wich represents color
Select Case iIndex
    Case 1, 9:
        lRGB = RGB(255, 128, 128)
    Case 2, 10:
        lRGB = RGB(255, 255, 128)
    Case 3, 11:
        lRGB = RGB(128, 255, 255)
    Case 4, 12:
        lRGB = RGB(128, 255, 128)
    Case 5, 13:
        lRGB = RGB(255, 128, 64)
    Case 6, 14:
        lRGB = RGB(255, 128, 255)
    Case 7, 15:
        lRGB = RGB(0, 128, 255)
    Case 8, 16:
        lRGB = RGB(128, 128, 192)
End Select
pack_color = lRGB
End Function
Private Function pack_index(iPack As Long) As Integer
Dim i As Integer, j As Integer
' ipack - package_id
' returns index for particular package_id in lstPack
For i = 1 To lstPack.ListItems.count
    If Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) = iPack Then
        j = lstPack.ListItems(i).Index
    End If
Next i
pack_index = j
End Function
Private Function air_check_trip(itrip As Long) As Integer
Dim i As Integer, x As Integer
' this function checks whether particular trip_id exists in grdTour.RowDate
air_check_trip = 0
For i = 1 To grdTour.Rows - 1
    If grdTour.RowData(i) = itrip Then
       air_check_trip = i
       Exit Function
    End If
Next i
End Function
Private Function Air_Depart_Date(dStartDate As Date, dDepartDate As Date) As Integer
Dim i As Integer
    'returns grdtour.col for particular departure date
    i = DateDiff("d", dStartDate, dDepartDate)
    Air_Depart_Date = i + 2
End Function
Private Sub Fill_Hotel()
Dim txtSQL$
Dim s As String, sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer, iGuest_conf As Integer, iGuest_conf1 As Integer, itrip As Long, x As Integer, start_col As Integer, last_col As Integer, r As Integer

grdTour.Redraw = False
   
    'build package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
        j = 1
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
   
   'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
 
    grdTour.Refresh

    
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,fit_trip_supplier_view.guest_config_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " lookup.description, fit_trip_supplier_view.code1,trip_header.status1,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.quantity, fit_trip_supplier_view.no_days, trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM ((trip_header INNER JOIN fit_trip_supplier_view ON"
    txtSQL$ = txtSQL$ & " trip_header.trip_id = fit_trip_supplier_view.trip_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN lookup ON fit_trip_supplier_view.code1=lookup.id)"
    txtSQL$ = txtSQL$ & " INNER JOIN supplier ON fit_trip_supplier_view.supplier_id = supplier.supplier_id"
    txtSQL$ = txtSQL$ & " WHERE  trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND lookup.type = 'HOTEL CATEGORY'"
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 1 "
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,fit_trip_supplier_view.guest_config_id,fit_trip_supplier_view.detail_date"
   
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = RECSET(0)("detail_date")
        max_date = RECSET(0)("end_date")
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = RECSET(0)("detail_date")
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = RECSET(0)("end_date")
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        '///////////////////////////////////////
        'grdTour.Cols = DateDiff("d", cboTime(0).Text, cboTime(1).Text) + 2
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = CDate(min_date)
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        If Not RECSET(0).EOF Then
            itrip = RECSET(0)("trip_id")
            iGuest_conf = RECSET(0)("guest_config_id")
        End If
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            If itrip = RECSET(0)("trip_id") Then
                If (iGuest_conf <> RECSET(0)("guest_config_id") And iGuest_conf <> 0) Or iGuest_conf1 = -1 Then
                        RECSET(0).MovePrevious
                        s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                        grdTour.TextMatrix(x, 1) = s
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                        End If
                Else
                   'find a date range for each record
                    If itrip <> RECSET(0)("trip_id") Then
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                    End If
                    
                    start_col = Air_Depart_Date(min_date, Format(RECSET(0)("detail_date"), gDateFmt))
                    
                    grdTour.col = start_col
                    last_col = start_col + RECSET(0)("no_days")
                    'If optDate(0).Value = True Then
                        If last_col > grdTour.Cols Then
                            last_col = grdTour.Cols
                        End If
                    'End If
                    grdTour.row = x
                    grdTour.MergeCells = flexMergeRestrictRows
                    grdTour.MergeRow(x) = True
                    For r = start_col To last_col - 1
                        grdTour.CellAlignment = flexAlignLeftTop
                        grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                          grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & RECSET(0)("comments")
                        If start_col < grdTour.Cols - 1 Then
                            start_col = start_col + 1
                            grdTour.col = r + 1
                        End If
                    Next r
                    start_col = 0
                    last_col = 0
                    iGuest_conf = RECSET(0)("guest_config_id")
                    If Not RECSET(0).EOF Then
                        itrip = RECSET(0)("trip_id")
                        iGuest_conf1 = iGuest_conf
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                            If iGuest_conf1 <> iGuest_conf Then
                                iGuest_conf = -1
                            End If
                        End If
                       
                    End If
                End If
            Else
                RECSET(0).MovePrevious
                s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                RECSET(0).MoveNext
                If Not RECSET(0).EOF Then
                    itrip = RECSET(0)("trip_id")
                    iGuest_conf = 0
                End If
            End If
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            If iGuest_conf = RECSET(0)("guest_config_id") Then
                    s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                    grdTour.TextMatrix(x, 1) = s
            End If
        Else
            x = x + 1
            grdTour.Cols = x + 1
            grdTour.col = x
            
        End If
        Call tot_room
    Else    'Attempt = 0
       grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If
    
grdTour.Redraw = True
fra.Refresh
End Sub

Private Sub tot_room()
Dim i As Integer, j As Integer, x As Integer, col_sum As Integer
Dim sNum As String

x = grdTour.Rows
grdTour.Rows = x + 1
grdTour.row = x
grdTour.CellFontBold = True
grdTour.CellAlignment = flexAlignRightTop
grdTour.TextMatrix(x, 1) = "TOTAL ROOMS:"
grdTour.CellFontBold = True
For i = 2 To grdTour.Cols - 1 'loop through cols
    col_sum = 0
    grdTour.col = i
    For j = 1 To grdTour.Rows - 2
        grdTour.row = j
        If grdTour.TextMatrix(j, i) <> "" Then
            sNum = Left$(grdTour.TextMatrix(j, i), InStr(grdTour.TextMatrix(j, i), "/") - 1)
            col_sum = col_sum + CInt(sNum)
        End If
    Next j
    grdTour.TextMatrix(x, i) = col_sum
Next i
End Sub


Private Sub Fill_Guide()
Dim txtSQL$
Dim s As String, sNum As String, sDesc As String, sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, q As Integer, x As Integer
Dim start_col As Integer, last_col As Integer
Dim r As Integer, col_sum As Integer

grdTour.Redraw = False
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
   
    grdTour.Refresh
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,fit_trip_supplier_view.room_type_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " trip_header.status1,fit_trip_supplier_view.quantity,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
    txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 3"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.detail_date"
    Debug.Print txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = Format(RECSET(0)("detail_date"), gDateFmt)
        max_date = Format(RECSET(0)("end_date"), gDateFmt)
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = Format(RECSET(0)("detail_date"), gDateFmt)
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = Format(RECSET(0)("end_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        itrip = RECSET(0)("trip_id")
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            If itrip <> RECSET(0)("trip_id") Then
                RECSET(0).MovePrevious
                s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s
                RECSET(0).MoveNext
                itrip = RECSET(0)("trip_id")
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                q = 0
            Else
                'find a date range for each record
                start_col = Air_Depart_Date((min_date), Format(RECSET(0)("detail_date"), gDateFmt))
                grdTour.col = start_col
                last_col = start_col + RECSET(0)("no_days")
                If last_col > grdTour.Cols Then
                    last_col = grdTour.Cols
                End If
                grdTour.row = x
                'q = q + RECSET(0)("quantity")
                q = RECSET(0)("quantity")
                 For r = start_col To last_col - 1
                    'grdTour.CellAlignment = flexAlignLeftTop
                    grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = q & "/" & RECSET(0)("comments")
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                    start_col = 0
                    last_col = 0
                RECSET(0).MoveNext
            End If
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
        Else
            x = x + 1
 
        End If
        'get totals
        x = grdTour.Rows + 1
        grdTour.Rows = x
        x = x - 1
        grdTour.row = x
        
        grdTour.CellAlignment = flexAlignRightTop
        grdTour.TextMatrix(grdTour.row, 1) = "TOTAL GUIDE:"
        For i = 2 To grdTour.Cols - 1 'loop through cols
            col_sum = 0
            grdTour.col = i
            For j = 1 To grdTour.Rows - 2
                grdTour.row = j
                If grdTour.TextMatrix(j, i) <> "" Then
                   col_sum = col_sum + CInt(mId(grdTour.TextMatrix(j, i), 1, InStr(1, grdTour.TextMatrix(j, i), "/") - 1))
                End If
            Next j
            grdTour.TextMatrix(x, i) = col_sum
        Next i
    Else
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If
grdTour.Redraw = True
fra.Refresh

End Sub
Private Sub Fill_Bus()
Dim txtSQL$
Dim s As String, sNum As String, sDesc As String
Dim sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, q As Integer, x As Integer
Dim start_col As Integer, last_col As Integer
Dim r As Integer, col_sum As Integer
    
grdTour.Redraw = False
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        If lstPack.ListItems(i).checked = True Then
            s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
            j = 1
        End If
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    If j = 0 Then
        MsgBox "Please check at least one Tour Package", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
   
    grdTour.Refresh

 
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,fit_trip_supplier_view.room_type_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " trip_header.status1,fit_trip_supplier_view.quantity,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
    txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 4"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.detail_date"
    Debug.Print txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
         '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = Format(RECSET(0)("detail_date"), gDateFmt)
        max_date = Format(RECSET(0)("end_date"), gDateFmt)
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = Format(RECSET(0)("detail_date"), gDateFmt)
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = Format(RECSET(0)("end_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        itrip = RECSET(0)("trip_id")
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            If itrip <> RECSET(0)("trip_id") Then
                RECSET(0).MovePrevious
                s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s
                RECSET(0).MoveNext
                itrip = RECSET(0)("trip_id")
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                q = 0
            Else
                'find a date range for each record
                start_col = Air_Depart_Date(min_date, Format(RECSET(0)("detail_date"), gDateFmt))
                grdTour.col = start_col
                last_col = start_col + RECSET(0)("no_days")
                If last_col > grdTour.Cols Then
                    last_col = grdTour.Cols
                End If
                grdTour.row = x
                q = q + RECSET(0)("quantity")
                 For r = start_col To last_col - 1
                     grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = q '& "/" & RECSET(0)("comments")
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                    start_col = 0
                    last_col = 0
                    q = 0 'iv
                RECSET(0).MoveNext
            End If
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
        Else
            x = x + 1

        End If
          x = grdTour.Rows + 1
            grdTour.Rows = x
            x = x - 1
            grdTour.row = x
            
            'grdTour.CellAlignment = flexAlignRightTop
            grdTour.TextMatrix(grdTour.row, 1) = "TOTAL BUS:"
            For i = 2 To grdTour.Cols - 1 'loop through cols
                col_sum = 0
                grdTour.col = i
                For j = 1 To grdTour.Rows - 2
                    grdTour.row = j
                    If grdTour.TextMatrix(j, i) <> "" Then
                       col_sum = col_sum + CInt(grdTour.TextMatrix(j, i))
                    End If
                Next j
                grdTour.TextMatrix(x, i) = col_sum
            Next i
            
    Else
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If
grdTour.Redraw = True
fra.Refresh
End Sub

Private Sub Fill_Misc()
Dim txtSQL$
Dim s As String, s1 As String, sDesc As String
Dim sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, q As Integer, x As Integer
Dim start_col As Integer, last_col As Integer
Dim r As Integer
    
grdTour.Redraw = False
    'build package string
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
    
    grdTour.Refresh
    
     
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " trip_header.status1,fit_trip_supplier_view.quantity,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
    txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 5"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.detail_date"
    Debug.Print txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
         '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = RECSET(0)("detail_date")
        max_date = RECSET(0)("end_date")
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = Format(RECSET(0)("detail_date"), gDateFmt)
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = Format(RECSET(0)("end_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        '///////////////////////////////////////
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        itrip = RECSET(0)("trip_id")
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
                'find a date range for each record
                start_col = Air_Depart_Date(CDate(min_date), Format(RECSET(0)("detail_date"), gDateFmt))
                grdTour.col = start_col
                last_col = start_col + RECSET(0)("no_days")
                If last_col > grdTour.Cols Then
                    last_col = grdTour.Cols
                End If
                grdTour.row = x
                grdTour.MergeCells = flexMergeRestrictRows
                grdTour.MergeRow(x) = True
                For r = start_col To last_col - 1
                    grdTour.CellAlignment = flexAlignLeftTop
                    grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & RECSET(0)("comments")
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                    start_col = 0
                    last_col = 0
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                RECSET(0).MoveNext
  
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
        Else
            x = x + 1
 
        End If
    Else
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 2
        grdTour.Rows = 2
    End If
grdTour.Redraw = True
fra.Refresh

End Sub

Private Sub Fill_Car()
Dim txtSQL$
Dim s As String, s1 As String, sDesc As String, sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, q As Integer, x As Integer
Dim start_col As Integer, last_col As Integer
Dim r As Integer
    
grdTour.Redraw = False
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
        
    grdTour.Refresh
    txtSQL$ = "SELECT min(detail_date) as min_date, max(end_date) as max_date"
    txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
    txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 11"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"

     If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If vb6IsNull(RECSET(0)("max_date")) = False Then
            grdTour.Cols = DateDiff("d", RECSET(0)("min_date"), RECSET(0)("max_date")) + 4
            min_date = Format(RECSET(0)("min_date"), gDateFmt)
            max_date = Format(RECSET(0)("max_date"), gDateFmt)
        Else
            grdTour.Redraw = True
            Exit Sub
        End If
    End If
    
    grdTour.Refresh
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date,trip_header.group_name,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " trip_header.status1,fit_trip_supplier_view.quantity,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
    txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 11"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.detail_date"
    Debug.Print txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        itrip = RECSET(0)("trip_id")
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
                'find a date range for each record
                start_col = Air_Depart_Date(CDate(min_date), Format(RECSET(0)("detail_date"), gDateFmt))
                grdTour.col = start_col
                last_col = start_col + RECSET(0)("no_days")
'                If optDate(0).Value = True Then
'                    If last_col > grdTour.Cols Then
'                        last_col = grdTour.Cols
'                    End If
'                End If
                grdTour.row = x
                grdTour.MergeCells = flexMergeRestrictRows
                grdTour.MergeRow(x) = True
                For r = start_col To last_col - 1
                    grdTour.CellAlignment = flexAlignLeftTop
                    grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                    grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & RECSET(0)("comments")
                    If start_col < grdTour.Cols - 1 Then
                        start_col = start_col + 1
                        grdTour.col = r + 1
                    End If
                Next r
                    start_col = 0
                    last_col = 0
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                RECSET(0).MoveNext
  
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
            grdTour.TextMatrix(x, 1) = s
        Else
            x = x + 1
  
        End If
    Else
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If
grdTour.Redraw = True
fra.Refresh
End Sub

Private Sub Fill_Transfer()
Dim txtSQL$
Dim s As String, s1 As String, sDesc As String, sstat As String, sconfig As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim Snap() As Recordset
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, q As Integer, x As Integer
Dim start_col As Integer, last_col As Integer, r As Integer
    
grdTour.Redraw = False
    'build package string
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
   
    grdTour.Refresh
         
       txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date,trip_header.group_name,guest_config_id,"
       txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
       txtSQL$ = txtSQL$ & " trip_header.status1,fit_trip_supplier_view.quantity,"
       txtSQL$ = txtSQL$ & " fit_trip_supplier_view.no_days , trip_header.trip_id"
       txtSQL$ = txtSQL$ & " FROM trip_header INNER JOIN fit_trip_supplier_view"
       txtSQL$ = txtSQL$ & " ON trip_header.trip_id = fit_trip_supplier_view.trip_id"
       txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
       txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type = 2"
       txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
       txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
       txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
       txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
       'txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
       txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
       txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
       txtSQL$ = txtSQL$ & " AND supplier_type = 0)"
       txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,"
       txtSQL$ = txtSQL$ & " fit_trip_supplier_view.detail_date"
       Debug.Print txtSQL$
       If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            '///////////////////////////////////////get min_date and max_date and gridcols
            min_date = RECSET(0)("detail_date")
            max_date = RECSET(0)("end_date")
            RECSET(0).MoveNext
            Do While RECSET(0).EOF = False
                If RECSET(0)("detail_date") < min_date Then
                    min_date = RECSET(0)("detail_date")
                End If
                If RECSET(0)("end_date") > max_date Then
                    max_date = RECSET(0)("end_date")
                End If
                RECSET(0).MoveNext
            Loop
            grdTour.Cols = DateDiff("d", min_date, max_date + 4)
            '///////////////////////////////////////
           RECSET(0).MoveFirst
           'fill grid header
           grdTour.ColWidth(0) = 0
           grdTour.ColWidth(1) = 3000
           grdTour.ColAlignment(1) = flexAlignLeftCenter
           cur_date = min_date
           grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
           grdTour.RowHeight(0) = 500
           
           For j = 2 To grdTour.Cols - 1
               grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
               grdTour.ColWidth(j) = 450
               grdTour.ColAlignment(j) = flexAlignCenterCenter
               cur_date = cur_date + 1
           Next j
           x = 1
           'fill grdtour
           itrip = RECSET(0)("trip_id")
           s = ""
           x = 1
           Do Until RECSET(0).EOF
               If itrip <> RECSET(0)("trip_id") Then
                   RECSET(0).MovePrevious
                   s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                   grdTour.TextMatrix(x, 1) = s
                   RECSET(0).MoveNext
                   itrip = RECSET(0)("trip_id")
                   x = x + 1
                   grdTour.Rows = x + 1
                   grdTour.row = x
                   q = 0
               Else
                   'find a date range for each record
                    start_col = Air_Depart_Date(min_date, Format(RECSET(0)("detail_date"), gDateFmt))
                    grdTour.col = start_col
                    last_col = start_col + RECSET(0)("no_days")
                    If last_col > grdTour.Cols Then
                       last_col = grdTour.Cols
                    End If
                    grdTour.row = x
                    grdTour.MergeCells = flexMergeRestrictRows
                    grdTour.MergeRow(x) = True
                    For r = start_col To last_col - 1
                        grdTour.CellAlignment = flexAlignLeftTop
                        grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                        If RECSET(0)("guest_config_id") = 1 Then ' to show per person/per item
                            sconfig = "I"
                        ElseIf RECSET(0)("guest_config_id") = 2 Then
                            sconfig = "P"
                        End If
                        grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & Format(RECSET(0)("detail_date"), "hh:mm AM/PM") & "/" & sconfig
                        If start_col < grdTour.Cols - 1 Then
                            start_col = start_col + 1
                            grdTour.col = r + 1
                        End If
                    Next r
                        start_col = 0
                        last_col = 0
                    RECSET(0).MoveNext
               End If
           Loop
           'You'll still have the last record to write to the grid
           RECSET(0).MovePrevious
           If itrip = RECSET(0)("trip_id") Then
               s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
               grdTour.TextMatrix(x, 1) = s
           Else
               x = x + 1
    
           End If
    End If
grdTour.Redraw = True
fra.Refresh

End Sub
Private Sub Fill_Rail()

Dim txtSQL$
Dim s As String, sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer
Dim iGuest_conf As Integer, iGuest_conf1 As Integer
Dim itrip As Long, x As Integer, start_col As Integer
Dim last_col As Integer, r As Integer
    
grdTour.Redraw = False
    'build package string
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
       
    grdTour.Refresh
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,fit_trip_supplier_view.guest_config_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.code1,trip_header.status1,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.quantity, fit_trip_supplier_view.no_days, trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM (trip_header INNER JOIN fit_trip_supplier_view ON"
    txtSQL$ = txtSQL$ & " trip_header.trip_id = fit_trip_supplier_view.trip_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN supplier ON fit_trip_supplier_view.supplier_id = supplier.supplier_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type=12"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,fit_trip_supplier_view.guest_config_id,fit_trip_supplier_view.detail_date"

    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = Format(RECSET(0)("detail_date"), gDateFmt)
        max_date = Format(RECSET(0)("end_date"), gDateFmt)
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = Format(RECSET(0)("detail_date"), gDateFmt)
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = Format(RECSET(0)("end_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        '///////////////////////////////////////
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        If Not RECSET(0).EOF Then
            itrip = RECSET(0)("trip_id")
            iGuest_conf = RECSET(0)("guest_config_id")
        End If
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            If itrip = RECSET(0)("trip_id") Then
                If (iGuest_conf <> RECSET(0)("guest_config_id") And iGuest_conf <> 0) Or iGuest_conf1 = -1 Then
                        RECSET(0).MovePrevious
                        s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                        grdTour.TextMatrix(x, 1) = s
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                        End If
                Else
                   'find a date range for each record
                    If itrip <> RECSET(0)("trip_id") Then
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                    End If
                    start_col = Air_Depart_Date(min_date, Format(RECSET(0)("detail_date"), gDateFmt))
                    grdTour.col = start_col
                    last_col = start_col + RECSET(0)("no_days")
                    grdTour.row = x
                    grdTour.MergeCells = flexMergeRestrictRows
                    grdTour.MergeRow(x) = True
                    For r = start_col To last_col - 1
                        grdTour.CellAlignment = flexAlignLeftTop
                        grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                        grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & RECSET(0)("comments")
                        If start_col < grdTour.Cols - 1 Then
                            start_col = start_col + 1
                            grdTour.col = r + 1
                        End If
                    Next r
                    start_col = 0
                    last_col = 0
                    iGuest_conf = RECSET(0)("guest_config_id")
                    If Not RECSET(0).EOF Then
                        itrip = RECSET(0)("trip_id")
                        iGuest_conf1 = iGuest_conf
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                            If iGuest_conf1 <> iGuest_conf Then
                                iGuest_conf = -1
                            End If
                        End If
                       
                    End If
                End If
            Else
                RECSET(0).MovePrevious
                s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                RECSET(0).MoveNext
                If Not RECSET(0).EOF Then
                    itrip = RECSET(0)("trip_id")
                    iGuest_conf = 0
                End If
            End If
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            If iGuest_conf = RECSET(0)("guest_config_id") Then
                    s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                    grdTour.TextMatrix(x, 1) = s
            End If
        Else
            x = x + 1
            grdTour.Cols = x + 1
            grdTour.col = x
            
        End If
        Call tot_room
    Else    'Attempt =0
       grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If

grdTour.Redraw = True
fra.Refresh

End Sub

Private Sub Fill_Cruise()
Dim txtSQL$
Dim s As String, sstat As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer, iGuest_conf As Integer
Dim iGuest_conf1 As Integer, itrip As Long
Dim x As Integer, start_col As Integer
Dim last_col As Integer, r As Integer
    
grdTour.Redraw = False
    'build package string
    'check if at least one package checked and build a package string
    j = 0
    s = "("
    For i = 1 To lstPack.ListItems.count
        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
    Next i
    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    j = 0
    i = 0
    
    grdTour.Refresh
    txtSQL$ = " SELECT  fit_trip_supplier_view.detail_date, fit_trip_supplier_view.end_date, trip_header.group_name,fit_trip_supplier_view.guest_config_id,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.package_id,fit_trip_supplier_view.comments,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.code1,trip_header.status1,"
    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.quantity, fit_trip_supplier_view.no_days, trip_header.trip_id"
    txtSQL$ = txtSQL$ & " FROM (trip_header INNER JOIN fit_trip_supplier_view ON"
    txtSQL$ = txtSQL$ & " trip_header.trip_id = fit_trip_supplier_view.trip_id)"
    txtSQL$ = txtSQL$ & " INNER JOIN supplier ON fit_trip_supplier_view.supplier_id = supplier.supplier_id"
    txtSQL$ = txtSQL$ & " WHERE trip_header.status1 IN " & sstat & ""
    txtSQL$ = txtSQL$ & " AND fit_trip_supplier_view.supplier_type=10"
    txtSQL$ = txtSQL$ & " AND trip_header.trip_id IN"
    txtSQL$ = txtSQL$ & " (SELECT DISTINCT trip_id FROM fit_trip_detail_supplier, tour WHERE"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.detail_date = tour.tour_date AND"
    txtSQL$ = txtSQL$ & " fit_trip_detail_supplier.package_id = tour.package_id AND"
    txtSQL$ = txtSQL$ & " tour_id = " & cboTour.ItemData(cboTour.ListIndex) & ""
    txtSQL$ = txtSQL$ & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND supplier_type = 0)"
    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.trip_id,fit_trip_supplier_view.guest_config_id,fit_trip_supplier_view.detail_date"

    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        '///////////////////////////////////////get min_date and max_date and gridcols
        min_date = Format(RECSET(0)("detail_date"), gDateFmt)
        max_date = Format(RECSET(0)("end_date"), gDateFmt)
        RECSET(0).MoveNext
        Do While RECSET(0).EOF = False
            If RECSET(0)("detail_date") < min_date Then
                min_date = Format(RECSET(0)("detail_date"), gDateFmt)
            End If
            If RECSET(0)("end_date") > max_date Then
                max_date = Format(RECSET(0)("end_date"), gDateFmt)
            End If
            RECSET(0).MoveNext
        Loop
        grdTour.Cols = DateDiff("d", min_date, max_date + 4)
        '///////////////////////////////////////
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 3000
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        cur_date = min_date
        grdTour.TextMatrix(0, 1) = "Res#/Name/" & MonthName(Month(min_date))
        grdTour.RowHeight(0) = 500
        
        For j = 2 To grdTour.Cols - 1
            grdTour.TextMatrix(0, j) = day(cur_date) & " " & Day_Name(Weekday(cur_date))
            grdTour.ColWidth(j) = 450
            grdTour.ColAlignment(j) = flexAlignCenterCenter
            cur_date = cur_date + 1
        Next j
        x = 1
        'fill grdtour
        If Not RECSET(0).EOF Then
            itrip = RECSET(0)("trip_id")
            iGuest_conf = RECSET(0)("guest_config_id")
        End If
        s = ""
        x = 1
        Do Until RECSET(0).EOF
            If itrip = RECSET(0)("trip_id") Then
                If (iGuest_conf <> RECSET(0)("guest_config_id") And iGuest_conf <> 0) Or iGuest_conf1 = -1 Then
                        RECSET(0).MovePrevious
                        s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                        grdTour.TextMatrix(x, 1) = s
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                        End If
                Else
                   'find a date range for each record
                    If itrip <> RECSET(0)("trip_id") Then
                        x = x + 1
                        grdTour.Rows = x + 1
                        grdTour.row = x
                    End If
                    start_col = Air_Depart_Date(min_date, Format(RECSET(0)("detail_date"), gDateFmt))
                    grdTour.col = start_col
                    last_col = start_col + RECSET(0)("no_days")
                    grdTour.row = x
                    grdTour.MergeCells = flexMergeRestrictRows
                    grdTour.MergeRow(x) = True
                    For r = start_col To last_col - 1
                        grdTour.CellAlignment = flexAlignLeftTop
                        grdTour.CellBackColor = pack_color(pack_index(RECSET(0)("package_id")))
                        grdTour.TextMatrix(x, r) = RECSET(0)("quantity") & "/" & RECSET(0)("comments")
                        If start_col < grdTour.Cols - 1 Then
                            start_col = start_col + 1
                            grdTour.col = r + 1
                        End If
                    Next r
                    start_col = 0
                    last_col = 0
                    iGuest_conf = RECSET(0)("guest_config_id")
                    If Not RECSET(0).EOF Then
                        itrip = RECSET(0)("trip_id")
                        iGuest_conf1 = iGuest_conf
                        RECSET(0).MoveNext
                        If Not RECSET(0).EOF Then
                            iGuest_conf = RECSET(0)("guest_config_id")
                            If iGuest_conf1 <> iGuest_conf Then
                                iGuest_conf = -1
                            End If
                        End If
                       
                    End If
                End If
            Else
                RECSET(0).MovePrevious
                s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                grdTour.TextMatrix(x, 1) = s
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.row = x
                RECSET(0).MoveNext
                If Not RECSET(0).EOF Then
                    itrip = RECSET(0)("trip_id")
                    iGuest_conf = 0
                End If
            End If
        Loop
        'You'll still have the last record to write to the grid
        RECSET(0).MovePrevious
        If itrip = RECSET(0)("trip_id") Then
            If iGuest_conf = RECSET(0)("guest_config_id") Then
                    s = RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & " - " & Get_Stat(RECSET(0)("status1"))
                    grdTour.TextMatrix(x, 1) = s
            End If
        Else
            x = x + 1
            grdTour.Cols = x + 1
            grdTour.col = x
            
        End If
        Call tot_room
    Else    'Attempt =0
       grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If

grdTour.Redraw = True
fra.Refresh

End Sub

Private Sub loadTours(ByVal findTxt$, ByVal srch_code As Integer)
Dim txtSQL$
Dim i As Integer
    
    If srch_code = 1 Then   'Open
        txtSQL$ = "SELECT DISTINCT tour_id, (CONVERT(varchar(5), tour_id) + ' - ' + description) as description FROM dbo.tour (nolock) WHERE tour_id = " & Val(findTxt$)
    Else        'Find
        ' dc-mod #1541
        sKeyword = findTxt$
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL$ = "SELECT DISTINCT tour_id, (CONVERT(varchar(5), tour_id) + ' - ' + description) as description FROM dbo.tour (nolock) WHERE description LIKE '%" & findTxt$ & "%' ORDER BY description, tour_id"
        Else
            txtSQL$ = "SELECT DISTINCT tour_id, max(CONVERT(varchar(5), tour_id) + ' - ' + description) as description FROM dbo.tour (nolock) WHERE description LIKE '%" & findTxt$ & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    Call LoadBox(cboTour, txtSQL$, 0)
    If cboTour.ListCount > 0 Then
        ' dc-mod #1541
        ChooseText_wTourId cboTour, cboTour.Text
        ' end
    Else
        cboGroup.clear
        cmbSeason.clear
        lstPack.ListItems.clear
        Tab1.tabs.clear
        lstPack.ListItems.clear
        grdTour.clear
        grdTour.FixedCols = 1
        grdTour.row = 0
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 3
        grdTour.Rows = 2
    End If
   
End Sub

Private Sub rptActmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String

    If Len(cboTour.Text) <= 0 Then
        MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    Select Case Index
        Case 1: 'hotel
            frmTxt$ = "{tour.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptName = gRPTDIR & "tour_act_hotel.rpt"
            rptTitle = "Tour Activity Report - Hotel"
        Case 7: 'air
            frmTxt$ = "{tour.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptName = gRPTDIR & "tour_air_list_new.rpt"
            rptTitle = "Tour Activity Report - Air"
            
    End Select
    If Len(frmTxt$) > 0 Then
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End If
End Sub

Private Sub rptActmnuPkg_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim param() As String, sort() As String
Dim subfrmTxt() As String
Dim rptTitle As String, rptName As String
Dim groupDesc() As String
Dim sstat As String, sstat1 As String, dOptDate As String
Dim j As Integer, i As Integer

    'build status string
    j = 0
    sstat = "["
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            If i = 0 Then
                sstat1 = "Confirmed"
            ElseIf i = 1 Then
                If Len(sstat1) > 0 Then
                    sstat1 = sstat1 & ", Operation"
                Else
                    sstat1 = sstat1 & "Operation"
                End If
            ElseIf i = 2 Then
                sstat1 = sstat1 & ", Cancelled"
                If Len(sstat1) > 0 Then
                    'sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Cancelled"
                End If
            ElseIf i = 3 Then
                sstat1 = sstat1 & ", Option"
                If Len(sstat1) > 0 Then
                    'sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Option"
                End If
            ElseIf i = 4 Then
                sstat1 = sstat1 & ", Cancelled Option"
                If Len(sstat1) > 0 Then
                    'sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Cancelled Option"
                End If
            End If
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & "]"
    
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    groupDesc = Split(cboGroup.Text, "-")
    
    j = 0
    i = 0
    
    Select Case Index
        Case 0: 'single group
            frmTxt$ = "{lookup.type} = 'FIT PRICE CATEGORY' AND {fit_trip_supplier_view.supplier_type} = 0 AND " & sPackRpt
            If InStr(1, sstat, "Q") > 0 Then
                If MsgBox("Do you want to include Confirmed Reservations which have passed their deposit date?", vbYesNo, GetAppTitle) = vbYes Then
                    frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN " & sstat & ""
                    sstat1 = sstat1 & "  ( includes Quotations which have passed their deposit date )"
                Else
                    dOptDate = "Date(" & Year(Now) & ", " & Month(Now) & ", " & day(Now) & ")"
                    frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN " & sstat & " AND {trip_header.option_date} > " & dOptDate & ""
                    sstat1 = sstat1 & " ( NOT include Confirmed Reservations which have passed their deposit date )"
                End If
            Else
                frmTxt$ = frmTxt$ & " AND {trip_header.status1} IN " & sstat
            End If
            ReDim param(3)
            param(1) = CStr(Trim$(cboTour.Text))
            param(2) = CStr(Trim$(groupDesc(1)))
            param(3) = CStr(sstat1)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt$ = ""
            rptTitle = "Tour Activity Package (Single Group)"
            rptName = gRPTDIR & "tour_pack_single.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
            
        Case 1: 'group range
            frmRpt1.Tag = mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1)
            frmRpt1.btnsel(0).Tag = 3
            frmRpt1.Show vbModal
    End Select
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim i As Integer, j As Integer
Dim sstat As String, sstat1 As String
Dim pNote As String
Dim reply&
Dim txtSQL$
Dim groupDesc() As String

     'build status string
    j = 0
    sstat = "["
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            If i = 0 Then
                sstat1 = "Quote"
            ElseIf i = 1 Then
                If Len(sstat1) > 0 Then
                    sstat1 = sstat1 & ", Operation"
                Else
                    sstat1 = sstat1 & "Operation"
                End If
            ElseIf i = 2 Then
                sstat1 = sstat1 & ", Cancelled"
                If Len(sstat1) > 0 Then
                    sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Cancelled"
                End If
            ElseIf i = 3 Then
                sstat1 = sstat1 & ", Option"
                If Len(sstat1) > 0 Then
                    'sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Option"
                End If
            ElseIf i = 3 Then
                sstat1 = sstat1 & ", Cancelled Option"
                If Len(sstat1) > 0 Then
                    'sstat1 = sstat1 & ", Cancelled"
                Else
                    sstat1 = sstat1 & "Cancelled Option"
                End If
            End If
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & "]"
    
    If j = 0 Then
        MsgBox " Please check at least one reservation status", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    groupDesc = Split(cboGroup.Text, "-")
    
    j = 0
    i = 0
    Select Case Index
        Case 0: 'tour list report
            frmTour.tagData = "T"
            LoadVBForm frmRpt1
            frmRpt1.btnsel(0).Tag = 2
            frmRpt1.Show vbModal
        Case 4: 'tour PNL report
            If Len(cboTour.Text) <= 0 Then
                MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Len(cboGroup.Text) <= 0 Then
                MsgBox "Please select a group in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            frmTxt$ = "{tour_view.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour_view.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & " AND {trip_header.status1} IN " & sstat & ""
            ReDim param(3)
            param(1) = CStr(mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1))
            param(2) = CStr(Trim$(groupDesc(1)))
            param(3) = CStr(sstat1)
            rptName = gRPTDIR & "Tour_PNL_all.rpt"
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Tour PNL (All Items)"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

       Case 6:  'Tour Vouchers
            If Len(cboTour.Text) <= 0 Then
                MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Len(cboGroup.Text) <= 0 Then
                MsgBox "Please select a group in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        
            txtSQL$ = "SELECT tour_id, group_id, actual_date, start_time, supplier_id, item_desc FROM tour_vouchers_view WHERE tour_id = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " GROUP BY tour_id, group_id, actual_date, start_time, supplier_id, item_desc"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                gDB.BeginTrans
                txtSQL$ = "DELETE FROM tour_voucher_log WHERE tour_id = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex)
                Do Until RECSET(0).EOF
                    'insert tour for group_id = 0 no packages
                    txtSQL$ = txtSQL$ & "; INSERT INTO tour_voucher_log (creator_id, creation_date, tour_id, group_id, actual_date, start_time, supplier_id, service)"
                    txtSQL$ = txtSQL$ & " VALUES ('" & FixQuote(gUSRID) & "', '" & Now & "', " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & ", " & cboGroup.ItemData(cboGroup.ListIndex) & ", '" & Format(RECSET(0)("actual_date"), gDateFmt) & "', '" & RECSET(0)("start_time") & "', " & RECSET(0)("supplier_id") & ", '" & Trim$(FixQuote(RECSET(0)("item_desc"))) & "')"
                    RECSET(0).MoveNext
                Loop
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    MsgBox "Vouchers were not saved to the Log file", vbOKOnly
                Else
                    gDB.CommitTrans
                End If
            End If

            ReDim param(2)
            param(1) = CStr(gCoID)
            param(2) = CStr(gOffID)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt$ = "{tour_vouchers_view.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour_vouchers_view.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
            frmGrpTxt$ = ""
            
            'Connections Office User
            If gOffID = 14 Then
                rptName = gRPTDIR & "TourVchs_connections.rpt"
            Else
                rptName = gRPTDIR & "TourVchs.rpt"
            End If
            
            rptTitle = "Tour Vouchers"
            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subfrmTxt())
       Case 7:  'Tour Voucher Logs
            If Len(cboTour.Text) <= 0 Then
                MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Len(cboGroup.Text) <= 0 Then
                MsgBox "Please select a group in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            ReDim param(2)
            param(1) = Trim$(cboTour.Text)
            param(2) = CStr(Trim$(groupDesc(1)))
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmTxt$ = "{tour_voucher_log_view.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour_voucher_log_view.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
            frmGrpTxt$ = ""
            rptName = gRPTDIR & "TourVchsLog.rpt"
            rptTitle = "Tour Voucher Log Report"
            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subfrmTxt())

        Case 9: 'Tour passenger list
            'select tour and group
            pNote = 0
            If Len(cboTour.Text) <= 0 Then
                MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Len(cboGroup.Text) <= 0 Then
                MsgBox "Please select a group in order to run a report", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            'select whether to print notes
            reply& = MsgBox("Do you wish to print Notes with this report?", vbYesNo, "Option")
            If reply& = vbYes Then
                pNote = 1
            End If
            'setup selection criteria
            frmTxt$ = "{usp_passenger_list_rep;1.status1} IN " & sstat
            frmGrpTxt$ = ""
            'setup parameters
            ReDim param(4)
            param(1) = CDbl(pNote)
            param(2) = CStr(cboTour.ItemData(cboTour.ListIndex))
            param(3) = CStr(Format(Left(Trim$(groupDesc(1)), 2) & " " & mId(Trim$(groupDesc(1)), 3, 3) & " " & mId(Trim$(groupDesc(1)), 6, 2), "dd mmm yy"))
            param(4) = CStr(Format(Left(Trim$(groupDesc(1)), 2) & " " & mId(Trim$(groupDesc(1)), 3, 3) & " " & mId(Trim$(groupDesc(1)), 6, 2), "dd mmm yy"))
            ReDim sort(0)
            ReDim subfrmTxt(0)
            'view report
            rptName = gRPTDIR & "TourPaxList.rpt"
            rptTitle = "Tour Passenger List"
            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subfrmTxt())
        
        Case 10: 'Tour Series Duplication Report
            frmTxt$ = ""
            frmGrpTxt$ = ""
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            rptName = gRPTDIR & "TourSeriesDuplication.rpt"
            rptTitle = "Tour Series Duplication Report"
            Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subfrmTxt())
            
    End Select
End Sub

Private Sub loadTabs()
Dim j As Integer, i As Integer, t As Integer
Dim txtSQL$
Dim s As String

    If lstPack.ListItems.count <= 0 Then Exit Sub
    Tab1.tabs.clear
'    j = 0
'    s = "("
'    For i = 1 To lstPack.ListItems.Count
'        s = s & Trim$(Mid(lstPack.ListItems(i).SubItems(1), 1, InStr(1, lstPack.ListItems(i).SubItems(1), "-") - 1)) & ","
'        j = 1
'    Next i
'    s = Mid(s, 1, Len(s) - 1) & ")"
'
'    If cboTour.ListCount > 0 Then
'        Tab1.Tabs.Add 1, "I0", "Package"
'        'Tabs
'        txtSQL$ = "SELECT DISTINCT supplier_type, lookup.description"
'        txtSQL$ = txtSQL$ & " FROM package_detail_supplier, lookup "
'        txtSQL$ = txtSQL$ & " WHERE package_detail_supplier.supplier_type = lookup.id AND lookup.type = 'CONTRACT TYPE' AND package_detail_supplier.supplier_type <> 8 AND package_id IN " & s & ""
'        txtSQL$ = txtSQL$ & " ORDER BY supplier_type"
'        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'            Do Until RECSET(0).EOF
'                t = Tab1.Tabs.Count + 1
'                Tab1.Tabs.Add , "I" & RECSET(0)("supplier_type"), RECSET(0)("description")
'                Select Case RECSET(0)("supplier_type") 'enabled mnu
'                    Case 1: 'hotel
'                        rptActmnu(0).Enabled = True
'                    Case 2: 'transfer
'                        rptActmnu(5).Enabled = True
'                        rptActmnu(6).Enabled = True
'                    Case 3: 'guide
'                        rptActmnu(4).Enabled = True
'                    Case 4: 'bus
'                        rptActmnu(1).Enabled = True
'                    Case 5: 'misc
'                        rptActmnu(7).Enabled = True
'                    Case 9: 'air
'                        rptActmnu(8).Enabled = True
'                    Case 10: 'cruise
'                        rptActmnu(3).Enabled = True
'                    Case 11: 'car
'                        rptActmnu(2).Enabled = True
'                    Case 12: 'rail
'                        rptActmnu(10).Enabled = True
'                End Select
'                RECSET(0).MoveNext
'            Loop
'        End If
'        Tab1.Tabs.Add , "I13", "TOTAL"
'    End If
Tab1.tabs.Add 1, "I0", "Package"
Tab1.tabs.Add 2, "I13", "TOTAL"
'Tab1.Tabs.Add 3, "I14", "Tour Plan"

End Sub

Private Sub statmnu_Click(Index As Integer)
'kc Allow entire tour to be opened or Closed for Sale

    Select Case Index:
    Case 0: 'Open for Sale
        frmTourOpen.Show vbModal
    Case 1: 'Close for Sale
        frmTourOpen.Show vbModal
    End Select
End Sub

Private Sub tab1_Click()
Dim i As Integer

    grdTour.clear
    grdTour.FixedCols = 1
    grdTour.row = 0
    grdTour.clear
    For i = 0 To grdTour.Rows - 1
        grdTour.RowData(i) = 0
    Next i
    grdTour.Cols = 3
    grdTour.Rows = 2
   
    Call FillGrid
    
    
End Sub

Private Sub Fill_Packages1()
Dim txtSQL$
Dim s As String, s1 As String, sDesc As String, sstat As String, sMnth As String, sPack As String
Dim cur_date As Date, max_date As Date, min_date As Date
Dim i As Integer, j As Integer, r As Integer, x As Integer, iPack As Long, q As Integer, qTot As Integer, qTotQv As Integer, qTotOp As Integer
Dim start_col As Integer, last_col As Integer, iCode As Integer

grdTour.Redraw = False
    grdTour.clear
    grdTour.FixedCols = 1
    grdTour.row = 0
    grdTour.clear
    For i = 0 To grdTour.Rows - 1
        grdTour.RowData(i) = 0
    Next i
    grdTour.Cols = 3
    grdTour.Rows = 2

    'this function fills the grdTour for packages
    grdTour.Redraw = False
    grdTour.MergeCells = flexMergeNever
    grdTour.Cols = 3
    grdTour.FixedCols = 2
    'check if at least one package checked and build a package string
''''    j = 0
''''    s = "("
''''    For i = 1 To lstPack.ListItems.count
''''        s = s & Trim$(mId(lstPack.ListItems(i).subItems(1), 1, InStr(1, lstPack.ListItems(i).subItems(1), "-") - 1)) & ","
''''        j = 1
''''    Next i
''''    s = mId(s, 1, Len(s) - 1) & ")"
    
    'build status string
    j = 0
    sstat = "("
    For i = 0 To 4
        If chk(i).Value = vbChecked Then
            sstat = sstat & chk(i).Tag & ","
            j = j + 1
        End If
    Next i
    sstat = mId(sstat, 1, Len(sstat) - 1) & ")"
''''
''''    txtSQL$ = " SELECT  fit_trip_supplier_view.package_id, fit_trip_supplier_view.quantity, trip_header.trip_id, "
''''    txtSQL$ = txtSQL$ & " package_header.pckg_description "
''''    txtSQL$ = txtSQL$ & " FROM fit_trip_supplier_view"
''''    txtSQL$ = txtSQL$ & " INNER JOIN trip_header ON (trip_header.trip_id = fit_trip_supplier_view.trip_id)"
''''    txtSQL$ = txtSQL$ & " INNER JOIN package_header ON (package_header.package_id = fit_trip_supplier_view.package_id)"
''''    txtSQL$ = txtSQL$ & " INNER JOIN lookup ON (fit_trip_supplier_view.code1=lookup.id)"
''''    txtSQL$ = txtSQL$ & " WHERE"
''''    txtSQL$ = txtSQL$ & " trip_header.status1 IN " & sstat & ""
''''    txtSQL$ = txtSQL$ & " AND lookup.type = 'FIT PRICE CATEGORY' AND"
''''    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.supplier_type = 0 AND"
''''    txtSQL$ = txtSQL$ & sPackDate
''''    txtSQL$ = txtSQL$ & " ORDER BY fit_trip_supplier_view.package_id, fit_trip_supplier_view.detail_date,"
''''    txtSQL$ = txtSQL$ & " fit_trip_supplier_view.trip_id, fit_trip_supplier_view.code1"
    txtSQL$ = "SELECT a.package_id, count(a.room_id) as quantity, trip_header.trip_id,  tour.pckg_description " & _
                "From tour " & _
                "INNER JOIN  fit_trip_detail_supplier a  on a.package_id = tour.package_id " & _
                "    and tour.tour_date = a.detail_Date " & _
                "      AND a.supplier_type = 0 " & _
                "INNER JOIN trip_header ON (trip_header.trip_id = a.trip_id) " & _
                "            and trip_header.status1 IN ('Q','O','U') " & _
                "INNER JOIN lookup ON (a.code1=lookup.id) " & _
                "            AND lookup.type = 'FIT PRICE CATEGORY' " & _
                "Where tour_id = " & cboTour.ItemData(cboTour.ListIndex) & _
                "      and tour.group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & _
                "      and tour.package_id <> 0 " & _
                "group by a.package_id, trip_header.trip_id, tour.pckg_description " & _
                "order by pckg_description"
    'Debug.Print txtSQL$
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        RECSET(0).MoveFirst
        'fill grid header
        grdTour.ColWidth(0) = 0
        grdTour.ColWidth(1) = 6000
        grdTour.ColWidth(2) = 800
        grdTour.ColAlignment(1) = flexAlignLeftCenter
        
        grdTour.TextMatrix(0, 1) = "Package"
        grdTour.TextMatrix(0, 2) = "Quantity"
        
        grdTour.RowHeight(0) = 600
        
        'fill grdtour
        x = 0
        RECSET(0).MoveFirst
        iPack = RECSET(0)("package_id")
        sPack = RECSET(0)("pckg_description")
        q = RECSET(0)("quantity")
        RECSET(0).MoveNext
        Do Until RECSET(0).EOF
            If iPack <> RECSET(0)("package_id") Then
                x = x + 1
                grdTour.Rows = x + 1
                grdTour.TextMatrix(x, 1) = iPack & " - " & sPack
                grdTour.TextMatrix(x, 2) = q
                iPack = RECSET(0)("package_id")
                sPack = RECSET(0)("pckg_description")
                q = RECSET(0)("quantity")
            Else
                q = q + RECSET(0)("quantity")
            End If
            RECSET(0).MoveNext
        Loop
        
        'You'll still have the last record to write to the grid
                RECSET(0).MovePrevious
                x = x + 1   'Get new Row
                grdTour.Rows = x + 1
                grdTour.TextMatrix(x, 1) = iPack & " - " & sPack
                grdTour.TextMatrix(x, 2) = q
    Else
        grdTour.clear
        For i = 0 To grdTour.Rows - 1
            grdTour.RowData(i) = 0
        Next i
        grdTour.Cols = 2
        grdTour.Rows = 2
    End If

    grdTour.Redraw = True
    fra.Refresh
End Sub

Private Sub FillGrid()

    Select Case Tab1.SelectedItem.Key
    Case "I0":     'Packages
        Fill_Packages
'    Case "I1":      'Hotel
'        Fill_Hotel
'    Case "I2":      'Transfer
'        Fill_Transfer
'    Case "I3":     'Guide
'        Fill_Guide
'    Case "I4":     'Bus
'        Fill_Bus
'    Case "I5":     'Misc
'        Fill_Misc
'    Case "I11":    'Car
'        Fill_Car
'    Case "I9":     'Air
'        Fill_Air
'    Case "I10":    'Cruise
'        Fill_Cruise
'    Case "I12":    'Rail
'        Fill_Rail
    Case "I13" 'TOTAL
        Fill_Packages1
'    Case "I14" 'TOTAL
'        Fill_TourPlan
    End Select
        
End Sub

Private Sub transmnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim rptName As String
Dim rptTitle As String
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String


    If Len(cboTour.Text) <= 0 Then
        MsgBox "Please select a tour in order to run a report", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    If Len(cboGroup.Text) <= 0 Then
        MsgBox "Please select a group in order to run a report", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    Select Case Index
        Case 0: 'pick up
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            frmTxt$ = " {tour.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
            rptName = gRPTDIR & "tour_act_transfer_PU.rpt"
            rptTitle = "Tour Activity Report - Transfer - Pick Up"
        Case 1: 'drop off
            ReDim param(0)
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptName = gRPTDIR & "tour_act_transfer_DO.rpt"
            rptTitle = "Tour Activity Report - Transfer - Drop Off"
            frmTxt$ = " AND {tour.tour_id} = " & mId(cboTour.Text, 1, InStr(1, cboTour.Text, "-") - 1) & " AND {tour.group_id} = " & cboGroup.ItemData(cboGroup.ListIndex) & ""
    End Select
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

End Sub
Private Sub Fill_TourPlan()
'  This subroutine will populate the grid with the Tour Plan board
Dim rcds&
Dim i As Integer, j As Integer, k As Integer, x As Integer
Dim clp$, txtSQL$


    'setup grid headings

    grdTour.Cols = 6   'set # columns in grid
    grdTour.ColWidth(0) = 1000      'Actual Date
    grdTour.ColWidth(1) = 500       'Time
    grdTour.ColWidth(2) = 850       'Supplier ID
    grdTour.ColWidth(3) = 1200      'Supplier Type
    grdTour.ColWidth(4) = 1000      'Allotment Code
    grdTour.ColWidth(5) = 2500      'Name
    grdTour.FixedCols = 0      'grdTour.Cols - 1
    'Setup column headers for departure dates
    clp$ = "Date " & vbTab & "Time" & vbTab & "Supplier ID" & vbTab & "Supplier Type" & vbTab & "Allotment" & vbTab & "Name"
    txtSQL$ = "SELECT distinct tour.pckg_description, package_header.package_id, tour_id FROM tour, package_header WHERE tour_id = " & cboTour.ItemData(cboTour.ListIndex) & " AND package_header.package_id = tour.package_id order by tour.pckg_description"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        i = grdTour.Cols
        Do Until RECSET(0).EOF
            grdTour.Cols = grdTour.Cols + 1
            clp$ = clp$ & " " & vbTab & RECSET(0).fields(0).Value
            grdTour.ColData(i) = RECSET(0).fields(1).Value
            i = i + 1
            RECSET(0).MoveNext
        Loop
    End If
    Call CLEARGrid(grdTour, clp$)
  
    'SQL to retrieve relevant data
    
    txtSQL$ = "SELECT DISTINCT actual_date, start_time, supplier_id, supp_type_desc, pool_code, name, package_id from tour_board_view WHERE tour_id = " & cboTour.ItemData(cboTour.ListIndex) & " AND group_id = " & cboGroup.ItemData(cboGroup.ListIndex) & " ORDER BY actual_date, start_time, supplier_id, package_id"
    'fill grid
    rcds& = ATTEMPT(0, QUERY, txtSQL, False)
    If rcds& <= 0 Then
        GoTo errLG
    End If
    RECSET(0).MoveFirst
    'resize grid rows
    If rcds& > 2048 Then
        grdTour.Rows = 2048
    Else
        grdTour.Rows = rcds& + 1
    End If
    
    'load grid, the first value is an ID and entered into to RowData Property
    j = grdTour.FixedRows
    x = grdTour.FixedCols + 1
    k = 0
    Do Until RECSET(0).EOF Or k < 2048    'Each record in the recordset represents a Row in the Grid
        k = k + 1
        If Format(RECSET(0).fields(0).Value, gDateFmt) = grdTour.TextMatrix(j - 1, 0) And RECSET(0).fields(1).Value = grdTour.TextMatrix(j - 1, 1) And RECSET(0).fields(2).Value = grdTour.TextMatrix(j - 1, 2) And RECSET(0).fields(4).Value = grdTour.TextMatrix(j - 1, 4) Then
            'need to be in the right column
            '*** needs to be further refined as this does not accurately reflect the correct tour.
            grdTour.TextMatrix(j - 1, x) = "X"
            x = x + 1   'increment to next column
        Else
            x = grdTour.FixedCols + 1  'reset pointer to group columns
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                grdTour.RowData(j) = RECSET(0).fields(0).Value
            Else
                grdTour.RowData(j) = 0
            End If
            'Column Index = 0 is always skipped
            For i = 0 To RECSET(0).fields.count - 2 'don't include package_id         'Each field in the recordset represents a Col in the Grid
                If grdTour.ColSel > 5 Then
                    grdTour.TextMatrix(j, i) = "X"
                Else
                    If Not vb6IsNull(RECSET(0).fields(i).Value) Then
                        If RECSET(0).fields(i).Type = adDBTimeStamp Then
                            grdTour.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, gDateFmt)
                        ElseIf RECSET(0).fields(i).Type = adCurrency Then
                            grdTour.TextMatrix(j, i) = Format(RECSET(0).fields(i).Value, "###0.00;-###0.00")
                        ElseIf IsNumeric(RECSET(0).fields(i).Value) Then
                            grdTour.TextMatrix(j, i) = RECSET(0).fields(i).Value
                        Else
                            grdTour.TextMatrix(j, i) = RECSET(0).fields(i).Value
                        End If
                    Else
                        grdTour.TextMatrix(j, i) = ""
                    End If
                End If
            Next i
            j = j + 1
        End If
        RECSET(0).MoveNext
    Loop

errLG:
    'display first row
    grdTour.TopRow = 1
    'make first data cell the active cell
    grdTour.row = 1
    grdTour.col = 1
'kc
End Sub

