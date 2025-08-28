VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmTourSrch 
   Caption         =   "Search Package"
   ClientHeight    =   4980
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   8115
   Icon            =   "frmTourSrch.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   8115
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtGroup 
      Height          =   285
      Index           =   2
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdTourSch 
      Height          =   735
      Left            =   120
      TabIndex        =   18
      Top             =   3360
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   1296
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   8
   End
   Begin VB.Frame Frame1 
      Caption         =   "Package Type"
      Height          =   1215
      Left            =   120
      TabIndex        =   16
      Top             =   2040
      Width           =   1455
      Begin VB.OptionButton opt 
         Caption         =   "Variation "
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   17
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Precursor "
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.TextBox txtGroup 
      Height          =   285
      Index           =   1
      Left            =   3720
      TabIndex        =   11
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox txtGroup 
      Height          =   285
      Index           =   0
      Left            =   1800
      TabIndex        =   1
      Top             =   240
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   555
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   8115
      TabIndex        =   15
      Top             =   4425
      Width           =   8115
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   3
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&OK"
         Height          =   375
         Index           =   1
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Searc&h"
      Height          =   375
      Index           =   0
      Left            =   5040
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtSearch 
      Height          =   285
      Left            =   1800
      TabIndex        =   3
      Top             =   1560
      Width           =   3135
   End
   Begin VB.ListBox lstPackSrch 
      Height          =   1230
      ItemData        =   "frmTourSrch.frx":000C
      Left            =   1800
      List            =   "frmTourSrch.frx":000E
      TabIndex        =   6
      Top             =   2040
      Width           =   4455
   End
   Begin VB.ListBox lstDateSrch 
      Height          =   2010
      ItemData        =   "frmTourSrch.frx":0010
      Left            =   6360
      List            =   "frmTourSrch.frx":0012
      TabIndex        =   7
      Top             =   1260
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "To:"
      Height          =   255
      Index           =   6
      Left            =   960
      TabIndex        =   19
      Top             =   600
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Group Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   2640
      TabIndex        =   10
      Tag             =   "1"
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Group #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   0
      Tag             =   "1"
      Top             =   240
      Width           =   735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   3
      X1              =   0
      X2              =   9000
      Y1              =   4200
      Y2              =   4200
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   0
      X1              =   0
      X2              =   9000
      Y1              =   4215
      Y2              =   4215
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   0
      X2              =   9000
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   9000
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "By Package # or  Package Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1800
      TabIndex        =   12
      Tag             =   "1"
      Top             =   1320
      Width           =   3015
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select a Package:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   1800
      TabIndex        =   13
      Tag             =   "1"
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select a Departure:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   6360
      TabIndex        =   14
      Tag             =   "1"
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "From:"
      Height          =   255
      Index           =   5
      Left            =   960
      TabIndex        =   20
      Top             =   240
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Search"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Add"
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
End
Attribute VB_Name = "frmTourSrch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim offset As Variant
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
Select Case Index
    Case 0: 'search
        Call flemnu_Click(0)
    Case 1: 'add
        Call flemnu_Click(1)
    Case 3: 'close
        Call flemnu_Click(3)
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    Select Case Index
    Case 0: 'search
        lstPackSrch.clear
        lstDateSrch.clear
        If Len(txtSearch.Text) > 0 Then
            If IsNumeric(Trim$(txtSearch.Text)) = True Then 'open
                txtSQL$ = "SELECT DISTINCT package_id, pckg_description"
                txtSQL$ = txtSQL$ & " FROM package_header WHERE package_id = " & Trim$(txtSearch.Text)
            Else 'find
                txtSQL$ = "SELECT DISTINCT package_id, pckg_description"
                txtSQL$ = txtSQL$ & " FROM package_header WHERE pckg_description LIKE '%" & Trim$(FixQuote(txtSearch.Text)) & "%'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
                Exit Sub
            Else
                For i = 0 To RECSET(0).RecordCount - 1
                    lstPackSrch.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
                    lstPackSrch.ItemData(lstPackSrch.NewIndex) = RECSET(0)("package_id")
                    RECSET(0).MoveNext
                Next i
'                If lstPackSrch.ListCount > 0 Then
'                    lstPackSrch.ListIndex = 0
'                End If
            End If
        Else
            MsgBox "Please enter package number or description for a search", vbOKOnly, GetAppTitle
            txtSearch.SetFocus
            Exit Sub
        End If
        
    Case 1: 'add
        If lstDateSrch.ListIndex < 0 And Len(grdTourSch.TextMatrix(1, 1)) <= 0 Then
            Call MsgBox("select a package before saving.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If grdTourSch.TextMatrix(1, 1) = "" Then
            Call MsgBox("Double Click on Departure Date to set up Joining and Leaving Days.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If txtGroup(0) = "" Then
            Call MsgBox("You must enter a Group before saving.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        gCHANGE = True
        frmTourDep.grdPack.Tag = lstPackSrch.ItemData(lstPackSrch.ListIndex)
        frmTourDep.btnsel(0).Tag = mId(lstPackSrch.List(lstPackSrch.ListIndex), InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") + 2, Len(lstPackSrch.List(lstPackSrch.ListIndex)))
        frmTourDep.btnsel(2).Tag = lstDateSrch.List(lstDateSrch.ListIndex)
        frmTourDep.txtID.Tag = Trim$(txtGroup(0).Text)
        frmTourDep.txtItem.Tag = Trim$(txtGroup(1).Text)
        If txtGroup(2).Visible = True Then
            frmTourDep.lbl(0).Tag = txtGroup(2).Text
        End If
        If opt(0).Value = True Then
            frmTourDep.Line1(0).Tag = 0    'precursor
        Else
            frmTourDep.Line1(0).Tag = 1    'variation
        End If
        frmTourDep.Line1(2).Tag = grdTourSch.TextMatrix(1, 4)  'joining day
        frmTourDep.Line1(3).Tag = grdTourSch.TextMatrix(1, 5)  'leaving day
        frmTourDep.Line1(1).Tag = grdTourSch.TextMatrix(1, 6)  'joining_time
        frmTourDep.Fra(1).Tag = grdTourSch.TextMatrix(1, 7)  'leaving_time
        If grdTourSch.TextMatrix(1, 3) > 0 Then     'kc if offset positive
            offset = offset - 1   'subtract one so addition to date is accurate
        End If
        
        frmTourDep.lbl(2).Tag = offset  'offset
        
        Unload frmTourSrch
        
    Case 2: 'dash
    
    Case 3: 'close
        Unload frmTourSrch
        
    End Select
    
End Sub
Private Sub Form_Activate()
    Loading = False
End Sub
Private Sub Form_Load()
    
    Loading = True
    gCHANGE = False
    'set up grdTourSch headings and column widths
    grdTourSch.ColWidth(0) = 0         'blank for loadHGrid
    grdTourSch.ColWidth(1) = 800       'package ID
    grdTourSch.ColWidth(2) = 2600      'package description
    grdTourSch.ColWidth(3) = 0         'offset
    grdTourSch.ColWidth(4) = 800       'start day (joining day/time)
    grdTourSch.ColWidth(5) = 800       'end day (leaving day/time)
    grdTourSch.ColWidth(6) = 800       'start time
    grdTourSch.ColWidth(7) = 800       'end time
    grdTourSch.row = 0
    grdTourSch.rowsel = grdTourSch.Rows - 1
    grdTourSch.col = 0
    grdTourSch.ColSel = grdTourSch.Cols - 1
    grdTourSch.clip = vbTab & "Package ID" & vbTab & "Package Description" & vbTab & "Offset" & vbTab & "Join Day" & vbTab & "Leave Day" & vbTab & "Join Time" & vbTab & "Leave Time"
    grdTourSch.ColSel = 0

    opt(0).Value = True
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstDateSrch_dblClick()
            'if precursor
   Dim txtSQL$
   Dim eday As Long
   Dim bday As Long
   Dim bTime As Date
   Dim eTime As Date
   Dim bTimex   As String
   Dim eTimex   As String
   Dim flag As Boolean
   Dim cib  As New clsInputBox
   Dim m    As VbMsgBoxResult
   
   If opt(0).Value = True Then
            grdTourSch.row = 1
            grdTourSch.rowsel = grdTourSch.Rows - 1
            grdTourSch.col = 0
            grdTourSch.ColSel = grdTourSch.Cols - 1
            'KC Mod 1589 26 Oct 2004
            'Remove hardcoded packge_id
            txtSQL$ = "SELECT distinct package_header.package_id,  min(start_time) as begin_time, max(start_time) as end_time, package_header.no_days FROM package_header inner join package_detail_supplier on package_detail_supplier.package_id = package_header.package_id WHERE package_header.package_id = " & lstPackSrch.ItemData(lstPackSrch.ListIndex) & " group by package_header.no_Days, package_header.package_id"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                eday = RECSET(0)("no_days")
                bTimex = RECSET(0)("begin_time")
                eTimex = RECSET(0)("end_time")
            Else
                eday = 99
                bTimex = "05:00"
                eTimex = "22:00"
            End If
        If grdTourSch.TextMatrix(1, 1) <> "" Then
            grdTourSch.row = 1
            grdTourSch.col = 0
            grdTourSch.ColSel = grdTourSch.Cols - 1
            grdTourSch.clear
        End If
        grdTourSch.clip = vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & "1" & vbTab & "1" & vbTab & eday & vbTab & bTimex & vbTab & eTimex & vbTab
        txtGroup(1).Text = Format(lstDateSrch.List(lstDateSrch.ListIndex), "ddMMMyy")
    Else    'else variation
        If lstPackSrch.ListIndex < 0 Then Exit Sub
        With cib
            .BoxCaption = "Tour joining day"
            .BoxPromptText = "Enter the tour joining day for this Package."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue "", offset, m
            If m = vbCancel Then Exit Sub
        End With
        With cib
            .BoxCaption = "Package start day"
            .BoxPromptText = "Enter the package start day for this Tour."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 1, bday, m
            If m = vbCancel Then Exit Sub
        End With
            
        With cib
            .BoxCaption = "Package start time"
            .BoxPromptText = "Enter the package start time for this Tour."
            .BoxDataType = ibxTime
            .ShowDataTypeDescription = False
            .InputBoxValue "05:00:00", bTime, m
        End With
        If m = vbCancel Then
            Exit Sub
        End If
        bTimex = Format(bTime, "hh:mm")
        With cib
            .BoxCaption = "Package end day"
            .BoxPromptText = "Enter the package end day for this Tour."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 99, eday, m
            If m = vbCancel Then Exit Sub
        End With
        
        With cib
            .BoxCaption = "Package end time"
            .BoxPromptText = "Enter the package end time for this Tour."
            .BoxDataType = ibxTime
            .ShowDataTypeDescription = False
            .InputBoxValue "22:00:00", eTime, m
        End With
        If m = vbCancel Then
            Exit Sub
        End If
        eTimex = Format(eTime, "hh:mm")
        grdTourSch.row = 1
        grdTourSch.rowsel = grdTourSch.Rows - 1
        grdTourSch.col = 0
        grdTourSch.ColSel = grdTourSch.Cols - 1
        grdTourSch.clip = vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & offset & vbTab & bday & vbTab & eday & vbTab & bTimex & vbTab & eTimex & vbTab
    End If
End Sub
Private Sub lstPackSrch_Click()

Dim txtSQL$
Dim error       As String
Dim i           As Integer
Dim bday        As Variant
Dim eday        As Variant
Dim reply       As Variant
Dim flag        As Boolean
Dim bTime       As Variant
Dim eTime       As Variant
Dim bTimex      As String
Dim eTimex      As String
Dim cib         As New clsInputBox
Dim m           As VbMsgBoxResult

    On Error GoTo LPS_ERR

    If lstDateSrch.Visible = True Then
        lstDateSrch.clear
        txtSQL$ = "SELECT DISTINCT start_date, end_date FROM package_price"
        txtSQL$ = txtSQL$ & " WHERE package_id = " & lstPackSrch.ItemData(lstPackSrch.ListIndex) & ""
        txtSQL$ = txtSQL$ & " ORDER BY start_date"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            For i = 0 To RECSET(0).RecordCount - 1
                lstDateSrch.AddItem Format(RECSET(0)("start_date"), gDateFmt)
                lstDateSrch.ItemData(lstDateSrch.NewIndex) = i
                RECSET(0).MoveNext
            Next i
            If lstDateSrch.ListCount > 0 Then
                lstDateSrch.ListIndex = 0
            End If
        End If
    Else
        If lstPackSrch.ListIndex < 0 Then Exit Sub
        With cib
            .BoxCaption = "Tour Joining Day"
            .BoxPromptText = "This package joins the precursor package on day #." & _
                vbCr & vbCr & _
                "Eg. If adding the CN11 you would enter 3 (starts day 3 of the CN13)"
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 1, reply, m
            If m = vbCancel Then GoTo LPS_END
        End With
        offset = CInt(reply)
        With cib
            .BoxCaption = "Variation Package Start Day"
            .BoxPromptText = "Enter the start day of the variation package" & _
                "for the section that relates to this Tour Series." & _
                vbCr & vbCr & _
                "Eg. Adding OQSS to the CN13 Tour Series, start day would be 16."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 1, bday, m
            If m = vbCancel Then GoTo LPS_END
        End With
        With cib
            .BoxCaption = "Variation Package start time"
            .BoxPromptText = "Enter the package start time for this Tour."
            .BoxDataType = ibxTime
            .ShowDataTypeDescription = False
            .InputBoxValue "05:00:00", bTime, m
        End With
        If m = vbCancel Then GoTo LPS_END
        bTimex = Format(bTime, "hh:mm")
        With cib
            .BoxCaption = "Variation Package End Day"
            .BoxPromptText = "Enter the package end day for this Tour."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .InputBoxValue 99, eday, m
            If m = vbCancel Then GoTo LPS_END
        End With
        
        With cib
            .BoxCaption = "Variation Package end time"
            .BoxPromptText = "Enter the package end time for this Tour."
            .BoxDataType = ibxTime
            .ShowDataTypeDescription = False
            .InputBoxValue "22:00:00", eTime, m
        End With
        If m = vbCancel Then GoTo LPS_END
        eTimex = Format(eTime, "hh:mm")
        grdTourSch.row = 1
        grdTourSch.rowsel = grdTourSch.Rows - 1
        grdTourSch.col = 0
        grdTourSch.ColSel = grdTourSch.Cols - 1
        grdTourSch.clip = vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & offset & vbTab & bday & vbTab & eday & vbTab & bTimex & vbTab & eTimex & vbTab
    End If
    
LPS_END:
    Exit Sub
LPS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LPS_END
End Sub
Private Sub txtGroup_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = cv.IntChar(KeyAscii)
End Sub
Private Sub txtGroup_lostfocus(Index As Integer)
    Dim txtSQL$
    Select Case Index:
    Case 0: 'group id
        If Len(Me.Tag) <> 0 Then
            txtSQL$ = "SELECT group_desc from tour where tour_id = " & Me.Tag & " AND group_id = " & txtGroup(0).Text
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtGroup(1).Text = RECSET(0)("group_desc")
            End If
        End If
    End Select
End Sub
Private Sub txtSearch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call flemnu_Click(0)
End Sub

