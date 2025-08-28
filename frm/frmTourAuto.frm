VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmTourAuto 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Create Groups"
   ClientHeight    =   7605
   ClientLeft      =   1575
   ClientTop       =   1215
   ClientWidth     =   8385
   Icon            =   "frmTourAuto.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   8385
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   360
      TabIndex        =   25
      Top             =   840
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtPrefix 
      Height          =   315
      Left            =   4680
      TabIndex        =   23
      Top             =   6240
      Width           =   975
   End
   Begin VB.ComboBox cmbGrp 
      Height          =   315
      Left            =   2280
      TabIndex        =   22
      Top             =   6240
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdPreTour 
      Height          =   735
      Left            =   120
      TabIndex        =   20
      Top             =   2280
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   1296
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      GridLinesUnpopulated=   1
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   8
   End
   Begin VB.OptionButton opt 
      Caption         =   "Per Day"
      Height          =   195
      Index           =   1
      Left            =   4200
      TabIndex        =   13
      Top             =   6720
      Width           =   2655
   End
   Begin VB.OptionButton opt 
      Caption         =   "Per Departure "
      Height          =   195
      Index           =   0
      Left            =   2280
      TabIndex        =   12
      Top             =   6720
      Value           =   -1  'True
      Width           =   1575
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   285
      Index           =   0
      Left            =   2280
      TabIndex        =   8
      Top             =   5880
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   61865987
      CurrentDate     =   36930
   End
   Begin VB.CommandButton cmdMove 
      Caption         =   "Variation"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   250
      Index           =   2
      Left            =   1320
      TabIndex        =   6
      Top             =   1320
      Width           =   1215
   End
   Begin VB.CommandButton cmdMove 
      Caption         =   "Precursor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   250
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   8385
      TabIndex        =   16
      Top             =   7035
      Width           =   8385
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   3
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&OK"
         Height          =   375
         Index           =   1
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   0
         X1              =   0
         X2              =   8350
         Y1              =   15
         Y2              =   15
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000003&
         Index           =   3
         X1              =   0
         X2              =   8350
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Searc&h"
      Height          =   375
      Index           =   0
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtSearch 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   2295
   End
   Begin VB.ListBox lstPackSrch 
      Height          =   1620
      ItemData        =   "frmTourAuto.frx":000C
      Left            =   3840
      List            =   "frmTourAuto.frx":000E
      TabIndex        =   3
      Top             =   360
      Width           =   3615
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   285
      Index           =   1
      Left            =   4200
      TabIndex        =   10
      Top             =   5880
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   61865987
      CurrentDate     =   36930
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdTourAuto 
      Height          =   2055
      Left            =   120
      TabIndex        =   17
      Top             =   3480
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   3625
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      WordWrap        =   -1  'True
      GridLinesFixed  =   1
      GridLinesUnpopulated=   1
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   8
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   195
      Left            =   240
      TabIndex        =   18
      Top             =   3840
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Package ID/Description:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "WithPrefix:"
      Height          =   255
      Index           =   2
      Left            =   3720
      TabIndex        =   21
      Top             =   6240
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "Variation Packages:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   3120
      Width           =   1935
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Create Group Names By:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   11
      Tag             =   "1"
      Top             =   6240
      Width           =   2055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Departing Between:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   7
      Tag             =   "1"
      Top             =   5880
      Width           =   2055
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Precursor Package:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Tag             =   "1"
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   0
      X2              =   8350
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   8350
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Search By Package # or  Package Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   -240
      Width           =   3135
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "And:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   3720
      TabIndex        =   9
      Tag             =   "1"
      Top             =   5880
      Width           =   375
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
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Delete &Precursor Package"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "Delete &Variation Package"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmTourAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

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

Private Sub cmbGrp_Click()

    If cmbGrp.ListIndex = 0 Then
        lbl(3).enabled = False
        txtPrefix.enabled = False
    Else
        lbl(3).enabled = True
        txtPrefix.enabled = True
    End If
    
End Sub

Private Sub cmdMove_Click(Index As Integer)
Dim clp$
Dim bTime As String, eTime As String
Dim bday As String, eday As String
Dim pDate As String
Dim offset As String
Dim txtSQL$
Dim rcds&
Dim error As String
Dim i As Integer

'Dim offset, bDay, eday As Integer

    Select Case Index
        Case 0:     'add precursor tour
            If lstPackSrch.ListIndex < 0 Then Exit Sub
            'check if package has already been added
            'as precursor or variation
            If grdPreTour.TextMatrix(1, 1) = mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) Then
                MsgBox "This package has already been included in the Tour.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            For i = 1 To grdTourAuto.Rows - 1
                If Len(grdTourAuto.TextMatrix(1, 1)) > 0 And grdTourAuto.TextMatrix(i, 1) = mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) Then
                    MsgBox "This package has already been included in the Tour.", vbOKOnly, GetAppTitle
                    Exit Sub
                    End If
            Next i
            
            If Len(grdPreTour.TextMatrix(1, 1)) <= 0 Then
                If btnsel(0).Tag = "1" Then
                    pDate = fGetDate("Please enter the Departure Date for this Precursor Package.", "")
                    If Len(pDate) <= 0 Then
                        Exit Sub
                    End If
                    'pgh mod 1944 - Don't allow duplicate group dates.
                    txtSQL$ = "SELECT DISTINCT group_desc FROM tour WHERE tour_id = " & Me.Tag & " AND group_id > 0"
                    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
                    For i = 1 To rcds&
                       If RECSET(0)("group_desc") = Format(pDate, "ddMMMyy") Then
                          MsgBox "This departure date already exists.", vbOKOnly, GetAppTitle
                          Exit Sub
                       End If
                       RECSET(0).MoveNext
                    Next i
                    
                    dtPick(0).Value = Format(pDate, gDateFmt)
                    dtPick(1).Value = dtPick(0).Value
                End If
                grdPreTour.row = 1
                grdPreTour.rowsel = grdPreTour.Rows - 1
                grdPreTour.col = 0
                grdPreTour.ColSel = grdPreTour.Cols - 1
                
                bday = 1 'start day
                txtSQL$ = "select no_days from package_header where package_id = " & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(0)("no_days")) Then
                        eday = RECSET(0)("no_days") 'end day
                    Else
                        eday = "99"
                    End If
                End If
                txtSQL$ = "select min(start_time) as s_time from package_detail_supplier where start_day = 1 and package_id = " & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(0)("s_time")) Then
                        bTime = Format(RECSET(0)("s_time"), "hh:mm")
                    Else
                        bTime = "08:00"
                    End If
                End If
                txtSQL$ = "select  max(start_time) as e_time from package_detail_supplier, package_header where start_day = package_header.no_days and package_detail_supplier.package_id = package_header.package_id and package_header.package_id = " & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If Not vb6IsNull(RECSET(0)("e_time")) Then
                        eTime = Format(RECSET(0)("e_time"), "hh:mm")
                    Else
                        eTime = "18:00"
                    End If
                End If
                
                grdPreTour.clip = vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & "1" & vbTab & bday & vbTab & eday & vbTab & bTime & vbTab & eTime & vbTab
                cmdMove(0).enabled = False
            End If
        Case 2: 'add variation package
        
'remove previous functionality 'kc TP
'            lstPack(1).AddItem lstPackSrch.List(lstPackSrch.ListIndex) & "|" & lstNum.List(lstNum.ListIndex)
'            lstPack(1).ItemData(lstPack(1).NewIndex) = Mid(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1)
'            If lstPack(1).ListIndex < 0 Then Exit Sub
'            If lstPack(1).ListCount <= 0 Then Exit Sub
'            lstPack(1).RemoveItem lstPack(1).ListIndex
'kc TP
            'fill lines in grid
            'default day ranges to begin and end days of variation - this should
            
            If lstPackSrch.ListIndex < 0 Then Exit Sub
            
            'check if package has already been added
            'as precursor or variation
            If grdPreTour.TextMatrix(1, 1) = mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) Then
                MsgBox "This package has already been included in the Tour.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            For i = 1 To grdTourAuto.Rows - 1
                If Len(grdTourAuto.TextMatrix(i, 1)) > 0 And grdTourAuto.TextMatrix(i, 1) = mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) Then
                    MsgBox "This package has already been included in the Tour.", vbOKOnly, GetAppTitle
                    Exit Sub
                    End If
            Next i
            
            lbl(0).Tag = ""
            lbl(1).Tag = ""
            lbl(2).Tag = ""
            lbl(3).Tag = ""
            lbl(4).Tag = ""
           
            LoadVBForm frmAddTourVar
            frmAddTourVar.Tag = mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1)
            frmAddTourVar.Show vbModal
            
            offset = lbl(0).Tag
            bday = lbl(1).Tag
            bTime = lbl(2).Tag
            eday = lbl(3).Tag
            eTime = lbl(4).Tag
            If (Len(offset) < 1 Or _
                Len(bday) < 1 Or _
                Len(bTime) < 1 Or _
                Len(eday) < 1 Or _
                Len(eTime) < 1) And _
                lbl(7).Tag <> "x" Then
                Call MsgBox("Incomplete information.  Cannot add variation package.", vbOKOnly, GetAppTitle)
                Exit Sub
            ElseIf lbl(7).Tag = "x" Then
                Exit Sub
                lbl(7).Tag = "" 'ensure tag cleared
            Else
                lbl(7).Tag = "" 'ensure tag cleared
            End If

            If grdTourAuto.TextMatrix(1, 1) = "" Then
                grdTourAuto.row = 1
                grdTourAuto.rowsel = grdTourAuto.Rows - 1
                grdTourAuto.col = 0
                grdTourAuto.ColSel = grdTourAuto.Cols - 1
                grdTourAuto.clip = vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & offset & vbTab & bday & vbTab & eday & vbTab & bTime & vbTab & eTime & vbTab
            Else
                grdTourAuto.AddItem vbTab & mId(lstPackSrch.List(lstPackSrch.ListIndex), 1, InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-") - 1) & vbTab & Trim$(Right$(lstPackSrch.List(lstPackSrch.ListIndex), Len(lstPackSrch.List(lstPackSrch.ListIndex)) - InStr(1, lstPackSrch.List(lstPackSrch.ListIndex), "-"))) & vbTab & offset & vbTab & bday & vbTab & eday & vbTab & bTime & vbTab & eTime & vbTab, grdTourAuto.Rows
            End If
            If grdTourAuto.Rows <= 1 Then
                grdTourAuto.Rows = 2
            End If
            grdTourAuto.ExpandAll
        Case 3: 'remove additional package
            If grdTourAuto.rowsel > grdTourAuto.FixedRows Then
                grdTourAuto.RemoveItem grdTourAuto.rowsel
            Else
                grdTourAuto.clear 'grdTourAuto.RowSel
            End If
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim j As Integer 'j = rows
Dim sPack As String, sNum As String
Dim sBDay As String, sEDay As String
Dim sBTime As String, sETime As String
Dim num As Integer

    Select Case Index
    Case 0: 'search
        lstPackSrch.clear
        If Len(txtSearch.Text) > 0 Then
            If IsNumeric(Trim$(txtSearch.Text)) = True Then 'open
                txtSQL$ = "SELECT DISTINCT package_id, pckg_description"
                txtSQL$ = txtSQL$ & " FROM package_header WHERE package_id = " & Trim$(txtSearch.Text)
                'KC don't select subpackages
                txtSQL$ = txtSQL$ & " AND pckg_type <>1"
                
            Else 'find
                txtSQL$ = "SELECT DISTINCT package_id, pckg_description"
                txtSQL$ = txtSQL$ & " FROM package_header WHERE pckg_description LIKE '%" & Trim$(FixQuote(txtSearch.Text)) & "%'"
                'KC don't select subpackages
                txtSQL$ = txtSQL$ & " AND pckg_type <>1"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
                Exit Sub
            Else
                For i = 0 To RECSET(0).RecordCount - 1
                    lstPackSrch.AddItem RECSET(0)("package_id") & " - " & RECSET(0)("pckg_description")
                    lstPackSrch.ItemData(lstPackSrch.NewIndex) = RECSET(0)("package_id")
                    RECSET(0).MoveNext
                Next i
                If lstPackSrch.ListCount > 0 Then
                    lstPackSrch.ListIndex = 0
                End If
            End If
        Else
            MsgBox "Please enter package number or description for a search", vbOKOnly, GetAppTitle
            txtSearch.SetFocus
            Exit Sub
        End If
        
    Case 1: 'add
        If Len(grdPreTour.TextMatrix(1, 1)) <= 0 Then
            Call MsgBox("Ensure a Precursor Tour has been entered.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        gCHANGE = True
        Call grdTourAuto_LeaveCell
        frmTourDep.btnsel(0).Tag = grdPreTour.TextMatrix(1, 1)
        sPack = ""
        sNum = "" 'kc initalise offset
        sBDay = "" 'kc initialise start day
        sEDay = "" 'kc initialise end day
        sBTime = "" 'kc initialise start time
        sETime = "" 'kc initialise end time
        'point to first row of grid
     
        j = grdTourAuto.FixedRows
        'put a check in here for any variations
        'if no variations then issue message, use
        'add package/departure date option
        For j = grdTourAuto.FixedRows To grdTourAuto.Rows - 1 'Each record in the recordset represents a Row in the Grid
            If Len(grdTourAuto.TextMatrix(j, 1)) > 0 Then
                sPack = sPack & grdTourAuto.TextMatrix(j, 1) & " ,"
                num = grdTourAuto.TextMatrix(j, 3)
                If num > 0 Then     'kc if number positive
                    num = num - 1   'subtract one so addiition to date is accurate
                End If
                sNum = sNum & num & " ," 'get offset for each package
                sBDay = sBDay & grdTourAuto.TextMatrix(j, 4) & " ,"
                sEDay = sEDay & grdTourAuto.TextMatrix(j, 5) & " ,"
                sBTime = sBTime & grdTourAuto.TextMatrix(j, 6) & " ,"
                sETime = sETime & grdTourAuto.TextMatrix(j, 7) & " ,"
            End If
        Next j
'kc replace with grid reference
'        For i = 0 To lstPack(1).ListCount - 1
'            sPack = sPack & lstPack(1).ItemData(i) & " ,"
'            num = Mid(lstPack(1).List(i), InStr(lstPack(1).List(i), "|") + 1, (Len(lstPack(1).List(i)) + 1 - InStr(lstPack(1).List(i), "|")))
'            If num > 0 Then     'kc if number positive
'                num = num - 1   'subtract one so addiition to date is accurate
'            End If
'            sNum = sNum & num & " ," 'get offset for each package
'        Next i
'kc end replace
        If Len(sPack) > 0 Then
            sPack = mId(sPack, 1, Len(sPack) - 2)   'remove last comma
            sNum = mId(sNum, 1, Len(sNum) - 2)      'kc remove last comma
            sBDay = mId(sBDay, 1, Len(sBDay) - 2)   'kc remove last comma
            sEDay = mId(sEDay, 1, Len(sEDay) - 2)   'kc remove last comma
            sBTime = mId(sBTime, 1, Len(sBTime) - 2)   'kc remove last comma
            sETime = mId(sETime, 1, Len(sETime) - 2)   'kc remove last comma
            frmTourDep.btnsel(2).Tag = sPack
            frmTourDep.grdPack.Tag = sNum           'kc store offsets
            frmTourDep.Line1(0).Tag = sBDay         'kc store start days
            frmTourDep.Line1(1).Tag = sEDay         'kc store end days
            frmTourDep.Line1(2).Tag = sBTime        'kc store end days
            frmTourDep.Line1(3).Tag = sETime        'kc store end days
        End If
        frmTourDep.txtID.Tag = Format(dtPick(0).Value, gDateFmt)
        frmTourDep.txtItem.Tag = Format(dtPick(1).Value, gDateFmt)
        frmTourDep.Fra(1).Tag = txtPrefix.Text
        Unload frmTourAuto
    Case 2: 'dash
    
    Case 3: 'close
        gCHANGE = False
        Unload frmTourAuto
        
    End Select
    
End Sub

Private Sub Form_Activate()
    
    On Error Resume Next
    'UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    'If Not prvRead Then
    '    Unload Me
    '    Exit Sub
    'End If
    
    Me.flemnu(1).enabled = True
    Me.mnu(1).enabled = True
    
    If Loading = True And btnsel(0).Tag = "1" Then     'if add group
        dtPick(0).enabled = False   'disable date range
        dtPick(1).enabled = False   'selection
        opt(0).enabled = False      'disable per departure/
        opt(1).enabled = False      'per day selection
    End If

    Loading = False
    
End Sub

Private Sub Form_Load()
    
    Loading = True
    cmbGrp.AddItem "Number"
    cmbGrp.ItemData(cmbGrp.NewIndex) = 0
    cmbGrp.AddItem "Date"
    cmbGrp.ItemData(cmbGrp.NewIndex) = 1
    cmbGrp.ListIndex = 0
    lbl(3).enabled = False
    txtPrefix.enabled = False
    
    'set up grdPreTour headings and column widths

    grdPreTour.ColWidth(0) = 0         'blank for loadHGrid
    grdPreTour.ColWidth(1) = 800       'package ID
    grdPreTour.ColWidth(2) = 2600      'package description
    grdPreTour.ColWidth(3) = 800       'offset
    grdPreTour.ColWidth(4) = 800       'start day (joining day/time)
    grdPreTour.ColWidth(5) = 1000       'end day (leaving day/time)
    grdPreTour.ColWidth(6) = 1000       'start time
    grdPreTour.ColWidth(7) = 1000       'end time
    grdPreTour.row = 0
    grdPreTour.rowsel = grdPreTour.Rows - 1
    grdPreTour.col = 0
    grdPreTour.ColSel = grdPreTour.Cols - 1
    grdPreTour.clip = vbTab & "Package ID" & vbTab & "Package Description" & vbTab & "Offset" & vbTab & "Start Day" & vbTab & "Leave Day" & vbTab & "Start Time" & vbTab & "Leave Time"
    grdPreTour.ColSel = 0
    
    'set up grdTourAuto headings and column widths

    grdTourAuto.ColWidth(0) = 0         'blank for loadHGrid
    grdTourAuto.ColWidth(1) = 800       'package ID
    grdTourAuto.ColWidth(2) = 2600      'package description
    grdTourAuto.ColWidth(3) = 800       'offset
    grdTourAuto.ColWidth(4) = 800       'start day (joining day/time)
    grdTourAuto.ColWidth(5) = 1000       'end day (leaving day/time)
    grdTourAuto.ColWidth(6) = 1000       'start time
    grdTourAuto.ColWidth(7) = 1000       'end time
    grdTourAuto.row = 0
    grdTourAuto.rowsel = grdTourAuto.Rows - 1
    grdTourAuto.col = 0
    grdTourAuto.ColSel = grdTourAuto.Cols - 1
    grdTourAuto.clip = vbTab & "Package ID" & vbTab & "Package Description" & vbTab & "Offset" & vbTab & "Start Day" & vbTab & "Leave Day" & vbTab & "Start Time" & vbTab & "Leave Time"
    grdTourAuto.ColSel = 0

End Sub
Private Sub grdTourAuto_Click()
    grdTourAuto_EnterCell
End Sub
Private Sub grdTourAuto_EnterCell()

    If Loading Then Exit Sub
    
    If grdTourAuto.col > 5 And grdTourAuto.row > 0 Then
        txtItem.Visible = True
'kctest        txtItem.Move grdTourAuto.Left + grdTourAuto.CellLeft, grdTourAuto.Top + grdTourAuto.CellTop, grdTourAuto.CellWidth, grdTourAuto.CellHeight
        txtItem.Left = grdTourAuto.CellLeft + grdTourAuto.Left
        txtItem.height = grdTourAuto.cellheight - 10
        txtItem.Top = grdTourAuto.CellTop + grdTourAuto.Top
        txtItem.width = grdTourAuto.cellwidth - 10
'
        txtItem.Text = CStr(grdTourAuto.Text)
        txtItem.SetFocus
        txtItem.ZOrder 0
    ElseIf grdTourAuto.col > 2 And grdTourAuto.row > 0 Then
        txtItem.Visible = True
'kctest        txtItem.Move grdTourAuto.Left + grdTourAuto.CellLeft, grdTourAuto.Top + grdTourAuto.CellTop, grdTourAuto.CellWidth, grdTourAuto.CellHeight
        txtItem.Left = grdTourAuto.CellLeft + grdTourAuto.Left
        txtItem.height = grdTourAuto.cellheight - 10
        txtItem.Top = grdTourAuto.CellTop + grdTourAuto.Top
        txtItem.width = grdTourAuto.cellwidth - 10
'
        txtItem.Text = grdTourAuto.Text
        txtItem.SetFocus
        txtItem.ZOrder 0
    Else
        txtItem.ZOrder 1
    End If
    
End Sub

Private Sub grdTourAuto_LeaveCell()
Dim i As Integer

    If Loading Then Exit Sub
    
    If grdTourAuto.col > 2 And grdTourAuto.row > 0 Then
        If grdTourAuto.Text <> txtItem.Text Then
            If IsNumeric(txtItem.Text) And grdTourAuto.col < 6 Then
                grdTourAuto.Text = txtItem.Text
            ElseIf InStr(txtItem.Text, ":") And grdTourAuto.col > 5 Then
                grdTourAuto.Text = txtItem.Text
            Else
                grdTourAuto.Text = 0
            End If
            grdTourAuto.CellAlignment = flexAlignRightCenter
            gCHANGE = True
        End If
        txtItem.ZOrder 1
    End If
    
End Sub
Private Sub grdTourAuto_Scroll()
    txtItem.ZOrder 1
End Sub
Private Sub lstPackSrch_Click()
Dim txtSQL$

    'lstDateSrch.Clear
'    txtSQL$ = "SELECT DISTINCT start_date, end_date FROM package_price"
'    txtSQL$ = txtSQL$ & " WHERE package_id = " & lstPackSrch.ItemData(lstPackSrch.ListIndex) & ""
'    txtSQL$ = txtSQL$ & " ORDER BY start_date"
'    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
'        For i = 0 To RECSET(0).RecordCount - 1
'            lstDateSrch.AddItem Format(RECSET(0)("start_date"), gDateFmt)
'            lstDateSrch.ItemData(lstDateSrch.NewIndex) = i
'            RECSET(0).MoveNext
'        Next i
'        If lstDateSrch.ListCount > 0 Then
'            lstDateSrch.ListIndex = 0
'        End If
'    End If
    
End Sub
Private Sub grdTourAuto_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdTourAuto.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub
Private Sub grdPreTour_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdPreTour.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim pckg As String
Dim clp$
        Select Case Index
        Case 0:   'delete precursor tour
            If Len(grdPreTour.TextArray(grdPreTour.row * grdPreTour.Cols + 1)) <= 0 Or grdPreTour.row = 0 Then Exit Sub
            If MsgBox("Are you sure you want to DELETE the precursor package: " & grdPreTour.TextArray(grdPreTour.row * grdPreTour.Cols + 1) & "?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If

            If grdPreTour.row <= 0 Then Exit Sub

            For i = grdPreTour.row To grdPreTour.rowsel
                If grdPreTour.Rows = grdPreTour.FixedRows + 1 Then
                    grdPreTour.Rows = grdPreTour.FixedRows + 2
                    'grdPreTour.RemoveItem (i) '(grdPreTour.Row)
                    clp$ = vbTab & "Package ID" & vbTab & "Package Description" & vbTab & "Offset" & vbTab & "Start Day" & vbTab & "Leave Day" & vbTab & "Start Time" & vbTab & "Leave Time"
                    Call CLEARHGrid(grdPreTour, clp$)
                    'lstDate.RemoveItem lstDate.ListIndex
                    'lstDate.ListIndex = 0
                Else
                    grdPreTour.RemoveItem (grdPreTour.row)
                End If
            Next i
            grdPreTour.Rows = 2
            grdPreTour.row = 1
            grdPreTour.col = 1
            cmdMove(0).enabled = True
            
        Case 1:   'delete variation tour
            If Len(grdTourAuto.TextArray(grdTourAuto.row * grdTourAuto.Cols + 1)) <= 0 Or grdTourAuto.row = 0 Then Exit Sub
            pckg = Trim$(grdTourAuto.TextArray(grdTourAuto.row * grdTourAuto.Cols + 1))
            For i = grdTourAuto.row + 1 To grdTourAuto.rowsel
                pckg = pckg & ", " & Trim$(grdTourAuto.TextArray(i * grdTourAuto.Cols + 1))
            Next i
            If MsgBox("Are you sure you want to DELETE the selected variations " & pckg & "?", vbYesNo, GetAppTitle) = vbNo Then
                Exit Sub
            End If

            If grdTourAuto.row <= 0 Then Exit Sub

            For i = grdTourAuto.row To grdTourAuto.rowsel
                If grdTourAuto.Rows = grdTourAuto.FixedRows + 1 Then
                    grdTourAuto.Rows = grdTourAuto.FixedRows + 2
                    grdTourAuto.RemoveItem (i)
                    'lstDate.RemoveItem lstDate.ListIndex
                    'lstDate.ListIndex = 0
                Else
                    grdTourAuto.RemoveItem (i)
                End If
            Next i
            
            If grdTourAuto.Rows < 2 Then
                grdTourAuto.Rows = 2
            Else
                grdTourAuto.Rows = grdTourAuto.Rows + 1
            End If
            grdTourAuto.row = 1
            grdTourAuto.col = 1
            
        End Select
        
End Sub
Private Sub txtSearch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call flemnu_Click(0)
    End If
End Sub
