VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddInvDep 
   Caption         =   "Build Coach Inventory"
   ClientHeight    =   7290
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   9300
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   9300
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkPrintRel 
      Alignment       =   1  'Right Justify
      Caption         =   "Print on Release Report"
      Height          =   375
      Left            =   4080
      TabIndex        =   55
      Top             =   2040
      Width           =   1575
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1440
      TabIndex        =   48
      Text            =   "cmbDept"
      Top             =   1920
      Width           =   2295
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1440
      TabIndex        =   47
      Text            =   "cmbOffice"
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Frame Frame3 
      Caption         =   "Allotment Details"
      Height          =   3135
      Left            =   5040
      TabIndex        =   27
      Top             =   3480
      Width           =   3975
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   10
         Left            =   1680
         TabIndex        =   53
         Top             =   1380
         Width           =   1815
      End
      Begin VB.ComboBox cmbStat 
         Height          =   315
         Left            =   1680
         TabIndex        =   33
         Text            =   "cmbStat"
         Top             =   2460
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Enabled         =   0   'False
         Height          =   285
         Index           =   5
         Left            =   1680
         TabIndex        =   32
         Text            =   "0"
         Top             =   2100
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   4
         Left            =   1680
         TabIndex        =   31
         Top             =   1740
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   3
         Left            =   1680
         TabIndex        =   30
         Top             =   1035
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   2
         Left            =   1680
         TabIndex        =   29
         Top             =   675
         Width           =   1815
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   28
         Top             =   315
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Groups Allotment"
         Height          =   255
         Index           =   19
         Left            =   360
         TabIndex        =   54
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Status"
         Height          =   255
         Index           =   15
         Left            =   360
         TabIndex        =   39
         Top             =   2460
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Allotment Sold"
         Height          =   255
         Index           =   14
         Left            =   360
         TabIndex        =   38
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Single Allotment"
         Height          =   255
         Index           =   13
         Left            =   360
         TabIndex        =   37
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Current Allotment"
         Height          =   255
         Index           =   12
         Left            =   360
         TabIndex        =   36
         Top             =   1035
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Original Allotment"
         Height          =   255
         Index           =   11
         Left            =   360
         TabIndex        =   35
         Top             =   675
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Days"
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   34
         Top             =   315
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Select Departure Dates For:"
      Height          =   975
      Left            =   120
      TabIndex        =   24
      Top             =   2400
      Width           =   3615
      Begin VB.OptionButton optType 
         Caption         =   "From Tour"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   26
         Top             =   480
         Width           =   1695
      End
      Begin VB.OptionButton optType 
         Caption         =   "Manually"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   25
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Inventory"
      Height          =   3255
      Left            =   3840
      TabIndex        =   13
      Top             =   120
      Width           =   5295
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   7
         Left            =   1560
         TabIndex        =   59
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         Caption         =   "Release Type:"
         Height          =   735
         Left            =   3240
         TabIndex        =   56
         Top             =   1440
         Width           =   1935
         Begin VB.OptionButton optRel 
            Caption         =   "%"
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   58
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optRel 
            Caption         =   "#"
            Height          =   375
            Index           =   1
            Left            =   1080
            TabIndex        =   57
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Cutoff Type:"
         Height          =   615
         Left            =   3240
         TabIndex        =   46
         Top             =   720
         Width           =   1935
         Begin VB.OptionButton optCut 
            Caption         =   "Final"
            Height          =   255
            Index           =   1
            Left            =   1080
            TabIndex        =   52
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optCut 
            Caption         =   "Prelim"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   51
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   3360
         TabIndex        =   8
         Top             =   2775
         Width           =   495
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   8
         Left            =   1560
         TabIndex        =   7
         Top             =   2760
         Width           =   1695
      End
      Begin VB.ComboBox cmbRelease 
         Height          =   315
         Left            =   1560
         TabIndex        =   6
         Text            =   "cmbRelease"
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox txt 
         Height          =   285
         Index           =   6
         Left            =   1560
         TabIndex        =   5
         Top             =   885
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   300
         Index           =   1
         Left            =   3720
         TabIndex        =   4
         Top             =   337
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   165937155
         CurrentDate     =   37105
      End
      Begin MSComCtl2.DTPicker DTPick 
         Height          =   300
         Index           =   0
         Left            =   1560
         TabIndex        =   3
         Top             =   337
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   165937155
         CurrentDate     =   37105
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Release %"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   60
         Top             =   1575
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Supplier"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   18
         Top             =   2775
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Release Action"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   17
         Top             =   2430
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Cutoff Days"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   16
         Top             =   900
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "to"
         Height          =   255
         Index           =   4
         Left            =   3360
         TabIndex        =   15
         Top             =   360
         Width           =   255
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Dates Available"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   14
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   9
      Left            =   1440
      TabIndex        =   1
      Top             =   600
      Width           =   2295
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Build"
      Height          =   375
      Index           =   0
      Left            =   6600
      TabIndex        =   9
      Top             =   6840
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   7920
      TabIndex        =   10
      Top             =   6840
      Width           =   1215
   End
   Begin VB.ComboBox cmbInv 
      Height          =   315
      Left            =   1440
      TabIndex        =   2
      Top             =   960
      Width           =   2295
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1440
      MaxLength       =   20
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
   Begin VB.Frame Frame4 
      Caption         =   "Allotment Dates"
      Height          =   3135
      Index           =   0
      Left            =   120
      TabIndex        =   19
      Top             =   3480
      Width           =   4815
      Begin VB.ListBox lstdep 
         Height          =   2400
         Left            =   120
         MultiSelect     =   1  'Simple
         TabIndex        =   23
         Top             =   480
         Width           =   1695
      End
      Begin MSComCtl2.MonthView cal 
         Height          =   2370
         Left            =   1920
         TabIndex        =   22
         Top             =   480
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   -2147483633
         Appearance      =   1
         StartOfWeek     =   165937154
         CurrentDate     =   37105
      End
      Begin VB.Label lbl 
         Caption         =   "Departure Dates"
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Tour Dates"
      Height          =   3135
      Index           =   1
      Left            =   120
      TabIndex        =   40
      Top             =   3480
      Width           =   4815
      Begin VB.ListBox lstGroup 
         Height          =   2535
         Left            =   2880
         Style           =   1  'Checkbox
         TabIndex        =   43
         Top             =   480
         Width           =   1815
      End
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   960
         TabIndex        =   42
         Text            =   "cmbTour"
         Top             =   840
         Width           =   1215
      End
      Begin VB.ComboBox cmbSeason 
         Height          =   315
         Left            =   960
         TabIndex        =   41
         Text            =   "cmbSeason"
         Top             =   480
         Width           =   1230
      End
      Begin VB.Label lbl 
         Caption         =   "Tour"
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   45
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Season"
         Height          =   255
         Left            =   240
         TabIndex        =   44
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department"
      Height          =   255
      Index           =   18
      Left            =   120
      TabIndex        =   50
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office"
      Height          =   255
      Index           =   17
      Left            =   120
      TabIndex        =   49
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   9600
      Y1              =   6735
      Y2              =   6735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   9600
      Y1              =   6720
      Y2              =   6720
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Description"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   12
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Allotment Prefix"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   240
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
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Departure Dates"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Departure Dates"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAddInvDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer
Dim txtSQL$

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub

Private Sub cal_Click()
Dim i As Integer

    If lstDep.ListCount > 0 Then
        For i = 0 To lstDep.ListCount - 1
            If lstDep.List(i) = Format(cal.Value, "d MMM yyyy") Then
                lstDep.ListIndex = i
                Exit For
            End If
        Next i
    End If
    
End Sub

Private Sub cal_DateDblClick(ByVal DateDblClicked As Date)
    Call optmnu_Click(0)
End Sub
Private Sub cmbOffice_Click()
Dim txtSQL$

    If Loading Then Exit Sub
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
End Sub
Private Sub Command1_Click()

    LoadVBForm frmFindRefSel
    gCHANGE = False
    frmFindRefSel.optRef(1).Value = True
    frmFindRefSel.Show vbModal
    If gCHANGE = True Then
        lbl(14).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)    'supplier_id
        txt(8).Text = frmFindRefSel.grdRef.TextMatrix(frmFindRefSel.grdRef.row, 1)  'supplier name
    End If
    Unload frmFindRefSel

End Sub
Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, inv_type$
Dim character As String
Dim j   As Integer
Dim x   As Integer
Dim y As Integer
Dim BeginDayRange   As Integer
Dim EndDayRange As Integer
Dim daylist As Collection
Dim strtemp As String               'temp storage space for building numbers
Dim hyphenencountered As Boolean    ' you'll see why you need this
Dim day As Variant                  'day in list
Dim counter As Variant
Dim difference As Variant              'suffix in allotment_id
Dim tempdate As String
Dim flag As Boolean
Dim addDate&
Dim release As String
Dim cutoff As Integer
Dim printRel As Integer

    Select Case Index
    Case 0:     'Save
        'Verify name exists
        If cmbInv.ListIndex <= 0 Then
            Call MsgBox("Please select an Inventory Pool", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If txt(0).Text = "" Then
            Call MsgBox("Please enter an Allotment ID", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If CalcLen(Me.txt(8)) < 1 Then
            MsgBox "Please select a supplier.", vbInformation, GetAppTitle
            Exit Sub
        End If
        If txt(9).Text = "" Then
            Call MsgBox("Please enter an Allotment Description", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If IsNumeric(txt(6).Text) = False Then
            Call MsgBox("Please enter a valid cutoff day", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If IsNumeric(txt(7).Text) = False Then
            Call MsgBox("Please enter a release quantity", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If lstGroup.ListCount < 1 And lstDep.ListCount < 1 Then
            Call MsgBox("Please enter a date or group", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Len(txt(2).Text) < 1 Then
            Call MsgBox("Please enter a Current Allotment", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Len(txt(4).Text) < 1 Then
            Call MsgBox("Please enter a Single Allotment", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If CInt(txt(2).Text) < CInt(txt(4).Text) Then    'if current allotment not greater than or equal to single allotment
            Call MsgBox("Current allotment must be greater than or equal to Singles allotment", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Len(txt(10).Text) < 1 Then txt(10).Text = "0"
        'pgh 21.03.2006
        txtSQL$ = "SELECT status_code FROM inventory_status WHERE status_id = " & cmbStat.ItemData(cmbStat.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbStat.Tag = RECSET(0)("status_code")
        End If
        
        If optRel(0).Value = True Then
            release = "%"
        Else
            release = "#"
        End If
        
        If optCut(0).Value = True Then
            cutoff = 0
        Else
            cutoff = 1
        End If
        
        If chkPrintRel.Value = vbChecked Then
            printRel = 1
        Else
            printRel = 0
        End If

        'Set inventory type
        inv_type$ = "A"
    
        Set daylist = New Collection
        'parse txt(1).text (day) for commas and dashes
        If txt(1).Text = "" Then
            Call MsgBox("Please enter days to create inventory for", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        For y = 1 To Len(txt(1).Text) + 1
            character = mId(txt(1).Text, y, 1)
            If y = Len(txt(1).Text) + 1 Then
                character = ","     'ensure last item processed
            End If
            Select Case (character)
            Case ","
                If hyphenencountered Then
                      hyphenencountered = False     'you're now processing a string "xx-yy" format
                      For x = (daylist.item(daylist.count) + 1) To CInt(strtemp)
                        daylist.Add (x)
                      Next x
                Else
                     daylist.Add (CInt(strtemp))
                End If
                strtemp = ""
            Case "-"
                hyphenencountered = True
                daylist.Add (CInt(strtemp))
                strtemp = ""
            Case Else
                If Not IsNumeric(character) Then
                    'GoTo error_processing   'raise a validation error back to                 user
                    Call MsgBox("Invalid day numbers input", vbOKOnly, GetAppTitle)
                    Exit Sub
                Else
                    strtemp = strtemp + character
                End If
            End Select
        Next y
        'UPDATE INVENTORY
        
        If lstDep.ListCount = 0 And lstGroup.ListCount = 0 Then
            Call MsgBox("Please enter a Departure Date", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        'pgh 21.03.2006
        txtSQL$ = "SELECT status_code FROM inventory_status WHERE status_id = " & cmbRelease.ItemData(cmbRelease.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbRelease.Tag = RECSET(0)("status_code")
        End If
        
        addDate& = False
        For j = 0 To lstDep.ListCount - 1
            difference = daylist(1)     'day counter defaults of first day in list
            For Each day In daylist
                counter = day - difference + 1
                If Len(counter) = 1 Then
                    counter = "0" & counter
                End If
                If j = 0 Then   'Insert Inventory record only for first departure
                    'Begin Transaction
                    gDB.BeginTrans
                    txtSQL$ = "INSERT INTO inventory (inventory_id, description, allotment_id, begin_date, end_date, cutoff_days, creator_id, creation_date, release_no, release_action, release_begin_date, release_end_date, inv_type, supplier_id, office_id, department_id, cutoff_type, release_type, print_rel, shipID, categoryID, threshold, book_cabin) VALUES (" & cmbInv.ItemData(cmbInv.ListIndex) & ",'" & txt(9).Text & "','" & txt(0).Text & "-" & counter & " ', '" & Format(dtPick(0).Value, gDateFmt) & "','" & Format(dtPick(1).Value, gDateFmt) & "'," & txt(6).Text & ",'" & FixQuote(gUSRID) & "', Getdate() ," & txt(7).Text / 100 & ",'" & cmbRelease.Tag & "','" & Format(DateAdd("d", -Int(txt(6).Text), dtPick(0).Value), gDateFmt) & "','" & Format(DateAdd("d", -Int(txt(6).Text), dtPick(1).Value), gDateFmt) & "','" & inv_type$ & "','" & lbl(14).Tag & "'," & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & cmbDept.ItemData(cmbDept.ListIndex) & ", " & cutoff & ",'" & release & "', " & printRel & ", 0,0,0,0)"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    Else
                        'UPDATE INVENTORY_DETAIL
                        txtSQL$ = "INSERT INTO inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, groups_allotment, allotment_single, allotment_single_sold, on_waitlist) VALUES('" & txt(0).Text & "-" & counter & "', DateAdd(d, " & day - 1 & ", '" & Format(lstDep.List(j), gDateFmt) & "')," & txt(2).Text & "," & txt(3).Text & "," & txt(5).Text & ",'" & cmbStat.Tag & "'," & txt(10).Text & "," & txt(4).Text & ",0,0)"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        addDate& = True
                    End If
                    'Save transaction
                    gDB.CommitTrans
                Else    'inventory record has already been created
                    'UPDATE INVENTORY_DETAIL
                    txtSQL$ = "INSERT INTO inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, groups_allotment, allotment_single, allotment_single_sold, on_waitlist) VALUES('" & txt(0).Text & "-" & counter & "', DateAdd(d, " & day - 1 & ", '" & Format(lstDep.List(j), gDateFmt) & "')," & txt(2).Text & "," & txt(3).Text & "," & txt(5).Text & ",'" & cmbStat.Tag & "'," & txt(10).Text & "," & txt(4).Text & ",0,0)"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        Exit Sub
                    End If
                    addDate& = True
                End If
            Next day
        Next j
        flag = False
        For j = 1 To lstGroup.ListCount - 1
            If lstGroup.Selected(j) = True Or lstGroup.Selected(0) = True Then
                If Len(lstGroup.List(j)) = 9 Then
                    tempdate = Right$(lstGroup.List(j), 7)
                ElseIf Len(lstGroup.List(j)) = 7 Then
                    tempdate = lstGroup.List(j)
                Else
                    Call MsgBox("There is a problem using Tour Dates to create inventory. Please check the Tour or create dates manually.", vbOKOnly, GetAppTitle)
                End If
                'difference = daylist(1)     'day counter defaults of first day in list
                For Each day In daylist
                    counter = day '- difference + 1
                    If Len(counter) = 1 Then
                        counter = "0" & counter
                    End If
                    If flag = False Then   'Insert Inventory record only for first departure
                        'Begin Transaction
                        gDB.BeginTrans
                        txtSQL$ = "INSERT INTO inventory (inventory_id, description, allotment_id, begin_date, end_date, cutoff_days, creator_id, creation_date, release_no, release_action, release_begin_date, release_end_date, inv_type, supplier_id, office_id, department_id, cutoff_type, release_type, print_rel, shipID, categoryID, threshold, book_cabin) VALUES (" & cmbInv.ItemData(cmbInv.ListIndex) & ",'" & txt(9).Text & "','" & txt(0).Text & "-" & counter & " ', '" & Format(dtPick(0).Value, gDateFmt) & "','" & Format(dtPick(1).Value, gDateFmt) & "'," & txt(6).Text & ",'" & FixQuote(gUSRID) & "', Getdate() ," & txt(7).Text / 100 & ",'" & cmbRelease.Tag & "','" & Format(DateAdd("d", -Int(txt(6).Text), dtPick(0).Value), gDateFmt) & "','" & Format(DateAdd("d", -Int(txt(6).Text), dtPick(1).Value), gDateFmt) & "','" & inv_type$ & "','" & lbl(14).Tag & "'," & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & cmbDept.ItemData(cmbDept.ListIndex) & ", " & cutoff & ",'" & release & "'," & printRel & ",0,0,0,0)"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        Else
                           'UPDATE INVENTORY_DETAIL
                            txtSQL$ = "INSERT INTO inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, groups_allotment, allotment_single, allotment_single_sold, on_waitlist) VALUES('" & txt(0).Text & "-" & counter & "', DateAdd(d, " & day - 1 & ", '" & Format(tempdate, gDateFmt) & "')," & txt(2).Text & "," & txt(3).Text & "," & txt(5).Text & ",'" & cmbStat.Tag & "'," & txt(10).Text & "," & txt(4).Text & ",0,0)"
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                            addDate& = True
                        End If
                        'Save transaction
                        gDB.CommitTrans
                        
                    Else    'inventory record has already been created
                        'UPDATE INVENTORY_DETAIL
                        txtSQL$ = "INSERT INTO inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, groups_allotment, allotment_single, allotment_single_sold, on_waitlist) VALUES('" & txt(0).Text & "-" & counter & "', DateAdd(d, " & day - 1 & ", '" & Format(tempdate, gDateFmt) & "')," & txt(2).Text & "," & txt(3).Text & "," & txt(5).Text & ",'" & cmbStat.Tag & "'," & txt(10).Text & "," & txt(4).Text & ",0,0)"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            Exit Sub
                        End If
                        addDate& = True
                    End If
                Next day
                flag = True
            End If
        Next j
        If addDate& = False Then
            Call MsgBox("Please enter a Departure Date", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        Call MsgBox("Data successfully saved", vbOKOnly, "Inventory")

     Case 2:     'Close
        Unload Me
        
    End Select
         
End Sub
Private Sub cmbRelease_Click()
    If Loading Then Exit Sub
    
    flemnu(0).enabled = True
    
End Sub

Private Sub Form_Activate()
    Loading = False
End Sub

Private Sub Form_Load()
'KC MOD TP  1/8/01
'New form
'This form is designed to allow the creation of
'inventory given a begin date and a duration.
'It assumes that there are no relevant release date
'rules, there are no singles sold, and that the allotment
'is consistent for the duration.

Dim i As Integer
Dim txtSQL$

    Loading = True
    
    'center form on screen
    Me.Move 700, 700
    
    flemnu(0).enabled = False
    dtPick(0).Value = Now
    dtPick(1).Value = Now
    cal.Value = dtPick(0)
            
    'load Inventory Pool box
    txtSQL$ = "SELECT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox_wText(cmbInv, txtSQL$, 0, "(None)")
    
    'load release action box
    txtSQL$ = "SELECT status_id, status_desc FROM inventory_status WHERE status_id <> 1"
    Call LoadBox(cmbRelease, txtSQL$, 1)    'pgh 21.03.2006
    
    'load Season box
    cmbSeason.clear
    txtSQL$ = "SELECT DISTINCT id, description FROM lookup WHERE type = 'SEASON' AND id > 0"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    
    'load status box
    txtSQL$ = "SELECT status_id, status_desc FROM inventory_status"
    Call LoadBox(cmbStat, txtSQL$, 2)    'pgh 21.03.2006
    cmbStat.Tag = ""
    
    'load offices box
    cmbOffice.clear
    txtSQL$ = "SELECT office_id, office_name FROM office"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        'KC Mod 2342, 20 Apr 2007
        'cmbOffice.ListIndex = (RECSET(0)("office_id"))
        Call ChooseItem(cmbOffice, RECSET(0)("office_id"))
    Else
        Call ChooseItem(cmbOffice, 0)
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
    
    optType(0).Value = True
    'KC Default to qty (%) release
    optRel(0).Value = True
    chkPrintRel.Value = vbUnchecked
    
    'KC Default to final cutoff
    optCut(1).Value = True
    
    txt(6).Text = "0"   'default cutoff
    txt(7).Text = "100"   'default release %
    
    'Disable current allotment and allotment sold boxes
    txt(3).enabled = False  'current
    txt(5).enabled = False  'sold
            
    Call InitForm(Me)
    
End Sub
Private Sub cmbSeason_Click()
    'load Tour box
    cmbTour.clear
    txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & "ORDER BY description"
    Call LoadBox(cmbTour, txtSQL$, 0)
    Loading = False
End Sub
Private Sub cmbTour_Click()
    lstGroup.clear
    txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND group_id <> 0 ORDER BY group_id"
    Call LoadBox_wText(lstGroup, txtSQL$, 0, vALL)
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstDep_Click()
Dim txtSQL$, txtDays$
Dim i&
    If lstDep.ListIndex > -1 Then
            cal.Value = Format(lstDep.List(lstDep.ListIndex), "Short Date")
    End If
End Sub
Private Sub lstDep_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        On Error Resume Next
        PopupMenu mnu(1)
    End If
End Sub
Private Sub lstGroup_Click()
Dim i As Integer
    If lstGroup.ListIndex = 0 Then
        For i = 1 To lstGroup.ListCount - 1
            lstGroup.Selected(i) = False
        Next i
    ElseIf lstGroup.Selected(lstGroup.ListIndex) = True And lstGroup.Selected(0) = True Then
        lstGroup.Selected(0) = False
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, selldat$, lstDate$
Dim i   As Integer
Dim j As Integer
Dim dte1    As Date
Dim dte2 As Date

    Select Case Index
    Case 0:     'Add Departure Date
        If cal.Value < Format(dtPick(0), gDateFmt) Or cal.Value > Format(dtPick(1), gDateFmt) Then
            Call MsgBox("Date must be within Inventory Date Range", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        lstDep.AddItem Format(cal.Value, "d mmm yyyy")
        For i = 0 To lstDep.ListCount - 1
            If lstDep.List(i) = Format(cal.Value, "d MMM yyyy") Then
                lstDep.ListIndex = i
            End If
        Next i
        gCHANGE = True
        
    Case 1:     'Delete Date
        If lstDep.ListIndex < 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE the departure date(s) selected?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        i = 0
        Do While i < lstDep.ListCount
            If lstDep.Selected(i) = True Then
                lstDep.RemoveItem (i)
                i = i - 1   'reindex to allow for removed item
            End If
            i = i + 1
        Loop
    
    End Select
        
End Sub

Private Sub loadDates()
Dim txtSQL$
Dim rcds&

    lstDep.clear
    txtSQL$ = "SELECT allotment_id, allotment_date, original_allotment, current_allotment, allotment_sold, allotment_status, on_waitlist FROM inventory_detail WHERE allotment_id = " & Me.Tag & "  ORDER BY start_date"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        If Format(RECSET(0)("start_date")) = Format(RECSET(0)("end_date")) Then
            Do Until RECSET(0).EOF
                lstDep.AddItem Format(RECSET(0)("start_date"), gDateFmt)
                lstDep.ItemData(lstDep.NewIndex) = 0
                RECSET(0).MoveNext
            Loop
        End If
        lstDep.ListIndex = 0
    Else
        cal.Value = Format(Now, "Short Date")
    End If
    
End Sub

Private Sub optType_Click(Index As Integer)
    Frame4(Index).ZOrder 0
End Sub
Private Sub txt_Change(Index As Integer)
    flemnu(0).enabled = True
    Select Case Index:
    Case 2:
        txt(3).Text = txt(2).Text
    End Select
End Sub
Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 1, 2, 3, 4, 5, 6, 10
            KeyAscii = cv.IntChar(KeyAscii)
        Case 7
            KeyAscii = cv.DecimalChar(KeyAscii)
    End Select
End Sub
