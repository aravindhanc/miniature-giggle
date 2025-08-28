VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddInv 
   Caption         =   "Inventory"
   ClientHeight    =   9090
   ClientLeft      =   1755
   ClientTop       =   765
   ClientWidth     =   7995
   ForeColor       =   &H80000008&
   Icon            =   "frmAddInv.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9090
   ScaleWidth      =   7995
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkBkCabins 
      Alignment       =   1  'Right Justify
      Caption         =   "Book Individual Cabins"
      Height          =   255
      Left            =   5400
      TabIndex        =   17
      Top             =   3120
      Width           =   2295
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   7
      Left            =   6240
      MaxLength       =   5
      TabIndex        =   18
      Top             =   3495
      Width           =   1455
   End
   Begin VB.ComboBox cmbCategory 
      Height          =   315
      Left            =   1440
      TabIndex        =   16
      Text            =   "cmbCategory"
      Top             =   3480
      Width           =   3615
   End
   Begin VB.ComboBox cmbShip 
      Height          =   315
      Left            =   1440
      TabIndex        =   15
      Text            =   "cmbShip"
      Top             =   3120
      Width           =   3615
   End
   Begin VB.TextBox txtItem 
      Height          =   2175
      Index           =   6
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   29
      Top             =   6360
      Width           =   7455
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Index           =   5
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   7
      Tag             =   "cutoff_days"
      Top             =   2220
      Width           =   3180
   End
   Begin VB.CheckBox chkRep 
      Caption         =   "Start Reporting Reservations"
      Height          =   255
      Left            =   4680
      TabIndex        =   24
      Top             =   4605
      Width           =   3015
   End
   Begin VB.CheckBox chkPrintRel 
      Caption         =   "Print on Release Report"
      Height          =   375
      Left            =   1440
      TabIndex        =   8
      Top             =   2540
      Width           =   2775
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Text            =   "cmbDept"
      Top             =   1550
      Width           =   3135
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1440
      TabIndex        =   4
      Text            =   "cmbOffice"
      Top             =   1200
      Width           =   3135
   End
   Begin VB.Frame Frame2 
      Caption         =   "Cutoff Type:"
      Height          =   615
      Left            =   2880
      TabIndex        =   44
      Top             =   4425
      Width           =   1695
      Begin VB.OptionButton optCut 
         Caption         =   "Final"
         Height          =   255
         Index           =   1
         Left            =   900
         TabIndex        =   23
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optCut 
         Caption         =   "Prelim"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Release by:"
      Height          =   615
      Left            =   2880
      TabIndex        =   43
      Top             =   5085
      Width           =   1695
      Begin VB.OptionButton opt 
         Caption         =   "#"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   27
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton opt 
         Caption         =   "%"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "..."
      Height          =   255
      Left            =   4200
      TabIndex        =   42
      Top             =   1915
      Width           =   375
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   285
      Index           =   4
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   6
      Tag             =   "cutoff_days"
      Top             =   1900
      Width           =   2715
   End
   Begin VB.Frame fra 
      Caption         =   "Inventory &Type"
      Height          =   855
      Index           =   0
      Left            =   4800
      TabIndex        =   34
      Top             =   120
      Width           =   2895
      Begin VB.OptionButton optInv 
         Caption         =   "Free Sale (F)"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   10
         Tag             =   "F"
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton optInv 
         Caption         =   "Allotment (A)"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Tag             =   "A"
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Action Type"
      Height          =   1695
      Index           =   1
      Left            =   4800
      TabIndex        =   35
      Top             =   1080
      Width           =   2895
      Begin VB.OptionButton optInv1 
         Caption         =   "Confirm on Finalise && Report AFTER RELEASE(F)"
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   14
         Top             =   1200
         Width           =   2655
      End
      Begin VB.OptionButton optInv1 
         Caption         =   "Confirm Only from Supplier (Q)"
         Enabled         =   0   'False
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Tag             =   "Q"
         Top             =   920
         Width           =   2655
      End
      Begin VB.OptionButton optInv1 
         Caption         =   "Confirm on Finalise && Report (R)"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Tag             =   "R"
         Top             =   640
         Width           =   2655
      End
      Begin VB.OptionButton optInv1 
         Caption         =   "Confirm on Finalise"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   2295
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   525
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   7995
      TabIndex        =   52
      Top             =   8565
      Width           =   7995
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   3
         Left            =   6600
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00808080&
         Index           =   4
         X1              =   0
         X2              =   8000
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         Index           =   3
         X1              =   0
         X2              =   8000
         Y1              =   15
         Y2              =   15
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   7440
         Y1              =   0
         Y2              =   0
      End
   End
   Begin MSComCtl2.DTPicker DtPick 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "dd MMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   19
      Tag             =   "begin_date"
      Top             =   4080
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   102760451
      CurrentDate     =   36797
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   3
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   2
      Tag             =   "allotment_id"
      Top             =   530
      Width           =   3105
   End
   Begin VB.ComboBox cmbInv 
      Height          =   315
      Left            =   1440
      TabIndex        =   3
      Text            =   "cmbInv"
      Top             =   850
      Width           =   3135
   End
   Begin VB.ComboBox cmbRel 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   28
      Top             =   5760
      Width           =   3135
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   2
      Left            =   1440
      MaxLength       =   16
      TabIndex        =   25
      Tag             =   "cutoff_days"
      Top             =   5250
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   1440
      MaxLength       =   16
      TabIndex        =   21
      Tag             =   "release_no"
      Top             =   4590
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1440
      MaxLength       =   20
      TabIndex        =   1
      Tag             =   "allotment_id"
      Top             =   240
      Width           =   3105
   End
   Begin MSComCtl2.DTPicker DtPick 
      Height          =   285
      Index           =   1
      Left            =   3240
      TabIndex        =   20
      Tag             =   "end_date"
      Top             =   4080
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   102760451
      CurrentDate     =   36797
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   7935
      Y1              =   3915
      Y2              =   3915
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   0
      X2              =   7920
      Y1              =   3900
      Y2              =   3900
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      Index           =   0
      X1              =   0
      X2              =   7935
      Y1              =   3015
      Y2              =   3015
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   0
      X1              =   0
      X2              =   7920
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "% Threshold:"
      Height          =   255
      Index           =   14
      Left            =   5040
      TabIndex        =   51
      Top             =   3510
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Ship Category:"
      Height          =   255
      Left            =   0
      TabIndex        =   50
      Top             =   3480
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ship:"
      Height          =   255
      Index           =   13
      Left            =   360
      TabIndex        =   49
      Top             =   3150
      Width           =   975
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Comments:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   12
      Left            =   240
      TabIndex        =   48
      Tag             =   "1"
      Top             =   6120
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Third Party:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   0
      TabIndex        =   47
      Tag             =   "1"
      Top             =   2235
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   46
      Top             =   1580
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   45
      Top             =   1230
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Supplier:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   0
      TabIndex        =   41
      Tag             =   "1"
      Top             =   1915
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "&Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   0
      TabIndex        =   32
      Tag             =   "1"
      Top             =   545
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Inventory Pool:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   0
      TabIndex        =   33
      Tag             =   "1"
      Top             =   880
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Release Action:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   0
      TabIndex        =   40
      Tag             =   "1"
      Top             =   5790
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Cutoff Days:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   38
      Tag             =   "1"
      Top             =   4605
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Release %/#:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   360
      TabIndex        =   39
      Tag             =   "1"
      Top             =   5265
      Width           =   975
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   8000
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   8000
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Allotment &Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Tag             =   "1"
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Dates A&vailable:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   36
      Tag             =   "1"
      Top             =   4095
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Caption         =   "to"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   2880
      TabIndex        =   37
      Tag             =   "1"
      Top             =   4095
      Width           =   255
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Save &As ..."
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmAddInv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1250 Inventory - when expanding, show 4 rows of Releases.
' kt - 16082016 - APP-4181 Ships Cabin Selection table in inventory showing same ship twice
Option Explicit ' Force variable declaration.

Dim Loading As Integer

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub chkBkCabins_Click()

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub chkPrintRel_Click()
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub chkRep_Click()
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbCategory_Click()

    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbDept_Click()
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbInv_Click()
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub cmbInv_LostFocus()
    'pgh mod1949 - Select closest match in list to typed value
    If Not ChooseText_Partial(cmbInv, cmbInv.Text) Then
        cmbInv.ListIndex = 0
    End If
End Sub

Private Sub cmbOffice_Click()
Dim txtSQL$

    'If Loading Then Exit Sub   'pgh - Need to reload departments even if loading
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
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

Private Sub cmbRel_Click()
    If Loading Then Exit Sub
    
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmbShip_Click()
Dim txtSQL$

    Select Case cmbShip.ListIndex
    Case 0:
        cmbCategory.enabled = False
        chkBkCabins.enabled = False
        txtItem(7).enabled = False
        lbl(14).enabled = False
    Case Else:
        cmbCategory.enabled = True
        txtSQL$ = "SELECT DISTINCT CabinCategory.CabinCategoryID, CabinCategory.CategoryName " & _
                "FROM Cabin " & _
                "JOIN Deck ON cabin.deckID = deck.deckID " & _
                "JOIN CabinContract ON Cabin.CabinID = CabinContract.CabinID " & _
                "JOIN CabinCategory ON CabinContract.CabinCategoryID = CabinCategory.CabinCategoryID " & _
                "WHERE deck.ShipID = " & cmbShip.ItemData(cmbShip.ListIndex) & _
                " ORDER BY CategoryName"
        Call LoadBox_wText(cmbCategory, txtSQL$, 0, "[None]")
        
        chkBkCabins.enabled = True
        chkBkCabins.Value = vbChecked
        txtItem(7).enabled = True
        txtItem(7).Text = 0
        lbl(14).enabled = True
    End Select
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub cmdSearch_Click()
Dim txtSQL$

    LoadVBForm frmFindRefSel
    gCHANGE = False
    frmFindRefSel.optRef(1).Value = True
    frmFindRefSel.optRef(0).enabled = False
    frmFindRefSel.Show vbModal
    If gCHANGE = True Then
        lbl(7).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
        txtSQL$ = "SELECT '(' + convert(varchar(10), s.supplier_id) + ') ' + s.name as name, isnull('(' + convert(varchar(10), t.supplier_id) + ') ' + t.name, '') as third_party, s.city_id, c.city_name FROM supplier s LEFT JOIN city c ON s.city_id = c.city_id LEFT JOIN supplier t ON s.third_party_id = t.supplier_id WHERE s.supplier_id = " & lbl(7).Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtItem(4).Text = RECSET(0)("name") & ", " & RECSET(0)("city_name")
            txtItem(5).Text = RECSET(0)("third_party")
        End If
    End If
    Unload frmFindRefSel
    Set frmFindRefSel = Nothing
        
End Sub
Private Sub dtPick_Change(Index As Integer)
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim sup$, supcat$, rcom$, inv_type$
Dim txtSQL$
Dim relType As String
Dim cutType As Integer
Dim printRel As Integer
Dim repRel As Integer
Dim bookCabin As Integer

    Select Case Index
    Case 0:  'save
        If cmbInv.ListIndex <= 0 Then
            Call MsgBox("Please select an Inventory Pool", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter an Allotment Code before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Trim$(txtItem(0).Text) = "FREESALE" Or Trim$(txtItem(0).Text) = "ONREQUEST" Then
            Call MsgBox("This Allotment Code is Reserved. Change before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If DTPick(0).Value > DTPick(1).Value Then
            Call MsgBox("Enter valid Date Range before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If CalcLen(Me.txtItem(4)) < 1 Then
            MsgBox "Supplier has not been selected.", vbInformation, GetAppTitle
            Exit Sub
        End If
        If CalcLen(Me.txtItem(1)) < 1 Then
            MsgBox "Please enter the Cutoff Days before Saving.", vbInformation, GetAppTitle
            Exit Sub
        End If
        If CalcLen(Me.txtItem(2)) < 1 Then
            MsgBox "Please enter the Release Amount before Saving.", vbInformation, GetAppTitle
            Exit Sub
        End If
        
        inv_type$ = ""
        If optInv(0).Value = True Then
            If optInv1(0).Value = True Then
                inv_type$ = "A"
            ElseIf optInv1(1).Value = True Then
                inv_type$ = "AR"
            ElseIf optInv1(2).Value = True Then
                inv_type$ = "AQ"
            Else
                inv_type$ = "AF"
            End If
        ElseIf optInv(1).Value = True Then
            If optInv1(0).Value = True Then
                inv_type$ = "F"
            ElseIf optInv1(1).Value = True Then
                inv_type$ = "FR"
            ElseIf optInv1(3).Value = True Then
                inv_type$ = "FF"
            End If
        End If
        
        If cmbShip.ListIndex > 0 Then
            If cmbCategory.ListIndex < 1 Then
                Call MsgBox("You must select a Category for this Ship Inventory.", vbOKOnly, "Warning")
                Exit Sub
            End If
        End If
        
        'KC TS 10/4/02  Save release type
        If opt(0).Value = True Then
            relType = "%"
        Else
            relType = "#"
        End If

        'KC Save cutoff type
        If optCut(0).Value = True Then
            cutType = 0
        ElseIf optCut(1).Value = True Then
            cutType = 1
        End If
        
        If chkPrintRel.Value = vbChecked Then
            printRel = 1
        Else
            printRel = 0
        End If
        
        If chkRep.Value = vbChecked Then
            repRel = 1
        Else
            repRel = 0
        End If
        
        If chkBkCabins = vbChecked Then
            bookCabin = True
        Else
            bookCabin = False
        End If
        
        gDB.BeginTrans
        'pgh 21.03.2006 - Save Release Action Code in cmbRel.Tag
        txtSQL$ = "SELECT status_code FROM inventory_status WHERE status_id = " & cmbRel.ItemData(cmbRel.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbRel.Tag = RECSET(0)("status_code")
        End If
        
        If gMODIFY Then
            txtSQL$ = "UPDATE inventory SET inventory_id = " & cmbInv.ItemData(cmbInv.ListIndex) & ", description = '" & FixQuote(txtItem(3).Text) & "', begin_date = '" & Format(DTPick(0).Value, gDateFmt) & "', end_date = '" & Format(DTPick(1).Value, gDateFmt) & "', cutoff_days = " & txtItem(1).Text & ", cutoff_type = " & cutType & ", release_begin_date = '" & Format(DateAdd("d", -Int(txtItem(1).Text), DTPick(0).Value), gDateFmt) & "', release_end_date = '" & Format(DateAdd("d", -Int(txtItem(1).Text), DTPick(1).Value), gDateFmt) & "', release_no = " & txtItem(2).Text / 100 & ", release_type = '" & relType & "', release_action = '" & cmbRel.Tag & "', inv_type = '" & inv_type$ & "', supplier_id = " & lbl(7).Tag & ", office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", department_id = " & cmbDept.ItemData(cmbDept.ListIndex) & ", comments = '" & FixQuote(Trim(txtItem(6).Text)) & "', print_rel = " & printRel & ", rep_release = " & repRel & _
                ", shipID = " & cmbShip.ItemData(cmbShip.ListIndex) & ", categoryID = " & cmbCategory.ItemData(cmbCategory.ListIndex) & ", threshold = " & txtItem(7).Text & ", book_cabin = " & bookCabin
            txtSQL$ = txtSQL$ & " WHERE allotment_id = '" & txtItem(0).Text & "' and begin_date = '" & Format(DTPick(0).Tag, gDateFmt) & "' AND end_date = '" & Format(DTPick(1).Tag, gDateFmt) & "' AND cutoff_days = " & txtItem(1).Tag
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
        Else
            txtSQL$ = "INSERT INTO inventory (inventory_id, description, allotment_id, begin_date, end_date, cutoff_days, cutoff_type, release_begin_date, release_end_date, creator_id, creation_date, release_no, release_type, release_action, inv_type, print_rel, supplier_id, office_id, department_id, comments, rep_release, shipID, categoryID, threshold, book_cabin) " & _
                "VALUES (" & cmbInv.ItemData(cmbInv.ListIndex) & ", '" & FixQuote(txtItem(3).Text) & "', '" & txtItem(0).Text & "', '" & Format(DTPick(0).Value, gDateFmt) & "', '" & Format(DTPick(1).Value, gDateFmt) & "', " & txtItem(1).Text & ", " & cutType & ",'" & Format(DateAdd("d", -Int(txtItem(1).Text), DTPick(0).Value), gDateFmt) & "', '" & Format(DateAdd("d", -Int(txtItem(1).Text), DTPick(1).Value), gDateFmt) & "', '" & FixQuote(gUSRID) & "', GETDATE(), " & (txtItem(2).Text / 100) & ",'" & relType & "', '" & cmbRel.Tag & "', '" & inv_type$ & "', " & printRel & ", " & lbl(7).Tag & "," & cmbOffice.ItemData(cmbOffice.ListIndex) & "," & cmbDept.ItemData(cmbDept.ListIndex) & ", '" & FixQuote(Trim(txtItem(6).Text)) & "', " & repRel & ", " & cmbShip.ItemData(cmbShip.ListIndex) & ", " & cmbCategory.ItemData(cmbCategory.ListIndex) & ", " & txtItem(7).Text & ", " & bookCabin & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
        gDB.CommitTrans
        txtSQL$ = "UPDATE inventory_Detail " & _
            "SET  rep_release = case " & _
                "when ('" & inv_type & "' = 'AR') then 1 " & _
                "when '" & inv_type & "' = 'AF' then " & _
                    "Case when(allotment_date >= DateAdd(d, isnull((select max(cutoff_days) " & _
                                "From inventory " & _
                                "where inventory.allotment_id = id.allotment_id and inv_type = 'AF' and rep_release = 1), cutoff_days), getdate())) " & _
                    "then  0 " & _
                    "Else " & _
                        "case when " & repRel & " =1 then 1 else id.rep_release end " & _
                    "End " & _
                "else 0 " & _
                "end " & _
            "FROM inventory_detail id " & _
            "JOIN  inventory i on i.allotment_id = id.allotment_id AND allotment_date >= begin_Date " & _
            "and allotment_date <= end_date " & _
            "and cutoff_days = " & txtItem(1).Text & " " & _
            "WHERE id.allotment_id = '" & txtItem(0).Text & "' " & _
            "AND allotment_date >= '" & DTPick(0).Value & "' " & _
            "and allotment_date <= '" & DTPick(1).Value & "' "
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
                
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        'frmInv.grd.Tag = txtItem(0).Text 'iv
        gCHANGE = True
        Me.Hide
    Case 3:   'cancel
        'do nothing; exiting anyway
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim clp$
Dim i As Integer
Dim rval&
Dim txtSQL$

    If Loading Then
        
        If gMODIFY Then
            flemnu(1).enabled = True
            
            txtItem(1).Tag = Val(txtItem(1).Text)
            DTPick(0).Tag = DTPick(0).Value
            DTPick(1).Tag = DTPick(1).Value
            
            txtSQL$ = "SELECT allotment_id, cutoff_days, release_no * 100, description, begin_date, end_date, release_action, release_type, inventory_id, inv_type, supplier_id, cutoff_type, office_id, department_id, status_id, comments,print_rel, rep_release, shipID, categoryID, threshold, book_cabin " & _
                "FROM inventory LEFT JOIN inventory_status ON release_action = status_code WHERE allotment_id = '" & txtItem(0).Text & "' AND begin_date = CONVERT(datetime, '" & Format(DTPick(0).Value, gDateFmt) & "') AND end_date = CONVERT(datetime, '" & Format(DTPick(1).Value, gDateFmt) & "') AND cutoff_days = " & Val(txtItem(1).Text)
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
                For i = 0 To 3
                    If vb6IsNull(RECSET(1).fields(i).Value) Then
                        txtItem(i).Text = ""
                    Else
                        txtItem(i).Text = RECSET(1).fields(i).Value
                    End If
                Next i
                DTPick(0).Value = RECSET(1)("begin_date")
                DTPick(1).Value = RECSET(1)("end_date")
                
                Call ChooseItem(cmbRel, RECSET(1)("status_id")) 'pgh 21.03.2006
                Call ChooseItem(cmbInv, RECSET(1)("inventory_id"))
                'KC 24/2/2003 - Disallow updating of inventory pool if modify
                cmbInv.enabled = False
                Call ChooseItem(cmbOffice, RECSET(1)("office_id"))
                'may need to repopulate department before choosing item
                Call ChooseItem(cmbDept, RECSET(1)("department_id"))
                Call ChooseItem(cmbShip, RECSET(1)("shipID"))
                Call ChooseItem(cmbCategory, RECSET(1)("categoryID"))
                
                Select Case RECSET(1)("print_rel")
                Case 0:
                    chkPrintRel.Value = vbUnchecked
                Case 1:
                    chkPrintRel.Value = vbChecked
                End Select
                
                Select Case RECSET(1)("shipid")
                Case 0:
                    chkBkCabins.enabled = False
                Case Else:
                    chkBkCabins.enabled = True
                    'check if cabins exist for this inventory
                    txtSQL$ = "SELECT DISTINCT 1 FROM inventory_detail_cabin WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date >= CONVERT(datetime, '" & Format(DTPick(0).Value, gDateFmt) & "') AND allotment_date <= CONVERT(datetime, '" & Format(DTPick(1).Value, gDateFmt) & "')"
                    If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                        cmbShip.ToolTipText = "The Ship can not be changed as cabins exist for this allotment."
                        cmbShip.enabled = False
                        cmbCategory.enabled = False
                    End If
                End Select
                
                Select Case RECSET(1)("book_cabin")
                Case False:
                    chkBkCabins.Value = vbUnchecked
                Case True:
                    chkBkCabins.Value = vbChecked
                End Select
                
                Select Case RECSET(1)("release_type")
                Case "%":
                    opt(0).Value = True
                Case "#":
                    opt(1).Value = True
                End Select
                
                Select Case RECSET(1)("cutoff_type")
                Case "0":   'Preliminary cutoff
                    optCut(0).Value = True
                Case "1":   'Final cutoff
                    optCut(1).Value = True
                End Select
               
                Select Case RECSET(1)("inv_type")
                Case "A"
                    optInv(0).Value = True
                    optInv1(0).Value = True
                Case "AR"
                    optInv(0).Value = True
                    optInv1(1).Value = True
                Case "AQ"
                    optInv(0).Value = True
                    optInv1(2).Value = True
                Case "AF"
                    optInv(0).Value = True
                    optInv1(3).Value = True
                    chkRep.enabled = True
                Case "F"
                    optInv(1).Value = True
                    optInv1(0).Value = True
                Case "FR"
                    optInv(1).Value = True
                    optInv1(1).Value = True
                Case "FF"
                    optInv(1).Value = True
                    optInv1(3).Value = True
                    chkRep.enabled = True
                End Select
                
                
                Select Case RECSET(1)("rep_release")
                Case 0:
                    chkRep.Value = vbUnchecked
                Case 1:
                    chkRep.Value = vbChecked
                End Select
                
                If vb6IsNull(RECSET(1)("supplier_id")) Then
                    lbl(7).Tag = 0
                Else
                    lbl(7).Tag = RECSET(1)("supplier_id")
                    txtSQL$ = "SELECT '(' + convert(varchar(10), s.supplier_id) + ') ' + s.name as name, isnull('(' + convert(varchar(10), t.supplier_id) + ') ' + t.name, '') as third_party, s.city_id, c.city_name FROM supplier s LEFT JOIN city c ON s.city_id = c.city_id LEFT JOIN supplier t ON s.third_party_id = t.supplier_id WHERE s.supplier_id = " & lbl(7).Tag
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        txtItem(4).Text = RECSET(0)("name") & ", " & RECSET(0)("city_name")
                        txtItem(5).Text = RECSET(0)("third_party")
                    End If
                End If
                txtItem(6).Text = RECSET(1)("comments")
                txtItem(7).Text = RECSET(1)("threshold")
            End If
            txtItem(0).enabled = False
        End If
        '////////////////
        If frmAddInv.Tag = "D" Then 'for add allotment dates
            flemnu(1).enabled = True
            txtItem(0).enabled = False
            'pgh mod1949 27.03.2006 - Use same department and office as original allotment.
            txtSQL$ = "SELECT office_id, department_id, shipID, categoryID, threshold, book_cabin FROM inventory WHERE allotment_id = '" & txtItem(0).Text & "' AND begin_date = CONVERT(datetime, '" & Format(DTPick(0).Value, gDateFmt) & "') AND end_date = CONVERT(datetime, '" & Format(DTPick(1).Value, gDateFmt) & "') AND cutoff_days = " & Val(txtItem(1).Tag)
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                Call ChooseItem(cmbOffice, RECSET(1)("office_id"))
                Call ChooseItem(cmbDept, RECSET(1)("department_id"))
                Call ChooseItem(cmbShip, RECSET(1)("shipID"))
                Call ChooseItem(cmbCategory, RECSET(1)("categoryID"))
                Select Case RECSET(1)("shipid")
                Case 0:
                    chkBkCabins.enabled = False
                Case Else:
                    chkBkCabins.enabled = True
                    'check if cabins exist for this inventory
                    txtSQL$ = "SELECT DISTINCT 1 FROM inventory_detail_cabin WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date >= CONVERT(datetime, '" & Format(DTPick(0).Value, gDateFmt) & "') AND allotment_date <= CONVERT(datetime, '" & Format(DTPick(1).Value, gDateFmt) & "') "
                    If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                        cmbShip.ToolTipText = "The Ship can not be changed as cabins exist for this allotment."
                        cmbShip.enabled = False
                        cmbCategory.enabled = False
                    End If
                End Select
                
                Select Case RECSET(1)("book_cabin")
                Case False:
                    chkBkCabins.Value = vbUnchecked
                Case True:
                    chkBkCabins.Value = vbChecked
                End Select
            End If
        End If
        
        '//////////////
    
        btnAdm(0).enabled = False
        flemnu(0).enabled = False
        
        Loading = False
    End If

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    'setup menu/buttons
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
    
    'Load inventory pool commbox
    txtSQL$ = "SELECT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox_wText(cmbInv, txtSQL$, 0, "[None]")
    
    txtSQL$ = "SELECT status_id, status_desc FROM inventory_status WHERE status_id <> 1"
    Call LoadBox(cmbRel, txtSQL$, 2)    'pgh 21.03.2006
    
    DTPick(0).Value = Format(Now, gDateFmt)     'Set Date Pickers to Today's Date
    DTPick(1).Value = Format(CDate(day(Now) & "/" & Month(Now) & "/2052"), gDateFmt)    'pgh mod1949
    
    lbl(7).Tag = 0
    
    'load offices box
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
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
    
    cmbShip.clear
    txtSQL$ = "SELECT ShipID, ShipName FROM Ship WHERE CabinSelection = 1 ORDER BY ShipName" ' APP-4181
    Call LoadBox_wText(cmbShip, txtSQL$, 0, "[None]")

    cmbCategory.clear
    cmbCategory.AddItem "[None]", 0
    cmbCategory.ListIndex = 0
    cmbCategory.enabled = False
    
    chkBkCabins.enabled = False
    txtItem(7).Text = 0
    txtItem(7).enabled = False
    lbl(14).enabled = False
    
    'KC TS 10/4/02 Default to qty (%) release
    opt(0).Value = True
    
    'pgh mod1949 - Default to Final cutoff
    optCut(1).Value = True
    
    chkPrintRel.Value = vbChecked
    chkRep.Value = vbUnchecked
    chkRep.enabled = False
    
    Call InitForm(Me)
    
End Sub

Private Sub Label3_Click()

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub opt_Click(Index As Integer)
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub optcut_Click(Index As Integer)
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
End Sub
Private Sub optInv_Click(Index As Integer)

    Select Case Index
    Case 0:     'Allotment
        optInv1(0).enabled = True
        optInv1(1).enabled = True
        optInv1(2).enabled = False
        optInv1(3).enabled = True
    Case 1:     'Free Sale
        optInv1(0).enabled = True
        optInv1(1).enabled = True
        optInv1(2).enabled = False
        optInv1(3).enabled = False
    End Select
    
    If Loading Then Exit Sub
    
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub optInv1_Click(Index As Integer)
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True
    
    Select Case Index
    Case 0, 1, 2:
        chkRep.Value = vbUnchecked
        chkRep.enabled = False
    Case Else
        chkRep.Value = vbChecked
        chkRep.enabled = True
    End Select
    
End Sub
Private Sub txtitem_Change(Index As Integer)
    'only enable save if changes made
    If Loading Then Exit Sub
    btnAdm(0).enabled = True
    flemnu(0).enabled = True

End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))

End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0
            KeyAscii = cv.UCaseAscii(KeyAscii)
        Case 1
            KeyAscii = cv.IntChar(KeyAscii)
        Case 2, 7
            KeyAscii = cv.DecimalChar(KeyAscii)
    End Select
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
'KC 24/2/2003 - If allotment_id exists, assign previously existing inventory pool
    Dim txtSQL$
    
    If Index = 0 Then
        If txtItem(0).enabled = False Then Exit Sub
        txtSQL$ = "SELECT inventory_id from inventory where allotment_id = '" & txtItem(0).Text & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("This allotment ID already exists.  Use add release dates to add a new date range or select a different name.", vbOKOnly, GetAppTitle)
            txtItem(0).Text = ""
            txtItem(0).SetFocus
        Else
            cmbInv.enabled = True
        End If
    ElseIf Index = 7 Then
        If Len(txtItem(7).Text) = 0 Then Exit Sub
        If txtItem(7).Text > 100 Then
            Call MsgBox("The value you have entered must be less than 100.", vbOKOnly, "Error")
            txtItem(7).Text = 0
        End If
    End If

End Sub
