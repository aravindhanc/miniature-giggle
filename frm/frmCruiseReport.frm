VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCruiseReport 
   Caption         =   "Operational Reports"
   ClientHeight    =   6765
   ClientLeft      =   555
   ClientTop       =   1170
   ClientWidth     =   13350
   LinkTopic       =   "Form1"
   ScaleHeight     =   6765
   ScaleWidth      =   13350
   Begin VB.Frame Frame1 
      Height          =   6615
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   13095
      Begin VB.Frame fmeMain 
         Height          =   5655
         Index           =   0
         Left            =   4320
         TabIndex        =   6
         Top             =   360
         Width           =   8655
         Begin VB.CheckBox chkIncWaitList 
            Caption         =   "Include Waitlist Passengers"
            Height          =   255
            Left            =   4560
            TabIndex        =   56
            Top             =   5040
            Visible         =   0   'False
            Width           =   2415
         End
         Begin VB.Frame fra 
            Caption         =   "Size"
            Height          =   615
            Index           =   2
            Left            =   120
            TabIndex        =   54
            Top             =   4920
            Width           =   4095
            Begin VB.OptionButton optSize 
               Caption         =   "Avery L7165"
               Height          =   255
               Index           =   1
               Left            =   1920
               TabIndex        =   19
               Tag             =   "1"
               Top             =   240
               Width           =   1335
            End
            Begin VB.OptionButton optSize 
               Caption         =   "Avery L7163"
               Height          =   255
               Index           =   0
               Left            =   360
               TabIndex        =   18
               Tag             =   "0"
               Top             =   240
               Value           =   -1  'True
               Width           =   1335
            End
         End
         Begin VB.Frame fme 
            Height          =   3975
            Index           =   0
            Left            =   120
            TabIndex        =   14
            Top             =   840
            Width           =   8055
            Begin VB.CheckBox chkPastDates 
               Caption         =   "Include Past Tour Series"
               Height          =   375
               Left            =   2280
               TabIndex        =   55
               Top             =   600
               Width           =   2055
            End
            Begin VB.CommandButton cmdDeselectAll 
               Caption         =   "Clear All"
               Height          =   375
               Left            =   1200
               TabIndex        =   25
               Top             =   600
               Width           =   975
            End
            Begin VB.CommandButton cmdSelectAll 
               Caption         =   "Select All"
               Height          =   375
               Left            =   120
               TabIndex        =   24
               Top             =   600
               Width           =   975
            End
            Begin VB.ListBox lstGroup 
               Height          =   2760
               Left            =   120
               Style           =   1  'Checkbox
               TabIndex        =   23
               Top             =   1080
               Width           =   2295
            End
            Begin VB.ComboBox cmbTour 
               Height          =   315
               Left            =   720
               TabIndex        =   22
               Top             =   210
               Width           =   3255
            End
            Begin VB.CommandButton cmdDeleteAll 
               Caption         =   "<<<  Delete All"
               Height          =   375
               Left            =   2760
               TabIndex        =   21
               Top             =   2760
               Width           =   1335
            End
            Begin VB.CommandButton cmdDelete 
               Caption         =   "<<<  Delete"
               Height          =   375
               Left            =   2760
               TabIndex        =   20
               Top             =   1920
               Width           =   1335
            End
            Begin VB.ListBox lstSelections 
               Height          =   3570
               Left            =   4440
               TabIndex        =   17
               Top             =   240
               Width           =   3495
            End
            Begin VB.CommandButton cmdAdd 
               Caption         =   "Add  >>>"
               Height          =   375
               Left            =   2760
               TabIndex        =   16
               Top             =   1320
               Width           =   1335
            End
            Begin VB.ListBox lstSelectionsData 
               BackColor       =   &H0080FFFF&
               Height          =   255
               Left            =   2760
               TabIndex        =   15
               Top             =   3240
               Visible         =   0   'False
               Width           =   1095
            End
            Begin VB.Label Label1 
               Caption         =   "Tour :"
               Height          =   255
               Left            =   240
               TabIndex        =   26
               Top             =   240
               Width           =   495
            End
         End
         Begin VB.Frame fra 
            Caption         =   "Reservation Status"
            Height          =   615
            Index           =   1
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   8055
            Begin VB.CheckBox chkStat1 
               Caption         =   "On Request"
               Height          =   255
               Index           =   0
               Left            =   6600
               TabIndex        =   13
               Tag             =   "R"
               Top             =   240
               Visible         =   0   'False
               Width           =   1215
            End
            Begin VB.CheckBox chkStat1 
               Caption         =   "Cancelled"
               Height          =   255
               Index           =   3
               Left            =   3720
               TabIndex        =   12
               Tag             =   "X"
               Top             =   240
               Width           =   1095
            End
            Begin VB.CheckBox chkStat1 
               Caption         =   "Operation"
               Height          =   255
               Index           =   2
               Left            =   1440
               TabIndex        =   11
               Tag             =   "O"
               Top             =   240
               Value           =   1  'Checked
               Width           =   1095
            End
            Begin VB.CheckBox chkStat1 
               Caption         =   "Confirmed"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   10
               Tag             =   "Q"
               Top             =   240
               Value           =   1  'Checked
               Width           =   1095
            End
            Begin VB.CheckBox chkStat1 
               Caption         =   "Cancelled Option"
               Height          =   255
               Index           =   5
               Left            =   4920
               TabIndex        =   9
               Tag             =   "XU"
               Top             =   240
               Width           =   1575
            End
            Begin VB.CheckBox chkStat1 
               Caption         =   "Option"
               Height          =   255
               Index           =   4
               Left            =   2760
               TabIndex        =   8
               Tag             =   "U"
               Top             =   240
               Value           =   1  'Checked
               Width           =   975
            End
         End
      End
      Begin VB.Frame fmeMain 
         Height          =   5655
         Index           =   2
         Left            =   4320
         TabIndex        =   43
         Top             =   360
         Width           =   8655
         Begin VB.Frame fme 
            Height          =   5295
            Index           =   2
            Left            =   120
            TabIndex        =   44
            Top             =   240
            Width           =   8415
            Begin VB.OptionButton optMode 
               Caption         =   "Vacant and Occupied Cabins"
               Height          =   255
               Index           =   2
               Left            =   1560
               TabIndex        =   52
               Tag             =   "2"
               Top             =   2040
               Width           =   2655
            End
            Begin VB.OptionButton optMode 
               Caption         =   "Occupied Cabins Only"
               Height          =   255
               Index           =   1
               Left            =   1560
               TabIndex        =   51
               Tag             =   "1"
               Top             =   1680
               Width           =   2055
            End
            Begin VB.OptionButton optMode 
               Caption         =   "Vacant Cabins Only"
               Height          =   255
               Index           =   0
               Left            =   1560
               TabIndex        =   50
               Tag             =   "0"
               Top             =   1320
               Value           =   -1  'True
               Width           =   2055
            End
            Begin VB.TextBox txtShipName2 
               Height          =   315
               Left            =   1560
               MaxLength       =   20
               TabIndex        =   45
               Top             =   360
               Width           =   3135
            End
            Begin MSComCtl2.DTPicker dtDatePick02 
               Height          =   300
               Left            =   1560
               TabIndex        =   46
               Top             =   840
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   529
               _Version        =   393216
               Format          =   76152833
               CurrentDate     =   36804
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               Caption         =   "Mode :"
               Height          =   255
               Left            =   600
               TabIndex        =   49
               Top             =   1320
               Width           =   855
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               Caption         =   "Sail Date :"
               Height          =   255
               Left            =   600
               TabIndex        =   48
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               Caption         =   "Ship Name :"
               Height          =   255
               Left            =   480
               TabIndex        =   47
               Top             =   390
               Width           =   975
            End
         End
      End
      Begin VB.ListBox lstReport02 
         Height          =   1860
         ItemData        =   "frmCruiseReport.frx":0000
         Left            =   120
         List            =   "frmCruiseReport.frx":0007
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   4680
         Width           =   4095
      End
      Begin VB.ListBox lstReport01 
         Height          =   3885
         ItemData        =   "frmCruiseReport.frx":0018
         Left            =   120
         List            =   "frmCruiseReport.frx":001F
         Style           =   1  'Checkbox
         TabIndex        =   0
         Top             =   360
         Width           =   4095
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "Exit"
         Height          =   375
         Left            =   11040
         TabIndex        =   1
         Top             =   6120
         Width           =   1335
      End
      Begin VB.CommandButton cmdReport 
         Caption         =   "View Report"
         Height          =   375
         Left            =   8640
         TabIndex        =   2
         Top             =   6120
         Width           =   1335
      End
      Begin VB.Frame fmeMain 
         Height          =   5655
         Index           =   1
         Left            =   4320
         TabIndex        =   27
         Top             =   360
         Width           =   8655
         Begin VB.Frame fme 
            Height          =   4455
            Index           =   1
            Left            =   120
            TabIndex        =   35
            Top             =   960
            Width           =   8055
            Begin VB.TextBox txtShipName 
               Height          =   315
               Left            =   1560
               MaxLength       =   20
               TabIndex        =   37
               Top             =   360
               Width           =   3135
            End
            Begin VB.ListBox lstBrand 
               Height          =   2985
               Left            =   1560
               Style           =   1  'Checkbox
               TabIndex        =   36
               Top             =   1320
               Width           =   5415
            End
            Begin MSComCtl2.DTPicker dtDatePick01 
               Height          =   300
               Left            =   1560
               TabIndex        =   38
               Top             =   840
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   529
               _Version        =   393216
               Format          =   76152833
               CurrentDate     =   36804
            End
            Begin MSComCtl2.DTPicker dtDatePick03 
               Height          =   300
               Left            =   4680
               TabIndex        =   39
               Top             =   840
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   529
               _Version        =   393216
               Format          =   76152833
               CurrentDate     =   36804
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               Caption         =   "Sail End Date :"
               Height          =   255
               Left            =   3240
               TabIndex        =   53
               Top             =   840
               Width           =   1215
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               Caption         =   "Ship Name :"
               Height          =   255
               Left            =   480
               TabIndex        =   42
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               Caption         =   "Sail From Date :"
               Height          =   255
               Left            =   240
               TabIndex        =   41
               Top             =   840
               Width           =   1215
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               Caption         =   "Brands :"
               Height          =   255
               Left            =   600
               TabIndex        =   40
               Top             =   1320
               Width           =   855
            End
         End
         Begin VB.Frame fra 
            Caption         =   "Reservation Status"
            Height          =   615
            Index           =   0
            Left            =   120
            TabIndex        =   28
            Top             =   240
            Width           =   8055
            Begin VB.CheckBox chkStat2 
               Caption         =   "Option"
               Height          =   255
               Index           =   4
               Left            =   2760
               TabIndex        =   34
               Tag             =   "U"
               Top             =   240
               Value           =   1  'Checked
               Width           =   975
            End
            Begin VB.CheckBox chkStat2 
               Caption         =   "Cancelled Option"
               Height          =   255
               Index           =   5
               Left            =   4920
               TabIndex        =   33
               Tag             =   "XU"
               Top             =   240
               Width           =   1575
            End
            Begin VB.CheckBox chkStat2 
               Caption         =   "Confirmed"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   32
               Tag             =   "Q"
               Top             =   240
               Value           =   1  'Checked
               Width           =   1095
            End
            Begin VB.CheckBox chkStat2 
               Caption         =   "Operation"
               Height          =   255
               Index           =   2
               Left            =   1440
               TabIndex        =   31
               Tag             =   "O"
               Top             =   240
               Value           =   1  'Checked
               Width           =   1095
            End
            Begin VB.CheckBox chkStat2 
               Caption         =   "Cancelled"
               Height          =   255
               Index           =   3
               Left            =   3720
               TabIndex        =   30
               Tag             =   "X"
               Top             =   240
               Width           =   1095
            End
            Begin VB.CheckBox chkStat2 
               Caption         =   "On Request"
               Height          =   255
               Index           =   0
               Left            =   6600
               TabIndex        =   29
               Tag             =   "R"
               Top             =   240
               Visible         =   0   'False
               Width           =   1215
            End
         End
      End
      Begin VB.Label Label2 
         Caption         =   "OR"
         Height          =   255
         Left            =   1680
         TabIndex        =   5
         Top             =   4320
         Width           =   375
      End
   End
End
Attribute VB_Name = "frmCruiseReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1540 2013-06-06 Fixed the report type listitem index.
' dc-mod #1540 2013-06-06 Enable report to run separately one after the other.
' dc-mod #1540 2013-06-06 Report text that contraint multiple tour date.
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season
' kt-mod APP-4153 2017-03-09 Add new Master Air Report to User Interfaces in Ody Admin
Option Explicit

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub cmbTour_Click()
Dim txtSQL As String

'Load tour list box
lstGroup.clear
If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
    txtSQL = "SELECT DISTINCT group_id, group_desc, convert(datetime, group_desc) FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 ORDER BY convert(datetime, group_desc)"
    Call LoadBox(lstGroup, txtSQL, 0)
End If

End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL As String

'Load tour list box
If KeyAscii = vbKeyReturn Then
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If
End If

End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL As String

    'Load tour list box
    If cmbTour.ListIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If
End Sub

Private Sub cmdAdd_Click()
Dim i As Integer
Dim x As Integer
Dim found As Boolean
    
    'Add tour and departure date into selection list
    'NB : there is a hidden list box whih contains the tour id and group id. This info is
    'passed into the report as a parameter
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If lstGroup.ListCount <= 0 Then Exit Sub
    For i = 0 To lstGroup.ListCount - 1
        If lstGroup.Selected(i) = True Then
            found = False
            For x = 0 To lstSelectionsData.ListCount - 1
                If CStr(Trim(lstSelectionsData.List(x))) = CStr(Trim(cmbTour.ItemData(cmbTour.ListIndex) & "," & lstGroup.ItemData(i))) Then
                    found = True
                    Exit For
                End If
            Next x
            If found = False Then
                'Add to lstSelections list box (displayed to user)
                lstSelections.AddItem "Tour : " & Trim(cmbTour.Text) & ",  Dept Date : " & lstGroup.List(i)
                'Add to lstSelectionsData list box (NOT displayed to user)
                lstSelectionsData.AddItem cmbTour.ItemData(cmbTour.ListIndex) & "," & lstGroup.ItemData(i)
                lstSelectionsData.ItemData(lstSelectionsData.NewIndex) = i
            End If
        End If
    Next i
End Sub

Private Sub cmdDelete_Click()
Dim x As Integer

    'Delete item from the selection list
    If lstSelections.ListCount <= 0 Then Exit Sub
    If lstSelections.ListIndex < 0 Then Exit Sub
    x = lstSelections.ListIndex
    lstSelections.RemoveItem x
    lstSelectionsData.RemoveItem x
End Sub

Private Sub cmdDeleteAll_Click()
Dim i As Integer
    'Clear selections
    If lstSelections.ListCount <= 0 Then Exit Sub
    lstSelections.clear
    lstSelectionsData.clear
End Sub

Private Sub cmdDeselectAll_Click()
Dim i As Integer
    'Clear selection list
    If lstGroup.ListCount <= 0 Then Exit Sub
    For i = 0 To lstGroup.ListCount - 1
        lstGroup.Selected(i) = False
    Next i
End Sub

Private Sub cmdExit_Click()
    'Exit
    Unload Me

End Sub

Private Sub cmdReport_Click()
    Dim frmTxt As String
    Dim frmGrpTxt As String
    Dim sort() As String
    Dim param() As String
    Dim subfrmTxt() As String
    Dim rptTitle As String
    Dim rptName As String
    Dim Status As String
    Dim checked As Boolean
    Dim i As Integer
    Dim tourgroups As String
    Dim brands As String
    Dim mode As String
    
    'Validate report list
    If lstReport01.selCount <= 0 And lstReport02.selCount <= 0 Then
        Call MsgBox("Select a reports(s).", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If lstReport01.selCount > 0 And lstReport02.selCount > 0 Then
        Call MsgBox("Please select reports from only one of the lists.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If lstReport02.selCount > 1 Then
        Call MsgBox("Please select only one of these reports from the list.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    If lstReport01.selCount > 0 Or (lstReport02.selCount > 0 And (lstReport02.Selected(0) Or lstReport02.Selected(1) Or lstReport02.Selected(2) Or lstReport02.Selected(3) Or lstReport02.Selected(4) Or lstReport02.Selected(5))) Then
        'Validate reservation status
        checked = False
        If lstReport01.selCount > 0 Then
            For i = 0 To 3
                If chkStat1(i).Value = vbChecked Then
                    checked = True
                    Exit For
                End If
            Next i
        ElseIf lstReport02.selCount > 0 And (lstReport02.Selected(0) Or lstReport02.Selected(1) Or lstReport02.Selected(2) Or lstReport02.Selected(3) Or lstReport02.Selected(4) Or lstReport02.Selected(5)) Then
            For i = 0 To 3
                If chkStat2(i).Value = vbChecked Then
                    checked = True
                    Exit For
                End If
            Next i
        End If
        
        If checked = False Then
            Call MsgBox("Select a reservation status.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        If lstReport01.selCount > 0 Then
            'Store reservation status
            Status = ""
            For i = 0 To 5
                If chkStat1(i).Value = vbChecked Then
                    If Status = "" Then
                        Status = chkStat1(i).Tag
                    Else
                        Status = Status & ", " & chkStat1(i).Tag
                    End If
                End If
            Next i
        Else
            'Store reservation status
            Status = ""
            For i = 0 To 5
                If chkStat2(i).Value = vbChecked Then
                    If Status = "" Then
                        Status = chkStat2(i).Tag
                    Else
                        Status = Status & ", " & chkStat2(i).Tag
                    End If
                End If
            Next i
        End If
        
    End If
    
    If lstReport01.selCount > 0 Then
    
        'Validate selection list
        If lstSelections.ListCount <= 0 Then
            Call MsgBox("Select a tour and departure date.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If lstSelections.ListCount > 1 Then
            ' dc-mod #1540
            If lstReport01.Selected(0) = True Then
                 Call MsgBox("Select ""All"" reports only accept a single tour and departure date.", vbExclamation, GetAppTitle)
                 Exit Sub
            End If
            ' If lstReport01.Selected(0) = True Or lstReport01.Selected(1) = True Then
            '     Call MsgBox("Cruise Arrival Transfer And Cruise Departure Transfer reports only accept a single tour and departure date.", vbExclamation, GetAppTitle)
            '     Exit Sub
            ' ElseIf lstReport01.Selected(12) = True Then
            '     Call MsgBox("Cruise Arrival Transfer report only accepts a single tour and departure date.", vbExclamation, GetAppTitle)
            '     Exit Sub
            ' ElseIf lstReport01.Selected(13) = True Then
            '     Call MsgBox("Cruise Departure Transfer report only accepts a single tour and departure date.", vbExclamation, GetAppTitle)
            '     Exit Sub
            ' End If
            ' end
        End If
        
        'tour#,group#;tour#,group#;tour#,group#;tour#,group#;etc...
        tourgroups = ""
        For i = 0 To lstSelectionsData.ListCount - 1
            If tourgroups = "" Then
                tourgroups = CStr(lstSelectionsData.List(i))
            Else
                tourgroups = tourgroups & ";" & CStr(CStr(lstSelectionsData.List(i)))
            End If
        Next i
        
    ElseIf lstReport02.selCount > 0 Then
        If lstReport02.Selected(0) Or lstReport02.Selected(1) Or lstReport02.Selected(2) Or lstReport02.Selected(3) Or lstReport02.Selected(4) Then
    
            'Validate brand list
            If lstBrand.selCount <= 0 Then
                Call MsgBox("Select a brand(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            'Validate Ship Name
            If txtShipName.Text = "" Then
                Call MsgBox("Please enter a ship name.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Validate Sailing From and End Dates
            If dtDatePick03.Value < dtDatePick01.Value Then
                Call MsgBox("Please enter a valid sailing date range.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'Determine brand selection criteria
            brands = ""
            If lstBrand.Selected(0) = True Then  'All brands are selected
                brands = ""
            Else    'only include selected brands
                For i = 1 To lstBrand.ListCount - 1
                    If lstBrand.Selected(i) = True Then
                        If Len(brands) = 0 Then
                            brands = lstBrand.ItemData(i)
                        Else
                            brands = brands & ", " & lstBrand.ItemData(i)
                        End If
                    End If
                Next i
            End If
        Else
            'Validate Ship Name
            If txtShipName2.Text = "" Then
                Call MsgBox("Please enter a ship name.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        
            mode = 0
            For i = 0 To 2
                If optMode(i).Value = True Then
                    mode = optMode(i).Tag
                    'Exit For
                End If
            Next i
        
        End If
        
    End If
            
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    
    If lstReport01.selCount > 0 Then
    
        ' dc-mod #1540
        Dim selectedTourGroups() As String
        Dim reportIndex As Integer
        selectedTourGroups = Split(tourgroups, ";")
        For reportIndex = 1 To (lstReport01.ListCount - 1)
            For i = 0 To UBound(selectedTourGroups)
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 3) Then
                    ReDim param(3)
                    param(1) = 0
                    param(2) = selectedTourGroups(i)
                    param(3) = Status
                    rptTitle = "Cruise Manifest"
                    rptName = gRPTDIR & "CruiseManifest.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 1) Then
                    ReDim param(3)
                    param(1) = 0
                    param(2) = selectedTourGroups(i)
                    param(3) = Status
                    rptTitle = "Cruise Manifest Europe - AMA"
                    rptName = gRPTDIR & "CruiseManifestEurope_AMA.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 4) Then
                    ReDim param(3)
                    param(1) = 1
                    param(2) = selectedTourGroups(i)
                    param(3) = Status
                    rptTitle = "Cruise Manifest"
                    rptName = gRPTDIR & "CruiseManifest.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 2) Then
                    ReDim param(3)
                    param(1) = 0
                    param(2) = selectedTourGroups(i)
                    param(3) = Status
                    rptTitle = "Cruise Manifest Europe"
                    rptName = gRPTDIR & "CruiseManifestEurope.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 5) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Meet and Greet"
                    rptName = gRPTDIR & "MeetNGreet.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 6) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Freedom of Choice"
                    rptName = gRPTDIR & "FreedomOfChoice.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 7) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Freedom of Choice (Cruising)"
                    rptName = gRPTDIR & "FreedomOfChoice_Cruise.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 8) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Dine Around Dinner Options"
                    rptName = gRPTDIR & "DineAroundDinner.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 9) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Tour Labels"
                    rptName = gRPTDIR & "NthAmericaTourLabels.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 10) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Comment Labels"
                    rptName = gRPTDIR & "NthAmericaCommentsLabels.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 11) Then
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Departure Report"
                    rptName = gRPTDIR & "Disembark.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 12) Then
                    ReDim param(3)
                    param(1) = Split(selectedTourGroups(i), ",")(0)
                    param(2) = Split(selectedTourGroups(i), ",")(1)
                    param(3) = Status
                    rptTitle = "Cruise Arrival Transfer"
                    rptName = gRPTDIR & "CruiseArrTransfer.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 13) Then
                    ReDim param(3)
                    param(1) = Split(selectedTourGroups(i), ",")(0)
                    param(2) = Split(selectedTourGroups(i), ",")(1)
                    param(3) = Status
                    rptTitle = "Cruise Departure Transfer"
                    rptName = gRPTDIR & "CruiseDepTransfer.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 14) Then
                    ReDim param(3)
                    If optSize(0).Value = True Then
                        param(1) = optSize(0).Tag
                    Else
                        param(1) = optSize(1).Tag
                    End If
                    param(2) = selectedTourGroups(i)
                    param(3) = Status
                    rptTitle = "Customer Address Labels"
                    rptName = gRPTDIR & "Cust_Address_Labels.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 15) Then
                    'ReDim param(3)
                    'If optSize(0).Value = True Then
                    '    param(1) = optSize(0).Tag
                    'Else
                    '    param(1) = optSize(1).Tag
                    'End If
                    'param(2) = tourgroups
                    'param(3) = Status
                    'param(1) = tourgroups
                    'param(2) = Status
                    'rptTitle = "Optional Excursions"
                    'rptName = gRPTDIR & "OptionalExcursions.rpt"
                    'Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    ReDim param(2)
                    param(1) = selectedTourGroups(i)
                    param(2) = Status
                    rptTitle = "Optional Excursions"
                    rptName = gRPTDIR & "OptionalExcursions.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                ' APP-4153 Start
                If lstReport01.Selected(0) = True Or (lstReport01.Selected(reportIndex) = True And reportIndex = 16) Then
                    ReDim param(3)
                    param(1) = chkIncWaitList.Value
                    param(2) = cmbTour.ItemData(cmbTour.ListIndex)
                    param(3) = lstGroup.ItemData(lstGroup.ListIndex)
                    rptTitle = "Flight Master"
                    rptName = gRPTDIR & "FlightMaster.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                End If
                ' APP-4153 End
            Next
        Next
        'end
        
    ElseIf lstReport02.selCount > 0 Then
        If lstReport02.Selected(2) = True Then ' New report (2) have to get parameters
            ReDim param(5)
            param(1) = Trim(txtShipName.Text)
            param(2) = CStr(dtDatePick01.Value)
            param(3) = brands
            param(4) = Status
            param(5) = CStr(dtDatePick03.Value)
            rptTitle = "Cruise Manifest - By Ship (Passport Details)"
            rptName = gRPTDIR & "CruiseManifest_ByShip_Passport.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        ElseIf lstReport02.Selected(0) = True Then
            ReDim param(5)
            param(1) = Trim(txtShipName.Text)
            param(2) = CStr(dtDatePick01.Value)
            param(3) = brands
            param(4) = Status
            param(5) = CStr(dtDatePick03.Value)
            rptTitle = "Cruise Manifest By Ship"
            rptName = gRPTDIR & "CruiseManifest_ByShip.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        ElseIf lstReport02.Selected(1) = True Then
            ReDim param(6)
            param(1) = 0
            param(2) = Trim(txtShipName.Text)
            param(3) = CStr(dtDatePick01.Value)
            param(4) = brands
            param(5) = Status
            param(6) = CStr(dtDatePick03.Value)
            rptTitle = "Cruise Manifest Europe By Ship"
            rptName = gRPTDIR & "CruiseManifestEurope_ByShip_AMA.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        ElseIf lstReport02.Selected(3) = True Then
            ReDim param(5)
            param(1) = Trim(txtShipName.Text)
            param(2) = CStr(dtDatePick01.Value)
            param(3) = brands
            param(4) = Status
            param(5) = CStr(dtDatePick03.Value)
            rptTitle = "Cruise Manifest By Ship(Pre/Post)"
            rptName = gRPTDIR & "CruiseManifest_ByShip_PrePost.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        ElseIf lstReport02.Selected(4) = True Then ' New report (3) have to get parameters
            ReDim param(5)
            param(1) = Trim(txtShipName.Text)
            param(2) = CStr(dtDatePick01.Value)
            param(3) = brands
            param(4) = Status
            param(5) = CStr(dtDatePick03.Value)
            rptTitle = "Cruise Land Manifest - By Ship"
            rptName = gRPTDIR & "CruiseLandManifest_ByShip.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        Else
            ReDim param(3)
            param(1) = Trim(txtShipName2.Text)
            param(2) = CStr(dtDatePick02.Value)
            param(3) = mode
            rptTitle = "Cabin Report By Ship"
            rptName = gRPTDIR & "Cabin_ByShip.rpt"
            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        End If
    End If
End Sub

Private Sub cmdSelectAll_Click()
Dim i As Integer
    'Select everything in list
    If lstGroup.ListCount <= 0 Then Exit Sub
    For i = 0 To lstGroup.ListCount - 1
        lstGroup.Selected(i) = True
    Next i
End Sub

Private Sub dtDatePick01_Change()
    dtDatePick03.Value = Format(dtDatePick01.Value, gDateFmt)
End Sub

Private Sub Form_Load()
Dim txtSQL$

    'initialise all list boxes
    cmbTour.clear
    lstGroup.clear
    lstSelections.clear
    lstSelectionsData.clear
    
    lstReport01.clear
    lstReport01.AddItem "All"
    lstReport01.ItemData(lstReport01.NewIndex) = -1
    lstReport01.AddItem "Cruise Manifest Europe - AMA"
    lstReport01.ItemData(lstReport01.NewIndex) = 0
    lstReport01.AddItem "Cruise Manifest Europe"
    lstReport01.ItemData(lstReport01.NewIndex) = 1
    lstReport01.AddItem "Cruise Manifest"
    lstReport01.ItemData(lstReport01.NewIndex) = 2
    lstReport01.AddItem "Cruise Manifest (with additional info)"
    lstReport01.ItemData(lstReport01.NewIndex) = 3
    lstReport01.AddItem "Meet and Greet"
    lstReport01.ItemData(lstReport01.NewIndex) = 4
    lstReport01.AddItem "Freedom of Choice"
    lstReport01.ItemData(lstReport01.NewIndex) = 5
    lstReport01.AddItem "Freedom of Choice (Cruising)"
    lstReport01.ItemData(lstReport01.NewIndex) = 6
    lstReport01.AddItem "Dine Around Dinner Options"
    lstReport01.ItemData(lstReport01.NewIndex) = 7
    lstReport01.AddItem "Tour Labels"
    lstReport01.ItemData(lstReport01.NewIndex) = 8
    lstReport01.AddItem "Comment Labels"
    lstReport01.ItemData(lstReport01.NewIndex) = 9
    lstReport01.AddItem "Departure Report"
    lstReport01.ItemData(lstReport01.NewIndex) = 10
    ' dc-mod #1540
    lstReport01.AddItem "Cruise Arrival Transfer"
    lstReport01.ItemData(lstReport01.NewIndex) = 11
    lstReport01.AddItem "Cruise Departure Transfer"
    lstReport01.ItemData(lstReport01.NewIndex) = 12
    ' end
    lstReport01.AddItem "Customer Address Labels"
    lstReport01.ItemData(lstReport01.NewIndex) = 13
    lstReport01.AddItem "Optional Excursions"
    lstReport01.ItemData(lstReport01.NewIndex) = 14
    ' APP-4153 Start
    lstReport01.AddItem "Flight Master"
    lstReport01.ItemData(lstReport01.NewIndex) = 15
    ' APP-4153 End
    lstReport01.ListIndex = 1
    
    lstReport02.clear
    lstReport02.AddItem "Cruise Manifest - By Ship"
    lstReport02.ItemData(lstReport02.NewIndex) = 0
    lstReport02.AddItem "Cruise Manifest Europe - By Ship"
    lstReport02.ItemData(lstReport02.NewIndex) = 1
    lstReport02.AddItem "Cruise Manifest - By Ship (Passport Details)"
    lstReport02.ItemData(lstReport02.NewIndex) = 2
    lstReport02.AddItem "Cruise Manifest - By Ship(Pre/Post)"
    lstReport02.ItemData(lstReport02.NewIndex) = 3
    lstReport02.AddItem "Cruise Land Manifest - By Ship"
    lstReport02.ItemData(lstReport02.NewIndex) = 4
    lstReport02.AddItem "Cabin Report - By Ship"
    lstReport02.ItemData(lstReport02.NewIndex) = 5
    
    lstReport02.ListIndex = 0
    
    dtDatePick01.Format = dtpCustom
    dtDatePick01.CustomFormat = gDateFmt
    dtDatePick01.Value = Format(Now, gDateFmt)
    
    dtDatePick02.Format = dtpCustom
    dtDatePick02.CustomFormat = gDateFmt
    dtDatePick02.Value = Format(Now, gDateFmt)
    
    dtDatePick03.Format = dtpCustom
    dtDatePick03.CustomFormat = gDateFmt
    dtDatePick03.Value = Format(DateAdd("d", 14, Now), gDateFmt)
    
    fra(2).Visible = False
        
    'load brand list
    txtSQL$ = "select id, description from dbo.lookup (nolock) where id > 0 and type = 'BRAND TYPE' order by description"
    Call LoadBox_wText(lstBrand, txtSQL, 0, vALL)
    lstBrand.Selected(0) = True
    
    fmeMain(0).ZOrder 0
End Sub

Private Sub lstBrand_Click()
Dim i As Integer
    
    'Select/Deselect appropriate brands within the list
    If lstBrand.ListIndex = 0 Then
        For i = 1 To lstBrand.ListCount - 1
            lstBrand.Selected(i) = False
        Next i
    Else
        lstBrand.Selected(0) = False
    End If
End Sub

Private Sub lstReport01_Click()
Dim i As Integer
    For i = 0 To lstReport02.ListCount - 1
        lstReport02.Selected(i) = False
    Next i
    
    If lstReport01.Selected(0) = True Or lstReport01.Selected(14) = True Then
        fra(2).Visible = True
    Else
        fra(2).Visible = False
    End If
    ' APP-4153 Start
    If lstReport01.Selected(0) = True Or lstReport01.Selected(16) = True Then
        chkIncWaitList.Visible = True
    Else
        chkIncWaitList.Visible = False
    End If
    ' APP-4153 End
    
    fmeMain(0).ZOrder 0

End Sub

Private Sub lstReport02_Click()
Dim i As Integer
    For i = 0 To lstReport01.ListCount - 1
        lstReport01.Selected(i) = False
    Next i
    
    If lstReport02.Selected(0) Or lstReport02.Selected(1) Or lstReport02.Selected(2) Or lstReport02.Selected(3) Or lstReport02.Selected(4) Then
        fmeMain(1).ZOrder 0
    ElseIf lstReport02.Selected(5) = True Then
        fmeMain(2).ZOrder 0
    Else
        fmeMain(1).ZOrder 0
    End If
End Sub

