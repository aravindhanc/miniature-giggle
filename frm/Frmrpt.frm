VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRpt 
   Caption         =   "Reports"
   ClientHeight    =   6450
   ClientLeft      =   3000
   ClientTop       =   1710
   ClientWidth     =   11340
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "Frmrpt.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6450
   ScaleWidth      =   11340
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Select Contracts for Exporting"
      Height          =   5655
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11175
      Begin VB.Frame fraDates 
         Caption         =   "Date Range"
         Height          =   2175
         Left            =   6360
         TabIndex        =   25
         Top             =   240
         Width           =   2775
         Begin VB.CheckBox chkChase 
            Alignment       =   1  'Right Justify
            Caption         =   "Chase"
            Height          =   255
            Left            =   90
            TabIndex        =   66
            Top             =   1200
            Width           =   845
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Leave Country"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   49
            Top             =   960
            Width           =   1575
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Cancelled"
            Height          =   255
            Index           =   5
            Left            =   1560
            TabIndex        =   47
            Top             =   720
            Width           =   1095
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Final Payment"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   44
            Top             =   720
            Width           =   1455
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Deposit"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   31
            Top             =   480
            Width           =   855
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Departure"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   30
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Creation "
            Height          =   255
            Index           =   3
            Left            =   1560
            TabIndex        =   27
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optDate 
            Caption         =   "Reminder "
            Height          =   255
            Index           =   4
            Left            =   1560
            TabIndex        =   26
            Top             =   480
            Width           =   975
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   300
            Index           =   0
            Left            =   720
            TabIndex        =   34
            Top             =   1440
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   78315523
            CurrentDate     =   36867
         End
         Begin MSComCtl2.DTPicker dtPick 
            Height          =   300
            Index           =   1
            Left            =   720
            TabIndex        =   35
            Top             =   1800
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "dd MMM yyyy"
            Format          =   78315523
            CurrentDate     =   36867
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "From:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   13
            Left            =   120
            TabIndex        =   32
            Top             =   1463
            Width           =   495
         End
         Begin VB.Label lbl 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "T&o:"
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   8
            Left            =   240
            TabIndex        =   28
            Top             =   1823
            Width           =   375
         End
      End
      Begin VB.Frame fraStatus 
         Caption         =   "Status"
         Height          =   2175
         Left            =   4560
         TabIndex        =   19
         Top             =   240
         Width           =   1695
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   41
            Tag             =   "U"
            Top             =   1680
            Width           =   1455
         End
         Begin VB.ListBox lstStatus 
            Height          =   1410
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   36
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame fraCon 
         Caption         =   "Company"
         Height          =   2175
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1815
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   40
            Tag             =   "U"
            Top             =   1680
            Width           =   1455
         End
         Begin VB.ListBox lstComp 
            Height          =   1185
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame fraTour 
         Caption         =   "Tour"
         Height          =   2175
         Left            =   2160
         TabIndex        =   50
         Top             =   240
         Width           =   2295
         Begin VB.CheckBox chkPastDates 
            Caption         =   "Include Past Tour Series"
            Height          =   375
            Left            =   120
            TabIndex        =   67
            Top             =   600
            Width           =   2055
         End
         Begin VB.ComboBox cmbGroup 
            Height          =   315
            Left            =   120
            TabIndex        =   52
            Top             =   1320
            Width           =   1935
         End
         Begin VB.ComboBox cmbTour 
            Height          =   315
            Left            =   120
            TabIndex        =   51
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label lblDepDate 
            Caption         =   "Dept Date:"
            Height          =   255
            Left            =   120
            TabIndex        =   53
            Top             =   1080
            Width           =   1095
         End
      End
      Begin Odyssey.ctlGetOfficeDept ctlGetOfficeDept1 
         Height          =   2175
         Left            =   120
         TabIndex        =   59
         Top             =   2520
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   5530
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   5415
      Index           =   2
      Left            =   0
      TabIndex        =   18
      Top             =   240
      Width           =   11175
      Begin VB.CheckBox chkOpenNote 
         Caption         =   "Open Notes Only"
         Height          =   375
         Left            =   240
         TabIndex        =   68
         Top             =   4800
         Width           =   2415
      End
      Begin VB.Frame fraDestination 
         Caption         =   "Destination "
         Height          =   4575
         Left            =   8040
         TabIndex        =   23
         Top             =   0
         Width           =   2895
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   42
            Tag             =   "U"
            Top             =   4200
            Width           =   2655
         End
         Begin VB.ListBox lstCtry 
            Height          =   3885
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   39
            Top             =   240
            Width           =   2655
         End
      End
      Begin VB.Frame fraNotation 
         Caption         =   "Notation Code"
         Height          =   4575
         Left            =   120
         TabIndex        =   29
         Top             =   0
         Width           =   4215
         Begin VB.ListBox lstNote 
            Height          =   3885
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   37
            Top             =   240
            Width           =   3975
         End
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Check All"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   38
            Tag             =   "U"
            Top             =   4200
            Width           =   2535
         End
      End
      Begin VB.Frame fraUsers 
         Caption         =   "Users"
         Height          =   4575
         Left            =   4440
         TabIndex        =   20
         Top             =   0
         Width           =   3375
         Begin VB.ListBox lstUser 
            Height          =   3210
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   45
            Top             =   840
            Width           =   3135
         End
         Begin VB.CommandButton cmdCheck 
            Caption         =   "Uncheck  All"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   43
            Tag             =   "C"
            Top             =   4200
            Width           =   2775
         End
         Begin VB.ComboBox cmbUsrGrp 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   480
            Width           =   3135
         End
         Begin VB.Label lbl 
            Caption         =   "User Group:"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   22
            Top             =   240
            Width           =   2055
         End
      End
   End
   Begin VB.Frame fra 
      Caption         =   "fra 1"
      Height          =   4935
      Index           =   1
      Left            =   240
      TabIndex        =   57
      Top             =   240
      Width           =   7455
      Begin Odyssey.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   4575
         Left            =   120
         TabIndex        =   58
         Top             =   240
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   8070
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   5535
      Index           =   5
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11175
      Begin VB.Frame fraAgentStatus 
         Caption         =   "Agent Status"
         Height          =   855
         Left            =   840
         TabIndex        =   62
         Top             =   2640
         Width           =   3615
         Begin VB.OptionButton optStat 
            Caption         =   "Both"
            Height          =   255
            Index           =   2
            Left            =   2640
            TabIndex        =   65
            Top             =   360
            Width           =   855
         End
         Begin VB.OptionButton optStat 
            Caption         =   "Credit"
            Height          =   255
            Index           =   1
            Left            =   1560
            TabIndex        =   64
            Top             =   360
            Width           =   855
         End
         Begin VB.OptionButton optStat 
            Caption         =   "Non-Credit"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   63
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.Frame fraDepRcvd 
         Caption         =   "Deposit Received"
         Height          =   855
         Left            =   840
         TabIndex        =   46
         Top             =   1560
         Width           =   2535
         Begin VB.OptionButton optDep 
            Caption         =   "Yes"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   11
            Top             =   360
            Width           =   735
         End
         Begin VB.OptionButton optDep 
            Caption         =   "No"
            Height          =   255
            Index           =   1
            Left            =   1440
            TabIndex        =   12
            Top             =   360
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.Frame fraDest 
         Caption         =   "Destination "
         Height          =   855
         Left            =   2400
         TabIndex        =   24
         Top             =   4320
         Width           =   2535
         Begin VB.OptionButton optDest 
            Caption         =   "Screen"
            Height          =   255
            Index           =   1
            Left            =   1440
            TabIndex        =   17
            Top             =   360
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optDest 
            Caption         =   "Printer"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   16
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Frame fraOutBal 
         Caption         =   "Outstanding Balances Only"
         Height          =   855
         Left            =   3840
         TabIndex        =   13
         Top             =   1560
         Width           =   2535
         Begin VB.OptionButton optBal 
            Caption         =   "No"
            Height          =   255
            Index           =   1
            Left            =   1440
            TabIndex        =   15
            Top             =   360
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton optBal 
            Caption         =   "Yes"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   14
            Top             =   360
            Width           =   735
         End
      End
      Begin VB.Label lbl 
         Caption         =   "Report Wizard Complete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   6
         Left            =   2393
         TabIndex        =   10
         Top             =   480
         Width           =   3015
      End
      Begin VB.Label lbl 
         Caption         =   "Click Finish to view the report"
         Height          =   375
         Index           =   5
         Left            =   2640
         TabIndex        =   9
         Top             =   1080
         Width           =   2415
      End
   End
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   5415
      Index           =   3
      Left            =   0
      TabIndex        =   48
      Top             =   120
      Width           =   7815
      Begin Odyssey.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   4815
         Left            =   240
         TabIndex        =   56
         Top             =   120
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   8493
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Frame4"
      Height          =   5055
      Index           =   4
      Left            =   120
      TabIndex        =   60
      Top             =   120
      Width           =   8655
      Begin Odyssey.ctlGetIndCust ctlGetIndCust1 
         Height          =   4335
         Left            =   360
         TabIndex        =   61
         Top             =   480
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   7646
      End
   End
   Begin VB.PictureBox picNav 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   11340
      TabIndex        =   2
      Top             =   5880
      Width           =   11340
      Begin VB.TextBox txtRptName 
         BackColor       =   &H0000FFFF&
         Height          =   375
         Left            =   1320
         TabIndex        =   55
         Text            =   "Text1"
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtRptIdx 
         BackColor       =   &H0000FFFF&
         Height          =   375
         Left            =   1680
         TabIndex        =   54
         Text            =   "-1"
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Finish"
         Height          =   312
         Index           =   4
         Left            =   6600
         MaskColor       =   &H00000000&
         TabIndex        =   7
         Tag             =   "104"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "&Next >"
         Height          =   312
         Index           =   3
         Left            =   4560
         MaskColor       =   &H00000000&
         TabIndex        =   6
         Tag             =   "103"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "< &Back"
         Height          =   312
         Index           =   2
         Left            =   3435
         MaskColor       =   &H00000000&
         TabIndex        =   5
         Tag             =   "102"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   312
         Index           =   1
         Left            =   2250
         MaskColor       =   &H00000000&
         TabIndex        =   4
         Tag             =   "101"
         Top             =   120
         Width           =   1092
      End
      Begin VB.CommandButton cmdNav 
         Caption         =   "Help"
         Height          =   312
         Index           =   0
         Left            =   108
         MaskColor       =   &H00000000&
         TabIndex        =   3
         Tag             =   "100"
         Top             =   120
         Width           =   1092
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   7800
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         Index           =   2
         X1              =   0
         X2              =   7800
         Y1              =   30
         Y2              =   30
      End
   End
End
Attribute VB_Name = "frmRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season
' kt-mod APP-5013 - 2017-06-15 Notation by Notation Creator report - add the option of filtering by Open Note
' kt-mod APP-5258 - 2017-07-13 Running by Creation Date with same from/to date range not working due to Time Stamp
' kt-mod APP-5482 - 2017-08-01 Running an sql Job in Job Scheduler and then to Odyssey Admin reports - kicks you out of Odyssey
Option Explicit

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Const rptMaxFrames                          As Integer = 6
Dim rptStepFrame(0 To rptMaxFrames - 1)     As Integer
Dim rptTotFrames                            As Integer
Dim currentStep                             As Integer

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
    Dim txtSQL$
    If Not Loading Then
        cmbGroup.clear
        If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
            txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 "
            Call LoadBox(cmbGroup, txtSQL, 0)
        End If
    End If
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
    Dim txtSQL$
    If Not Loading Then
        If KeyAscii = 13 Then
            If cmbTour.ListIndex >= 0 Then Exit Sub
            If Len(Trim$(cmbTour.Text)) <= 0 Then Exit Sub
            If IsNumeric(cmbTour.Text) = True Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
            Else
                ' dc-mod #1541
                sKeyword = cmbTour.Text
                ' end
                If chkPastDates.Value = vbChecked Then
                    txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
                Else
                    txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
                End If
            End If
            If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                cmbTour.clear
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
    End If
End Sub
Private Sub cmbTour_LostFocus()
    Dim txtSQL$
    If Not Loading Then
        If cmbTour.ListIndex >= 0 Then Exit Sub
        If Len(Trim$(cmbTour.Text)) <= 0 Then Exit Sub
        If IsNumeric(cmbTour.Text) = True Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text)
        Else
            ' dc-mod #1541
            sKeyword = cmbTour.Text
            ' end
            If chkPastDates.Value = vbChecked Then
                txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
            Else
                txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim$(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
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
Private Sub cmbUsrGrp_Click()
    Dim txtSQL$
    lstUser.clear
    If cmbUsrGrp.ListIndex > 0 Then
        txtSQL$ = "SELECT usr_id + '- ' + usr_name AS usr, usr_id FROM users WHERE usr_group = '" & cmbUsrGrp.ItemData(cmbUsrGrp.ListIndex) & "' ORDER BY usr_id"
    Else
        txtSQL$ = "SELECT usr_id + '- ' + usr_name AS usr, usr_id FROM users ORDER BY usr_id"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        RECSET(0).MoveFirst
        Do Until RECSET(0).EOF
            lstUser.AddItem RECSET(0)("usr")
            lstUser.Selected(lstUser.NewIndex) = True
            RECSET(0).MoveNext
        Loop
        If lstUser.ListCount > 0 Then
            lstUser.ListIndex = 0
        End If
        cmdCheck(4).Caption = "Uncheck All"
        cmdCheck(4).Tag = "C"
    End If
End Sub
Private Sub cmdCheck_Click(Index As Integer)
    Dim i As Integer
    
    Select Case Index
    Case 0: 'lstComp
        If cmdCheck(0).Tag = "U" Then
            For i = 0 To lstComp.ListCount - 1
                If lstComp.Selected(i) = False Then
                   lstComp.Selected(i) = True
                End If
            Next i
            cmdCheck(0).Caption = "Uncheck All"
            cmdCheck(0).Tag = "C"
        Else
            For i = 0 To lstComp.ListCount - 1
                If lstComp.Selected(i) = True Then
                   lstComp.Selected(i) = False
                End If
            Next i
            cmdCheck(0).Caption = "Check All"
            cmdCheck(0).Tag = "U"
        End If
    Case 1: 'lstPackage
    Case 2: 'lstStatus
        If cmdCheck(2).Tag = "U" Then
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.Selected(i) = False Then
                   lstStatus.Selected(i) = True
                End If
            Next i
            cmdCheck(2).Caption = "Uncheck All"
            cmdCheck(2).Tag = "C"
        Else
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.Selected(i) = True Then
                   lstStatus.Selected(i) = False
                End If
            Next i
            cmdCheck(2).Caption = "Check All"
            cmdCheck(2).Tag = "U"
        End If
    Case 3: 'lstCtry
        If cmdCheck(3).Tag = "U" Then
            For i = 0 To lstCtry.ListCount - 1
                If lstCtry.Selected(i) = False Then
                   lstCtry.Selected(i) = True
                End If
            Next i
            cmdCheck(3).Caption = "Uncheck All"
            cmdCheck(3).Tag = "C"
        Else
            For i = 0 To lstCtry.ListCount - 1
                If lstCtry.Selected(i) = True Then
                   lstCtry.Selected(i) = False
                End If
            Next i
            cmdCheck(3).Caption = "Check All"
            cmdCheck(3).Tag = "U"
        End If
    Case 4: 'lstUsr
        If cmdCheck(4).Tag = "U" Then
            For i = 0 To lstUser.ListCount - 1
                If lstUser.Selected(i) = False Then
                   lstUser.Selected(i) = True
                End If
            Next i
            cmdCheck(4).Caption = "Uncheck All"
            cmdCheck(4).Tag = "C"
        Else
            For i = 0 To lstUser.ListCount - 1
                If lstUser.Selected(i) = True Then
                   lstUser.Selected(i) = False
                End If
            Next i
            cmdCheck(4).Caption = "Check All"
            cmdCheck(4).Tag = "U"
        End If
    Case 5: 'lstNote
        If cmdCheck(5).Tag = "U" Then
            For i = 0 To lstNote.ListCount - 1
                If lstNote.Selected(i) = False Then
                   lstNote.Selected(i) = True
                End If
            Next i
            cmdCheck(5).Caption = "Uncheck All"
            cmdCheck(5).Tag = "C"
        Else
            For i = 0 To lstNote.ListCount - 1
                If lstNote.Selected(i) = True Then
                   lstNote.Selected(i) = False
                End If
            Next i
            cmdCheck(5).Caption = "Check All"
            cmdCheck(5).Tag = "U"
        End If
    End Select
End Sub
Private Sub cmdNav_Click(Index As Integer)
    Dim rx      As Integer
    
    rx = CInt(Me.txtRptIdx)
    
    Select Case Index
    Case 1:     'Cancel
        Unload Me
    Case 2:     'Previous
        SetStep -1
    Case 3:     'Next
        SetStep 1
    Case 4:     'Finish
        Call runReport
    End Select
End Sub
Private Sub Form_Initialize()
    SetRptFrames
End Sub
Private Sub Form_Load()
    
    Dim i           As Integer
    Dim txtSQL$
    Dim x           As String
    
    ' App-5482 Start
    If gDB.state = 1 Then
        gDB.Close
        gDB.ConnectionString = gCONSTMT
        gDB.Open
    End If
    ' App-5482 End
    
    DTPick(0).Value = Now
    DTPick(1).Value = Now
    
    With Me.fra(0)
        .Caption = ""
        .BorderStyle = vb6BorderStyleNone
        For i = Me.fra.LBound + 1 To Me.fra.UBound
            Me.fra(i).Caption = ""
            Me.fra(i).BorderStyle = vb6BorderStyleNone
        Next i
    End With
    
    x = gDB.ConnectionString
    Me.ctlGetOfficeDept1.ConnectionString = x
    Me.ctlGetCustSelections1.ConnectionString = x
    Me.ctlGetProdSelections1.HideTourCodes = True
    Me.ctlGetProdSelections1.ConnectionString = x
    Me.ctlGetIndCust1.ConnectionString = x
    
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'USER GROUP' AND id > 0 ORDER BY description"
    Call LoadBox_wText(cmbUsrGrp, txtSQL, 0, "All")
    txtSQL = "SELECT company_code, company_name FROM company"
    Call LoadBox(lstComp, txtSQL, 0)
    For i = 0 To lstComp.ListCount - 1
        If lstComp.ItemData(i) = gCoID Then
            lstComp.Selected(i) = True
        End If
    Next
    
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'NOTATION CATEGORY' AND id > 0 ORDER BY description"
    Call LoadBox(lstNote, txtSQL, 0)
                  
    With Me.lstStatus
        .clear
        'KC Mod 2494, 2 Nov 2007
        'Remove the On Request Option and renumber other items.
'        .AddItem "On Request" 'R
'        .ItemData(.NewIndex) = 0
        .AddItem "Confirmed" 'Q
        .ItemData(.NewIndex) = 0
        .AddItem "Operation" 'O
        .ItemData(.NewIndex) = 1
        .AddItem "Cancelled" 'X
        .ItemData(.NewIndex) = 2
        'KC Mod 360, 9 August 2006
        'Include 'Option' status
        .AddItem "Option" 'U
        .ItemData(.NewIndex) = 3
        .AddItem "Cancelled Option" 'XU
        .ItemData(.NewIndex) = 4
    End With
    
    'KC Mod 2494, 2 Nov 2007
    'Disable Chase box
    chkChase.enabled = False
    
    txtSQL$ = "SELECT country_id, country_name FROM country ORDER by country_name"
    Call LoadBox(lstCtry, txtSQL$, 0)
    
    SetRptFrames
    currentStep = 0
    SetStep 0
                
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    
    On Error Resume Next
    
    If Me.height < 5950 Then Me.height = 5940
    If Me.width < 9210 Then Me.width = 9210
    
    With Me.fra(0)
        .Left = Me.ScaleLeft
        .Top = Me.ScaleTop
        .width = Me.ScaleWidth - (.Left + 300)
        .height = Me.ScaleHeight - (Me.picNav.height + 150)
        For i = Me.fra.LBound + 1 To Me.fra.UBound
            Me.fra(i).Left = .Left
            Me.fra(i).height = .height
            Me.fra(i).Top = .Top
            Me.fra(i).width = .width
        Next i
    End With
    With Me.ctlGetCustSelections1
        .Top = 0
        .height = Me.fra(0).height - 150
        .width = Me.fra(0).width - 150
        .Left = 0
        Me.ctlGetProdSelections1.Left = .Left
        Me.ctlGetProdSelections1.Top = .Top
        Me.ctlGetProdSelections1.width = .width
        Me.ctlGetProdSelections1.height = .height
        Me.ctlGetIndCust1.Left = .Left
        Me.ctlGetIndCust1.Top = .Top
        Me.ctlGetIndCust1.width = .width
        Me.ctlGetIndCust1.height = .height
    End With
    With Me.ctlGetOfficeDept1
        .width = Me.fra(0).width - (.Left + 150)
        .Top = Me.fraCon.Top + Me.fraCon.height + 150
        .height = Me.fra(0).height - _
            (Me.fraCon.height + Me.fraCon.Top + 300)
        'don't remove these two lines - the scroll bars
        'on the list box disappear for some reason. This
        'seems to get around the problem
        .Visible = False
        .Visible = True
        'Good one Microsoft
    End With
    Me.Line1(2).x2 = Me.width
    Me.Line1(3).x2 = Me.width
End Sub
Private Sub SetStep(stepDir As Integer)

    Dim i   As Integer
    Dim r   As Integer
    Dim s   As Integer
    Dim f   As Integer

    r = CInt(Me.txtRptIdx)
    If r > -1 Then
        s = currentStep + stepDir
        f = rptStepFrame(s)
        For i = Me.fra.LBound To f - 1
            Me.fra(i).Visible = False
        Next i
        For i = f + 1 To Me.fra.UBound
            Me.fra(i).Visible = False
        Next i
        Me.fra(f).Visible = True
        currentStep = s
        Me.cmdNav(2).enabled = True
        Me.cmdNav(3).enabled = True
        Me.cmdNav(4).enabled = False
        If currentStep = rptTotFrames - 1 Then
            Me.cmdNav(3).enabled = False
            Me.cmdNav(4).enabled = True
        Else
            If currentStep = 0 Then
                Me.cmdNav(2).enabled = False
            End If
        End If
    End If
    

End Sub
Private Sub SetRptFrames()

    Dim i   As Integer
    Dim r   As Integer
    
    Me.fraTour.enabled = False
    Me.cmbGroup.enabled = False
    Me.cmbTour.enabled = False
    Me.lblDepDate.enabled = False
    Me.fraNotation.enabled = False  'Not used
    Me.fraUsers.enabled = False
    Me.fraDestination.enabled = False
    
    Me.fraAgentStatus.Visible = False
    For i = Me.optDate.LBound To Me.optDate.UBound
        Me.optDate(i).enabled = False
    Next i
    
    r = CInt(Me.txtRptIdx)
    If r > -1 Then
        Select Case r
        Case 0: 'departure date
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(0).enabled = True
            optDate(0).Value = True
        Case 1: 'creation Date
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(3).enabled = True
            optDate(3).Value = True
        Case 2, 22, 24: 'deposit date
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(1).enabled = True
            optDate(1).Value = True
            'KC Mod 2494, 2 Nov 2007
            'Enable Chase box
            chkChase.enabled = True
        Case 3, 23: 'final payment
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(2).enabled = True
            optDate(2).Value = True
            'KC Mod 2494, 2 Nov 2007
            'Enable Chase box
            chkChase.enabled = True
            Me.fraAgentStatus.Visible = True
            Me.optStat(0) = False
            Me.optStat(1) = False
            Me.optStat(2) = True
        Case 4:    'cancellation
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(5).enabled = True
            optDate(5).Value = True
        Case 5:    'creator
            rptTotFrames = 6
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 3
            rptStepFrame(4) = 4
            rptStepFrame(5) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = True
            optDate(0).enabled = True
            optDate(1).enabled = True
            optDate(3).enabled = True
            If InStr(1, Me.Caption, "Departure") > 0 Then
                optDate(0).Value = True
            ElseIf InStr(1, Me.Caption, "Deposit") > 0 Then
                optDate(1).Value = True
            Else
                optDate(3).Value = True
            End If
        Case 6: 'operator
            rptTotFrames = 4
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 4
            rptStepFrame(3) = 5
            fraNotation.Visible = False
            fraUsers.Visible = True
            fraDestination.Visible = True
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = True
            fraDestination.enabled = False
            fraStatus.enabled = True
            fraOutBal.enabled = True
            optDate(0).enabled = True
            optDate(0).Value = True
            optDate(2).enabled = False
            optDate(3).enabled = True
        Case 7: 'destination
            rptTotFrames = 6
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 3
            rptStepFrame(4) = 4
            rptStepFrame(5) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = False
            fraDestination.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = True
            If InStr(1, Me.Caption, "Departure") > 0 Then
                optDate(0).Value = True
            Else
                optDate(3).Value = True
            End If
            optDate(0).enabled = True
            optDate(3).enabled = True
        Case 8: 'leave
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraNotation.Visible = False
            fraUsers.Visible = False
            fraDestination.Visible = False
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraDestination.enabled = True
            fraStatus.enabled = True
            'KC Mod ?, 2 Nov 2007
            'Select default status
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.List(i) = "Confirmed" Or lstStatus.List(i) = "Operation" Then
                    lstStatus.Selected(i) = True
                End If
            Next
            fraOutBal.enabled = True
            optDate(6).Value = True
            optDate(6).enabled = True
        Case 12: 'notation creator
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraNotation.enabled = True
            fraDestination.enabled = False
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = False
            optDate(3).enabled = True
            optDate(3).Value = True
            optDate(4).enabled = True
        Case 13: 'Notation Operator
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraNotation.enabled = True
            fraDestination.enabled = False
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = False
            optDate(3).enabled = True
            optDate(3).Value = True
            optDate(4).enabled = True
        Case 14: 'Notation By Reservation
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraNotation.enabled = True
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = False
            optDate(3).enabled = True
            optDate(3).Value = True
            optDate(4).enabled = True
        Case 15: 'Tour summary
            rptTotFrames = 4
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 5
            Me.fraTour.enabled = True
            Me.cmbGroup.enabled = True
            Me.cmbTour.enabled = True
            Me.lblDepDate.enabled = True
            fraStatus.enabled = False
            fraCon.enabled = False
            fraDates.Visible = True
            fraDates.enabled = False
        Case 16, 17: 'Reservations By Customer/Reservations By Online Customers
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(3).enabled = True
            optDate(3).Value = True
        Case 19: 'Cancelled Options
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.List(i) = "Cancelled Option" Then
                    lstStatus.Selected(i) = True
                End If
            Next
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(5).enabled = True
            optDate(5).Value = True
        Case 20: 'Confirmed Options
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.List(i) = "Cancelled Option" Then
                    lstStatus.Selected(i) = True
                End If
            Next
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.List(i) = "Confirmed" Or lstStatus.List(i) = "Operation" Then
                    lstStatus.Selected(i) = True
                Else
                    lstStatus.Selected(i) = False
                End If
            Next
        Case 21: 'Options due to Expire
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            For i = 0 To lstStatus.ListCount - 1
                If lstStatus.List(i) = "Option" Then
                    lstStatus.Selected(i) = True
                End If
            Next
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            
        Case 25:    'Agent Incentive
            rptTotFrames = 6
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 2
            rptStepFrame(3) = 3
            rptStepFrame(4) = 4
            rptStepFrame(5) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraUsers.enabled = True
            fraStatus.enabled = True
            fraOutBal.enabled = True
            optDate(0).enabled = True
            optDate(3).enabled = True
            If InStr(1, Me.Caption, "Departure") > 0 Then
                optDate(0).Value = True
            ElseIf InStr(1, Me.Caption, "Deposit") > 0 Then
                optDate(1).Value = True
            Else
                optDate(3).Value = True
            End If
            
        Case Else:
            rptTotFrames = 5
            rptStepFrame(0) = 0
            rptStepFrame(1) = 1
            rptStepFrame(2) = 3
            rptStepFrame(3) = 4
            rptStepFrame(4) = 5
            fraStatus.enabled = True
            fraCon.enabled = True
            fraDates.Visible = True
            fraDates.enabled = True
            fraOutBal.enabled = True
            optDate(0).enabled = True
            optDate(0).Value = True
        End Select
        SetStep 0
     End If
End Sub
Private Sub runReport()
    
    Dim frmTxt$, rval$, iLoc$, sOptDate$
    Dim x&
    Dim frmGrpTxt$
    Dim i                       As Long
    Dim stDate                  As String
    Dim endDate                 As String
    Dim usr                     As String
    Dim svar()                  As String
    Dim vcomma                  As String
    Dim Status                  As String
    Dim s                       As String
    Dim s1                      As String
    Dim comp                    As String
    Dim sPckg                   As String
    Dim sCntry                  As String
    Dim ParComp                 As String
    Dim parMrkt                 As String
    Dim parCntry                As String
    Dim sNote                   As String
    Dim parNote                 As String
    Dim RECS                    As Long
    Dim flag                    As Integer
    Dim iCounter                As Integer
    Dim rptName                 As String
    Dim rptTitle                As String
    Dim rptIndex                As Integer
    
    Dim sort()                  As String
    Dim subfrmTxt()             As String
    Dim param()                 As String
    Dim w1                      As String
    
    Dim pDept                   As String
    Dim pOffice                 As String
    
    Dim custTypes               As String
    Dim custMarkets             As String
    Dim rtlc                    As String
    Dim atyp                    As String
    Dim aSubTyp                 As String
    Dim indCust                 As String
    
    Dim brands                  As String
    Dim packageTypes            As String
    Dim tourMarkets             As String
    Dim tourClassifications     As String
    
    rptIndex = CInt(Me.txtRptIdx)
    custTypes = ""
    custMarkets = ""
    rtlc = ""
    atyp = ""
    aSubTyp = ""
    
    With Me.ctlGetProdSelections1
        brands = Replace(.GetSelectedBrandsKey, vbTab, ",")
        packageTypes = Replace(.GetSelectedPackageTypesKey, vbTab, ",")
        tourMarkets = Replace(.GetSelectedTourMarketsKey, vbTab, ",")
        tourClassifications = Replace(.GetSelectedTourClassesKey, vbTab, ",")
    End With
    
    With Me.ctlGetCustSelections1
        custTypes = Replace(.GetSelectedCustomerTypeKey, vbTab, ",")
        custMarkets = Replace(.GetSelectedCustomerMarketKey, vbTab, ",")
        rtlc = Replace(.GetSelectedCustomerChainKey, vbTab, ",")
        atyp = Replace(.GetSelectedAgentTypeKey, vbTab, ",")
        aSubTyp = Replace(.GetSelectedAgentSubTypeKey, vbTab, ",")
    End With

    With Me.ctlGetIndCust1
        indCust = Replace(.GetSelectedCustomersKey, vbTab, ",")
    End With
    With Me.ctlGetOfficeDept1
        pOffice = Replace(.GetSelectedOfficesKey, vbTab, ",")
        pDept = Replace(.GetSelectedDepartmentsKey, vbTab, ",")
    End With
    
    RECS = 0
    usr = ""
    frmTxt$ = ""
    parMrkt = ""
    frmGrpTxt = ""
    
    If DTPick(0).Value > DTPick(1).Value Then
        MsgBox "Please check the date range", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    flag = 0
    For i = 0 To lstStatus.ListCount - 1
        If i = 0 Then
'            s = "'R'"
            s = "'Q'"
        ElseIf i = 1 Then
            s = "'O'"
        ElseIf i = 2 Then
            s = "'X'"
        'KC Mod 360, 9 August 2006
        'Include 'Option' status
        ElseIf i = 3 Then
            s = "'U'"
        ElseIf i = 4 Then
            s = "'XU'"
        End If
        
        If lstStatus.Selected(i) = True Then
            If flag = 0 Then
                iCounter = 0
                Status = s
                flag = 1
            Else
                Status = Status & ", " & s
                iCounter = iCounter + 1
            End If
        End If
    Next i
    If rptIndex <> 15 Then
        If flag = 0 Then
            Call MsgBox("At least one status field must be checked.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        flag = 0
       iCounter = 0
       s = ""
       s1 = ""
       ParComp = ""
        'set company value
        For i = 0 To lstComp.ListCount - 1
            If lstComp.Selected(i) = True Then
                s = lstComp.ItemData(i)
                s1 = lstComp.List(i)
                If flag = 0 Then
                    iCounter = 0
                    comp = s
                    ParComp = s1
                    flag = 1
                Else
                    comp = comp & ", " & s
                    ParComp = ParComp & ", " & s1
                    iCounter = iCounter + 1
                End If
            End If
        Next i
        If flag = 0 Then
            Call MsgBox("At least one company must be checked.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        flag = 0
        iCounter = 0
        s = ""
        s1 = ""
        
        ' build country string
        flag = 0
        iCounter = 0
        s = ""
        s1 = ""
        'set market string
        For i = 0 To lstCtry.ListCount - 1
            If lstCtry.Selected(i) = True Then
                s = lstCtry.ItemData(i)
                s1 = lstCtry.List(i)
                If flag = 0 Then
                    iCounter = 0
                    sCntry = s
                    parCntry = s1
                    flag = 1
                Else
                    sCntry = sCntry & ", " & s
                    parCntry = Trim$(parCntry) & ", " & Trim$(s1)
                    iCounter = iCounter + 1
                End If
            End If
        Next i
        flag = 0
        iCounter = 0
        s = ""
        s1 = ""
        'set notation_code value
        If rptIndex = 12 Or rptIndex = 13 Or rptIndex = 14 Then
            For i = 0 To lstNote.ListCount - 1
                If lstNote.Selected(i) = True Then
                s = lstNote.ItemData(i)
                s1 = lstNote.List(i)
                    If flag = 0 Then
                        iCounter = 0
                        sNote = s
                        parNote = s1
                        flag = 1
                    Else
                        sNote = sNote & ", " & s
                        parNote = parNote & ", " & s1
                        iCounter = iCounter + 1
                    End If
                End If
            Next i
            If flag = 0 Then
                Call MsgBox("At least one notation code must be checked.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        flag = 0
        iCounter = 0
        s = ""
        s1 = ""
        If rptIndex = 8 Then
            If Len(packageTypes) < 1 Then
                MsgBox "At least one package type must be checked.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
      
        'convert date formats to crystal rpts date format
        stDate = "DateTime(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ", 00,00,00)" ' APP-5258
        endDate = "DateTime(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ", 23,59,59)" ' APP-5258
        
        flag = 0
        If rptIndex = 5 Or rptIndex = 6 Or rptIndex = 12 Or rptIndex = 13 Then
            For i = 0 To lstUser.ListCount - 1
                If lstUser.Selected(i) Then
                    iCounter = iCounter + 1
                    RECS = RECS + 1
                    ReDim Preserve svar(1 To RECS)
                    lstUser.ListIndex = i
                    svar(RECS) = FixQuote(Left$(lstUser.Text, (InStr(lstUser.Text, "- ")) - 1))
                End If
            Next i
            If RECS < 1 Then
                Call MsgBox("You must select a user.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            For i = 1 To RECS
                If i > 1 Then
                    vcomma = ", "
                Else
                    vcomma = ""
                End If
                usr = usr & vcomma & "'" & svar(i) & "'"
            Next i
        End If
    End If
        
    rptName = gRPTDIR & Me.txtRptName
    rptTitle = Me.Caption

    Select Case rptIndex
    Case 0:  'Departure Date
        frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(4)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(4) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 1:  'Creation Date
        frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
            
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 2, 22, 24:  'Deposit Date
        If rptIndex = 24 Then
            If chkChase.Value = vbUnchecked Then
                frmTxt$ = "{trip_header_view.deposit_due2_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "(({trip_header_view.option_date_chase} in " & stDate & " to " & endDate & " )"
                frmTxt$ = frmTxt & " OR (({trip_header_view.deposit_due2_date} in " & stDate & " to " & endDate & ") and {trip_header_view.option_date_chase} = Date(2000,1,1)))"
            End If
        Else
            If chkChase.Value = vbUnchecked Then
                frmTxt$ = "{trip_header_view.option_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "(({trip_header_view.option_date_chase} in " & stDate & " to " & endDate & " )"
                frmTxt$ = frmTxt & " OR (({trip_header_view.option_date} in " & stDate & " to " & endDate & ") and {trip_header_view.option_date_chase} = Date(2000,1,1)))"
            End If
        End If
        
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
                
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 3, 23:  'Final Payment Date
        If chkChase.Value = vbUnchecked Then
            frmTxt$ = "{trip_header_view.followup_date} in " & stDate & " to " & endDate & ""
        Else
            frmTxt$ = "(({trip_header_view.followup_date_chase} in " & stDate & " to " & endDate & " )"
            frmTxt$ = frmTxt & " OR (({trip_header_view.followup_date} in " & stDate & " to " & endDate & ") and {trip_header_view.followup_date_chase} = Date(2000,1,1)))"
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        If Me.optStat(0) Then
            frmTxt$ = frmTxt$ & " and {customer.agency_status_code}<>4"
            rptTitle = rptTitle & " (Non-Credit Agents)"
        ElseIf Me.optStat(1) Then
            frmTxt$ = frmTxt$ & " and {customer.agency_status_code}=4"
            rptTitle = rptTitle & " (Credit Agents)"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 4:  'Cancellation Date
        frmTxt$ = "{fit_trip_history.history_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeHistBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(3)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 5:  'Creator
        If optDate(3).Value = True Then 'creation date
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & " AND {trip_header_view.creator} in [" & usr & "]"
            End If
        ElseIf optDate(0).Value = True Then 'departure date
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & " AND {trip_header_view.creator} in [" & usr & "]"
            End If
        ElseIf optDate(5).Value = True Then 'cancelled date
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & " AND {trip_header_view.creator} in [" & usr & "]"
            End If
        Else ' deposit_date
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.option_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.option_date} in " & stDate & " to " & endDate & " AND {trip_header_view.creator} in [" & usr & "]"
            End If
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        If optDate(3).Value = True Then
            sOptDate = "Creation Date"
        ElseIf optDate(0).Value = True Then
            sOptDate = "Departure Date"
        ElseIf optDate(1).Value = True Then
            sOptDate = "Deposit Date"
        End If
        
        ReDim param(5)
        param(1) = CStr(Left$(ParComp, 255))
        If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
            param(2) = CStr("All")
        Else
            param(2) = CStr(Left$(usr, 255))
        End If
        param(3) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(4) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(5) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 6:  'Operator
        If optDate(3).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & " AND {trip_header_view.operator} in [" & usr & "]"
            End If
        ElseIf optDate(0).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & " AND {trip_header_view.operator} in [" & usr & "]"
            End If
        Else
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{trip_header_view.option_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{trip_header_view.option_date} in " & stDate & " to " & endDate & " AND {trip_header_view.operator} in [" & usr & "]"
            End If
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        If optDate(3).Value = True Then
            sOptDate = "Creation Date"
        ElseIf optDate(0).Value = True Then
            sOptDate = "Departure Date"
        ElseIf optDate(1).Value = True Then
            sOptDate = "Deposit Date"
        End If
        ReDim param(7)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(3) = CStr(Left$(ParComp, 255))
        param(4) = CStr(Left$(parMrkt, 255))
        param(5) = CStr(sOptDate)
        If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
            param(6) = CStr("All")
        Else
            param(6) = CStr(Left$(usr, 255))
        End If
        param(7) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 7:  'Destination
        If optDate(0).Value = True Then
            frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
        ElseIf optDate(3).Value = True Then
            frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        If Len(sCntry) > 0 Then
            frmTxt$ = frmTxt$ & " AND {city.country_id} IN [" & sCntry & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(4)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(4) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 8:  'Leave Country Date
        frmTxt$ = "{trip_header_view.leave_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(4)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(4) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 9:  'Wait List Report
        frmTxt$ = "{fit_trip_detail_supplier.detail_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(4)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(4) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 10:  'Requiring documents
        frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(4)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(4) = CStr(Status)
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 11:     'operations report
        frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(5)
        param(0) = CStr(Left$(ParComp, 255))
        param(1) = CStr(Status)
        param(2) = CStr(Left$(parMrkt, 255))
        param(3) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(4) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 12:  'Notation By Creator
        If optDate(3).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{note_report_view.note_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{note_report_view.note_date} in " & stDate & " to " & endDate & " AND {note_report_view.usr_id} in [" & usr & "]"
            End If
        ElseIf optDate(4).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{note_report_view.reminder_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{note_report_view.reminder_date} in " & stDate & " to " & endDate & " AND {note_report_view.usr_id} in [" & usr & "]"
            End If
       End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.company_code} IN [" & comp & "]"
        End If
        If Len(sNote) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.notation_code} IN [" & sNote & "]"
        End If
        
        ' APP-5013 Start
        If chkOpenNote.Value = 1 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.status1} = '1'"
        Else
            frmTxt$ = frmTxt$ & " AND {note_report_view.status1} = '0'"
        End If
        ' APP-5013 End
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(5)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Status)
        param(3) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(4) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(5) = CStr(Left$(parNote, 255))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 13:  'Notation By Operator
        If optDate(3).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{note_report_view.note_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{note_report_view.note_date} in " & stDate & " to " & endDate & " AND {trip_header_view.operator} in [" & usr & "]"
            End If
        ElseIf optDate(4).Value = True Then
            If Trim$(cmbUsrGrp.Text) = "All" And iCounter = lstUser.ListCount Then
                frmTxt$ = "{note_report_view.reminder_date} in " & stDate & " to " & endDate & ""
            Else
                frmTxt$ = "{note_report_view.reminder_date} in " & stDate & " to " & endDate & " AND {trip_header_view.operator} in [" & usr & "]"
            End If
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.company_code} IN [" & comp & "]"
        End If
        If Len(sNote) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.notation_code} IN [" & sNote & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(6)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Status)
        param(3) = CStr(Left$(parMrkt, 255))
        param(4) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(5) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(6) = CStr(Left$(parNote, 255))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 14:  'Notation By Reservation
        If optDate(3).Value = True Then
            frmTxt$ = "{note_report_view.note_date} in " & stDate & " to " & endDate & ""
        ElseIf optDate(4).Value = True Then
            frmTxt$ = "{note_report_view.reminder_date} in " & stDate & " to " & endDate & ""
        End If
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.company_code} IN [" & comp & "]"
        End If
        If Len(sNote) > 0 Then
            frmTxt$ = frmTxt$ & " AND {note_report_view.notation_code} IN [" & sNote & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(5)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Status)
        param(3) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(4) = CStr(Format(DTPick(1).Value, gDateFmt))
        param(5) = CStr(Left$(parNote, 255))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 15:  'Tour Summary Report
        ReDim param(2)
        If cmbTour.ListIndex < 0 Then Exit Sub
        If cmbGroup.ListIndex < 0 Then Exit Sub
        param(1) = CStr(cmbTour.ItemData(cmbTour.ListIndex))
        param(2) = CStr(cmbGroup.ItemData(cmbGroup.ListIndex))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 16, 17, 25:  'Reservations By Customer, Reservations By Online Customers, Agent Incentive
        
        If rptIndex = 25 Then
            If optDate(3).Value = True Then 'creation date
                frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
            ElseIf optDate(0).Value = True Then 'departure date
                frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
            End If
        Else
            frmTxt$ = "{trip_header_view.date_entered} in " & stDate & " to " & endDate & ""
        End If
        
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    Case 18:  'Trip Held Report
        frmTxt$ = "{trip_header_view.start_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
  Case 19:  'Option Cancellation Date
        frmTxt$ = "{fit_trip_history_canx_option_vw.history_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {fit_trip_history_canx_option_vw.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept_Opt frmTxt$, pOffice, pDept
        IncludeHistBranding_Opt frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo_Opt frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(3)
        param(1) = CStr(Left$(ParComp, 255))
        param(2) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(3) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
  Case 20:  'Confirmed Options
        frmTxt$ = "{trip_header_view.confirm_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
  Case 21:  'Options to Expiry
        frmTxt$ = "{trip_header_view.option_expiry_date} in " & stDate & " to " & endDate & ""
        If Len(comp) > 0 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.company_code} IN [" & comp & "]"
        End If
        
        IncludeOfficeDept frmTxt$, pOffice, pDept
        IncludeBranding frmTxt$, brands, packageTypes, _
                tourMarkets, tourClassifications
        IncludeCustomerInfo frmTxt$, custTypes, custMarkets, _
            rtlc, atyp, aSubTyp, indCust
        
        ReDim param(2)
        param(1) = CStr(Format(DTPick(0).Value, gDateFmt))
        param(2) = CStr(Format(DTPick(1).Value, gDateFmt))
        ReDim sort(0)
        ReDim subfrmTxt(0)
    End Select

    If rptIndex <> 8 And rptIndex <> 12 And rptIndex <> 13 And rptIndex <> 14 And rptIndex <> 7 And rptIndex <> 15 And rptIndex <> 19 Then
        If rptIndex <> 4 Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
        End If
        If optBal(0).Value = True Then
           frmTxt$ = frmTxt$ & " AND (Round(({trip_header_view.totPricef} - {trip_header_view.totcommf}), 2) <> Round({trip_header_view.totRecf}, 2))"  'AND {@Due} <> 0
        End If
        If optDep(0).Value = True Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.totRecf}> 0"
        End If
    ElseIf rptIndex = 7 Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
    ElseIf rptIndex = 8 Then
        'KC Mod ?, 2 Nov 2007
        'Include status in criteria
        frmTxt$ = frmTxt$ & " AND {trip_header_view.status1} in [" & Status & "]"
        If optBal(0).Value = True Then
            frmTxt$ = frmTxt$ & " AND (({trip_header_view.totPricef} - {trip_header_view.totcommf}) <> {trip_header_view.totRecf})"  'AND {@Due} <> 0
        End If
        If optDep(0).Value = True Then
            frmTxt$ = frmTxt$ & " AND {trip_header_view.totRecf}> 0"
        End If
    ElseIf rptIndex = 19 Then
        If rptIndex <> 4 Then
            frmTxt$ = frmTxt$ & " AND {fit_trip_history_canx_option_vw.status1} in [" & Status & "]"
        End If
        If optBal(0).Value = True Then
           frmTxt$ = frmTxt$ & " AND (Round(({fit_trip_history_canx_option_vw.totPricef} - {fit_trip_history_canx_option_vw.totcommf}), 2) <> Round({fit_trip_history_canx_option_vw.totRecf}, 2))"  'AND {@Due} <> 0
        End If
        If optDep(0).Value = True Then
            frmTxt$ = frmTxt$ & " AND {fit_trip_history_canx_option_vw.totRecf}> 0"
        End If
    End If
    frmGrpTxt = ""
    
    Call ViewReport(rptTitle, rptName, frmTxt, param(), _
                sort(), frmGrpTxt, subfrmTxt())
    
End Sub
Private Sub IncludeOfficeDept(frmTxt As String, _
                    pOffice As String, pDept As String)
    If Len(pOffice) > 0 Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.office_id} IN [" & pOffice & "] "
    End If
    If Len(pDept) > 0 Then
        frmTxt$ = frmTxt$ & " AND {trip_header_view.department_id} IN [" & pDept & "] "
    End If
End Sub

Private Sub IncludeOfficeDept_Opt(frmTxt As String, _
                    pOffice As String, pDept As String)
    If Len(pOffice) > 0 Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_history_canx_option_vw.office_id} IN [" & pOffice & "] "
    End If
    If Len(pDept) > 0 Then
        frmTxt$ = frmTxt$ & " AND {fit_trip_history_canx_option_vw.department_id} IN [" & pDept & "] "
    End If
End Sub
Private Sub IncludeBranding(frmTxt As String, brands As String, _
                packageTypes As String, _
                tourMarkets As String, tourClassifications As String)

    If Len(brands) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.brand_id} IN [" & brands & "]"
    End If
    If Len(packageTypes) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.pckg_type} IN [" & packageTypes & "]"
    End If
    If Len(tourMarkets) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.tour_market_id} IN [" & tourMarkets & "]"
    End If
    If Len(tourClassifications) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_detail_supplier.tour_classification_id} IN [" & tourClassifications & "]"
    End If
End Sub
Private Sub IncludeHistBranding(frmTxt As String, brands As String, _
                packageTypes As String, _
                tourMarkets As String, tourClassifications As String)

    If Len(brands) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history.brand_id} IN [" & brands & "]"
    End If
    If Len(packageTypes) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history.pckg_type} IN [" & packageTypes & "]"
    End If
    If Len(tourMarkets) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history.tour_market_id} IN [" & tourMarkets & "]"
    End If
    If Len(tourClassifications) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history.tour_classification_id} IN [" & tourClassifications & "]"
    End If
End Sub
Private Sub IncludeHistBranding_Opt(frmTxt As String, brands As String, _
                packageTypes As String, _
                tourMarkets As String, tourClassifications As String)

    If Len(brands) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.brand_id} IN [" & brands & "]"
    End If
    If Len(packageTypes) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.pckg_type} IN [" & packageTypes & "]"
    End If
    If Len(tourMarkets) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.tour_market_id} IN [" & tourMarkets & "]"
    End If
    If Len(tourClassifications) > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.tour_classification_id} IN [" & tourClassifications & "]"
    End If
End Sub
Private Sub IncludeCustomerInfo(frmTxt As String, _
                custTypes As String, custMarkets As String, _
                rtlc As String, atyp As String, _
                aSubTyp As String, indCust As String)
                
    If Me.ctlGetIndCust1.GetSelectionCount > 0 Then
        frmTxt = frmTxt & " AND {trip_header_view.customer_id} IN [" & indCust & "] "
    Else
        If Len(custTypes) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.customer_code} IN [" & custTypes & "] "
        End If
        If Len(custMarkets) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.cust_market_code} IN [" & custMarkets & "] "
        End If
        If Len(rtlc) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_chain_code} IN [" & rtlc & "] "
        End If
        If Len(atyp) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_code} IN [" & atyp & "] "
        End If
        If Len(aSubTyp) > 0 Then
            frmTxt = frmTxt & " AND {trip_header_view.agency_subtype_code} IN [" & aSubTyp & "] "
        End If
    End If
End Sub
Private Sub IncludeCustomerInfo_Opt(frmTxt As String, _
                custTypes As String, custMarkets As String, _
                rtlc As String, atyp As String, _
                aSubTyp As String, indCust As String)
                
    If Me.ctlGetIndCust1.GetSelectionCount > 0 Then
        frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.customer_id} IN [" & indCust & "] "
    Else
        If Len(custTypes) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.customer_code} IN [" & custTypes & "] "
        End If
        If Len(custMarkets) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.cust_market_code} IN [" & custMarkets & "] "
        End If
        If Len(rtlc) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.agency_chain_code} IN [" & rtlc & "] "
        End If
        If Len(atyp) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.agency_code} IN [" & atyp & "] "
        End If
        If Len(aSubTyp) > 0 Then
            frmTxt = frmTxt & " AND {fit_trip_history_canx_option_vw.agency_subtype_code} IN [" & aSubTyp & "] "
        End If
    End If
End Sub

Private Sub txtRptIdx_Change()
    SetRptFrames
End Sub
