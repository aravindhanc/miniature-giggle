VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddInv1 
   Caption         =   "Allotment Details"
   ClientHeight    =   9780
   ClientLeft      =   825
   ClientTop       =   1125
   ClientWidth     =   10665
   ForeColor       =   &H80000008&
   Icon            =   "frmAddInv1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9780
   ScaleWidth      =   10665
   Begin VB.Frame Frame2 
      Caption         =   "Step 1 (Allotment Numbers/Status) :"
      Height          =   1815
      Left            =   120
      TabIndex        =   44
      Top             =   1080
      Width           =   4935
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   7
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   4
         Tag             =   "original_allotment"
         Text            =   "0"
         Top             =   615
         Width           =   825
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   1
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   5
         Tag             =   "original_allotment"
         Text            =   "0"
         Top             =   960
         Width           =   825
      End
      Begin VB.ComboBox cmbStat 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1335
         Width           =   2895
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   3
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   3
         Tag             =   "current_allotment"
         Text            =   "0"
         Top             =   270
         Width           =   825
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Groups Allotment:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   48
         Tag             =   "1"
         Top             =   630
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Single Allotment :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   47
         Tag             =   "1"
         Top             =   975
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Status :"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   46
         Tag             =   "1"
         Top             =   1365
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Original Allotment:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   45
         Tag             =   "1"
         Top             =   300
         Width           =   1335
      End
   End
   Begin VB.TextBox txtItem 
      Enabled         =   0   'False
      Height          =   285
      Index           =   2
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   1
      Top             =   600
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.CommandButton cmdCopy 
      Caption         =   "Import Existing Dates"
      Height          =   375
      Left            =   6240
      TabIndex        =   2
      Top             =   480
      Width           =   1815
   End
   Begin VB.ComboBox cmbGuest 
      Height          =   315
      Left            =   240
      TabIndex        =   27
      Text            =   "cmbGuest"
      Top             =   7800
      Width           =   2775
   End
   Begin VB.TextBox txtItem 
      Enabled         =   0   'False
      Height          =   285
      Index           =   0
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   0
      Top             =   120
      Width           =   2775
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "--->"
      Height          =   375
      Left            =   5280
      TabIndex        =   21
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "<---"
      Height          =   375
      Left            =   5280
      TabIndex        =   22
      Top             =   3240
      Width           =   855
   End
   Begin VB.ListBox lstCabins 
      Height          =   3180
      ItemData        =   "frmAddInv1.frx":000C
      Left            =   7920
      List            =   "frmAddInv1.frx":000E
      MultiSelect     =   1  'Simple
      TabIndex        =   31
      Top             =   5760
      Width           =   2535
   End
   Begin VB.CommandButton cmdAddnew 
      Caption         =   "-->"
      Height          =   255
      Left            =   7080
      TabIndex        =   29
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdRemovenew 
      Caption         =   "<--"
      Height          =   255
      Left            =   7080
      TabIndex        =   30
      Top             =   7275
      Width           =   615
   End
   Begin VB.ListBox lstCabin 
      Height          =   3180
      ItemData        =   "frmAddInv1.frx":0010
      Left            =   4320
      List            =   "frmAddInv1.frx":0012
      MultiSelect     =   2  'Extended
      TabIndex        =   28
      Top             =   5760
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Caption         =   "Add Cabins"
      Height          =   1455
      Left            =   240
      TabIndex        =   39
      Top             =   5760
      Width           =   2775
      Begin VB.OptionButton optCabin 
         Caption         =   "All"
         Height          =   300
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   1080
         Width           =   735
      End
      Begin VB.OptionButton optCabin 
         Caption         =   "Select Cabins to Add"
         Height          =   540
         Index           =   1
         Left            =   120
         TabIndex        =   25
         Top             =   600
         Width           =   2415
      End
      Begin VB.OptionButton optCabin 
         Caption         =   "None"
         Height          =   300
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.ListBox lstInvDates 
      Height          =   4350
      ItemData        =   "frmAddInv1.frx":0014
      Left            =   6240
      List            =   "frmAddInv1.frx":001B
      MultiSelect     =   2  'Extended
      TabIndex        =   23
      Top             =   960
      Width           =   4215
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   240
      ScaleHeight     =   375
      ScaleWidth      =   10215
      TabIndex        =   38
      Top             =   9240
      Width           =   10215
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   7560
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.Frame fra 
      Caption         =   "Step 2 (Dates Available) :"
      Height          =   2535
      Left            =   120
      TabIndex        =   37
      Top             =   3000
      Width           =   4935
      Begin VB.TextBox txtOffset 
         Height          =   285
         Left            =   840
         MaxLength       =   3
         TabIndex        =   20
         Text            =   "0"
         Top             =   2160
         Width           =   495
      End
      Begin VB.TextBox txtDay 
         Height          =   285
         Left            =   1440
         TabIndex        =   11
         Top             =   1080
         Width           =   375
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   195
         Index           =   6
         Left            =   4200
         TabIndex        =   19
         Tag             =   "J"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   195
         Index           =   5
         Left            =   3600
         TabIndex        =   18
         Tag             =   "F"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   195
         Index           =   4
         Left            =   2880
         TabIndex        =   17
         Tag             =   "Q"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   735
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   195
         Index           =   3
         Left            =   2160
         TabIndex        =   16
         Tag             =   "W"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   735
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   195
         Index           =   2
         Left            =   1560
         TabIndex        =   15
         Tag             =   "T"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   195
         Index           =   1
         Left            =   840
         TabIndex        =   14
         Tag             =   "M"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chk 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Tag             =   "S"
         Top             =   1800
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.OptionButton Opt 
         Caption         =   "Day Interval"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   1215
      End
      Begin VB.OptionButton Opt 
         Caption         =   "Week Days"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   12
         Top             =   1440
         Width           =   1335
      End
      Begin VB.OptionButton Opt 
         Caption         =   "Daily"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   720
         Value           =   -1  'True
         Width           =   735
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   1
         Left            =   2640
         TabIndex        =   8
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36791
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   0
         Left            =   600
         TabIndex        =   7
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   75628547
         CurrentDate     =   36791
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         Caption         =   "Offset:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   49
         Tag             =   "1"
         Top             =   2160
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Caption         =   "&To:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   10
         Left            =   2160
         TabIndex        =   36
         Tag             =   "1"
         Top             =   390
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "From:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   35
         Tag             =   "1"
         Top             =   390
         Width           =   375
      End
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "To Allotment &Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   43
      Tag             =   "1"
      Top             =   600
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label lbl 
      Caption         =   "Guest Configuration:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   42
      Top             =   7440
      Width           =   1575
   End
   Begin VB.Line Line4 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   10560
      Y1              =   5640
      Y2              =   5640
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Cabins:"
      Height          =   255
      Index           =   11
      Left            =   3600
      TabIndex        =   41
      Top             =   5880
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Select Required Cabins"
      ForeColor       =   &H8000000D&
      Height          =   735
      Index           =   2
      Left            =   3480
      TabIndex        =   40
      Top             =   6120
      Width           =   735
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   10560
      Y1              =   9090
      Y2              =   9090
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   10560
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
      Left            =   120
      TabIndex        =   34
      Tag             =   "1"
      Top             =   150
      Width           =   1695
   End
   Begin VB.Line Line5 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   10560
      Y1              =   5640
      Y2              =   5640
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   3
      X1              =   0
      X2              =   10560
      Y1              =   9075
      Y2              =   9075
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10560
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
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddInv1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmdAdd_Click()
Dim sstr As String
Dim flag As Boolean
Dim i As Integer
Dim txtSQL As String
Dim offset As Integer

    If Not IsDate(dtPick(0).Value) Or Not IsDate(dtPick(1).Value) Then
        Call MsgBox("Please enter valid DATES.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If Not IsNumeric(txtItem(3).Text) Then
        Call MsgBox("Please enter valid allotment numbers.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Not IsNumeric(txtItem(7).Text) Then
        Call MsgBox("Please enter valid allotment numbers.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    If Not IsNumeric(txtItem(1).Text) Then
        Call MsgBox("Please enter valid allotment numbers.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    If Trim(txtOffset.Text) = "" Then
        txtOffset.Text = "0"
        offset = 0
    End If

    If Not IsNumeric(txtOffset.Text) Then
        Call MsgBox("Please enter a valid offset.", vbExclamation, GetAppTitle)
        Exit Sub
    End If

    offset = Val(txtOffset.Text)

    If Me.Tag = "1" Or Me.Tag = "2" Then
        cmbStat.Tag = "O"
        txtSQL$ = "SELECT status_code FROM dbo.inventory_status (nolock) WHERE status_id = " & cmbStat.ItemData(cmbStat.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbStat.Tag = RECSET(0)("status_code")
        End If
    
        If Opt(0).Value = True Then 'Daily
            If CDate(dtPick(0).Value) < CDate(dtPick(0).Tag) Or CDate(dtPick(1).Value) > CDate(dtPick(1).Tag) Then
                MsgBox "The Allotment Dates must be between " & Format(dtPick(0).Tag, gDateFmt) & " and " & Format(dtPick(1).Tag, gDateFmt) & ". Please check your date range. ", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            lstInvDates.AddItem Format(dtPick(0).Value, gDateFmt) & " - " & Format(dtPick(1).Value, gDateFmt) & "  ||0||SMTWQFJ" & "||" & txtItem(3).Text & "||" & txtItem(7).Text & "||" & txtItem(1).Text & "||" & cmbStat.Tag
        ElseIf Opt(1).Value = True Then 'Day Interval
            If Trim(txtDay.Text) = "" Then
                MsgBox "Please enter a valid day interval.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Not IsNumeric(txtDay.Text) Then
                MsgBox "Please enter a valid day interval.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If CInt(txtDay.Text) <= 0 Then
                MsgBox "Please enter a valid day interval.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            lstInvDates.AddItem Format(dtPick(0).Value, gDateFmt) & " - " & Format(dtPick(1).Value, gDateFmt) & "  ||1||" & txtDay.Text & "||" & txtItem(3).Text & "||" & txtItem(7).Text & "||" & txtItem(1).Text & "||" & cmbStat.Tag
        ElseIf Opt(2).Value = True Then 'Days of Week
            sstr = ""
            flag = False
            For i = 0 To 6
                If chk(i).Value = vbChecked Then
                    sstr = sstr & chk(i).Tag
                    flag = True
                Else
                    sstr = sstr & "-"
                End If
            Next i
            If flag = False Then
                MsgBox "Please check at least one day of the week.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            lstInvDates.AddItem Format(dtPick(0).Value, gDateFmt) & " - " & Format(dtPick(1).Value, gDateFmt) & "  ||2||" & sstr & "||" & txtItem(3).Text & "||" & txtItem(7).Text & "||" & txtItem(1).Text & "||" & cmbStat.Tag
        End If
    Else
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter an allotment.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        'Verify that the 'from' allotment code exists
        txtSQL$ = "SELECT isnull(count(*), 0) as cnt FROM dbo.inventory (nolock) WHERE allotment_id = '" & Trim$(txtItem(0).Text) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("cnt") <= 0 Then
                Call MsgBox("'FROM' allotment code does not exist.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
    
        cmbStat.Tag = "O"
        txtSQL$ = "SELECT status_code FROM dbo.inventory_status (nolock) WHERE status_id = " & cmbStat.ItemData(cmbStat.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbStat.Tag = RECSET(0)("status_code")
        End If

        txtSQL$ = "SELECT dateadd(d, " & offset & ", allotment_date) as allotment_date " & _
                    " FROM dbo.inventory_detail (nolock) " & _
                    " WHERE allotment_id = '" & txtItem(0).Text & "'" & _
                    " AND allotment_date between '" & Format(dtPick(0).Value, gDateFmt) & "'" & _
                    " AND '" & Format(dtPick(1).Value, gDateFmt) & "'" & _
                    " ORDER BY allotment_date"
        If ATTEMPT(0, QUERY, txtSQL$, True) Then
            Do While Not RECSET(0).EOF
                lstInvDates.AddItem Format(RECSET(0)("allotment_date"), gDateFmt) & "  ||" & txtItem(3).Text & "||" & txtItem(7).Text & "||" & txtItem(1).Text & "||" & cmbStat.Tag
                RECSET(0).MoveNext
            Loop
        End If
    End If
End Sub

Private Sub cmdAddnew_Click()
Dim i As Integer
Dim j As Integer
Dim k As Integer

    j = 0
    For i = 0 To lstCabin.ListCount - 1
        If lstCabin.Selected(i) = True Then
            lstCabins.AddItem (lstCabin.List(i))
            lstCabins.ItemData(lstCabins.ListCount - 1) = lstCabin.ItemData(i)
            j = j + 1
        End If
    Next i
    
    If j = 0 Then Exit Sub

    k = 0
    i = lstCabin.ListCount - 1
    Do While k < j And i >= 0
        If lstCabin.Selected(i) = True Then
            lstCabin.RemoveItem (i)
            k = k + 1
        End If
        i = i - 1
    Loop
    
End Sub

Private Sub cmdCopy_Click()
Dim txtSQL$

    txtSQL$ = "select MinInv.allotment_date as min_date, " & _
        "(select top 1 allotment_date " & _
        "from dbo.inventory_detail (nolock) MaxInv " & _
        "Where MaxInv.allotment_id = MinInv.allotment_id " & _
        "and MaxInv.allotment_date > MinInv.allotment_date " & _
        "and not exists (select * " & _
            "from dbo.inventory_detail (nolock) PrevDate " & _
            "Where PrevDate.allotment_id = MaxInv.allotment_id " & _
            "and PrevDate.allotment_date = dateadd(d, 1, MaxInv.allotment_date)) " & _
            ") as max_date " & _
        "from dbo.inventory_detail (nolock) MinInv " & _
        "where MinInv.allotment_id = '" & txtItem(0).Text & "' " & _
        "and  not exists (select * " & _
            "from dbo.inventory_detail (nolock) PrevDate " & _
            "Where PrevDate.allotment_id = MinInv.allotment_id " & _
            "and PrevDate.allotment_date = dateadd(d, -1, MinInv.allotment_date)) " & _
        "order by MinInv.allotment_date"
    If ATTEMPT(0, QUERY, txtSQL$, True) Then
        'populate lstInvDates
        Do While Not RECSET(0).EOF
            lstInvDates.AddItem Format(RECSET(0)("min_date"), gDateFmt) & " - " & Format(RECSET(0)("max_date"), gDateFmt) & "  ||0||SMTWQFJ"
            RECSET(0).MoveNext
        Loop
    End If
End Sub

Private Sub cmdRemovenew_Click()
Dim i As Integer
Dim j As Integer
Dim k As Integer

    j = 0
    For i = 0 To lstCabins.ListCount - 1
        If lstCabins.Selected(i) = True Then
            lstCabin.AddItem (lstCabins.List(i))
            lstCabin.ItemData(lstCabin.ListCount - 1) = lstCabins.ItemData(i)
            j = j + 1
        End If
    Next i
    
    If j = 0 Then Exit Sub

    k = 0
    i = lstCabins.ListCount - 1
    Do While k < j And i >= 0
        If lstCabins.Selected(i) = True Then
            lstCabins.RemoveItem (i)
            k = k + 1
        End If
        i = i - 1
    Loop
    
End Sub
Private Sub cmdRemove_Click()
Dim i As Integer
    For i = 0 To lstInvDates.ListCount - 1
        If i > lstInvDates.ListCount - 1 Then Exit For
        If lstInvDates.Selected(i) = True Then
            lstInvDates.RemoveItem (i)
            i = i - 1
        End If
    Next i
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i, j, x As Integer
Dim sup$, supcat$, rcom$
Dim txtSQL$
Dim response&
Dim response_msg As String
Dim response_addType As String
Dim flag As Boolean
Dim sstr As String
Dim errNo As Integer
Dim errMsg As String
Dim noCabins As Integer
Dim skipCabin As Boolean

    flag = False
    Select Case Index
    Case 0:  'save
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter a NAME before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If Me.Tag = "3" And Len(Trim$(txtItem(2).Text)) <= 0 Then
            Call MsgBox("Please enter a TO allotment code.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If lstInvDates.ListCount <= 0 Then
            Call MsgBox("No dates have been entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If Me.Tag = "1" Or Me.Tag = "2" Then
        
            For i = 0 To lstInvDates.ListCount - 1
                If txtItem(1).Visible Then
                    response_msg = "Allotments for "
                    response_addType = "Dates"
                    txtSQL$ = "SELECT allotment_date FROM dbo.inventory_detail (nolock) "
                Else
                    response_msg = "Allotment Cabins for "
                    response_addType = "Cabins"
                    txtSQL$ = "SELECT allotment_date FROM dbo.inventory_detail_cabin (nolock) "
                End If
                txtSQL$ = txtSQL$ & "WHERE allotment_id = '" & Trim$(txtItem(0).Text) & "' AND allotment_date >= '" & Format(Split(Split(lstInvDates.List(i), "||")(0), "-")(0), gDateFmt) & "' AND allotment_date <= '" & Format(Split(Split(lstInvDates.List(i), "||")(0), "-")(1), gDateFmt) & "'"
                If CInt(Split(lstInvDates.List(i), "||")(1)) = 2 Then   'check if any allotment for particular day of the week exists
                    sstr = ""
                    For j = 1 To 7
                        If mId(Split(lstInvDates.List(i), "||")(2), j, 1) <> "-" Then
                            sstr = sstr & j 'build a string which concatinates dayofweek checked by user
                        End If
                    Next j
                    txtSQL$ = txtSQL$ & " AND "
                    If Len(sstr) > 1 Then
                        txtSQL$ = txtSQL$ & " ("
                    End If
                    For j = 1 To Len(sstr)
                        txtSQL$ = txtSQL$ & "DATEPART(dw, allotment_date) = " & mId(sstr, j, 1) & " OR "
                    Next j
                    txtSQL = mId(txtSQL, 1, Len(txtSQL) - 3)
                    If Len(sstr) > 1 Then
                        txtSQL = txtSQL & ")"
                    End If
                End If
                'KC Mod 1436, 27 Nov 2007
                'Allow inventory to be added even if already exists.
                'Warn and give user option to continue.
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    response& = MsgBox(response_msg & txtItem(0).Text & " already exist for Dates Starting From: " & Format(Split(Split(lstInvDates.List(i), "||")(0), "-")(0), gDateFmt) & " End: " & Format(Split(Split(lstInvDates.List(i), "||")(0), "-")(1), gDateFmt) & ". Are you sure you want to continue and add " & response_addType & " for this Date Range?", _
                        vbYesNo, GetAppTitle)
                    If response& = vbNo Then Exit Sub
                End If
            Next i
            
        End If
        
        txtSQL$ = "SELECT status_code FROM dbo.inventory_status (nolock) WHERE status_id = " & cmbStat.ItemData(cmbStat.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbStat.Tag = RECSET(0)("status_code")
        End If
        
        noCabins = 0
        If optCabin(1).Value Then
            noCabins = lstCabins.ListCount
        ElseIf optCabin(2).Value Then
            If Me.Tag = "1" Or Me.Tag = "2" Then
                txtSQL$ = "SELECT count(distinct Cabin.CabinID) as cabins FROM dbo.inventory (nolock)" & _
                    " JOIN dbo.Deck (nolock) on deck.shipID = inventory.shipID " & _
                    " JOIN dbo.Cabinv on cabin.deckID = deck.DeckID" & _
                    " JOIN dbo.CabinContract (nolock) on cabin.CabinID = CabinContract.CabinID" & _
                    "   AND dbo.CabinContract.CabinCategoryID = inventory.CategoryID" & _
                    " WHERE dbo.inventory.allotment_id = '" & txtItem(0).Text & "'" & _
                    " AND dbo.inventory.begin_date <= '" & Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt) & "'" & _
                    " AND dbo.inventory.end_date >= '" & Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(1), gDateFmt) & "'"
            Else
                txtSQL$ = "SELECT count(distinct Cabin.CabinID) as cabins FROM dbo.inventory (nolock)" & _
                    " JOIN dbo.Deck (nolock) on deck.shipID = inventory.shipID " & _
                    " JOIN dbo.Cabin (nolock) on cabin.deckID = deck.DeckID" & _
                    " JOIN dbo.CabinContract (nolock) on cabin.CabinID = CabinContract.CabinID" & _
                    "   AND dbo.CabinContract.CabinCategoryID = inventory.CategoryID" & _
                    " WHERE dbo.inventory.allotment_id = '" & txtItem(0).Text & "'" & _
                    " AND dbo.inventory.begin_date <= '" & Format(Split(lstInvDates.List(x), "||")(0), gDateFmt) & "'" & _
                    " AND dbo.inventory.end_date >= '" & Format(Split(lstInvDates.List(x), "||")(1), gDateFmt) & "'"
            End If
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                noCabins = RECSET(0)("cabins")
            End If
        End If
            
        'If allotments and cabins being added, ensure allotment matches cabin count
        If txtItem(3).Visible And (noCabins > 0 Or optCabin(0).Value = False) Then
            If noCabins <> CInt(txtItem(3).Text) Then
                Call MsgBox("Current Allotment must equal number of cabins for this ship category.  There are " & noCabins & " cabin(s).", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        gDB.BeginTrans
        For x = 0 To lstInvDates.ListCount - 1
            errNo = 0
            If Me.Tag = "1" Or Me.Tag = "2" Then
                If CInt(Split(lstInvDates.List(x), "||")(1)) = 0 Or CInt(Split(lstInvDates.List(x), "||")(1)) = 2 Then
                    For i = 0 To DateDiff("d", Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt), Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(1), gDateFmt))
                        skipCabin = False
                        If CInt(Split(lstInvDates.List(x), "||")(1)) = 0 Then 'daily
                            If txtItem(1).Visible = True Then
                                txtSQL$ = "INSERT INTO dbo.inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, groups_allotment, allotment_single, allotment_status) VALUES ('" & txtItem(0).Text & "', '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "', " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(4) & ", " & Split(lstInvDates.List(x), "||")(5) & ", '" & Split(lstInvDates.List(x), "||")(6) & "')"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            Else 'check current allotment
                                txtSQL$ = "SELECT current_allotment FROM dbo.inventory_detail (nolock) WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date = '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "'"
                                If ATTEMPT(0, QUERY, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                                If RECSET(0).RecordCount < 1 Then
                                    response& = MsgBox("Inventory has not been created for this allotment on " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & ". To skip this date only select OK. To cancel the entire Date Creation process select Cancel.", vbOKCancel, GetAppTitle)
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbOK Then skipCabin = True
                                ElseIf RECSET(0)("current_allotment") <> noCabins Then
                                    response& = MsgBox("Current Allotment must equal number of cabins for this ship category.  The current allotment for " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & " is " & RECSET(0)("current_allotment") & ". Select: " & vbCr & vbLf & vbCr & vbLf & "Yes - To add Cabin(s) to this date" & vbCr & vbLf & "No - To skip adding Cabins for this date only" & vbCr & vbLf & "Cancel -  To cancel the entire Add Cabin process.", vbYesNoCancel, GetAppTitle)
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbNo Then skipCabin = True
                                End If
                            End If
                            
                            If Not skipCabin Then
                                CreateCabin txtItem(0).Text, Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt), errNo, errMsg
                                If errNo > 0 Then
                                   gDB.RollbackTrans
                                   Call MsgBox(errMsg, vbOKOnly, "Error")
                                   Exit Sub
                                End If
                            End If
                        ElseIf CInt(Split(lstInvDates.List(x), "||")(1)) = 2 Then 'week Days
                            For j = 1 To 7
                                skipCabin = False
                                If mId(Split(lstInvDates.List(x), "||")(2), j, 1) <> "-" Then
                                    If Weekday(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt))) = j Then
                                        If txtItem(1).Visible = True Then
                                            txtSQL$ = "INSERT INTO dbo.inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, groups_allotment, allotment_single, allotment_status) VALUES ('" & txtItem(0).Text & "', '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "', " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(4) & ", " & Split(lstInvDates.List(x), "||")(5) & ", '" & Split(lstInvDates.List(x), "||")(6) & "')"
                                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                                gDB.RollbackTrans
                                                Exit Sub
                                            End If
                                        Else 'check current allotment
                                            txtSQL$ = "SELECT current_allotment FROM dbo.inventory_detail (nolock) WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date = '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "'"
                                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                                gDB.RollbackTrans
                                                Exit Sub
                                            End If
                                            If RECSET(0).RecordCount < 1 Then
                                                response& = MsgBox("Inventory has not been created for this allotment on " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & ". To skip this date only select OK. To cancel the entire Date Creation process select Cancel.", vbOKCancel, GetAppTitle)
                                                If response& = vbCancel Then
                                                    gDB.RollbackTrans
                                                    Exit Sub
                                                End If
                                                If response& = vbOK Then skipCabin = True
                                            ElseIf RECSET(0)("current_allotment") <> noCabins Then
                                                response& = MsgBox("Current Allotment must equal number of cabins for this ship category.  The current allotment for " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & " is " & RECSET(0)("current_allotment") & ". Select: " & vbCr & vbLf & vbCr & vbLf & "Yes - To add Cabin(s) to this date" & vbCr & vbLf & "No - To skip adding Cabins for this date only" & vbCr & vbLf & "Cancel -  To cancel the entire Add Cabin process.", vbYesNoCancel, GetAppTitle)
                                                If response& = vbCancel Then
                                                    gDB.RollbackTrans
                                                    Exit Sub
                                                End If
                                                If response& = vbNo Then skipCabin = True
                                            End If
                                        End If
                                        If Not skipCabin Then
                                            CreateCabin txtItem(0).Text, Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt), errNo, errMsg
                                            If errNo > 0 Then
                                                gDB.RollbackTrans
                                                Call MsgBox(errMsg, vbOKOnly, "Error")
                                                Exit Sub
                                            End If
                                        End If
                                    End If
                                End If
                            Next j
                        End If
                    Next i
                ElseIf CInt(Split(lstInvDates.List(x), "||")(1)) = 1 Then 'day interval
                    For i = 0 To DateDiff("d", Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt), Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(1), gDateFmt)) Step Val(Split(lstInvDates.List(x), "||")(2))
                        skipCabin = False
                        If i = 0 Then
                            j = 0
                            If txtItem(1).Visible = True Then
                                txtSQL$ = "INSERT INTO dbo.inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment,  groups_allotment, allotment_single, allotment_status) " & _
                                    "VALUES ('" & txtItem(0).Text & "', '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "', " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(4) & ", " & Split(lstInvDates.List(x), "||")(5) & ", '" & Split(lstInvDates.List(x), "||")(6) & "')"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                   Exit Sub
                                End If
                            Else 'check current allotment
                                txtSQL$ = "SELECT current_allotment FROM dbo.inventory_detail (nolock) WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date = '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "'"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                                If RECSET(0).RecordCount < 1 Then
                                    response& = MsgBox("Inventory has not been created for this allotment on " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & ". To skip this date only select OK. To cancel the entire Date Creation process select Cancel.", vbOKCancel, GetAppTitle)
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbOK Then skipCabin = True
                                ElseIf RECSET(0)("current_allotment") <> noCabins Then
                                    response& = MsgBox("Current Allotment must equal number of cabins for this ship category.  The current allotment for " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & " is " & RECSET(0)("current_allotment") & ". Select: " & vbCr & vbLf & vbCr & vbLf & "Yes - To add Cabin(s) to this date" & vbCr & vbLf & "No - To skip adding Cabins for this date only" & vbCr & vbLf & "Cancel -  To cancel the entire Add Cabin process.", vbYesNoCancel, GetAppTitle)
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbNo Then skipCabin = True
                                End If
                            End If
                            If Not skipCabin Then
                                CreateCabin txtItem(0).Text, Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt), errNo, errMsg
                                If errNo > 0 Then
                                    gDB.RollbackTrans
                                    Call MsgBox(errMsg, vbOKOnly, "Error")
                                    Exit Sub
                                End If
                            End If
                        Else
                            If txtItem(1).Visible = True Then
                                txtSQL$ = "INSERT INTO dbo.inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, groups_allotment, allotment_single, allotment_status) VALUES ('" & txtItem(0).Text & "', '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "', " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(3) & ", " & Split(lstInvDates.List(x), "||")(4) & ", " & Split(lstInvDates.List(x), "||")(5) & ", '" & Split(lstInvDates.List(x), "||")(6) & "')"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            Else 'check current allotment
                                txtSQL$ = "SELECT current_allotment FROM dbo.inventory_detail (nolock) WHERE allotment_id = '" & txtItem(0).Text & "' AND allotment_date = '" & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & "'"
                                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                                If RECSET(0).RecordCount < 1 Then
                                    response& = MsgBox("Inventory has not been created for this allotment on " & Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt) & ". To skip this date only select OK. To cancel the entire Date Creation process select Cancel.", vbOKCancel, GetAppTitle)
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbOK Then skipCabin = True
                                ElseIf RECSET(0)("current_allotment") <> noCabins Then
                                    If response& = vbCancel Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                    If response& = vbNo Then skipCabin = True
                                End If
                            End If
                            If skipCabin Then
                                CreateCabin txtItem(0).Text, Format(DateAdd("d", i, Format(Split(Split(lstInvDates.List(x), "||")(0), "-")(0), gDateFmt)), gDateFmt), errNo, errMsg
                                If errNo > 0 Then
                                    gDB.RollbackTrans
                                    Call MsgBox(errMsg, vbOKOnly, "Error")
                                    Exit Sub
                                End If
                            End If
                        End If
                    Next i
                End If
            Else    'Me.Tag = "3"
                txtSQL$ = "INSERT INTO dbo.inventory_detail (allotment_id, allotment_date, original_allotment, current_allotment, groups_allotment, allotment_single, allotment_status) " & _
                        " VALUES ('" & txtItem(2).Text & "', '" & Format(Split(lstInvDates.List(x), "||")(0), gDateFmt) & "', " & Split(lstInvDates.List(x), "||")(1) & ", " & Split(lstInvDates.List(x), "||")(1) & ", " & Split(lstInvDates.List(x), "||")(2) & ", " & Split(lstInvDates.List(x), "||")(3) & ", '" & Split(lstInvDates.List(x), "||")(4) & "')"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                                
                If optCabin(1).Value Or optCabin(2).Value Then
                    CreateCabin txtItem(2).Text, Format(Split(lstInvDates.List(x), "||")(0), gDateFmt), errNo, errMsg
                    If errNo > 0 Then
                       gDB.RollbackTrans
                       Call MsgBox(errMsg, vbOKOnly, "Error")
                       Exit Sub
                    End If
                End If
            End If
        Next x
        gDB.CommitTrans
        
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        gCHANGE = True
        Me.Hide
    Case 2:   'cancel
         Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    lbl(11).Visible = False
    lbl(2).Visible = False
    lstCabin.Visible = False
    lstCabins.Visible = False
    cmdAddnew.Visible = False
    cmdRemovenew.Visible = False
    lbl(4).Visible = False
    cmbGuest.Visible = False
    If Me.Tag = "1" Or Me.Tag = "2" Then
        lbl(9).Visible = False
        txtOffset.Visible = False
    Else
        lbl(9).Visible = True
        txtOffset.Visible = True
    End If
    If Me.Tag = "1" Or Me.Tag = "2" Then
        txtSQL$ = "SELECT shipID FROM dbo.inventory (nolock) WHERE allotment_id = '" & txtItem(0).Text & "' " & _
            "AND begin_date = '" & dtPick(0).Value & "'" & _
            "AND end_date = '" & dtPick(1).Value & "'"
    Else
        txtSQL$ = "SELECT shipID FROM dbo.inventory (nolock) WHERE allotment_id = '" & txtItem(2).Text & "' " & _
            "AND begin_date = '" & dtPick(0).Value & "'" & _
            "AND end_date = '" & dtPick(1).Value & "'"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("shipID") = 0 Then
            optCabin(0).Value = True
            optCabin(0).enabled = False
            optCabin(1).enabled = False
            optCabin(2).enabled = False
        Else
            optCabin(0).enabled = True
            optCabin(0).Value = True
            optCabin(1).enabled = True
            optCabin(2).enabled = True
            optCabin(2).Value = False
'            If optCabin(1).Value = True Then
'                lbl(11).Visible = True
'                lbl(2).Visible = True
'                lstCabin.Visible = True
'                lstCabins.Visible = True
'                cmdAddnew.Visible = True
'                cmdRemovenew.Visible = True
'            End If
            lbl(4).Visible = True
            cmbGuest.Visible = True
            txtSQL$ = "SELECT guest_config_id, guest_desc FROM dbo.supplier_guest_config (nolock) ORDER BY guest_desc"
            Call LoadBox_wText(cmbGuest, txtSQL$, 0, "[All]")
        End If
    End If
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Me.Refresh
    
    flemnu(0).enabled = False
    btnAdm(0).enabled = False
    
    txtSQL$ = "SELECT status_id, status_desc FROM dbo.inventory_status (nolock)"
    Call LoadBox(cmbStat, txtSQL$, 2)
    cmbStat.Tag = ""
    
    Opt(0).Value = True
    For i = 0 To 6
        chk(i).enabled = False
    Next i
    txtDay.enabled = False
    lstInvDates.clear
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub opt_Click(Index As Integer)
Dim i As Integer
Select Case Index
    Case 0:
        For i = 0 To 6
               chk(i).enabled = False
        Next i
        txtDay.enabled = False
    Case 1:
        For i = 0 To 6
               chk(i).enabled = False
        Next i
        txtDay.enabled = True
    Case 2:
        For i = 0 To 6
               chk(i).enabled = True
        Next i
        txtDay.enabled = False
End Select
End Sub


Private Sub optCabin_Click(Index As Integer)
Dim txtSQL$

    Select Case Index
    Case 0  'None
        'Hide Cabins
        lbl(11).Visible = False
        lbl(2).Visible = False
        lstCabin.Visible = False
        lstCabins.Visible = False
        cmdAddnew.Visible = False
        cmdRemovenew.Visible = False
    Case 1  'Specific Cabins
        'Show Cabins
        lbl(11).Visible = True
        lbl(2).Visible = True
        lstCabin.Visible = True
        lstCabins.Visible = True
        cmdAddnew.Visible = True
        cmdRemovenew.Visible = True
        'Populate lstCabin box
        If lstCabin.ListCount = 0 And lstCabins.ListCount = 0 Then
            If Me.Tag = "1" Or Me.Tag = "2" Then
                txtSQL$ = "SELECT Cabin.CabinID, CabinName " & _
                            "FROM dbo.inventory (nolock) " & _
                            "JOIN dbo.Ship (nolock) ON inventory.ShipID = Ship.ShipID " & _
                            "JOIN dbo.Deck (nolock) ON Ship.ShipID = deck.ShipID " & _
                            "JOIN dbo.Cabin (nolock) ON Deck.DeckID = Cabin.DeckID " & _
                            "JOIN dbo.CabinContract (nolock) ON Cabin.CabinID  = CabinContract.CabinID  and inventory.CategoryID = CabinContract.CabinCategoryID " & _
                            "WHERE allotment_id = '" & txtItem(0).Text & "' and cutoff_type = 1 " & _
                            "AND begin_date <= '" & Format(dtPick(0).Value, gDateFmt) & "' AND end_date >= '" & Format(dtPick(1).Value, gDateFmt) & "' " & _
                            "ORDER BY CabinName"
            Else
                txtSQL$ = "SELECT Cabin.CabinID, CabinName " & _
                            "FROM dbo.inventory (nolock) " & _
                            "JOIN dbo.Ship (nolock) ON inventory.ShipID = Ship.ShipID " & _
                            "JOIN dbo.Deck (nolock) ON Ship.ShipID = deck.ShipID " & _
                            "JOIN dbo.Cabin (nolock) ON Deck.DeckID = Cabin.DeckID " & _
                            "JOIN dbo.CabinContract (nolock) ON Cabin.CabinID  = CabinContract.CabinID  and inventory.CategoryID = CabinContract.CabinCategoryID " & _
                            "WHERE allotment_id = '" & txtItem(2).Text & "' and cutoff_type = 1 " & _
                            "AND begin_date <= '" & Format(dtPick(0).Value, gDateFmt) & "' AND end_date >= '" & Format(dtPick(1).Value, gDateFmt) & "' " & _
                            "ORDER BY CabinName"
            End If
            Call LoadBox(lstCabin, txtSQL$, 0)
        End If
        
    Case 2  'All
        'Hide Cabins
        lbl(11).Visible = False
        lbl(2).Visible = False
        lstCabin.Visible = False
        lstCabins.Visible = False
        cmdAddnew.Visible = False
        cmdRemovenew.Visible = False
        'Create inventory_detail_cabin for all cabins for this ship and category
    End Select
    
End Sub

Private Sub Text1_Change()

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.IntChar(KeyAscii)
End Sub

Private Sub txtDay_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.IntChar(KeyAscii)
End Sub

Private Sub txtitem_Change(Index As Integer)
    flemnu(0).enabled = True
    btnAdm(0).enabled = True
End Sub

Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0, 2
            KeyAscii = cv.UCaseAscii(KeyAscii)
        Case 1, 3, 4, 5, 6, 7
            KeyAscii = cv.IntChar(KeyAscii)
    End Select
End Sub

Public Sub CreateCabin(allotment_id As String, allotment_date As Date, error_no As Integer, error_msg As String)
Dim i As Integer
Dim txtSQL$

    If optCabin(0).Value = True Then    'None
        'Don't insert cabins
    ElseIf optCabin(1).Value = True Then 'Specific Cabins
        'Create inventory_detail_cabin for specified cabins for this ship and category
        For i = 0 To lstCabins.ListCount - 1
            txtSQL$ = "INSERT INTO dbo.inventory_detail_cabin " & _
                "(allotment_id, allotment_date, CabinID, StatusID, GuestConfigOverride, TimeStamp, trip_id, session_id) " & _
                "VALUES('" & allotment_id & "','" & allotment_date & "','" & lstCabins.ItemData(i) & "',1, " & cmbGuest.ItemData(cmbGuest.ListIndex) & ",'19000101',0,0)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                error_no = 1
                error_msg = "Unable to Insert Cabins. Please check dates/cabins and try again."
                Exit Sub
            End If
        Next i
    ElseIf optCabin(2).Value = True Then 'All
            txtSQL$ = "INSERT INTO dbo.inventory_detail_cabin " & _
                    "SELECT '" & allotment_id & "','" & allotment_date & "', Cabin.CabinID,1," & cmbGuest.ItemData(cmbGuest.ListIndex) & ",'19000101',0,0 " & _
                    "FROM dbo.inventory (nolock) " & _
                    "JOIN dbo.Ship (nolock) ON inventory.ShipID = Ship.ShipID " & _
                    "JOIN dbo.Deck (nolock) ON Ship.ShipID = deck.ShipID " & _
                    "JOIN dbo.Cabin (nolock) ON Deck.DeckID = Cabin.DeckID " & _
                    "JOIN dbo.CabinContract (nolock) ON Cabin.CabinID = CabinContract.CabinID and inventory.CategoryID = CabinContract.CabinCategoryID " & _
                    "WHERE allotment_id = '" & allotment_id & "'" & _
                    "   AND cutoff_type = 1 " & _
                    "   AND begin_date <= '" & Format(dtPick(0).Value, gDateFmt) & "' AND end_date >= '" & Format(dtPick(1).Value, gDateFmt) & "'"
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                error_no = 1
                error_msg = "Unable to Insert Cabins. Please check dates/cabins and try again."
                Exit Sub
            End If
    End If

End Sub

Private Sub txtOffset_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.IntChar(KeyAscii)
End Sub
