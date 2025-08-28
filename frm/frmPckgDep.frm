VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPckgDep 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Departure Dates"
   ClientHeight    =   4455
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   6135
   Icon            =   "frmPckgDep.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4455
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   3240
      TabIndex        =   7
      Text            =   "cmbSeason"
      Top             =   360
      Width           =   2655
   End
   Begin MSComCtl2.MonthView cal 
      Height          =   2370
      Left            =   3240
      TabIndex        =   6
      Top             =   960
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   164429825
      CurrentDate     =   36784
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   0
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3960
      Width           =   1215
   End
   Begin VB.ComboBox cmb 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   3015
   End
   Begin VB.ListBox lstDep 
      Height          =   2790
      ItemData        =   "frmPckgDep.frx":000C
      Left            =   120
      List            =   "frmPckgDep.frx":000E
      MultiSelect     =   2  'Extended
      TabIndex        =   3
      Top             =   960
      Width           =   3015
   End
   Begin VB.Label lbl 
      Caption         =   "Season:"
      Height          =   255
      Index           =   3
      Left            =   3240
      TabIndex        =   8
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl 
      ForeColor       =   &H00800000&
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Tag             =   "1"
      Top             =   3960
      Width           =   3135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Da&te Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "De&parture Dates:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Tag             =   "1"
      Top             =   720
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add Departure Date"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Departure Date"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "Add Date &Range"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "Delete Date Range"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "Modify Date Range"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "Import Dates"
         Index           =   7
      End
   End
End
Attribute VB_Name = "frmPckgDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean

Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cal_Click()
Dim i As Integer
    If lstDep.ListCount > 0 Then
        For i = 0 To lstDep.ListCount - 1
            If lstDep.List(i) = Format(cal.Value, "mmm d yyyy") Then
                lstDep.ListIndex = i
                Exit For
            End If
        Next i
    End If
End Sub
Private Sub cal_DateDblClick(ByVal DateDblClicked As Date)
    If cmb.ListIndex = 0 Then Call optmnu_Click(0)
End Sub
Private Sub cmb_Click()
    If cmb.ListIndex = 0 Then
        optmnu(0).enabled = True
        optmnu(1).enabled = True
        optmnu(3).enabled = False
        optmnu(4).enabled = False
        optmnu(5).enabled = False
    Else
        optmnu(0).enabled = False
        optmnu(1).enabled = False
        optmnu(3).enabled = True
        optmnu(4).enabled = True
        optmnu(5).enabled = True
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
    Select Case Index
    Case 0:     'Close
        Unload Me
    End Select
End Sub
Private Sub Form_Activate()
    If Loading Then
        loadDates
        Loading = False
    End If
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    flemnu(0).enabled = False
    cmb.AddItem "Single Departure Date(s)"
    cmb.AddItem "Date Range(s)"
    cmb.ListIndex = 0
    cal.Value = Now
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)

End Sub
Private Sub lstDep_Click()
Dim txtSQL$, txtDays$
Dim i&

    If lstDep.ListIndex > -1 Then
        If cmb.ListIndex = 0 Then
            cal.Value = Format(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), "Short Date") 'KC MOD ??
        Else
            cal.Value = Format(Trim$(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1)), "Short Date")
            txtDays$ = ""
            txtSQL$ = "SELECT days_of_week FROM package_price WHERE package_id = " & Me.Tag & " and price_config_id = 0 AND start_date = '" & Format(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1), gDateFmt) & "' AND end_date = '" & Format(Right$(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), Len(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1)) - InStr(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), "-") - 1), gDateFmt) & "'" 'KC MOD ??
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    For i& = 0 To 6
                    If mId(RECSET(0)("days_of_week"), i& + 1, 1) <> "-" Then
                        Select Case mId(RECSET(0)("days_of_week"), i& + 1, 1)
                        Case "F":
                            txtDays$ = txtDays$ & "Fri "
                        Case "J":
                            txtDays$ = txtDays$ & "Sat "
                        Case "M":
                            txtDays$ = txtDays$ & "Mon "
                        Case "Q":
                            txtDays$ = txtDays$ & "Thu "
                        Case "S":
                            txtDays$ = txtDays$ & "Sun "
                        Case "T":
                            txtDays$ = txtDays$ & "Tue "
                        Case "W":
                            txtDays$ = txtDays$ & "Wed "
                        End Select
                    End If
                Next i&
            End If
            lbl(1).Caption = "Sell on: " & txtDays$
        End If
    End If
    
End Sub
Private Sub lstDep_DblClick()
    If cmb.ListIndex = 1 Then Call optmnu_Click(5)
End Sub
Private Sub lstDep_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        On Error Resume Next
        PopupMenu mnu(1)
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, selldat$, lstDate$
Dim i As Integer
Dim j As Integer
Dim flag As Integer
Dim pckg_id As Long
Dim no_days As Integer
Dim dte1 As Date
Dim dte2 As Date
Dim rcds&
Dim change As Boolean
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:     'Add Departure Date
        
        txtSQL$ = "SELECT package_id FROM package_price WHERE package_id = " & Me.Tag & _
            " AND start_date = '" & Format(cal.Value, "mmm d yyyy") & "'" & _
            " AND end_date = '" & Format(cal.Value, "mmm d yyyy") & "'" & _
            " AND price_config_id = 0 AND sale_curr = '' " & _
            " AND sale_code = '' AND pax_type = 0 "
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& <= 0 Then  'if no duplicate prices exist
            txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, pax_type, guest_config_id, sale_curr, season) VALUES (" & Me.Tag & ", '" & Format(cal.Value, "mmm d yyyy") & "', '" & Format(cal.Value, "mmm d yyyy") & "', 0, 0, 0, '', " & cmbSeason.ItemData(cmbSeason.ListIndex) & ")"  'kc MOD ??
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            lstDep.AddItem Format(cal.Value, "mmm d yyyy") & ", " & cmbSeason.List(cmbSeason.ListIndex)     'kc MOD ??
            For i = 0 To lstDep.ListCount - 1
                If lstDep.List(i) = Format(cal.Value, "mmm d yyyy") & ", " & cmbSeason.List(cmbSeason.ListIndex) Then    'kc MOD ??
                    lstDep.ListIndex = i
                End If
            Next i
            gCHANGE = True
            cmb.enabled = False
        End If
        
    Case 1:     'Delete Date
        If lstDep.ListIndex < 0 Then Exit Sub
        lstDate$ = ""
        flag = 0
        For i = 0 To lstDep.ListCount - 1
            If lstDep.Selected(i) = True Then
                If Len(Trim$(lstDate)) = 0 Then
                       lstDate$ = "'" & Trim$(Left$(lstDep.List(i), InStr(lstDep.List(i), ",") - 1)) & "'"
                Else
                    lstDate$ = lstDate$ & ", '" & Trim$(Left$(lstDep.List(i), InStr(lstDep.List(i), ",") - 1)) & "'"
                End If
                flag = 1
            End If
        Next i
        If flag = 0 Then Exit Sub
        If MsgBox("Are you sure you want to DELETE the departure date(s) selected?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        txtSQL$ = "DELETE FROM package_price WHERE package_id = " & Me.Tag & " AND start_date IN (" & lstDate$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            Call loadDates
            gCHANGE = True
        End If
        If lstDep.ListCount <= 0 Then
            cmb.enabled = True
        End If
       
    Case 3:     'Add Date Range

        gMODIFY = False
        LoadVBForm frmAddDep
        frmAddDep.Tag = Me.Tag
        If lstDep.ListCount > 0 Then
            frmAddDep.DTPick(0).Value = DateAdd("d", 1, Right$(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1), Len(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1)) - InStr(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1), "-") - 1)) 'kc MOD ??
            frmAddDep.DTPick(1).Value = DateAdd("d", 1, Right$(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1), Len(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1)) - InStr(Left$(lstDep.List(lstDep.ListCount - 1), InStr(lstDep.List(lstDep.ListCount - 1), ",") - 1), "-") - 1)) 'kc MOD ??
        End If
        'ph mod745 18.03.2005 Add season selection box to frmAddDep
        Call setComboListIndex(frmAddDep.cmbSeason, cmbSeason.List(cmbSeason.ListIndex))
        frmAddDep.Show vbModal
        If gCHANGE = True Then
            txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, pax_type, guest_config_id, days_of_week, season) VALUES (" & Me.Tag & ", '" & Format(frmAddDep.DTPick(0).Value, gDateFmt) & "', '" & Format(frmAddDep.DTPick(1).Value, gDateFmt) & "', 0, '', 0, 0, '" & Trim$(frmAddDep.lbl(0).Tag) & "', " & frmAddDep.cmbSeason.ItemData(frmAddDep.cmbSeason.ListIndex) & ")"  'kc MOD ??
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            lstDep.AddItem Format(frmAddDep.DTPick(0).Value, gDateFmt) & " - " & Format(frmAddDep.DTPick(1).Value, gDateFmt) & ", " & frmAddDep.cmbSeason.List(frmAddDep.cmbSeason.ListIndex)    'kc MOD ??
            For i = 0 To lstDep.ListCount - 1
                If lstDep.List(i) = Format(frmAddDep.DTPick(0).Value, gDateFmt) & " - " & Format(frmAddDep.DTPick(0).Value, gDateFmt) & ", " & frmAddDep.cmbSeason.List(frmAddDep.cmbSeason.ListIndex) Then  'kc MOD ??
                    lstDep.ListIndex = i
                End If
            Next i
            Call lstDep_Click
            Unload frmAddDep
            Set frmAddDep = Nothing
        End If
        cmb.enabled = False
        
    Case 4:     'Delete Date Range
        If MsgBox("Are you sure you want to DELETE the date range(s) selected?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        lstDate$ = ""
        For i = 0 To lstDep.ListCount - 1
            If lstDep.Selected(i) = True Then
                If Len(Trim$(lstDate)) = 0 Then
                    lstDate$ = "'" & Trim$(Left$(lstDep.List(i), InStr(lstDep.List(i), "-") - 1)) & "'"
                Else
                    lstDate$ = lstDate$ & ", '" & Trim$(Left$(lstDep.List(i), InStr(lstDep.List(i), "-") - 1)) & "'"
                End If
            
            End If
        Next i
        If Len(lstDate$) = 0 Then Exit Sub
        txtSQL$ = "DELETE FROM package_price WHERE package_id = " & Me.Tag & " AND start_date in (" & lstDate$ & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            Call loadDates
            gCHANGE = True
        End If
        If lstDep.ListCount <= 0 Then
            cmb.enabled = True
        Else
            lstDep.ListIndex = 0
        End If
        
    Case 5:     'Modify Date Range
        gMODIFY = True
        LoadVBForm frmAddDep
        frmAddDep.DTPick(0).Value = Format(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1), gDateFmt)
        frmAddDep.DTPick(0).Tag = Format(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), "-") - 1), gDateFmt)
        frmAddDep.DTPick(1).Value = Format(Right$(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), Len(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1)) - InStr(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), "-") - 1), gDateFmt)   'kc MOD ??
        frmAddDep.DTPick(1).Tag = Format(Right$(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), Len(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1)) - InStr(Left$(lstDep.List(lstDep.ListIndex), InStr(lstDep.List(lstDep.ListIndex), ",") - 1), "-") - 1), gDateFmt)     'kc MOD ??
        frmAddDep.Tag = Me.Tag
        frmAddDep.lbl(1).Tag = 0
        'ph mod745 18.03.2005 Add season selection box to frmAddDep
        Call setComboListIndex(frmAddDep.cmbSeason, Right(lstDep.List(lstDep.ListIndex), Len(lstDep.List(lstDep.ListIndex)) - (InStr(lstDep.List(lstDep.ListIndex), ",") + 1)))
        frmAddDep.Show vbModal
        If gCHANGE Then
            txtSQL$ = "UPDATE package_price SET start_date = '" & frmAddDep.DTPick(0).Value & "', end_date = '" & frmAddDep.DTPick(1).Value & "', days_of_week = '" & Trim$(frmAddDep.lbl(0).Tag) & "', season = " & frmAddDep.cmbSeason.ItemData(frmAddDep.cmbSeason.ListIndex) & " WHERE package_id = " & Me.Tag & " AND start_date = '" & frmAddDep.DTPick(0).Tag & "' AND end_date = '" & frmAddDep.DTPick(1).Tag & "'"    'kc MOD ??
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
            lstDep.List(lstDep.ListIndex) = Format(frmAddDep.DTPick(0).Value, gDateFmt) & " - " & Format(frmAddDep.DTPick(1).Value, gDateFmt) & ", " & frmAddDep.cmbSeason.List(frmAddDep.cmbSeason.ListIndex) 'kc MOD ??
            Call lstDep_Click
            Unload frmAddDep
            Set frmAddDep = Nothing
        End If
        
    Case 7:     'import dates
        With cib
            .BoxCaption = "Package #"
            .BoxPromptText = "Enter the Package Number to Import."
            .BoxDataType = ibxLongInteger
            .InputBoxValue "", pckg_id, m
        End With
        If m = vbCancel Or pckg_id <= 0 Then
            Exit Sub
        End If
        
        With cib
            .BoxCaption = "Start Day"
            .BoxPromptText = "Enter the first day you want to import from package #" & pckg_id
            .BoxDataType = ibxInteger
            .InputBoxValue 1, no_days, m
        End With
        If m = vbCancel Then
            Exit Sub
        ElseIf no_days > 0 Then
            no_days = no_days - 1
        End If
        
        txtSQL$ = "SELECT * from package_price where package_id = " & Me.Tag
        rcds& = 0
        change = True
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            rcds& = RECSET(0).RecordCount
        End If
        If rcds& > 0 Then
            If MsgBox("Departure dates already exist.  These will be replaced by the new departure dates.  Do you wish to proceed?", vbYesNo, "Departure Dates Exist") = vbNo Then change = False
        End If
        If change = True Then
        'delete existing departure dates, need a commit rollback here
            gDB.BeginTrans
            txtSQL$ = "DELETE package_price WHERE package_id = " & Me.Tag
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            Else
                txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, pax_type, guest_config_id, sale_curr, days_of_week, season) select " & Me.Tag & ", DateAdd(d, " & no_days & ", start_date), DateAdd(d, " & no_days & ",end_date), price_config_id, pax_type, guest_config_id, sale_curr, days_of_week, season FROM package_price WHERE package_id = " & pckg_id & " AND price_config_id = 0"  'kc MOD 169 add season
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                Else
                    gDB.CommitTrans
                    Call loadDates
                    Call MsgBox("Your Data has been Successfully Saved.", vbExclamation, GetAppTitle)
                End If
            End If
        End If
    End Select
        
End Sub

Private Sub loadDates()
Dim txtSQL$
Dim rcds&

    lstDep.clear
'KC MOD ??    txtsql$ = "SELECT DISTINCT start_date, end_date FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0 ORDER BY start_date"
    txtSQL$ = "SELECT DISTINCT start_date, end_date, season FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0 ORDER BY start_date"  'KC MOD ??
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        If Format(RECSET(0)("start_date")) = Format(RECSET(0)("end_date")) Then
            Do Until RECSET(0).EOF
'KC MOD ??                lstDep.AddItem Format(RECSET(0)("start_date"), gDateFmt)
                lstDep.AddItem Format(RECSET(0)("start_date"), gDateFmt) & ", " & cmbSeason.List(RECSET(0)("season") - 1)  'KC MOD ??
                lstDep.ItemData(lstDep.NewIndex) = 0
                RECSET(0).MoveNext
            Loop
            cmb.ListIndex = 0
        Else
            Do Until RECSET(0).EOF
'KC MOD ??                lstDep.AddItem Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt)
                lstDep.AddItem Format(RECSET(0)("start_date"), gDateFmt) & " - " & Format(RECSET(0)("end_date"), gDateFmt) & ", " & cmbSeason.List(RECSET(0)("season") - 1)  'KC MOD ??
                lstDep.ItemData(lstDep.NewIndex) = 0
                RECSET(0).MoveNext
            Loop
            cmb.ListIndex = 1
        End If
        cmb.enabled = False
        lstDep.ListIndex = 0
    Else
        cal.Value = Format(Now, "Short Date")
    End If
    
End Sub

Private Sub setComboListIndex(box As Control, ByVal txtStr As String)
Dim i As Integer
    
    'ph This method takes in a combobox and string then sets the
    'ph selected item to match the string.
    If box.ListCount > 0 Then
        For i = 0 To box.ListCount - 1
            If box.List(i) = txtStr Then
                box.ListIndex = i
                Exit For
            End If
        Next i
    End If

End Sub

