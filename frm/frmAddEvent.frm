VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddEvent 
   Caption         =   "Odyssey Events"
   ClientHeight    =   6210
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   7065
   LinkTopic       =   "Form1"
   ScaleHeight     =   6210
   ScaleWidth      =   7065
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnMain 
      Caption         =   "Save"
      Height          =   390
      Index           =   0
      Left            =   4545
      TabIndex        =   11
      Top             =   5760
      Width           =   1035
   End
   Begin VB.CommandButton btnMain 
      Caption         =   "Close"
      Height          =   390
      Index           =   3
      Left            =   5947
      TabIndex        =   10
      Top             =   5760
      Width           =   1035
   End
   Begin VB.Frame fme 
      Caption         =   "Show Events"
      Height          =   3315
      Index           =   3
      Left            =   82
      TabIndex        =   7
      Top             =   60
      Width           =   6900
      Begin VB.TextBox txtModify 
         Height          =   345
         Left            =   3090
         MultiLine       =   -1  'True
         TabIndex        =   23
         Top             =   2715
         Width           =   540
      End
      Begin MSComCtl2.DTPicker datModifyDate 
         Height          =   315
         Left            =   3720
         TabIndex        =   24
         Top             =   2715
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75431937
         CurrentDate     =   2
      End
      Begin MSComCtl2.DTPicker datModifyTime 
         Height          =   315
         Left            =   5220
         TabIndex        =   25
         Top             =   2730
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75431938
         CurrentDate     =   2
      End
      Begin VB.CommandButton btnMain 
         Caption         =   "Search"
         Height          =   390
         Index           =   1
         Left            =   5835
         TabIndex        =   4
         Top             =   195
         Width           =   900
      End
      Begin MSFlexGridLib.MSFlexGrid grdEvents 
         Height          =   2475
         Left            =   105
         TabIndex        =   5
         Top             =   720
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   4366
         _Version        =   393216
         Cols            =   4
         SelectionMode   =   1
      End
      Begin MSComCtl2.DTPicker datSearch 
         Height          =   315
         Index           =   0
         Left            =   2010
         TabIndex        =   2
         Top             =   225
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75431937
         CurrentDate     =   2
      End
      Begin MSComCtl2.DTPicker datSearch 
         Height          =   315
         Index           =   1
         Left            =   4035
         TabIndex        =   3
         Top             =   225
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   75431937
         CurrentDate     =   2
      End
      Begin VB.Label lbl 
         Caption         =   "To:"
         Height          =   240
         Index           =   5
         Left            =   3675
         TabIndex        =   9
         Top             =   285
         Width           =   345
      End
      Begin VB.Label lbl 
         Caption         =   "Seach For Events From:"
         Height          =   285
         Index           =   4
         Left            =   180
         TabIndex        =   8
         Top             =   285
         Width           =   1800
      End
   End
   Begin VB.Frame fme 
      Caption         =   "Add Event"
      Height          =   2205
      Index           =   2
      Left            =   82
      TabIndex        =   0
      Top             =   3465
      Width           =   6900
      Begin VB.Frame fme 
         Caption         =   "Event Time"
         Height          =   1815
         Index           =   0
         Left            =   3285
         TabIndex        =   12
         Top             =   300
         Width           =   3510
         Begin VB.TextBox txtCount 
            Height          =   315
            Index           =   0
            Left            =   1485
            MaxLength       =   2
            TabIndex        =   17
            Text            =   "00"
            Top             =   1380
            Width           =   330
         End
         Begin VB.TextBox txtCount 
            Height          =   315
            Index           =   1
            Left            =   2265
            MaxLength       =   2
            TabIndex        =   16
            Text            =   "00"
            Top             =   1380
            Width           =   330
         End
         Begin VB.TextBox txtCount 
            Height          =   315
            Index           =   2
            Left            =   3075
            MaxLength       =   2
            TabIndex        =   15
            Text            =   "00"
            Top             =   1380
            Width           =   330
         End
         Begin VB.OptionButton optMode 
            Caption         =   "Add by Date / Time"
            Height          =   315
            Index           =   0
            Left            =   120
            TabIndex        =   14
            Top             =   255
            Width           =   2280
         End
         Begin VB.OptionButton optMode 
            Caption         =   "Add by Countdown"
            Height          =   315
            Index           =   1
            Left            =   135
            TabIndex        =   13
            Top             =   1005
            Width           =   2280
         End
         Begin MSComCtl2.DTPicker datDate 
            Height          =   315
            Left            =   315
            TabIndex        =   18
            Top             =   615
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Format          =   75431937
            CurrentDate     =   2
         End
         Begin MSComCtl2.DTPicker datTime 
            Height          =   315
            Left            =   1950
            TabIndex        =   19
            Top             =   615
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Format          =   75431938
            CurrentDate     =   2
         End
         Begin VB.Label lbl 
            Caption         =   "Hours:"
            Height          =   270
            Index           =   1
            Left            =   945
            TabIndex        =   22
            Top             =   1410
            Width           =   450
         End
         Begin VB.Label lbl 
            Caption         =   "Min:"
            Height          =   270
            Index           =   2
            Left            =   1905
            TabIndex        =   21
            Top             =   1410
            Width           =   450
         End
         Begin VB.Label lbl 
            Caption         =   "Sec:"
            Height          =   270
            Index           =   3
            Left            =   2715
            TabIndex        =   20
            Top             =   1410
            Width           =   450
         End
      End
      Begin VB.TextBox txtMessage 
         Height          =   1590
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   1
         Top             =   510
         Width           =   3060
      End
      Begin VB.Label lbl 
         Caption         =   "Message Text:"
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   255
         Width           =   1155
      End
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   7100
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   7100
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Se&arch"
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
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify"
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmAddEvent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Const ROW_NORMAL        As Integer = 250    'Default row height
Const ROW_MODIFY        As Integer = 315    'Row height when modifying row

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Function Max(intValue1 As Integer, intValue2 As Integer)
    If intValue1 > intValue2 Then
        Max = intValue1
    Else
        Max = intValue2
    End If
End Function

Private Sub ResizeGridCols(ParamArray arrFixed() As Variant)
    Dim intFixedWidth As Integer
    Dim intFreeWidth As Integer
    Dim i As Integer
    Dim arrResize() As Integer
    
    ReDim arrResize(grdEvents.Cols)
    
    For i = LBound(arrFixed) To UBound(arrFixed)
        intFixedWidth = intFixedWidth + grdEvents.ColWidth(arrFixed(i))
        arrResize(arrFixed(i)) = 1
    Next i
    intFreeWidth = Int((grdEvents.width - (intFixedWidth + 400)) / (grdEvents.Cols - (UBound(arrFixed) - LBound(arrFixed) + 1)))
    intFreeWidth = Max(intFreeWidth, 500)
    For i = 0 To grdEvents.Cols - 1
        If arrResize(i) <> 1 Then
            grdEvents.ColWidth(i) = intFreeWidth
        End If
    Next i
End Sub

Private Sub ReSetForm()
    Dim i As Integer
    
    'Reset all form inputs back to their original state.
    'Reset the search results as well.
    datDate.Value = Now()
    datTime.Value = Now()
    txtMessage.Text = "Odyssey Reservation System will be shutting down shortly. Shutdown will be for approximately 15 minutes. We apologise for the inconvenience."
    For i = 0 To txtCount.count - 1
        txtCount(i).Text = "00"
    Next i
    datSearch(0).Value = Now()
    datSearch(1).Value = Now()
    
    Call flemnu_Click(1)    'Search
    optMode(1).Value = True
    btnMain(0).enabled = False
End Sub

Private Sub btnMain_click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub datModifyDate_LostFocus()
    If Screen.ActiveControl <> txtModify And Screen.ActiveControl <> datModifyDate And Screen.ActiveControl <> datModifyTime And Screen.ActiveControl <> flemnu(0) And Screen.ActiveControl <> btnMain(0) Then
        Call SaveModify(True)
    End If
End Sub

Private Sub datModifyTime_LostFocus()
    If Screen.ActiveControl <> txtModify And Screen.ActiveControl <> datModifyDate And Screen.ActiveControl <> datModifyTime And Screen.ActiveControl <> flemnu(0) And Screen.ActiveControl <> btnMain(0) Then
        Call SaveModify(True)
    End If
End Sub

Private Sub edtmnu_Click(Index As Integer)
    Dim txtSQL As String
    
    Select Case Index
    Case 0: 'Modify
        If prvModify Then
            grdEvents.RowHeight(grdEvents.row) = ROW_MODIFY
            grdEvents.col = 1
            datModifyDate.Top = grdEvents.CellTop + grdEvents.Top
            datModifyDate.Left = grdEvents.CellLeft + grdEvents.Left
            datModifyDate.height = grdEvents.cellheight
            datModifyDate.width = grdEvents.cellwidth
            datModifyDate.Visible = True
            grdEvents.col = 2
            datModifyTime.Top = grdEvents.CellTop + grdEvents.Top
            datModifyTime.Left = grdEvents.CellLeft + grdEvents.Left
            datModifyTime.height = grdEvents.cellheight
            datModifyTime.width = grdEvents.cellwidth
            datModifyTime.Visible = True
            grdEvents.col = 3
            txtModify.Top = grdEvents.CellTop + grdEvents.Top
            txtModify.Left = grdEvents.CellLeft + grdEvents.Left
            txtModify.height = grdEvents.cellheight
            txtModify.width = grdEvents.cellwidth
            txtModify.Visible = True
            If prvModify Then btnMain(0).enabled = True
            
            datModifyDate.Value = grdEvents.TextMatrix(grdEvents.row, 1)
            datModifyTime.Value = grdEvents.TextMatrix(grdEvents.row, 2)
            txtModify.Text = grdEvents.TextMatrix(grdEvents.row, 3)
            txtModify.Tag = grdEvents.row   'Save row for when lost focus.
            txtModify.SetFocus
        Else
            Call MsgBox("You do not have permission to Modify or Add Events.", vbExclamation)
        End If
    
    Case 1: 'Delete
        If prvDelete Then
            If MsgBox("Are you sure you want to delete the Event '" & grdEvents.TextMatrix(grdEvents.row, 3) & "' ?", vbOKCancel) = vbOK Then
                gDB.BeginTrans
                txtSQL = "DELETE FROM event WHERE event_id = " & grdEvents.RowData(grdEvents.row)
                If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                gDB.CommitTrans
                Call flemnu_Click(1)    'Search
            End If
        Else
            Call MsgBox("You do not have permission to Delete Events.", vbExclamation)
        End If
        
    End Select
End Sub

Private Sub flemnu_Click(Index As Integer)
    Dim i, j As Integer
    Dim txtSQL As String
    Dim intEventID As Integer
    Dim datEventTime As Date
    Dim intRecCount As Integer
    
    Select Case Index
    Case 0: 'Save
        If prvModify Then
            If Len(txtModify.Tag) Then  'If Modifying
                Call SaveModify(False)
                Exit Sub
            End If
            
            If Len(txtMessage.Text) <= 0 Then
                Call MsgBox("Please enter message text.", vbExclamation)
                Exit Sub
            End If
            If optMode(0).Value = True Then
                datEventTime = CDate(Format(datDate, gDateFmt) & " " & Format(datTime, "hh:mm:ss"))
            Else
                datEventTime = DateAdd("s", txtCount(2).Text, Now())
                datEventTime = DateAdd("n", txtCount(1).Text, datEventTime)
                datEventTime = DateAdd("h", txtCount(0).Text, datEventTime)
            End If
            
            'Get max id from event table
            txtSQL = "SELECT IsNull(max(event_id), 0) AS event_id FROM event"
            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
                intEventID = RECSET(0)("event_id") + 1
            End If
            gDB.BeginTrans
            txtSQL = "INSERT INTO event (event_id, event_time, message) VALUES (" & _
                intEventID & ", '" & Format(datEventTime, "yyyymmDd hh:mm:ss") & "', '" & Replace(txtMessage.Text, "'", "''") & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
            
            Call ReSetForm
        Else
            Call MsgBox("You do not have permission to Modify or Add Events.", vbExclamation)
        End If
        
    Case 1: 'Search
        txtSQL = "SELECT event_id, event_time, Convert(varchar(10), event_time, 108), message FROM event " & _
            "WHERE event_time >= '" & Format(datSearch(0).Value, "yyyymmDd") & "' AND event_time < '" & Format(DateAdd("d", 1, datSearch(1).Value), "yyyymmDd") & "' ORDER BY event_time DESC"
        intRecCount = LoadGrid(grdEvents, txtSQL, "Date" & vbTab & "Time" & vbTab & "Message")
        
        For i = grdEvents.FixedRows To grdEvents.Rows - 1
            If IsDate(grdEvents.TextMatrix(i, 1) & " " & grdEvents.TextMatrix(i, 2)) Then
                If CDate(grdEvents.TextMatrix(i, 1) & " " & grdEvents.TextMatrix(i, 2)) > Now() Then
                    grdEvents.row = i
                    For j = 0 To grdEvents.Cols - 1
                        grdEvents.col = j
                        grdEvents.CellBackColor = &HEEEEEE
                    Next j
                Else
                    Exit For
                End If
            End If
        Next i
        grdEvents.row = 1
        grdEvents.col = 1
        
    Case 3: 'Close
        Unload Me
        
    End Select
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
End Sub

Private Sub Form_Resize()
'    If Me.width > 7185 Then     'Minimum Size Constraints
'        fme(3).width = Me.width - 285
'        fme(2).width = Me.width - 285
'        Line1(0).x2 = Me.width
'        Line1(1).x2 = Me.width
'        btnMain(0).Left = Me.width - 2625
'        grdEvents.width = Me.width - 495
'        fme(0).Left = Me.width - 3927
'        txtMessage.width = Max(Me.width - 4125, 0)
'        btnMain(3).Left = btnMain(0).Left + 1387
'    End If
'    If Me.height > 5000 Then
'        fme(3).height = Max(Me.height - 3585, 0)
'        fme(2).Top = Me.height - 3435
'        btnMain(0).Top = fme(2).Top + 2295
'        btnMain(3).Top = fme(2).Top + 2295
'        grdEvents.height = Max(Me.height - 4425, 0)
'    End If
'
'    Call ResizeGridCols(0, 1, 2)
'    If txtModify.Visible Then
'        txtModify.width = grdEvents.ColWidth(3) - 10
'    End If

    Call ResizeMe(Me)
    
End Sub

Private Sub grdEvents_Click()
    Call SaveModify(True)
End Sub
Private Sub SaveModify(blnShowPrompt)
Dim i As Integer
Dim txtSQL$
Dim response

    If Len(txtModify.Tag) Then  'Have been modifying row. Save changes.
        If grdEvents.TextMatrix(txtModify.Tag, 3) <> txtModify.Text Or grdEvents.TextMatrix(txtModify.Tag, 2) <> Format(datModifyTime.Value, "HH:mm:ss") Or grdEvents.TextMatrix(txtModify.Tag, 1) <> Format(datModifyDate.Value, gDateFmt) Then
            If blnShowPrompt Then
                response = MsgBox("Do you want to save your changes?", vbYesNoCancel)
            Else
                response = vbYes
            End If
            If response = vbYes Then
                gDB.BeginTrans
                txtSQL$ = "UPDATE event SET message = '" & Replace(txtModify.Text, "'", "''") & "', " & _
                    "event_time = '" & Format(datModifyDate, "yyyymmDd") & " " & Format(datModifyTime, "hh:mm:ss") & "' WHERE event_id = " & grdEvents.RowData(txtModify.Tag)
                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                Else
                    gDB.CommitTrans
                End If
            ElseIf response = vbCancel Then
                txtModify.SetFocus
                Exit Sub
            End If
        End If
        grdEvents.RowHeight(txtModify.Tag) = ROW_NORMAL
        txtModify.Tag = ""
        datModifyDate.Visible = False
        datModifyTime.Visible = False
        txtModify.Visible = False
        btnMain(0).enabled = False
        Call flemnu_Click(1)
    End If
End Sub

Private Sub grdEvents_DblClick()
    Call edtmnu_Click(0)
End Sub

Private Sub grdEvents_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        If grdEvents.row > 0 Then
            PopupMenu mnu(1)
        End If
    End If
End Sub

Private Sub optMode_Click(Index As Integer)
    Dim i As Integer
    
    'Toggle whether the Event has a specific end time or
    'a time relative to the current time.
    Select Case Index
    Case 0: 'By Date / Time
        If prvModify Then btnMain(0).enabled = True
        For i = 0 To txtCount.count - 1
            txtCount(i).enabled = False
            lbl(i + 1).enabled = False
        Next i
        datDate.enabled = True
        datTime.enabled = True
        
    Case 1: 'By Countdown
        If datDate.enabled And prvModify Then btnMain(0).enabled = True
        For i = 0 To txtCount.count - 1
            txtCount(i).enabled = True
            lbl(i + 1).enabled = True
        Next i
        datDate.enabled = False
        datTime.enabled = False
    
    End Select
End Sub

Private Sub Form_Load()
    grdEvents.Cols = 4
    grdEvents.ColWidth(0) = 0
    grdEvents.ColWidth(1) = 1500    'Date
    grdEvents.ColWidth(2) = 1500    'Time
    grdEvents.ColWidth(3) = 3000    'Message
    Call ReSetForm
    
    txtModify.Visible = False
    datModifyDate.Visible = False
    datModifyTime.Visible = False
    
    Call InitForm(Me)
    
End Sub

Private Sub txtCount_Change(Index As Integer)
    If prvModify Then btnMain(0).enabled = True
End Sub

Private Sub txtModify_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = vbKeyReturn Then
'        Call grdEvents_Click
'    End If
End Sub

Private Sub txtModify_LostFocus()
    If Screen.ActiveControl <> txtModify And Screen.ActiveControl <> datModifyDate And Screen.ActiveControl <> datModifyTime And Screen.ActiveControl <> flemnu(0) And Screen.ActiveControl <> btnMain(0) Then
        Call SaveModify(True)
    End If
End Sub
