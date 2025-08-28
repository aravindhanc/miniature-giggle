VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Begin VB.Form frmNotation 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Notations"
   ClientHeight    =   8685
   ClientLeft      =   660
   ClientTop       =   1410
   ClientWidth     =   11205
   ForeColor       =   &H80000008&
   Icon            =   "FRMNOTATION.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8685
   ScaleWidth      =   11205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   4080
      TabIndex        =   6
      Top             =   240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   6840
      TabIndex        =   5
      Top             =   8040
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   5520
      TabIndex        =   4
      Top             =   8040
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   4200
      TabIndex        =   3
      Top             =   8040
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Close"
      Height          =   375
      Left            =   9360
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdNote 
      Height          =   7095
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   12515
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   3360
      Top             =   8040
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      AddressEditFieldCount=   1
      AddressModifiable=   0   'False
      AddressResolveUI=   0   'False
      FetchSorted     =   0   'False
      FetchUnreadOnly =   0   'False
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   2520
      Top             =   8040
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   0
      X2              =   11040
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Notations:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   2775
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify..."
         Index           =   2
      End
      Begin VB.Menu edtmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu edtmnu 
         Caption         =   "Send &Notation as Message"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   2
      Begin VB.Menu srtmnu 
         Caption         =   "By &Date"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Creator Name"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmNotation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'General Information
'Notation Source    P:Package
'                   T:Tour
'                   C:Contract
'                   I:Inventory
'                   R:Reservation Inventory Note

Option Explicit ' Force variable declaration.

Dim Loading             As Boolean
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim arrHeaders(4)       As String

Private Sub btnAdm_Click()
    Call flemnu_Click(2)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub
Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim flt$, dte$
Dim rval&
Dim txtSQL$, txtvar$
Dim msg$, savePNR$, msgtype$

    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        gNEWNOTE = True
    
        LoadVBForm frmNote
        frmNote.Tag = Me.tagData
        frmNote.btn(0).Tag = lbl(1).Tag
        frmNote.btn(1).Tag = btnAdm.Tag
        If lbl(1).Tag = "P" Then
            frmNote.Caption = "Note for [Package #" & Me.tagData & "]"     'Title captions
        ElseIf lbl(1).Tag = "T" Then
            frmNote.Caption = "Note for [Tour Series #" & Me.tagData & "]"     'Title captions
        ElseIf lbl(1).Tag = "I" Then
            frmNote.Caption = "Note for [Allotment " & Me.tagData & "]"     'Title captions
        ElseIf lbl(1).Tag = "C" Then
            frmNote.Caption = "Note for [Contract # " & Me.tagData & "]"     'Title captions
        ElseIf lbl(1).Tag = "R" Then
            frmNote.Caption = "Res Instructions for [Allotment " & Me.tagData & "]"     'Title captions
            frmNote.lbl3.Caption = "End Date:"
        End If
        frmNote.Show vbModal
        
        If gCHANGE Then
            Call LoadNotes
        End If

    Case 1:   'delete row
        If Not prvDelete Then Exit Sub
        grdNote.row = grdNote.rowsel
        grdNote.col = 1
        If Len(Trim$(grdNote.Text)) < 1 Then Exit Sub
        
        If MsgBox("Are you absolutely sure you want to DELETE this notation?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        If lbl(1).Tag = "I" Or lbl(1).Tag = "R" Then
            txtSQL$ = "delete from notes where allotment_id = '" & Me.tagData & "' and note_id = " & Format(grdNote.RowData(grdNote.row))
        Else
            txtSQL$ = "delete from notes where trip_id = " & Me.tagData & " and note_id = " & Format(grdNote.RowData(grdNote.row))
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        Call LoadNotes

    Case 2:   'modify note
    
        If Not prvModify Then Exit Sub
        gMODIFY = True
        grdNote.row = grdNote.rowsel
        grdNote.col = 1
        If Len(Trim$(grdNote.Text)) < 1 Then Exit Sub
        
        
        gNEWNOTE = False
        If lbl(1).Tag = "I" Or lbl(1).Tag = "R" Then
            txtSQL$ = "SELECT note_date, usr_name, note_text, note_id, reminder_date, notation_code FROM notes WHERE allotment_id = '" & Me.tagData & "' AND note_id = " & Format(grdNote.RowData(grdNote.row)) & " AND notation_source = '" & lbl(1).Tag & "'"
        Else
            txtSQL$ = "SELECT note_date, usr_name, note_text, note_id, reminder_date, notation_code FROM notes WHERE trip_id = " & Me.tagData & " AND note_id = " & Format(grdNote.RowData(grdNote.row)) & " AND notation_source = '" & lbl(1).Tag & "'"
        End If
        'loop thru recordcount
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            LoadVBForm frmNote
            frmNote.btn(0).Tag = lbl(1).Tag
            If lbl(1).Tag = "P" Then
                frmNote.Caption = "Note for [Package #" & Me.tagData & "]"     'Title captions
            ElseIf lbl(1).Tag = "T" Then
                frmNote.Caption = "Note for [Tour Series #" & Me.tagData & "]"     'Title captions
            ElseIf lbl(1).Tag = "I" Then
                frmNote.Caption = "Note for [Allotment " & Me.tagData & "]"     'Title captions
                frmNote.btn(1).Tag = btnAdm.Tag
            ElseIf lbl(1).Tag = "C" Then
                frmNote.Caption = "Note for [Contract #" & Me.tagData & "]"     'Title captions
            ElseIf lbl(1).Tag = "R" Then
                frmNote.Caption = "Res Instructions for [Allotment " & Me.tagData & "]"     'Title captions
                frmNote.lbl3.Caption = "End Date:"
            End If
            frmNote.lblDate.Caption = Format(RECSET(0)("note_date"), "dd Mmm YYYY hh:nn am/pm")
            frmNote.txtNote.Text = RECSET(0)("note_text")
            frmNote.txtID.Text = RECSET(0)("note_id")
            frmNote.txtDate.Text = Format(RECSET(0)("reminder_date"), gDateFmt)
            frmNote.lblUsr.Caption = RECSET(0)("usr_name")
            frmNote.Frame1.Tag = Format(grdNote.RowData(grdNote.row))
            'Reset to previous selection
            Call ChooseItem(frmNote.cmb, Format(RECSET(0)("notation_code")))
            frmNote.Tag = Me.tagData
            frmNote.btn(0).enabled = True
            frmNote.Show vbModal  'modal
            If gCHANGE Then
                Call LoadNotes
            End If
        End If
    Case 4:     'Send Air Request
        grdNote.row = grdNote.rowsel
        grdNote.col = 1
        If Len(Trim$(grdNote.Text)) < 1 Then Exit Sub

        If lbl(1).Tag = "I" Then
            txtSQL$ = "select note_text, usr_name from Notes where allotment_id = '" & Me.tagData & "' and allotment_date = '" & btnAdm.Tag & "' and note_id = " & Format(grdNote.RowData(grdNote.row)) & " AND notation_source = '" & lbl(1).Tag & "'"
        Else
            txtSQL$ = "select note_text, usr_name from Notes where trip_id = " & Me.tagData & " and note_id = " & Format(grdNote.RowData(grdNote.row)) & " AND notation_source = '" & lbl(1).Tag & "'"
        End If
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then    'get value, then reset new value
            MAPISession1.DownLoadMail = False
            MAPISession1.SignOn
            MAPIMessages1.SessionID = MAPISession1.SessionID
            MAPIMessages1.Compose
            If lbl(1).Tag = "P" Then
                MAPIMessages1.MsgSubject = "Notation for Package " & Me.tagData & " from " & RECSET(0).fields(1).Value
            ElseIf lbl(1).Tag = "T" Then
                MAPIMessages1.MsgSubject = "Notation for Tour Series " & Me.tagData & " from " & RECSET(0).fields(1).Value
            ElseIf lbl(1).Tag = "I" Then
                MAPIMessages1.MsgSubject = "Notation for Allotment " & Me.tagData & " from " & RECSET(0).fields(1).Value
            ElseIf lbl(1).Tag = "C" Then
                MAPIMessages1.MsgSubject = "Notation for Contract " & Me.tagData & " from " & RECSET(0).fields(1).Value
            End If
            MAPIMessages1.MsgNoteText = RECSET(0).fields(0).Value
            MAPIMessages1.Send True
            MAPISession1.SignOff
        End If
                
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim Qok As Integer
Dim savePax As Integer
Dim txtSQL$
Dim Wobj As Object

Const DateFmt = "dd mmm"

    Select Case Index
    Case 0:     'print
        'place database data
        'setup word document
        On Error GoTo Wobj_err:
        Set Wobj = CreateObject("Word.Basic")
        
        txtSQL$ = "Select * from trip_letter_view where trip_id = " & Me.tagData
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then    'get value, then reset new value
            Wobj.StartOfDocument
            Wobj.EditFind "[date]"
            Wobj.Insert Format(Now, "mm/dd/yy")

            Wobj.StartOfDocument
            Wobj.EditFind "[group_name]"
            If Not vb6IsNull(RECSET(0)("group_name")) Then
                Wobj.Insert Format(RECSET(0)("group_name"), DateFmt)
            End If
            
            Wobj.StartOfDocument
            Wobj.EditFind "[trip_id]"
            If Not vb6IsNull(RECSET(0)("trip_id")) Then
                Wobj.Insert CStr(RECSET(0)("trip_id"))
            Else
                Wobj.Insert "   "
            End If
        End If
            
        'txtSQL$ = "select pnr, airports, flight, departure_date, departure_time, arrival_time, pax_id, name, comments FROM air_list_view WHERE trip_id = " & Me.Tagdata & " ORDER BY pax_id"
        txtSQL$ = "SELECT DISTINCT pnr FROM air_list_view WHERE trip_id = " & Me.tagData & " ORDER BY pnr"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            Wobj.StartOfDocument
            Wobj.EditFind "[text]"
            savePax = 0  'initialize pax id
            i = 0
            
            Do Until RECSET(0).EOF
                txtSQL$ = "select DISTINCT airports, flight, departure_date, departure_time, arrival_time, class_of_service FROM air_list_view WHERE trip_id = " & Me.tagData & " AND pnr = '" & RECSET(0).fields(0).Value & "' ORDER BY departure_date, departure_time"
                If ATTEMPT(1, QUERY, txtSQL, True) >= 0 Then
                    Wobj.Insert "PNR # " & Format(RECSET(0)("pnr")) & vbCrLf
                    Do Until RECSET(1).EOF
                        Wobj.Insert Format(RECSET(1)("airports")) & "  " & Format(RECSET(1)("flight")) & "   " & Format(RECSET(1)("departure_date"), DateFmt) & "   " & Format(RECSET(1)("departure_time"), "Short Time") & "   " & Format(RECSET(1)("arrival_time"), "Short Time") & "   " & Format(RECSET(1)("class_of_service")) & vbCrLf
                        RECSET(1).MoveNext
                    Loop
                End If
                
                txtSQL$ = "select DISTINCT pax_id, name, comments FROM air_list_view WHERE trip_id = " & Me.tagData & " AND pnr = '" & RECSET(0).fields(0).Value & "' ORDER BY pax_id"
                If ATTEMPT(1, QUERY, txtSQL, True) >= 0 Then
                    Do Until RECSET(1).EOF
                        i = i + 1
                        If Len(Format(RECSET(1)("name"))) < 13 Then
                            Wobj.Insert Chr(9) & Format(i) & ".  " & Format(RECSET(1)("name")) & Chr(9) & "- " & Format(RECSET(1)("comments")) & vbCrLf
                        Else
                            Wobj.Insert Chr(9) & Format(i) & ".  " & Format(RECSET(1)("name")) & Chr(9) & "- " & Format(RECSET(1)("comments")) & vbCrLf
                        End If
                        RECSET(1).MoveNext
                    Loop
                End If
                RECSET(0).MoveNext
                Wobj.Insert vbCrLf
            Loop
            
            'output WORD file
            MsgBox ("The Passenger List is the active document in Word.")
        End If
            
    Case 2:  'cancel
        Unload Me
    End Select
    
Wobj_err:
    If Err = 440 Then       'file already open
        Call MsgBox("The file you selected is already open.  Close the file and re-Write the Letter.", vbExclamation, GetAppTitle)
        Wobj.FileClose (2)
    ElseIf Err Then
        Call MsgBox("Error number: " & Err & "--> " & error(Err) & " occurred generating confirmation letter.", vbExclamation, GetAppTitle)
        If Not (Wobj Is Nothing) Then Wobj.FileClose (2)
    End If

    Exit Sub
End Sub

Private Sub Form_Activate()
Dim i As Integer
    
    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.edtmnu(0).enabled = prvModify
    Me.edtmnu(2).enabled = prvModify
    Me.edtmnu(1).enabled = prvDelete
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(1).enabled = prvDelete
    
    'pgh - Array of column headers
    arrHeaders(0) = ""
    arrHeaders(1) = "Date"
    arrHeaders(2) = "Creator"
    arrHeaders(3) = "Note"
    If lbl(1).Tag = "R" Then
        arrHeaders(4) = "End Date"
    Else
        arrHeaders(4) = "Reminder Date"
    End If
    
    For i = 0 To grdNote.Cols - 1
        grdNote.TextArray(i) = arrHeaders(i)
    Next i
    
    If Not Loading Then
        Exit Sub
    End If
    
    Loading = False
    Call LoadNotes

End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    
    Loading = True
    'initialize grid

    With Me.grdNote
        .Cols = 5       'sets grdCnt
        .ColWidth(0) = 0
        .ColWidth(1) = 1300
        .ColWidth(2) = 1300
        .ColWidth(3) = 9000
        .ColWidth(4) = 0
    '    .TextArray(1) = "Date"
    '    .TextArray(2) = "Creator"
    '    .TextArray(3) = "Note"
    '    .TextArray(4) = "Reminder Date"
    '    .TextArray(0) = ""
        .row = 1
        .col = 1
    End With
End Sub
Private Sub grdNote_DblClick()
    Call edtmnu_Click(2)
End Sub
Public Sub LoadNotes()
Dim rval&
Dim txtSQL$
Dim i As Long

    'build sql and sort string
    If IsNumeric(Me.tagData) Then
        If Me.tagData > 0 Then
            txtSQL$ = "SELECT note_id, note_date, usr_name, note_text, reminder_date FROM notes WHERE trip_id = " & Me.tagData & " AND notation_source = '" & lbl(1).Tag & "'"
            If srtmnu(0).checked Then
                txtSQL$ = txtSQL$ & " ORDER BY note_date"
            ElseIf srtmnu(1).checked Then
                txtSQL$ = txtSQL$ & " ORDER BY usr_name"
            End If
            rval& = LoadGrid(grdNote, txtSQL$, arrHeaders(1) & vbTab & arrHeaders(2) & vbTab & arrHeaders(3) & vbTab & arrHeaders(4))
            If rval& > 0 Then
                For i = 1 To grdNote.Rows - 2
                    'grdNote.RowHeight(i) = 1200
                Next i
            End If
        End If
    Else    'must be allotment
        If Len(Me.tagData) > 0 Then
            txtSQL$ = "SELECT note_id, note_date, usr_name, note_text, reminder_date FROM notes WHERE allotment_id = '" & Me.tagData & "' AND notation_source = '" & lbl(1).Tag & "'"
            If lbl(1).Tag = "I" Then txtSQL$ = txtSQL$ & " AND allotment_date = '" & btnAdm.Tag & "'"
            If srtmnu(0).checked Then
                txtSQL$ = txtSQL$ & " ORDER BY note_date"
            ElseIf srtmnu(1).checked Then
                txtSQL$ = txtSQL$ & " ORDER BY usr_name"
            End If
        
            rval& = LoadGrid(grdNote, txtSQL$, arrHeaders(1) & vbTab & arrHeaders(2) & vbTab & arrHeaders(3) & vbTab & arrHeaders(4))
            If rval& > 0 Then
                For i = 1 To grdNote.Rows - 2
                    'grdNote.RowHeight(i) = 600
                Next i
            End If
        End If
    End If
    
End Sub
Private Sub srtmnu_Click(Index As Integer)
    Dim i As Integer
    
    For i = 0 To 3
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i
    srtmnu(Index).checked = True
    'load Add ons with new sort
    Call LoadNotes
End Sub

