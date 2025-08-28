VERSION 5.00
Begin VB.Form frmNote 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Note"
   ClientHeight    =   5010
   ClientLeft      =   3030
   ClientTop       =   1935
   ClientWidth     =   4860
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "Frmnote.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5010
   ScaleWidth      =   4860
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btn 
      Caption         =   "&Cancel"
      Height          =   330
      Index           =   1
      Left            =   3735
      TabIndex        =   11
      Top             =   45
      Width           =   990
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Save"
      Height          =   330
      Index           =   0
      Left            =   2655
      TabIndex        =   10
      Top             =   45
      Width           =   990
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
      Height          =   960
      Left            =   60
      TabIndex        =   4
      Top             =   3750
      Width           =   4740
      Begin VB.TextBox txtDate 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   285
         Left            =   2265
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   7
         Tag             =   "reminder_date"
         Top             =   600
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.ComboBox cmb 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   1275
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   210
         Width           =   3135
      End
      Begin VB.Label lbl3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0000FFFF&
         BackStyle       =   0  'Transparent
         Height          =   270
         Left            =   1050
         TabIndex        =   12
         Top             =   600
         Width           =   1110
      End
      Begin VB.Label lbl2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0000FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Action: "
         Height          =   270
         Left            =   465
         TabIndex        =   6
         Top             =   255
         Width           =   720
      End
   End
   Begin VB.TextBox txtRef 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   288
      Left            =   4185
      TabIndex        =   3
      Tag             =   "trip_id"
      Top             =   3315
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   288
      Left            =   3495
      TabIndex        =   2
      Top             =   3315
      Visible         =   0   'False
      Width           =   612
   End
   Begin VB.TextBox txtNote 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3285
      Left            =   120
      MaxLength       =   254
      MultiLine       =   -1  'True
      TabIndex        =   1
      Tag             =   "note_text"
      Top             =   480
      Width           =   4665
   End
   Begin VB.Label lblDate 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   75
      TabIndex        =   9
      Tag             =   "note_date"
      Top             =   4755
      Width           =   2625
   End
   Begin VB.Label lblUsr 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0FF&
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   2490
      TabIndex        =   8
      Tag             =   "usr_name"
      Top             =   4755
      Width           =   2280
   End
   Begin VB.Label lbl1 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Edit Note:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   405
      Left            =   75
      TabIndex        =   0
      Top             =   15
      Width           =   1935
   End
End
Attribute VB_Name = "frmNote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer

Private Sub btn_Click(Index As Integer)
Const NOQUOTE = 0
Const QUOTE = 1

Dim i As Integer
Dim rval&
Dim txtSQL$
Dim vcomma As String

    gCHANGE = True
    If Index = 0 Then 'save or delete
        If Len(Trim$(txtNote.Text)) <= 0 Then
            Call MsgBox("Enter a Note before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If

'remove code to disallow multiple notes for inventory
'        If btn(0).Tag = "I" Then
'            txtSQL$ = "SELECT note_id FROM notes WHERE allotment_id = '" & ucase$(Me.Tag) & "' AND allotment_date = '" & btn(1).Tag & "'"
'            If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
'                Call MsgBox("Notation already exists for this Allotment on this Date.  Can not have more than one note per allotment date.", vbOKOnly, getapptitle)
'                Unload Me
'                Exit Sub
'            End If
'        End If
                
        'check date
        If Not IsDate(txtDate.Text) Then
            Call MsgBox("Enter a Valid Reminder Date before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
            
        'setup data entry variables and move data into array
        ReDim svar(10) As String     'value of field
        ReDim nvar(10) As String     'name of field
        ReDim qvar(10) As Integer    'quotes or not

        'only get this if new note
        rval& = GetId("NOTE")
        If rval& Then
            If Not gMODIFY Then
                svar(0) = Format(rval&)
            Else
                svar(0) = Format(Frame1.Tag)
            End If
            nvar(0) = "note_id"
            qvar(0) = NOQUOTE

            'user id
            svar(1) = lblUsr.Caption
            nvar(1) = lblUsr.Tag
            qvar(1) = QUOTE

            'text (eliminate single quote), date, and type
            'svar(2) = FixQuote(txtNote.Text)
            svar(2) = Trim(txtNote.Text)
            nvar(2) = txtNote.Tag
            qvar(2) = QUOTE

            svar(3) = lblDate.Caption
            nvar(3) = lblDate.Tag
            qvar(3) = QUOTE
            
            If btn(0).Tag = "I" Or btn(0).Tag = "R" Then
                svar(4) = UCase$(Me.Tag)
                nvar(4) = "allotment_id"
                qvar(4) = QUOTE
            Else
                svar(4) = UCase$(Me.Tag)
                nvar(4) = "trip_id"
                qvar(4) = NOQUOTE
            End If
            
            svar(5) = Format("31 Dec 2050", gDateFmt) 'kc format date
            nvar(5) = txtDate.Tag
            qvar(5) = QUOTE

            'build transaction
            svar(6) = gUSRID
            nvar(6) = "usr_id"
            qvar(6) = QUOTE
            
            svar(7) = btn(0).Tag
            nvar(7) = "notation_source"
            qvar(7) = QUOTE
            
            '////////////
            svar(8) = cmb.ItemData(cmb.ListIndex)
            nvar(8) = "notation_code"
            qvar(8) = QUOTE
            '////////////
            
            If btn(0).Tag = "I" Then
                svar(9) = btn(1).Tag
                qvar(9) = QUOTE
            Else
                svar(9) = 0
                qvar(9) = NOQUOTE
            End If
            nvar(9) = "allotment_date"

            If Not gMODIFY Then 'Add Note
                rval& = GetId("NOTE")
                txtSQL$ = "INSERT INTO notes ("
                For i = 0 To 9
                    If i > 0 Then
                        txtSQL$ = txtSQL$ & ", " & nvar(i)
                    Else
                        txtSQL$ = txtSQL$ & nvar(i)
                    End If
                Next i
        
                txtSQL$ = txtSQL$ & ") VALUES ("
                For i = 0 To 9
                    If i > 0 Then
                        vcomma = ", "
                    Else
                        vcomma = " "
                    End If
        
                    If qvar(i) = QUOTE Then
                        txtSQL$ = txtSQL$ & vcomma & "'" & FixQuote(svar(i)) & "'"
                    Else
                        txtSQL$ = txtSQL$ & vcomma & svar(i)
                    End If
                Next i
                txtSQL$ = txtSQL$ & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                    Unload Me
                End If
            Else 'Modify Note
                txtSQL$ = "UPDATE notes "
                For i = 1 To 9
                    If i > 1 Then
                        txtSQL$ = txtSQL$ & ", " & nvar(i) & " = "
                    Else
                        txtSQL$ = txtSQL$ & "SET " & nvar(i) & " = "
                        
                    End If
                    If qvar(i) = QUOTE Then
                        txtSQL$ = txtSQL$ & "'" & FixQuote(svar(i)) & "'"
                    Else
                        txtSQL$ = txtSQL$ & svar(i)
                    End If
                Next i
        
                txtSQL$ = txtSQL$ & " WHERE note_id = " & svar(0)
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                    Unload Me
                End If
            End If
        End If
    
    Else             'cancel
        Unload Me
    End If
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    'only if loading data
    If Not Loading Then Exit Sub
    
    Loading = False
    
    If Not gNEWNOTE Then   'view old notes
        'hide the save button, change notation
        ' and disallow modification
        lbl1.Caption = "Modify Note"
    Else
        lblUsr.Caption = gUSRName
        lblDate.Caption = Format(Now, "dd Mmm YYYY hh:nn am/pm")
        If btn(0).Tag = "R" Then
            txtDate.Text = "1 Jan 1900"
        Else
            txtDate.Text = Format(Now, gDateFmt)
        End If
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    If Loading Then Exit Sub

    'ctrl-c key for copying
    If Shift = 2 Then  'ctrl key
        If KeyCode = 67 Then   'C character
            If TypeOf Screen.ActiveControl Is TextBox Then
                Clipboard.SetText Screen.ActiveControl.SelText
            End If
        End If
    End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

    'if viewing notes
    If TypeOf Screen.ActiveControl Is TextBox Then
        If Not gNEWNOTE And btn(1).enabled = False Then
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    txtSQL = "SELECT id, description FROM lookup WHERE type = 'NOTATION CATEGORY' AND id > 0 ORDER BY description"
    Call LoadBox_wText(cmb, txtSQL, 0, vALL)

End Sub

Private Sub txtDate_GotFocus()
    txtDate.BackColor = &HFFFFFF
End Sub

Private Sub txtDate_LostFocus()
    txtDate.BackColor = &HFFFF&
End Sub
