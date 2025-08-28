VERSION 5.00
Begin VB.Form frmAddItin 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6150
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   8550
   ForeColor       =   &H80000008&
   Icon            =   "additin.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6150
   ScaleWidth      =   8550
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSpellCheck 
      Caption         =   "Check Spelling"
      Height          =   975
      Left            =   6480
      Picture         =   "additin.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   120
      Width           =   1815
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   4200
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   3
      Left            =   6720
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5760
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   3195
      Index           =   2
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Tag             =   "description"
      Top             =   1200
      Width           =   8145
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   8
      Left            =   1800
      MaxLength       =   50
      TabIndex        =   13
      Tag             =   "remarks"
      Top             =   5280
      Width           =   5985
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   7
      Left            =   1800
      MaxLength       =   50
      TabIndex        =   11
      Tag             =   "web_page"
      Top             =   4920
      Width           =   5985
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   6
      Left            =   5040
      MaxLength       =   10
      TabIndex        =   9
      Tag             =   "total_time"
      Text            =   "0"
      Top             =   4560
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   1800
      MaxLength       =   10
      TabIndex        =   7
      Tag             =   "max_mileage"
      Text            =   "0"
      Top             =   4560
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1560
      MaxLength       =   25
      TabIndex        =   1
      Tag             =   "itinerary_id"
      Top             =   240
      Width           =   3585
   End
   Begin VB.ComboBox cmbCity 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1560
      TabIndex        =   3
      Tag             =   "city_id"
      Top             =   600
      Width           =   4575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Itinerary Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Tag             =   "1"
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&City:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   11
      Left            =   960
      TabIndex        =   2
      Top             =   600
      Width           =   495
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   4
      Tag             =   "1"
      Top             =   960
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Maximum Mileage:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   5
      Left            =   360
      TabIndex        =   6
      Tag             =   "1"
      Top             =   4560
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "D&uration in Hours:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   6
      Left            =   3360
      TabIndex        =   8
      Tag             =   "1"
      Top             =   4560
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&WEB Page:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   7
      Left            =   720
      TabIndex        =   10
      Tag             =   "1"
      Top             =   4920
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Remarks:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   8
      Left            =   960
      TabIndex        =   12
      Tag             =   "1"
      Top             =   5280
      Width           =   735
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
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&View WEB Page ..."
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmAddItin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub chkDay_Click(Index As Integer)
    If Loading Then Exit Sub
    flemnu(0).enabled = True
End Sub
Private Sub cmbCity_Click()
    If Loading Then Exit Sub
    flemnu(0).enabled = True
End Sub
Private Sub cmbCity_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call load_city
End Sub
Private Sub cmbCity_LostFocus()
    Call load_city
End Sub
Private Sub cmdSpellCheck_Click()
    Dim oldText As String
    Dim newText As String
    Dim mResp   As Integer
    If Len(Trim$(Me.txtItem(2))) > 0 Then
        oldText = Trim$(Me.txtItem(2))
        CheckTheSpelling oldText, newText
        'If oldText <> newText Then
        '    mResp = MsgBox("Apply changes?", vbYesNo + vbQuestion + vbDefaultButton1, GetAppTitle)
        '    If mResp = vbYes Then Me.txtitem(2) = newText
        'End If
        Me.txtItem(2) = newText
    End If
End Sub
Private Sub CheckTheSpelling(spellText As String, newText As String)
    
    Dim oWord       As Word.application
    Dim oTmpDoc     As Word.Document
    Dim lOrigTop    As Long
    Dim selLen      As Long

    
    On Error GoTo CTS_ERR
    
    Set oWord = CreateObject("Word.Application")
    Set oTmpDoc = oWord.Documents.Add
    oWord.Visible = True
   ' Position Word off screen to avoid having document visible...
    lOrigTop = oWord.Top
    oWord.WindowState = 0
    oWord.Top = -3000

    selLen = Len(spellText)
    Clipboard.clear
    Clipboard.SetText spellText

    With oTmpDoc
        .Content.Paste
        .Activate
        .CheckSpelling
        .Content.Copy
        newText = Trim$(Clipboard.GetText(vbCFText))
        .Saved = True
        .Close
      End With
      
CTS_END:
    On Error Resume Next
    Set oTmpDoc = Nothing
    oWord.Top = lOrigTop
    oWord.Quit
    Set oWord = Nothing
    Exit Sub
CTS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CTS_END
End Sub

Private Sub flemnu_Click(Index As Integer)

Const NOQUOTE = 0
Const QUOTE = 1
Const RECS = 16

Dim i As Integer
Dim rcom$
Dim rval&
Dim sup$, supcat$
Dim txtSQL$
Dim vcomma As String
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    gCHANGE = False
    Select Case Index
    Case 0:  'save
        'check data
        If Not gMODIFY Then
            txtSQL$ = "SELECT itinerary_id FROM itinerary_header WHERE itinerary_id = '" & Trim$(txtItem(0).Text) & "' AND trip_id = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Call MsgBox("Itinerary " & txtItem(0).Text & " already exists.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        If Len(Trim$(txtItem(0).Text)) <= 0 Then
            Call MsgBox("Enter a NAME before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    
        If cmbCity.ListIndex < 0 Then
            Call MsgBox("Select a CITY before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If Not IsNumeric(txtItem(5).Text) Or Not IsNumeric(txtItem(6).Text) Then
            Call MsgBox("Enter a valid Max Mileage or Duration before Saving.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If gMODIFY = True And lbl(0).Tag <> "D" Then ' for update itin
            txtSQL$ = "UPDATE itinerary_header SET itinerary_id = '" & FixQuote(Trim$(txtItem(0).Text)) & "',"
            txtSQL$ = txtSQL$ & " trip_id = 0,"
            txtSQL$ = txtSQL$ & " city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ","
            txtSQL$ = txtSQL$ & " max_mileage = " & Trim$(txtItem(5).Text) & ","
            txtSQL$ = txtSQL$ & " total_time = " & Trim$(txtItem(6).Text) & ","
            txtSQL$ = txtSQL$ & " web_page = '" & Trim$(txtItem(7).Text) & "',"
            txtSQL$ = txtSQL$ & " Description = '" & FixQuote(Trim$(txtItem(2).Text)) & "',"
            txtSQL$ = txtSQL$ & " remarks = '" & FixQuote(Trim$(txtItem(8).Text)) & "'"
            txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & txtItem(0).Tag & "' AND trip_id = 0 "
            
        Else 'for all adding
            txtSQL$ = "INSERT INTO itinerary_header(itinerary_id, trip_id, city_id,"
            txtSQL$ = txtSQL$ & " max_mileage, total_time, web_page, description, remarks)"
            txtSQL$ = txtSQL$ & " VALUES ("
            txtSQL$ = txtSQL$ & " '" & FixQuote(Trim$(txtItem(0).Text)) & "', 0,"
            txtSQL$ = txtSQL$ & " " & cmbCity.ItemData(cmbCity.ListIndex) & "," & Trim$(txtItem(5).Text) & ","
            txtSQL$ = txtSQL$ & " " & Trim$(txtItem(6).Text) & ","
            txtSQL$ = txtSQL$ & " '" & Trim$(txtItem(7).Text) & "', '" & FixQuote(Trim$(txtItem(2).Text)) & "', '" & FixQuote(Trim$(txtItem(8).Text)) & "')"
       End If
        'execute transaction
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
        End If

        'close trans if everything was ok
        If rval& = 0 Then
            gDB.CommitTrans
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            gCHANGE = True
        Else
            gDB.RollbackTrans
        End If
        If lbl(0).Tag = "PN" Then
            frmAddItin1.lbl(1).Tag = cmbCity.ItemData(cmbCity.ListIndex)
            frmAddItin1.lbl(2).Tag = txtItem(0).Text  'iv
        End If
        Me.Hide
        
    Case 1:   'save as
        With cib
            .Initialise
            .BoxCaption = "Save As"
            .BoxPromptText = "Enter a New Name:"
            .BoxDataType = ibxText
            .InputBoxValue "", rcom$, m
        End With
        If m <> vbCancel Then
            If rcom$ <> "" Then
                'check if already exists
                For i = 1 To frmItin!trvItin.Nodes.count
                    If frmItin!trvItin.Nodes(i).Text = rcom$ Then
                        If Val(Me.Tag) <> 0 Then
                            Call MsgBox("Itinerary " & rcom$ & " already exists.", vbExclamation, GetAppTitle)
                            Exit Sub
                        Else
                            If Split(frmItin!trvItin.Nodes(i).Key, ":")(1) = Val(txtItem(0).Text) Then
                                Call MsgBox("Itinerary " & rcom$ & " and period number " & txtItem(0).Text & " already exists.", vbExclamation, GetAppTitle)
                                Exit Sub
                            End If
                        End If
                    End If
                Next i
                'set field value
                txtItem(0).Text = rcom$
                
                'set flags and save data
                gMODIFY = False
                Call flemnu_Click(0)   'save option
            End If
        End If

    Case 3:   'cancel
        Me.Hide
    End Select
    
End Sub
Private Sub Form_Activate()
    Dim clp$
    Dim i As Integer
    Dim rval&
    Dim txtSQL$
    
    If gMODIFY Then
        txtItem(0).Text = txtItem(0).Tag
            flemnu(1).enabled = True
            txtSQL$ = "SELECT itinerary_id, description, max_mileage, total_time, web_page, remarks, city_id, city_name FROM itinerary_view WHERE itinerary_id = '" & txtItem(0).Text & "' AND trip_id = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
                txtItem(0).Text = RECSET(0)("itinerary_id")
                txtItem(2).Text = RECSET(0)("description")
                txtItem(5).Text = RECSET(0)("max_mileage")
                txtItem(6).Text = RECSET(0)("total_time")
                txtItem(7).Text = RECSET(0)("web_page")
                txtItem(8).Text = RECSET(0)("remarks")
                cmbCity.AddItem Trim$(RECSET(0)("city_name"))
                cmbCity.ItemData(cmbCity.NewIndex) = RECSET(0)("city_id")
                cmbCity.ListIndex = 0
            End If
    End If
    Loading = False      'form is loaded and now ready to display

End Sub
Private Sub Form_Load()
    Dim i As Integer
    Dim txtSQL$
    
    Loading = True
    Me.Refresh
    cmbCity.clear
    For i = 0 To 1
        flemnu(i).enabled = False
    Next i
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Loading Then Exit Sub
    flemnu(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 0 Then
         KeyAscii = cv.UCaseAscii(KeyAscii)
    End If
End Sub
Private Sub load_city()
    Dim txtSQL$
    If Len(cmbCity.Text) > 0 And cmbCity.ListIndex < 0 Then
        txtSQL$ = "Select city_id, city_name from city_view WHERE city_name LIKE '" & FixQuote(cmbCity.Text) & "%'"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
End Sub
