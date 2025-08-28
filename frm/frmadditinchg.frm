VERSION 5.00
Begin VB.Form frmAddItinChg 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5295
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   6495
   ForeColor       =   &H80000008&
   Icon            =   "frmadditinchg.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5295
   ScaleWidth      =   6495
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4800
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   3
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4800
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   2235
      Index           =   2
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Tag             =   "description"
      Top             =   1200
      Width           =   6105
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   0
      Tag             =   "1"
      Top             =   960
      Width           =   975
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
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   3
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAddItinChg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer

Private Sub btnAdm_Click(Index As Integer)
    
    Call flemnu_Click(Index)

End Sub

Private Sub chkDay_Click(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub
    
    flemnu(0).Enabled = True
    
End Sub

Private Sub cmbCity_Click()

    'only enable save if changes made
    If Loading Then Exit Sub
    
    flemnu(0).Enabled = True

End Sub

Private Sub cmbCity_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then Call load_city
    
End Sub

Private Sub cmbCity_LostFocus()
    
    Call load_city
    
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

    gCHANGE = False
    Select Case Index
    Case 0:  'save
        'check data
        If Not gMODIFY Then
            txtSQL$ = "SELECT itinerary_id FROM itinerary_header WHERE itinerary_id = '" & Trim(txtItem(0).text) & "' AND trip_id = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Call MsgBox("Itinerary " & txtItem(0).text & " already exists.", vbExclamation, "Notice")
                Exit Sub
            End If
        End If
        
        If Len(Trim(txtItem(0).text)) <= 0 Then
            Call MsgBox("Enter a NAME before Saving.", vbExclamation, "Please")
            Exit Sub
        End If
    
        If cmbCity.ListIndex < 0 Then
            Call MsgBox("Select a CITY before Saving.", vbExclamation, "Warning")
            Exit Sub
        End If
        
        If Not IsNumeric(txtItem(5).text) Or Not IsNumeric(txtItem(6).text) Then
            Call MsgBox("Enter a valid Max Mileage or Duration before Saving.", vbExclamation, "Please...")
            Exit Sub
        End If
        
        Screen.MousePointer = vbHourglass
        If gMODIFY = True And lbl(0).Tag <> "D" Then ' for update itin
            txtSQL$ = "UPDATE itinerary_header SET itinerary_id = '" & FixQuote(Trim(txtItem(0).text)) & "',"
            txtSQL$ = txtSQL$ & " trip_id = 0,"
            txtSQL$ = txtSQL$ & " city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & ","
            txtSQL$ = txtSQL$ & " max_mileage = " & Trim(txtItem(5).text) & ","
            txtSQL$ = txtSQL$ & " total_time = " & Trim(txtItem(6).text) & ","
            txtSQL$ = txtSQL$ & " web_page = '" & Trim(txtItem(7).text) & "',"
            txtSQL$ = txtSQL$ & " Description = '" & FixQuote(Trim(txtItem(2).text)) & "',"
            txtSQL$ = txtSQL$ & " remarks = '" & FixQuote(Trim(txtItem(8).text)) & "'"
            txtSQL$ = txtSQL$ & " WHERE itinerary_id = '" & txtItem(0).Tag & "' AND trip_id = 0 "
            
        Else 'for all adding
            txtSQL$ = "INSERT INTO itinerary_header(itinerary_id, trip_id, city_id,"
            txtSQL$ = txtSQL$ & " max_mileage, total_time, web_page, description, remarks)"
            txtSQL$ = txtSQL$ & " VALUES ("
            txtSQL$ = txtSQL$ & " '" & FixQuote(Trim(txtItem(0).text)) & "', 0,"
            txtSQL$ = txtSQL$ & " " & cmbCity.ItemData(cmbCity.ListIndex) & "," & Trim(txtItem(5).text) & ","
            txtSQL$ = txtSQL$ & " " & Trim(txtItem(6).text) & ","
            txtSQL$ = txtSQL$ & " '" & Trim(txtItem(7).text) & "', '" & FixQuote(Trim(txtItem(2).text)) & "', '" & FixQuote(Trim(txtItem(8).text)) & "')"
       End If
        'execute transaction
        gDB.BeginTrans
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 And rval& >= 0 Then
        End If

        'close trans if everything was ok
        If rval& = 0 Then
            gDB.CommitTrans
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, "Notice")
            gCHANGE = True
        Else
            gDB.RollbackTrans
        End If
        If lbl(0).Tag = "PN" Then
            frmadditinchg1.lbl(1).Tag = cmbCity.ItemData(cmbCity.ListIndex)
            frmadditinchg1.lbl(2).Tag = txtItem(0).text  'iv
        End If
        Me.Hide
        
    Case 1:   'save as
        rcom$ = UCase(InputBox("Enter a New Name:", "Save As", ""))
        
        If rcom$ <> "" Then
            'check if already exists
            For i = 0 To frmItin!lstIt.ListCount - 1
                If frmItin!lstIt.List(i) = rcom$ Then
                    If Val(Me.Tag) <> 0 Then
                        Call MsgBox("Itinerary " & rcom$ & " already exists.", vbExclamation, "Notice")
                        Exit Sub
                    Else
                        If frmItin!lstIt.ItemData(i) = Val(txtItem(1).text) Then
                            Call MsgBox("Itinerary " & rcom$ & " and period number " & txtItem(1).text & " already exists.", vbExclamation, "Notice")
                            Exit Sub
                        End If
                    End If
                End If
            Next i
            'set field value
            txtItem(0).text = rcom$
            
            'set flags and save data
            gMODIFY = False
            Call flemnu_Click(0)   'save option
        Else
            Exit Sub
        End If

    Case 2:   'dash

    Case 3:   'cancel
        Me.Hide
        
    End Select
    
    Screen.MousePointer = vbDefault
    
End Sub

Private Sub Form_Activate()
Dim clp$
Dim i As Integer
Dim rval&
Dim txtSQL$
    If gMODIFY Then
        txtItem(0).text = txtItem(0).Tag
            flemnu(1).Enabled = True
            txtSQL$ = "SELECT itinerary_id, description, max_mileage, total_time, web_page, remarks, city_id, city_name FROM itinerary_view WHERE itinerary_id = '" & txtItem(0).text & "' AND trip_id = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
                txtItem(0).text = RECSET(0)("itinerary_id")
                txtItem(2).text = RECSET(0)("description")
                txtItem(5).text = RECSET(0)("max_mileage")
                txtItem(6).text = RECSET(0)("total_time")
                txtItem(7).text = RECSET(0)("web_page")
                txtItem(8).text = RECSET(0)("remarks")
                'Call ChooseItem(cmbCity, RECSET(0)("city_id"))
                cmbCity.AddItem Trim(RECSET(0)("city_name"))
                cmbCity.ItemData(cmbCity.NewIndex) = RECSET(0)("city_id")
                cmbCity.ListIndex = 0
            End If
    End If
    Screen.MousePointer = vbDefault
    Loading = False     'form is loaded and now ready to display

End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$
    
    Screen.MousePointer = vbHourglass
    'center form on screen
    Call PositionForm(Me, Screen.ActiveForm, 500, 500)
    Loading = True
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    Me.Refresh
    
    cmbCity.clear
    
    For i = 0 To 1
        flemnu(i).Enabled = False
    Next i
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim numData&
Dim Tmp&

    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub


Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub

Private Sub txtitem_Change(Index As Integer)

    'only enable save if changes made
    If Loading Then Exit Sub
    
    flemnu(0).Enabled = True

End Sub

Private Sub txtItem_GotFocus(Index As Integer)

    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 0 Then
       'change keystroke to uppercase
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If

End Sub


Private Sub load_city()
Dim txtSQL$

    If Len(cmbCity.text) > 0 And cmbCity.ListIndex < 0 Then
        txtSQL$ = "Select city_id, city_name from city_view WHERE city_name LIKE '" & FixQuote(cmbCity.text) & "%'"
        Call LoadBox(cmbCity, txtSQL$, 0)
    End If
    
End Sub
