VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddItinChg1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Itinerary"
   ClientHeight    =   8925
   ClientLeft      =   1440
   ClientTop       =   810
   ClientWidth     =   12780
   ForeColor       =   &H80000008&
   Icon            =   "frmAddItinChg1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8925
   ScaleWidth      =   12780
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtItem 
      Height          =   315
      Index           =   2
      Left            =   1560
      TabIndex        =   1
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      Caption         =   "Description"
      Height          =   7695
      Left            =   2400
      TabIndex        =   5
      Top             =   600
      Width           =   10215
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00C00000&
         Height          =   7215
         Index           =   0
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Tag             =   "begin_date"
         Top             =   360
         Width           =   9855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Departure Dates "
      Height          =   7695
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   2055
      Begin VB.ListBox lstDep 
         Height          =   7035
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   480
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtpick 
         Height          =   300
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Tag             =   "begin_date"
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   59113475
         CurrentDate     =   36984
      End
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   7080
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8400
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   11280
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8400
      Width           =   1095
   End
   Begin VB.ComboBox cmbDay 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Day of Package:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddItinChg1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer
Dim Callfrm As Form


Private Sub btnAdm_Click(Index As Integer)
Dim txtSQL$
Dim sDOW As String
Dim i As Integer
Dim reply&

    Select Case Index
    Case 0:  'save
        'validate data

        gDB.BeginTrans
        For i = 0 To lstDep.ListCount - 1
            If lstDep.Selected(i) = True Then
                If gMODIFY = False Then 'add
                    txtSQL$ = "SELECT * from dbo.package_detail_change WHERE package_id = " & Me.Tag & "  AND day = " & cmbDay.List(cmbDay.ListIndex) & ""
                    txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        reply& = MsgBox("An Itinerary Change Note already exists for day " & cmbDay.List(cmbDay.ListIndex) & " of Package # " & Me.Tag & " for Departure Date " & Format(lstDep.List(i), gDateFmt) & ".  Do you wish to replace it?", vbYesNoCancel, GetAppTitle)
                        If reply& = vbYes Then
                            txtSQL$ = "INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                            txtSQL$ = txtSQL$ & " SELECT " & Me.Tag & ", 'D', '" & FixQuote(gUSRID) & "', getdate(), day, start_date, itin_change"
                            txtSQL$ = txtSQL$ & " FROM dbo.package_detail_change"
                            txtSQL$ = txtSQL$ & " WHERE package_id = " & Me.Tag & " AND day = " & cmbDay.List(cmbDay.ListIndex)
                            txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                            txtSQL$ = txtSQL$ & "; DELETE FROM dbo.package_detail_change WHERE package_id = " & Me.Tag & "  AND day = " & cmbDay.List(cmbDay.ListIndex) & ""
                            txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                            If ATTEMPT(1, TRANSACTION, txtSQL$, True) <= 0 Then
                                Call MsgBox("Error replacing Itinerary Change Note for day " & cmbDay.List(cmbDay.ListIndex) & " of Package # " & Me.Tag & " for Departure Date " & Format(lstDep.List(i), gDateFmt) & ".  Do you wish to replace it?", vbOKOnly, GetAppTitle)
                                gDB.RollbackTrans
                                Exit Sub
                            End If
                            txtSQL$ = "INSERT INTO package_detail_change(package_id, day, start_date, itin_change) VALUES"
                            txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(txtItem(0).Text) & "')"
                            txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                            txtSQL$ = txtSQL$ & " VALUES (" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(Trim(txtItem(0).Text)) & "')"
                        ElseIf reply& = vbCancel Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                    Else
                        txtSQL$ = "INSERT INTO package_detail_change(package_id, day, start_date, itin_change) VALUES"
                        txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(txtItem(0).Text) & "')"
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                        txtSQL$ = txtSQL$ & " VALUES (" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(Trim(txtItem(0).Text)) & "')"
                    End If
                Else 'modify
                    txtSQL$ = "SELECT * FROM dbo.package_detail_change WHERE package_id = " & Me.Tag & "  AND day = " & cmbDay.List(cmbDay.ListIndex) & ""
                    txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        txtSQL$ = "INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                        txtSQL$ = txtSQL$ & " SELECT " & Me.Tag & ", 'D', '" & FixQuote(gUSRID) & "', getdate(), day, start_date, itin_change"
                        txtSQL$ = txtSQL$ & " FROM dbo.package_detail_change"
                        txtSQL$ = txtSQL$ & " WHERE package_id = '" & Me.Tag & "'  AND day = " & cmbDay.Tag & ""
                        txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                        txtSQL$ = txtSQL$ & " VALUES (" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(Trim(txtItem(0).Text)) & "')"
                        txtSQL$ = txtSQL$ & "; UPDATE dbo.package_detail_change SET day = " & Trim$(cmbDay.List(cmbDay.ListIndex)) & ","
                        txtSQL$ = txtSQL$ & " start_date = '" & Format(lstDep.List(i), gDateFmt) & "',itin_change = '" & FixQuote(txtItem(0).Text) & "'"
                        txtSQL$ = txtSQL$ & " WHERE package_id = '" & Me.Tag & "'  AND day = " & cmbDay.Tag & ""
                        txtSQL$ = txtSQL$ & " AND start_date = '" & Format(lstDep.List(i), gDateFmt) & "'"
                    Else
                        txtSQL$ = "INSERT INTO dbo.package_detail_change(package_id, day, start_date, itin_change) VALUES"
                        txtSQL$ = txtSQL$ & " (" & Me.Tag & ", " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(txtItem(0).Text) & "')"
                        txtSQL$ = txtSQL$ & "; INSERT INTO dbo.package_detail_itin_changes (package_id, action_code, usr_id, creation_date, day, start_date, itin_change)"
                        txtSQL$ = txtSQL$ & " VALUES (" & Me.Tag & ", 'I', '" & FixQuote(gUSRID) & "', getdate(), " & cmbDay.List(cmbDay.ListIndex) & ", '" & Format(lstDep.List(i), gDateFmt) & "','" & FixQuote(Trim(txtItem(0).Text)) & "')"
                    End If
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                    If reply& <> vbNo Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
                gCHANGE = True
            End If
        Next i
        gDB.CommitTrans

        Me.Hide

    Case 1:   'cancel
        Unload Me
  
    End Select

End Sub

Private Sub chkDay_Click(Index As Integer)
    btnAdm(0).enabled = True
End Sub


Private Sub cmbDay_Click()
Dim txtSQL$
    'If Loading = False Then
    If gMODIFY = True Then
        btnAdm(0).enabled = True
    End If

End Sub

Private Sub dtPick_Click(Index As Integer)
    btnAdm(0).enabled = True
End Sub

Private Sub dtpick_DblClick(Index As Integer)
    btnAdm(0).enabled = True
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim rcds&
Dim i As Integer
Dim iCity As Integer

    If Loading = True Then
        lbl(3).Caption = "Day of Package"
        cmbDay.Visible = True
        txtItem(2).Visible = False
        txtSQL$ = "SELECT no_days FROM dbo.package_header WHERE package_id = " & Me.Tag & ""
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbDay.clear
            For i = 1 To RECSET(0)("no_days")
                cmbDay.AddItem i
                cmbDay.ItemData(cmbDay.NewIndex) = i
            Next i
            If gMODIFY = True Then
                cmbDay.ListIndex = CInt(cmbDay.Tag) - 1
            Else
                cmbDay.ListIndex = 0
            End If
        End If
        
        txtSQL$ = "SELECT DISTINCT package_id, start_date, end_date FROM dbo.package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            RECSET(0).MoveFirst
            i = 0
            Do Until RECSET(0).EOF
                lstDep.AddItem Format(RECSET(0).fields(1).Value, gDateFmt)
                lstDep.ItemData(lstDep.NewIndex) = RECSET(0).fields(0).Value
                If Format(lstDep.List(i), gDateFmt) = Format(dtpick(0).Tag, gDateFmt) Then
                    lstDep.Selected(i) = True
                End If
                i = i + 1
                RECSET(0).MoveNext
            Loop
        End If
        
        If lstDep.ListCount > 0 Then
            lstDep.ListIndex = 0
        End If
        
        
        If gMODIFY = True Then
           ' btnAdm(2).Enabled = False
            dtpick(0).Value = dtpick(0).Tag
            'dtpick(1).Value = dtpick(1).Tag
            txtItem(2).Text = txtItem(2).Tag
            txtSQL$ = "SELECT itin_change FROM dbo.package_detail_change WHERE package_id = " & Me.Tag & " AND day = " & cmbDay.ItemData(cmbDay.ListIndex) & " AND start_date = '" & dtpick(0).Value & "'"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtItem(0).Text = RECSET(0)("itin_change")
                    'txtItem(0).Enabled = False
                End If
        End If
        Loading = False
    End If  'IV
    
End Sub
Private Sub Form_Load()
    Loading = True
    Set Callfrm = Screen.ActiveForm
    gCHANGE = False
    btnAdm(0).enabled = False
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    btnAdm(0).enabled = True
    
End Sub

