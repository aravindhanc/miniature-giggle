VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmTourStaff 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tour Staff"
   ClientHeight    =   5100
   ClientLeft      =   1785
   ClientTop       =   1845
   ClientWidth     =   5835
   ForeColor       =   &H80000008&
   Icon            =   "frmTourStaff.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5100
   ScaleWidth      =   5835
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btn 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   720
      Width           =   1095
   End
   Begin VB.ListBox lstItems 
      Height          =   1410
      ItemData        =   "frmTourStaff.frx":000C
      Left            =   240
      List            =   "frmTourStaff.frx":000E
      Style           =   1  'Checkbox
      TabIndex        =   7
      Top             =   3480
      Width           =   5295
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   255
      Index           =   0
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3000
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   255
      Index           =   1
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3000
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdStaff 
      Height          =   1455
      Left            =   240
      TabIndex        =   3
      Top             =   1440
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   2566
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.ComboBox cmbDates 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   3735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select Tour Suppliers"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   6
      Top             =   3240
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   5760
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   5760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Staff"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Tour Dates"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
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
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add Tour Staff..."
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete Tour Staff"
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmTourStaff"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim Loading As Integer

Private Sub btn_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call edtmnu_Click(Index)

End Sub

Private Sub cmbDates_Click()
Dim txtSQL$
Dim RECS&
Dim i As Integer
    
    If Loading Then Exit Sub
    
    If cmbDates.ListIndex > -1 Then
        txtSQL$ = "SELECT DISTINCT pax_id, last_name, first_name, comments FROM fit_room_item_view WHERE trip_id = -1 AND package_id IN (SELECT DISTINCT package_id FROM tour WHERE tour_id = " & Me.Tag & ") AND birth_date = '" & cmbDates.Text & "' AND age = " & Me.Tag
        RECS& = LoadGrid(grdStaff, txtSQL$, "Last" & vbTab & "First" & vbTab & "Notes")
        If RECS& > 0 Then
            For i = 0 To lstItems.ListCount - 1
                lstItems.Selected(i) = False
            Next i
            txtSQL$ = "SELECT DISTINCT supplier_id FROM fit_room_item_view WHERE trip_id = -1 AND package_id IN (SELECT DISTINCT package_id FROM tour WHERE tour_id = " & Me.Tag & ") AND creation_date = '" & cmbDates.Text & "' AND room_type_id = " & Me.Tag
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do Until RECSET(0).EOF
                    For i = 0 To lstItems.ListCount - 1
                        If RECSET(0)("supplier_id") = lstItems.ItemData(i) Then
                            lstItems.Selected(i) = True
                            Exit For
                        End If
                    Next i
                    RECSET(0).MoveNext
                Loop
            End If
        End If
        edtmnu(1).enabled = True
        btnsel(1).enabled = True
    End If
    
End Sub

Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$

    Select Case Index
    Case 0:   'add row
        gCHANGE = False
        LoadVBForm frmAddTourStaff
        frmAddTourStaff.Show vbModal
        If gCHANGE = True Then
            btnsel(1).enabled = True
            edtmnu(1).enabled = True
            btn(0).enabled = True
            flemnu(0).enabled = True
            gCHANGE = False
        End If
        
    Case 1:   'delete row
        grdStaff.Row = grdStaff.rowsel
        grdStaff.col = 1
        If Len(Trim$(grdStaff.Text)) < 1 Then Exit Sub
        If MsgBox("Are you sure you want to delete this staff member?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        If grdStaff.Rows = 2 Then
            Call CLEARGrid(grdStaff, "Last" & vbTab & "First" & vbTab & "Notes")
        Else
            grdStaff.RemoveItem (grdStaff.Row)
        End If
        Call flemnu_Click(0)
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer, j As Integer
Dim intPax As Integer
Dim intMax As Integer
Dim Paxid() As Integer

    Select Case Index
    Case 0:     'Save
        If lstItems.selCount = 0 Then
            Call MsgBox("At least one supplier must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        grdStaff.Row = 1
        grdStaff.col = 1
        
        txtSQL$ = "DELETE FROM pax_list WHERE trip_id = -1 AND age = " & Me.Tag & " AND birth_date = '" & cmbDates.Text & "'"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        txtSQL$ = "DELETE FROM fit_trip_detail_supplier WHERE trip_id = -1 AND package_id IN (SELECT package_id FROM tour WHERE tour_id = " & Me.Tag & ") AND creation_date = '" & cmbDates.Text & "' AND room_type_id = " & Me.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Exit Sub
        End If
        
        If Len(Trim$(grdStaff.Text)) <= 0 Then
            Exit Sub
        End If
        gDB.BeginTrans
        intMax = 0
        intPax = 0
        ReDim Paxid(1 To grdStaff.Rows - 1)
        For j = 1 To grdStaff.Rows - 1
            grdStaff.Row = j
            If intPax = 0 Then
                txtSQL$ = "SELECT MAX(pax_id) as max_pax FROM pax_list WHERE trip_id = -1"
                If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                    If Not vb6IsNull(RECSET(2)("max_pax")) Then
                        intPax = RECSET(2)("max_pax") + 1
                    Else
                        intPax = 1
                    End If
                End If
            Else
                intPax = intPax + 1
            End If
            Paxid(j) = intPax
            txtSQL$ = "INSERT INTO pax_list (pax_id, trip_id, pax_type, last_name, first_name, comments, birth_date, age) VALUES (" & intPax & ", -1, 0, '" & grdStaff.TextArray(j * grdStaff.Cols + 1) & "', '" & grdStaff.TextArray(j * grdStaff.Cols + 2) & "', '" & grdStaff.TextArray(j * grdStaff.Cols + 3) & "' , '" & cmbDates.Text & "', " & Me.Tag & ")"    'age = tour_id, birthdate = tour date
            If ATTEMPT(3, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Data could not be saved.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Next j
        
        For i = 0 To lstItems.ListCount - 1
            If lstItems.Selected(i) = True Then
                txtSQL$ = "SELECT DISTINCT contract_id, start_date, no_days, pool_code, supplier_type FROM package_detail_supplier WHERE supplier_id = " & lstItems.ItemData(i) & " AND package_id IN (SELECT package_id FROM tour WHERE tour_id = " & Me.Tag & ")"
                If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                    If intMax = 0 Then
                        txtSQL$ = "SELECT MAX(room_id) as max_id FROM fit_trip_detail_supplier WHERE trip_id = -1 AND detail_date = '" & DateAdd("d", RECSET(0)("no_days") - 1, cmbDates.Text) & "'"
                        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                            If Not vb6IsNull(RECSET(1)("max_id")) Then
                                intMax = RECSET(1)("max_id") + 1
                            Else
                                intMax = 1
                            End If
                        End If
                    Else
                        intMax = intMax + 1
                    End If
                    txtSQL$ = "INSERT INTO fit_trip_detail_supplier (trip_id, detail_date, package_id, contract_id, supplier_id, supplier_type, guest_config_id, room_type_id, code1, room_id, no_days, voucher, pool_code, pool_quantity, cost, price, non_commission, commission, creator_id, creation_date, comments, invoice) VALUES(-1, '" & DateAdd("d", RECSET(0)("no_days") - 1, cmbDates.Text) & "', " & lbl(0).Tag & ", " & RECSET(0)("contract_id") & ", " & lstItems.ItemData(i) & ", " & RECSET(0)("supplier_type") & ", 0, " & Me.Tag & ", 0, " & intMax & ", " & RECSET(0)("no_days") & ", 0, '" & RECSET(0)("pool_code") & "', 0, 0, 0, 0, 0, '" & FixQuote(gUSRID) & "', '" & cmbDates.Text & "', '" & grdStaff.TextArray(1 * grdStaff.Cols + 3) & "', 0)"   'room_type_id = tour_id, creation_date = tour_date
                    If ATTEMPT(3, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Call MsgBox("Data could not be saved.", vbExclamation, GetAppTitle)
                        Exit Sub
                    End If
                    For j = 1 To grdStaff.Rows - 1
                        txtSQL$ = "INSERT INTO trip_rooms (trip_id, pax_id, room_id, room_date, share_id) VALUES(-1, " & Paxid(j) & ", " & intMax & ", '" & DateAdd("d", RECSET(0)("no_days") - 1, cmbDates.Text) & "', 0)"
                        If ATTEMPT(3, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Call MsgBox("Data could not be saved.", vbExclamation, GetAppTitle)
                            Exit Sub
                        End If
                    Next j
                End If
            End If
        Next i
        gDB.CommitTrans
        Call MsgBox("Data has successfully been saved", vbExclamation, GetAppTitle)
    Case 2:     'Close
        Unload Me
        
    End Select
        
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer
    If Loading Then
        txtSQL$ = "SELECT DISTINCT 0, tour_date FROM tour_view WHERE tour_id = " & Me.Tag
        Call LoadBox(cmbDates, txtSQL$, 0)
        
        txtSQL$ = "SELECT DISTINCT package_detail_supplier.supplier_id, supplier.name, package_detail_supplier.supplier_type FROM package_detail_supplier, supplier WHERE package_detail_supplier.supplier_id = supplier.supplier_id AND package_id IN (SELECT package_id FROM tour WHERE tour_id = " & Me.Tag & " AND package_id > 0)"
        Call LoadBox(lstItems, txtSQL$, 0)
        Loading = False
        For i = 0 To lstItems.ListCount - 1
            lstItems.Selected(i) = True
        Next i
        Call cmbDates_Click
        
    End If
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    grdStaff.Cols = 4
    grdStaff.ColWidth(0) = 200
    grdStaff.ColWidth(1) = 1500
    grdStaff.TextArray(1) = "Last"
    grdStaff.ColWidth(2) = 1200
    grdStaff.TextArray(2) = "First"
    grdStaff.ColWidth(3) = 3000
    grdStaff.TextArray(3) = "Notes"
    Loading = True
    edtmnu(1).enabled = False
    btnsel(1).enabled = False
    btn(0).enabled = False
    flemnu(0).enabled = False
    
End Sub
