VERSION 5.00
Begin VB.Form frmAddMessagePax 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Passenger List Information"
   ClientHeight    =   5040
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4440
   Icon            =   "frmAddMessagePax.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   4440
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkTot 
      Caption         =   "Include Room Totals"
      Height          =   255
      Left            =   360
      TabIndex        =   19
      Top             =   3840
      Width           =   3495
   End
   Begin VB.CheckBox chkHotel 
      Caption         =   "Include Hotel List "
      Height          =   255
      Left            =   360
      TabIndex        =   18
      Top             =   4080
      Width           =   3495
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Last Name"
      Height          =   255
      Index           =   1
      Left            =   1800
      TabIndex        =   17
      Top             =   3600
      Width           =   1215
   End
   Begin VB.OptionButton optSort 
      Caption         =   "Room Assignment"
      Height          =   255
      Index           =   0
      Left            =   1800
      TabIndex        =   16
      Top             =   3360
      Value           =   -1  'True
      Width           =   1575
   End
   Begin VB.ComboBox cmbList 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   240
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select the Columns you want on your Pax List"
      Height          =   2535
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   4215
      Begin VB.CheckBox ChkItem 
         Caption         =   "Passenger Comments"
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   12
         Tag             =   "comments"
         Top             =   2160
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Passport Expiration"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   11
         Tag             =   "passport_expiration"
         Top             =   1920
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Passport Issue"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   10
         Tag             =   "country_name"
         Top             =   1680
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Passport #"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   9
         Tag             =   "passport_no"
         Top             =   1440
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Birth Date"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   8
         Tag             =   "birth_date"
         Top             =   1200
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Age"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   7
         Tag             =   "age"
         Top             =   960
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Guest Configuration (DBL, SGL, etc...)"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Tag             =   "guest_config_id"
         Top             =   720
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Type (Adult, Child, etc...)"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   5
         Tag             =   "paxtype"
         Top             =   480
         Width           =   3735
      End
      Begin VB.CheckBox ChkItem 
         Caption         =   "Name (Last, First)"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   3735
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   4440
      TabIndex        =   0
      Top             =   4425
      Width           =   4440
      Begin VB.CommandButton btnCan 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   3240
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "OK"
         Height          =   375
         Left            =   1920
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Label lbl 
      Caption         =   "Sort Passengers By:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   15
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Select a Room &List:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   14
      Top             =   240
      Width           =   1575
   End
End
Attribute VB_Name = "frmAddMessagePax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnCan_Click()

    Unload Me
    
End Sub

Private Sub btnOK_Click()
Dim txtSQL$, Msg$
Dim vcomma      As String
Dim i           As Integer
Dim j           As Integer
Dim k           As Integer
Dim lastRoom    As Integer
Dim totPax      As Long
Dim vSpace      As String
    
    vSpace = Space$(5)
    
    If ChkItem(2).Value = 1 Then
        txtSQL$ = "SELECT guest_config_id, guest_desc FROM supplier_guest_config ORDER BY guest_config_id"
        Call ATTEMPT(1, QUERY, txtSQL$, True)
    End If
    txtSQL$ = "SELECT pax_list_view.pax_id, "
    If ChkItem(0).Value = 1 Then
        txtSQL$ = txtSQL$ & "last_name + ', ' + first_name AS pax_name"
    End If
    For i = 1 To 8
        If ChkItem(i).Value = 1 Then
            If i = 1 And ChkItem(0).Value = 0 Then
                txtSQL$ = txtSQL$ & " " & ChkItem(i).Tag
            Else
                txtSQL$ = txtSQL$ & ", " & ChkItem(i).Tag
            End If
        End If
    Next i
    
    If optSort(0).Value = True Then
        txtSQL$ = txtSQL$ & ", room_id FROM pax_list_view LEFT JOIN trip_rooms ON (pax_list_view.trip_id = trip_rooms.trip_id AND pax_list_view.pax_id = trip_rooms.pax_id) WHERE pax_list_view.trip_id = " & Me.Tag & " AND trip_rooms.list_id = " & cmbList.ItemData(cmbList.ListIndex) & " ORDER BY room_id, pax_list_view.pax_id"
    Else
        txtSQL$ = txtSQL$ & ", 0 AS room_id FROM pax_list_view WHERE trip_id = " & Me.Tag & " ORDER BY last_name, pax_list_view.pax_id"
    End If
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        totPax = 0
        lastRoom = RECSET(0)("room_id")
        Msg$ = ""
        Do Until RECSET(0).EOF
            totPax = totPax + 1
            If lastRoom <> RECSET(0)("room_id") Then
                Msg$ = Msg$ & vbCrLf
            End If
            Msg$ = Msg$ & Format(totPax) & ".  "
            For j = 1 To RECSET(0).Fields.Count - 2
                If RECSET(0).Fields(j).Name = "guest_config_id" Then
                    RECSET(1).MoveFirst
                    Do Until RECSET(1).EOF
                        If RECSET(1)("guest_config_id") = RECSET(0)("guest_config_id") Then
                            Msg$ = Msg$ & RECSET(1)("guest_desc") & vSpace
                            Exit Do
                        End If
                        RECSET(1).MoveNext
                    Loop
                Else
                    Msg$ = Msg$ & RECSET(0).Fields(j).Value & vSpace
                    If RECSET(0).Fields(j).Name = "pax_name" Then
                        Msg$ = Msg$ & vSpace
                    End If
                End If
            Next j
            Msg$ = Msg$ & vbCrLf
            
            lastRoom = RECSET(0)("room_id")
            RECSET(0).MoveNext
        Loop
    End If
    
    btnOK.Tag = Msg$
    
    If chkTot.Value = 1 Then        'Add Room totals
        Msg$ = "Room Totals: "
        If optSort(0).Value = True Then
            i = 0
            txtSQL$ = "SELECT COUNT(pax_list.pax_id) AS pax_no, supplier_guest_config.guest_desc, pax_list.guest_config_id, no_adult + no_child AS pax_room FROM pax_list LEFT JOIN supplier_guest_config ON (pax_list.guest_config_id = supplier_guest_config.guest_config_id) LEFT JOIN"
            txtSQL$ = txtSQL$ & " trip_rooms ON (pax_list.trip_id = trip_rooms.trip_id AND pax_list.pax_id = trip_rooms.pax_id) WHERE pax_list.trip_id = " & Me.Tag & " AND package_id > 0 AND trip_rooms.list_id = " & cmbList.ItemData(cmbList.ListIndex) & " GROUP BY pax_list.guest_config_id, supplier_guest_config.guest_desc, no_adult, no_child"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                Do Until RECSET(0).EOF
                    i = i + 1
                    If i = 1 Then
                        vcomma = ""
                    Else
                        vcomma = ", "
                    End If
                    Msg$ = Msg$ & vcomma & Int(RECSET(0)("pax_no") / RECSET(0)("pax_room")) & " " & RECSET(0)("guest_desc")
            
                    RECSET(0).MoveNext
                Loop
            End If
        Else
            Msg$ = "Total Passengers: " & Format(totPax)
        End If
        chkTot.Tag = Msg$
    End If
    
    If chkHotel.Value = 1 Then
        Msg$ = ""
        txtSQL$ = "SELECT DISTINCT detail_date, no_days, name, city_name, fit_trip_detail_supplier.supplier_id, room_type_id, code1 FROM fit_trip_detail_supplier, supplier_view WHERE trip_id = " & Me.Tag & " AND fit_trip_detail_supplier.supplier_id = supplier_view.supplier_id AND supplier_type = 1 AND package_id = 1 ORDER BY detail_date"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                Msg$ = Msg$ & Format(RECSET(0)("detail_date"), "mmm dd") & "-" & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), gDateFmt) & vSpace & Format(RECSET(0)("no_days")) & " Nts " & vSpace & Format(RECSET(0)("name")) & vSpace & Trim$(Format(RECSET(0)("city_name")))
                txtSQL$ = "SELECT a.description, b.description AS code FROM lookup AS a, lookup AS b WHERE a.type = 'HOTEL CATEGORY' AND a.id = " & RECSET(0)("room_type_id") & " AND b.type = 'BOARD ARRANGEMENT' AND b.id = " & RECSET(0)("code1")
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    Msg$ = Msg$ & vSpace & Format(RECSET(1).Fields(0).Value) & "-" & Format(RECSET(1)("code"))
                End If
                Msg$ = Msg$ & vbCrLf
                RECSET(0).MoveNext
            Loop
        End If
        chkHotel.Tag = Msg$
    End If
    
    gCHANGE = True
    Me.Hide
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    txtSQL$ = "SELECT 0 AS list_id , 'Group List ' UNION "
    txtSQL$ = txtSQL$ & "SELECT DISTINCT list_id, 'List ' + CONVERT(varchar(5), list_id) FROM trip_rooms WHERE trip_id = " & Me.Tag & " AND list_id > 0 ORDER BY list_id"
    Call LoadBox(cmbList, txtSQL$, 0)
    
End Sub

Private Sub Form_Load()
Dim i As Integer

    gCHANGE = False
        
    For i = 0 To 2
        ChkItem(i).Value = 1
    Next i
    chkTot.Value = 1
    
End Sub

