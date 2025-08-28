VERSION 5.00
Begin VB.Form FrmAddAirItem 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Air Information"
   ClientHeight    =   5295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4470
   Icon            =   "FrmAddAirItem.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   4470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdok 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3120
      TabIndex        =   14
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton cmdcancel 
      Caption         =   "OK"
      Height          =   375
      Left            =   1560
      TabIndex        =   13
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   120
      TabIndex        =   12
      Top             =   2400
      Width           =   4215
      Begin VB.CheckBox chkair 
         Caption         =   "Passenger Comments"
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   22
         Top             =   1920
         Width           =   2175
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Passport Expiration"
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   21
         Top             =   1680
         Width           =   1815
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Passport Issue"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   20
         Top             =   1440
         Width           =   1815
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Passport No"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   19
         Top             =   1200
         Width           =   1575
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Birth date"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   18
         Tag             =   "airline_code"
         Top             =   960
         Width           =   1155
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Age"
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   17
         Tag             =   "airline_code"
         Top             =   720
         Width           =   1155
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Type (Adult, Child, etc...)"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   16
         Top             =   480
         Width           =   2235
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Name (Last, First)"
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Width           =   2235
      End
   End
   Begin VB.CheckBox chkair 
      Caption         =   "Include Passenger List"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   1935
   End
   Begin VB.ComboBox cmblist 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   360
      Width           =   3615
   End
   Begin VB.Frame FmaAddAir 
      Caption         =   "Select the Columns you want on your Air List"
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   4215
      Begin VB.CheckBox chkair 
         Caption         =   "AirLine"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   10
         Tag             =   "airline_code"
         Top             =   240
         Width           =   1155
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Flight Status"
         Height          =   255
         Index           =   6
         Left            =   2520
         TabIndex        =   9
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Class"
         Height          =   255
         Index           =   5
         Left            =   2520
         TabIndex        =   8
         Top             =   720
         Width           =   795
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Departure Date/Time"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   7
         Top             =   960
         Width           =   1815
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Arrival Date/Time"
         Height          =   255
         Index           =   3
         Left            =   2520
         TabIndex        =   6
         Top             =   240
         Width           =   1575
      End
      Begin VB.CheckBox chkair 
         Caption         =   "# Seats"
         Height          =   255
         Index           =   2
         Left            =   2520
         TabIndex        =   5
         Top             =   480
         Width           =   855
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Airports"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   855
      End
      Begin VB.CheckBox chkair 
         Caption         =   "Flight"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   3
         Tag             =   "flight_no"
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Select a  PNR:"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
End
Attribute VB_Name = "FrmAddAirItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
 
Private Sub cmdCancel_Click()
        Dim txtSQL$, txtsql1$
        Dim i       As Integer
        Dim j       As Integer
        Dim k       As Integer
        
        Dim Airdetls$
        Dim paxdetls$
        
        paxdetls = ""
        Airdetls = ""
        k = 0
        i = 0
        j = 0
        txtSQL = "SELECT distinct flight_no,dep_air + '- ' + arr_air as airport,no_seats,arrival_date,departure_date,class_of_service,status,airline_code from trip_air_view1 where trip_id=" & Me.Tag & " and pnr='" & cmbList.text & "'"
        If ATTEMPT(1, QUERY, txtSQL, True) < 0 Then Exit Sub
        For i = 0 To RECSET(1).RecordCount - 1
            For j = 0 To RECSET(1).Fields.Count - 1
                If chkair(j).Value <> 0 Then
                    Airdetls = Airdetls & Space(3) & _
                            RECSET(1).Fields(j) & Space(2)
                End If
            Next j
            Airdetls = Airdetls + vbNewLine
            RECSET(1).MoveNext
        Next i
        
        If chkair(8).Value = 1 Then
            i = 0
            j = 0
            txtSQL = "select distinct first_name + '.'+last_name as name,pax_type,age,birth_date,passport_no,passport_issue_id,passport_expiration,comments from  pax_list where trip_id=" & Me.Tag & " and pnr='" & cmbList.text & "'"
            If ATTEMPT(2, QUERY, txtSQL, True) < 0 Then Exit Sub
            k = 9
            For i = 1 To RECSET(2).RecordCount
                k = 9
                For j = 0 To RECSET(2).Fields.Count - 1
                    If chkair(k).Value = 0 Then GoTo k
                    If j = 1 Then
                        txtsql1 = "select description from lookup where id=" & RECSET(2).Fields(1).Value & " and type= 'FIT PRICE CATEGORY' "
                        If ATTEMPT(0, QUERY, txtsql1, True) < 0 Then Exit Sub
                            paxdetls = paxdetls & Space(3) & RECSET(0).Fields(0) & Space(2)
                        Else
                            paxdetls = paxdetls & Space(3) & RECSET(2).Fields(j) & Space(2)
                        End If
                        k = k + 1
k:              Next j
                paxdetls = paxdetls & vbNewLine
                RECSET(2).MoveNext
         Next i
         If RECSET(1).RecordCount = 0 Then Airdetls = "": Exit Sub
    
        End If
            frmAddMessage.txtitem(1).text = frmAddMessage.txtitem(1).text + vbNewLine + "AirLine Details ( PNR-" + cmbList.text + " )" + vbNewLine + Airdetls + vbNewLine + "Pax Details" + vbNewLine + paxdetls
    Me.Hide
    
End Sub

Private Sub cmdOK_Click()
Unload Me
End Sub

Private Sub Form_Activate()
Dim txtSQL$
txtSQL = "select distinct 0,pnr from trip_air where trip_id=" & Me.Tag
If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
 Call LoadBox(cmbList, txtSQL, 0)
End If
End Sub

