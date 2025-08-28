VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPaxSearch 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Passenger Profiles"
   ClientHeight    =   4080
   ClientLeft      =   2985
   ClientTop       =   1740
   ClientWidth     =   6510
   Icon            =   "frmPaxSearch.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4080
   ScaleWidth      =   6510
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "&Enter Passenger Last Name/First Name:"
      Height          =   735
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   6255
      Begin VB.CommandButton btnsel 
         Caption         =   "Find"
         Height          =   315
         Index           =   0
         Left            =   3840
         TabIndex        =   8
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox txt 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   3615
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Close"
         Height          =   315
         Index           =   2
         Left            =   5040
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "&Delete"
      Height          =   315
      Index           =   1
      Left            =   2760
      TabIndex        =   3
      Top             =   3720
      Width           =   975
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "&Add"
      Height          =   315
      Index           =   0
      Left            =   1680
      TabIndex        =   2
      Top             =   3720
      Width           =   975
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "&Modify"
      Height          =   315
      Index           =   2
      Left            =   3840
      TabIndex        =   4
      Top             =   3720
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdPax 
      Height          =   2415
      Left            =   120
      TabIndex        =   1
      Top             =   1200
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   4260
      _Version        =   393216
      BackColorBkg    =   12632256
      SelectionMode   =   1
   End
   Begin VB.Label lbl 
      Caption         =   "&Select a Passenger:"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   3615
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Find"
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
      Caption         =   "&Profile"
      Index           =   1
      Begin VB.Menu promnu 
         Caption         =   "&Add Passenger Profile..."
         Index           =   0
      End
      Begin VB.Menu promnu 
         Caption         =   "&Delete Passenger Profile"
         Index           =   1
      End
      Begin VB.Menu promnu 
         Caption         =   "&Modify Passenger Profile..."
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   2
      Begin VB.Menu rptmnu 
         Caption         =   "&PAX Profile Report"
         Index           =   0
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Future Destinations Report"
         Index           =   1
      End
      Begin VB.Menu rptmnu 
         Caption         =   "&Direct Pax Labels"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmPaxSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim clp$

Private Sub btnopt_Click(Index As Integer)

    Call promnu_Click(Index)
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
        Case 0:     'Find Passenger
            If Len(txt.Text) <= 1 Then
                Call MsgBox("You must enter at least two characters.", vbExclamation, GetAppTitle)
                txt.SetFocus
                Exit Sub
            End If
            Call loadPax
        Case 1:     'Dash
        Case 2:     'Cancel
            Unload Me
            
    End Select
    
End Sub


Private Sub Form_Activate()

    If Loading Then
        txt.SetFocus
        Loading = False
    End If
End Sub

Private Sub Form_Load()
    
    Loading = True
    grdPax.Cols = 6
    grdPax.ColWidth(5) = 0
    grdPax.row = 0
    grdPax.ColWidth(0) = 200
    grdPax.ColWidth(1) = 1000
    grdPax.ColWidth(2) = 1750
    grdPax.ColWidth(3) = 1700
    grdPax.ColWidth(4) = 1200
    grdPax.col = 1
    grdPax.ColSel = grdPax.Cols - 1
    clp$ = "Res #" & vbTab & "Last Name" & vbTab & "First Name" & vbTab & "Dep. Date"
    grdPax.clip = clp$
    grdPax.col = 1
    grdPax.row = 1
    
End Sub

Public Sub loadPax()
Dim txtSQL$

    'build sql and sort string
    txt.Text = Trim$(txt.Text)
    If InStr(txt.Text, "/") > 0 Then
    
        txtSQL$ = "SELECT DISTINCT pax_id, pax_profile.trip_id AS trip, last_name, first_name, trip_header. start_date,profile_id FROM  pax_profile left join trip_header on PAX_PROFILE.TRIP_ID= TRIP_HEADER.TRIP_ID where last_name LIKE '" & FixQuote(Left$(txt.Text, InStr(txt.Text, "/") - 1)) & "%' AND first_name LIKE '" & FixQuote(Right$(txt.Text, Len(txt.Text) - InStr(txt.Text, "/"))) & "%' ORDER BY pax_profile.trip_id, first_name"
    Else
        txtSQL$ = "SELECT DISTINCT pax_id, pax_profile.trip_id AS trip, last_name, first_name, trip_header.start_date,profile_id FROM pax_profile left join  trip_header on PAX_PROFILE.TRIP_ID= TRIP_HEADER.TRIP_ID WHERE  last_name LIKE '" & FixQuote(txt.Text) & "%' ORDER BY pax_profile.trip_id, first_name"
    End If
    
    Call LoadGrid(grdPax, txtSQL$, clp$)
    
    grdPax.row = 1

    
End Sub


Private Sub grdPax_DblClick()

    Call promnu_Click(2)
    
End Sub
Private Sub promnu_Click(Index As Integer)
Dim txtSQL$
    
    Select Case Index
    Case 0:     'Add
        gMODIFY = False
        frmAddPaxProfile.Caption = "Add " & frmAddPaxProfile.Caption
        LoadVBForm frmAddPaxProfile
        frmAddPaxProfile.Tag = 0
        If grdPax.RowData(grdPax.row) > 0 Then
            frmAddPaxProfile.txtItem(10).Text = 0 'Val(grdPax.TextMatrix(grdPax.Row, 1))
            frmAddPaxProfile.lbl(0).Tag = 0 'grdPax.RowData(grdPax.Row)
        Else
            frmAddPaxProfile.txtItem(10).enabled = True
            frmAddPaxProfile.txtItem(10).Text = 0
            
            frmAddPaxProfile.lbl(0).Tag = 0
        End If
        frmAddPaxProfile.Show vbModal
       ' Call grdPax_Click
        
    Case 1:     'Delete
       ' If lstProf.ListIndex > -1 Then
       If grdPax.Rows > 1 Then
            If MsgBox("Are you sure you want to DELETE the Profile for " & grdPax.TextMatrix(grdPax.row, 5) & "?", vbYesNo, GetAppTitle) = vbYes Then
                txtSQL$ = "DELETE FROM pax_profile WHERE profile_id = " & Val(grdPax.TextMatrix(grdPax.row, 5)) & " AND trip_id = " & Val(grdPax.TextMatrix(grdPax.row, 1)) & " AND pax_id = " & grdPax.RowData(grdPax.row)
                If ATTEMPT(0, TRANSACTION, txtSQL$, True) >= 0 Then
                    loadPax
                End If
            End If
       End If
        
    Case 2:     'Modify
      '  If lstProf.ListIndex > -1 Then
            gMODIFY = True
            frmAddPaxProfile.Caption = "Modify " & frmAddPaxProfile.Caption

            LoadVBForm frmAddPaxProfile
            frmAddPaxProfile.Tag = Val(grdPax.TextMatrix(grdPax.row, 5))
            frmAddPaxProfile.txtItem(10).Text = Val(grdPax.TextMatrix(grdPax.row, 1))
            frmAddPaxProfile.lbl(0).Tag = grdPax.RowData(grdPax.row)
            frmAddPaxProfile.Show vbModal
            'Call grdPax_Click
      '  End If
        
    End Select
    
End Sub

Private Sub prtmnu_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim rptName As String, rptTitle As String
Dim sort() As String, param() As String
Dim subfrmTxt() As String
   
    frmTxt = ""
    frmGrpTxt = ""
    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    Select Case Index
    Case 0:
        rptTitle = "PAX Profile Report"
        rptName = gRPTDIR & "pax_profile.rpt"
    Case 1:
        rptTitle = "Destination Report"
        rptName = gRPTDIR & "future_dest.rpt"
    End Select
    
    'output report
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
End Sub

Private Sub rptmnu_Click(Index As Integer)
Dim frmTxt$, frmGrpTxt$
Dim rptName As String, rptTitle As String
Dim sort() As String, param() As String
Dim subfrmTxt() As String

    frmTxt = ""
    frmGrpTxt = ""
    ReDim param(0)
    ReDim sort(0)
    ReDim subfrmTxt(0)
    Select Case Index
    Case 0:
        rptTitle = "PAX Profile Report"
        rptName = gRPTDIR & "pax_profile.rpt"
    Case 1:
        rptTitle = "Destination Report"
        rptName = gRPTDIR & "future_dest.rpt"
    End Select
    
    'output report
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    
    
    Select Case Index
'    Case 0: 'pax_profile
'
'    Case 1: 'future destination
'
    Case 2: 'direct pax labels
        LoadVBForm frmRptCust
        frmRptCust.frarpt.Tag = "PL"
        frmRptCust.Show vbModal
    End Select

    
End Sub

Private Sub txt_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call flemnu_Click(0)
    End If
    
End Sub

