VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAir 
   Caption         =   "Air Tickets"
   ClientHeight    =   8385
   ClientLeft      =   1230
   ClientTop       =   1140
   ClientWidth     =   11280
   Icon            =   "frmAir.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8385
   ScaleWidth      =   11280
   Begin VB.CommandButton btnAdm 
      Caption         =   "Im&port ..."
      Height          =   375
      Index           =   0
      Left            =   9600
      TabIndex        =   15
      Top             =   600
      Width           =   1215
   End
   Begin VB.Frame fra 
      Caption         =   "Search By"
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9255
      Begin VB.CommandButton cmdFind 
         Caption         =   "F&ind"
         Height          =   420
         Left            =   7920
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtFind 
         Height          =   285
         Left            =   240
         TabIndex        =   6
         Top             =   600
         Width           =   2295
      End
      Begin VB.OptionButton opt 
         Caption         =   "Depart Date"
         Height          =   255
         Index           =   4
         Left            =   5160
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Pax Name"
         Height          =   255
         Index           =   3
         Left            =   3840
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Res #"
         Height          =   255
         Index           =   2
         Left            =   2760
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton opt 
         Caption         =   "Ticket Date"
         Height          =   255
         Index           =   1
         Left            =   1320
         TabIndex        =   2
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Ticket #"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   0
         Left            =   3360
         TabIndex        =   17
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75235331
         CurrentDate     =   36942
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   285
         Index           =   1
         Left            =   5760
         TabIndex        =   9
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "d MMM yyyy"
         Format          =   75235331
         CurrentDate     =   36942
      End
      Begin VB.Label lbl 
         Caption         =   "To:"
         Height          =   255
         Index           =   1
         Left            =   5400
         TabIndex        =   8
         Top             =   615
         Width           =   255
      End
      Begin VB.Label lbl 
         Caption         =   "From:"
         Height          =   255
         Index           =   0
         Left            =   2760
         TabIndex        =   7
         Top             =   615
         Width           =   495
      End
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   9720
      TabIndex        =   16
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdOpt 
      Caption         =   "&Modify"
      Height          =   375
      Index           =   2
      Left            =   4725
      TabIndex        =   14
      Top             =   7800
      Width           =   975
   End
   Begin VB.CommandButton cmdOpt 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   3405
      TabIndex        =   13
      Top             =   7800
      Width           =   975
   End
   Begin VB.CommandButton cmdOpt 
      Caption         =   "&Add"
      Height          =   375
      Index           =   0
      Left            =   2085
      TabIndex        =   12
      Top             =   7800
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdAir 
      Height          =   6255
      Left            =   120
      TabIndex        =   11
      Top             =   1440
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   11033
      _Version        =   393216
      Cols            =   7
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Import"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   2
      Begin VB.Menu srtmnu 
         Caption         =   "By &Ticket #"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Ticke&t Date"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Res #"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Pax Name"
         Index           =   3
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Depart Date"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Report"
      Index           =   3
      Begin VB.Menu rptmnu 
         Caption         =   "&Air Ticket Reports"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmAir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim grd_id() As Long
Dim modFlag As Boolean
Dim Loading As Integer
Dim repdate1 As Date
Dim repdate2 As Date
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub cmdFind_Click()
    Call loadTickets
End Sub

Private Sub cmdOpt_Click(Index As Integer)
    
    Call optmnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0: 'Import
        frmAirImprt.Show vbModal
        
    Case 1: 'Dash
    
    Case 2: 'cancel
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Load()
Dim sql$
 
    Call InitForm(Me)
    Call PlaceForm(Me)
    
    'initialize grid
    grdAir.Cols = 16
    grdAir.row = 0
    
    txtFind.enabled = True
    dtPick(0).enabled = False
    lbl(0).enabled = False
    dtPick(1).enabled = False
    lbl(1).enabled = False
    
    dtPick(0).Format = dtpCustom
    dtPick(0).CustomFormat = gDateFmt
    dtPick(0).Value = Format(Now, gDateFmt)
    dtPick(1).Format = dtpCustom
    dtPick(1).CustomFormat = gDateFmt
    dtPick(1).Value = Format(Now, gDateFmt)
    
    grdAir.ColWidth(0) = 200
    grdAir.ColWidth(1) = 1100
    grdAir.ColWidth(2) = 1300
    grdAir.ColWidth(3) = 1100
    grdAir.ColWidth(4) = 500
    grdAir.ColWidth(5) = 800
    grdAir.ColWidth(6) = 1200
    grdAir.ColWidth(7) = 2000
    grdAir.ColWidth(8) = 0
    grdAir.ColWidth(9) = 0
    grdAir.ColWidth(10) = 800
    grdAir.ColWidth(11) = 800
    grdAir.ColWidth(12) = 800
    grdAir.ColWidth(13) = 800
    grdAir.ColWidth(14) = 800
    grdAir.ColWidth(15) = 1000
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdAir_DblClick()

    Call optmnu_Click(2)
    
End Sub

Private Sub opt_Click(Index As Integer)
    
    Select Case Index
    Case 1, 4: 'by Date
        txtFind.enabled = False
        dtPick(0).enabled = True
        dtPick(0).Format = dtpCustom
        dtPick(0).CustomFormat = gDateFmt
        dtPick(0).Value = Format(Now, gDateFmt)
        lbl(0).enabled = True
        dtPick(1).enabled = True
        dtPick(1).Format = dtpCustom
        dtPick(1).CustomFormat = gDateFmt
        dtPick(1).Value = Format(Now, gDateFmt)
        lbl(1).enabled = True
        
    Case Else: 'by Res #
        txtFind.enabled = True
        dtPick(0).enabled = False
        lbl(0).enabled = False
        dtPick(1).enabled = False
        lbl(1).enabled = False
        
    End Select

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim cAmount As Currency
Dim i As Integer

    Select Case Index
    Case 0:     'Add
        gMODIFY = False
        LoadVBForm frmAirDetail
        
        '/////////////////////
        If Len(grdAir.TextMatrix(1, 1)) > 0 Then
            'Here we default all values to last ticket in the grid
            frmAirDetail.txt(0).Text = grdAir.TextMatrix(grdAir.Rows - 1, 1) 'ticket number
            frmAirDetail.cmbTickCode.Tag = grdAir.TextMatrix(grdAir.Rows - 1, 8) 'ticket_type
            frmAirDetail.dtPick(0).Value = grdAir.TextMatrix(grdAir.Rows - 1, 3) 'issue_date
            frmAirDetail.cmbAirLine.Tag = grdAir.TextMatrix(grdAir.Rows - 1, 4) 'airline
            frmAirDetail.txt(2).Text = grdAir.TextMatrix(grdAir.Rows - 1, 5) 'trip_id
            frmAirDetail.dtPick(1).Value = grdAir.TextMatrix(grdAir.Rows - 1, 6) 'depart date
            frmAirDetail.txtPrice(0).Text = grdAir.TextMatrix(grdAir.Rows - 1, 10) 'fare
            frmAirDetail.txtPrice(5).Text = grdAir.TextMatrix(grdAir.Rows - 1, 11) 'tax
            frmAirDetail.txtPrice(6).Text = grdAir.TextMatrix(grdAir.Rows - 1, 12) 'gst/vat
            frmAirDetail.txtPrice(3).Text = grdAir.TextMatrix(grdAir.Rows - 1, 13)  'comm
            If grdAir.TextMatrix(grdAir.Rows - 1, 14) = "CONJ" Then
                frmAirDetail.opt(1).Value = True
            End If
            If Len(grdAir.TextMatrix(grdAir.Rows - 1, 15)) > 0 Then
                frmAirDetail.opt(2).Value = True
            End If
        Else
            frmAirDetail.txt(0).Text = "" 'ticket number
            frmAirDetail.cmbTickCode.Tag = 1 'ticket_type
            frmAirDetail.dtPick(0).Value = Format(Now, gDateFmt) 'issue_date
            frmAirDetail.txt(2).Text = "" 'trip_id
            frmAirDetail.dtPick(1).Value = Format(Now, gDateFmt) 'depart date
            frmAirDetail.txtPrice(0).Text = Format(0, "0.00") 'fare
            frmAirDetail.txtPrice(5).Text = Format(0, "0.00") 'tax
            frmAirDetail.txtPrice(3).Text = Format(0, "0.00")  'comm
            frmAirDetail.opt(0).Value = True
            
        End If
        
        '/////////////////////
        frmAirDetail.Caption = "Air Tickets Detailed Info"
        frmAirDetail.Tag = "A"
        'frmAirDetail.txt(0).Text = frmAir.txtFind.Tag
'        If frmAir.DTPick(0).Tag <> "" Then
'            frmAirDetail.cmbAirLine.ListIndex = frmAir.DTPick(0).Tag
'        End If
        frmAirDetail.Show vbModal
    
        If gCHANGE Then
            'txtFind.Text = txtFind.Tag
            txtFind.Text = frmAirDetail.txt(0).Text
            opt(0).Value = True
            Call loadTickets
            Unload frmAirDetail
            Set frmAirDetail = Nothing
        End If
 
    Case 1: 'delete
        If Len(grdAir.TextArray(grdAir.row * grdAir.Cols + 1)) <= 0 Then Exit Sub
                
        gDB.BeginTrans
        For i = grdAir.row To grdAir.rowsel
            If MsgBox("Are you sure you want to Delete this Air Ticket, No [" & grdAir.TextArray(i * grdAir.Cols + 1) & "]", vbYesNo, GetAppTitle) = vbYes Then
                cAmount = CCur(grdAir.TextMatrix(grdAir.row, 10)) + CCur(grdAir.TextMatrix(grdAir.row, 11)) - CCur(grdAir.TextMatrix(grdAir.row, 13))
                
                txtSQL$ = "DELETE FROM arc WHERE ticket_no= '" & grdAir.TextArray(i * grdAir.Cols + 1) & "'"
                'txtSQL$ = txtSQL & "AND ticket_code=" & grdAir.TextArray(i * grdAir.Cols + 8) & " AND "
                'txtSQL$ = txtSQL & "pax_id=" & grdAir.TextArray(i * grdAir.Cols + 9) & ""
                If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                    
                'update trip_header
                txtSQL$ = "UPDATE trip_header SET totpayair = totPayAir "
                txtSQL$ = txtSQL$ & " - CONVERT(money," & cAmount & " ) "
                txtSQL$ = txtSQL$ & " WHERE trip_id = " & grdAir.TextMatrix(grdAir.row, 5) & ""
                If ATTEMPT(1, TRANSACTION, txtSQL, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        Next i
        gDB.CommitTrans
        
        Call loadTickets
        
    Case 2:   'modify
        If Len(grdAir.TextArray(grdAir.row * grdAir.Cols + 1)) <= 0 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAirDetail
        frmAirDetail.Caption = "Air Tickets Detailed Info"
        frmAirDetail.Tag = grdAir.TextArray(grdAir.row * grdAir.Cols + 1)
        frmAirDetail.cmbTickCode.Tag = grdAir.TextMatrix(grdAir.row, 8)
        frmAirDetail.cmbPasg.Tag = grdAir.TextArray(grdAir.row * grdAir.Cols + 9)
        frmAirDetail.Show vbModal
        If gCHANGE Then
            grdAir.TextArray(grdAir.row * grdAir.Cols + 1) = frmAirDetail.txt(0).Text
            grdAir.TextArray(grdAir.row * grdAir.Cols + 2) = frmAirDetail.cmbTickCode.Text
            grdAir.TextArray(grdAir.row * grdAir.Cols + 3) = Format(frmAirDetail.dtPick(0).Value, gDateFmt)
            grdAir.TextArray(grdAir.row * grdAir.Cols + 5) = frmAirDetail.txt(2).Text
            grdAir.TextArray(grdAir.row * grdAir.Cols + 7) = frmAirDetail.cmbPasg.Text
            grdAir.TextArray(grdAir.row * grdAir.Cols + 6) = Format(frmAirDetail.dtPick(1).Value, gDateFmt)
            grdAir.TextArray(grdAir.row * grdAir.Cols + 4) = frmAirDetail.cmbAirLine.Text
            Unload frmAirDetail
            Set frmAirDetail = Nothing
        End If
        
    Case 3: 'cancel
        Unload Me
    
    End Select
    
End Sub


Private Sub rptmnu_Click(Index As Integer)
    LoadVBForm frmAirRpt
'    frmAirRpt.Tag = Index
'    If Index = 0 Then
'        frmAirRpt.Caption = "Ticket Report by Issue Date"
'    ElseIf Index = 1 Then
'        frmAirRpt.Caption = "Ticket Report by Start Date"
'    ElseIf Index = 2 Then
'        frmAirRpt.Caption = "Ticket Report by Airline"
'    ElseIf Index = 4 Then
'        frmAirRpt.Caption = "IATA Sales Report"
'    End If
    frmAirRpt.Show vbModal
    
End Sub

Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer
    
    For i = 0 To 4
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i
    srtmnu(Index).checked = True
    Call loadTickets
    
End Sub

Private Sub loadTickets()
Dim txtSQL$

        txtSQL$ = "SELECT 0, ticket_no, ticket_code_text, issue_date, airline_code, trip_id, start_date, pax_name, ticket_code,pax_id,ticket_fare, tax, gst_vat, comm_amount,conj_exch, exch_ticket "
        txtSQL$ = txtSQL & "FROM arc_view WHERE"
        
        If opt(0).Value = True Then
            txtSQL$ = txtSQL & " ticket_no LIKE '" & Trim$(FixQuote(txtFind.Text)) & "%' "
        ElseIf opt(1).Value = True Then
            If dtPick(0).Value <= dtPick(1).Value Then
                txtSQL$ = txtSQL & " issue_date >= '" & dtPick(0).Value & "' AND issue_date < '" & DateAdd("d", 1, dtPick(1).Value) & "'"
            Else
                MsgBox "Please check Dates", vbOKOnly, GetAppTitle
                dtPick(0).SetFocus
            Exit Sub
        End If
        ElseIf opt(2).Value = True Then
            txtSQL$ = txtSQL & " trip_id = " & Trim$(txtFind.Text) & ""
        ElseIf opt(3).Value = True Then
            txtSQL$ = txtSQL & " pax_name LIKE '" & Trim$(FixQuote(txtFind.Text)) & "%'"
        ElseIf opt(4).Value = True Then
            txtSQL$ = txtSQL & " start_date >= '" & dtPick(0).Value & "' AND start_date < '" & DateAdd("d", 1, dtPick(1).Value) & "'"
        End If
        
        If srtmnu(0).checked = True Then
            txtSQL$ = txtSQL & " ORDER BY ticket_no"
        ElseIf srtmnu(1).checked = True Then
            txtSQL$ = txtSQL & " ORDER BY issue_date, ticket_no"
        ElseIf srtmnu(2).checked = True Then
            txtSQL$ = txtSQL & " ORDER BY trip_id, ticket_no"
        ElseIf srtmnu(3).checked = True Then
            txtSQL$ = txtSQL & " ORDER BY pax_name"
        Else
            txtSQL$ = txtSQL & " ORDER BY start_date, ticket_no"
        End If
        
        Call LoadGrid(grdAir, txtSQL$, "Ticket #" & vbTab & "Ticket Type" & vbTab & "Ticket Date" & vbTab & "Airline" & vbTab & "Res #" & vbTab & "Depart Date" & vbTab & "Pax Name" & vbTab & "" & vbTab & "" & vbTab & "Fare" & vbTab & "Tax" & vbTab & "GST/VAT" & vbTab & "Comm" & vbTab & "Conj" & vbTab & "Exch Ticket")
  
    
End Sub


Private Sub txtFind_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call loadTickets
    End If
    
End Sub
