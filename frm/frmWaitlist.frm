VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmWaitlist 
   Caption         =   "Process Waitlist"
   ClientHeight    =   6465
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   12270
   LinkTopic       =   "Form1"
   ScaleHeight     =   6465
   ScaleWidth      =   12270
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
      Caption         =   "Include"
      Height          =   735
      Left            =   240
      TabIndex        =   18
      Top             =   1920
      Width           =   3855
      Begin VB.CheckBox chkSingInv 
         Caption         =   "Single Inv"
         Height          =   255
         Left            =   2040
         TabIndex        =   20
         Top             =   360
         Width           =   1695
      End
      Begin VB.CheckBox chkStdInv 
         Caption         =   "Standard Inv"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   1
      Left            =   10920
      TabIndex        =   16
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Run"
      Height          =   375
      Index           =   0
      Left            =   8400
      TabIndex        =   15
      Top             =   6000
      Width           =   975
   End
   Begin VB.Frame Frame3 
      Caption         =   "Select:"
      Height          =   1695
      Left            =   6480
      TabIndex        =   7
      Top             =   120
      Width           =   5655
      Begin VB.TextBox txt 
         Height          =   285
         Left            =   2040
         TabIndex        =   17
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox cmbSrch3 
         Height          =   315
         Left            =   2040
         TabIndex        =   10
         Text            =   "Combo4"
         Top             =   1200
         Width           =   3375
      End
      Begin VB.ComboBox cmbSrch2 
         Height          =   315
         Left            =   2040
         TabIndex        =   9
         Text            =   "Combo3"
         Top             =   780
         Width           =   3375
      End
      Begin VB.ComboBox cmbSrch1 
         Height          =   315
         Left            =   2040
         TabIndex        =   8
         Text            =   "Combo2"
         Top             =   360
         Width           =   3375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Label3"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   13
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Label2"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   12
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Label1"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   5655
      Begin VB.ComboBox cmbInv 
         Height          =   315
         Left            =   1800
         TabIndex        =   3
         Text            =   "Combo1"
         Top             =   240
         Width           =   3735
      End
      Begin VB.Label lbl 
         Caption         =   "Inventory Pool"
         Height          =   255
         Index           =   3
         Left            =   600
         TabIndex        =   14
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select:"
      Height          =   975
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   3855
      Begin VB.OptionButton optSrch 
         Caption         =   "by Tour"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton optSrch 
         Caption         =   "by Reservation"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   5
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optSrch 
         Caption         =   "by Office"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   1695
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdWait 
      Height          =   3135
      Left            =   120
      TabIndex        =   0
      Top             =   2760
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   5530
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   1
      End
   End
End
Attribute VB_Name = "FrmWaitlist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim txtSQL$


Private Sub cmbSrch1_Click()

    If optSrch(0).Value = True Then 'by Office & Dept
        cmbSrch2.clear
        txtSQL$ = "SELECT department_id, department FROM department WHERE office_id = " & cmbSrch1.ItemData(cmbSrch1.ListIndex) & " ORDER BY department"
        Call LoadBox_wText(cmbSrch2, txtSQL$, 0, "[None]")
        txtSQL$ = "select office_id, department_id from users where usr_id = '" & FixQuote(gUSRID) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbSrch2, RECSET(0)("department_id"))
        End If
    ElseIf optSrch(1).Value = True Then 'by Reservation
        Exit Sub
    ElseIf optSrch(2).Value = True Then 'by Tour & Group
        cmbSrch2.clear
        txtSQL$ = "SELECT DISTINCT tour_id, description FROM tour WHERE season = " & cmbSrch1.ItemData(cmbSrch1.ListIndex)
        Call LoadBox(cmbSrch2, txtSQL$, 0)
    End If
End Sub

Private Sub cmbSrch2_Click()
    
    If optSrch(0).Value = True Then 'by Office & Dept
        Exit Sub
    ElseIf optSrch(1).Value = True Then 'by Reservation
        Exit Sub
    ElseIf optSrch(2).Value = True Then 'by Tour & Group
        cmbSrch3.clear
        txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbSrch2.ItemData(cmbSrch2.ListIndex) & " AND group_id > 0"
        Call LoadBox(cmbSrch3, txtSQL$, 0)
    End If

End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim cmd As New ADODB.Command
Dim batch_date As String
Dim clp$
Dim note As Long, trip As Long, prev_trip As Long, prev_creator As String
Dim Text As String
Dim i As Integer
Dim osp         As VB6MousePointer
        
    Select Case Index:
    Case 0: 'Run waitlist process
        If cmbInv.ListIndex < 0 Then   'if no inventory pool selected
            Call MsgBox("You must select an Inventory Pool.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
        osp = GetMousePointer
        SetMousePointer vb6Hourglass
        
        Set cmd = New ADODB.Command
        cmd.ActiveConnection = gDB
        cmd.CommandTimeout = 600
        cmd.CommandText = "usp_process_waitlist"
        If cmbInv.Text = vALL Then
            cmd.Parameters.Append cmd.CreateParameter("@inv_pool", adSmallInt, adParamInput, , -1)
        Else
            cmd.Parameters.Append cmd.CreateParameter("@inv_pool", adSmallInt, adParamInput, , cmbInv.ItemData(cmbInv.ListIndex))
        End If
        batch_date = CStr(Now())
        cmd.Parameters.Append cmd.CreateParameter("@date", adVarChar, adParamInput, 50, batch_date)
                
        If optSrch(0).Value = True Then 'by Office & Dept
            cmd.Parameters.Append cmd.CreateParameter("@search_type", adSmallInt, adParamInput, , 2)
            cmd.Parameters.Append cmd.CreateParameter("@office_id", adSmallInt, adParamInput, , cmbSrch1.ItemData(cmbSrch1.ListIndex))
            cmd.Parameters.Append cmd.CreateParameter("@dept_id", adSmallInt, adParamInput, , cmbSrch2.ItemData(cmbSrch2.ListIndex))
        ElseIf optSrch(1).Value = True Then 'by Reservation
            cmd.CommandText = "usp_process_waitlist"
            cmd.Parameters.Append cmd.CreateParameter("@search_type", adSmallInt, adParamInput, , 3)
            If Len(txt.Text) < 1 Then
                cmd.Parameters.Append cmd.CreateParameter("@office_id", adSmallInt, adParamInput, , 0) 'trip_id = 0
            Else
                cmd.Parameters.Append cmd.CreateParameter("@office_id", adInteger, adParamInput, , txt.Text)  'where office_id = trip_id
            End If
            cmd.Parameters.Append cmd.CreateParameter("@dept_id", adSmallInt, adParamInput, , 0) 'where office_id = trip_id
        ElseIf optSrch(2).Value = True Then 'by Tour & Group
            cmd.CommandText = "usp_process_waitlist"
            cmd.Parameters.Append cmd.CreateParameter("@search_type", adSmallInt, adParamInput, , 4)
            cmd.Parameters.Append cmd.CreateParameter("@office_id", adSmallInt, adParamInput, , cmbSrch2.ItemData(cmbSrch2.ListIndex))
            If cmbSrch3.ListIndex < 1 Then  'if no group selected set group to 0
                cmd.Parameters.Append cmd.CreateParameter("@dept_id", adSmallInt, adParamInput, , 0)
            Else
                cmd.Parameters.Append cmd.CreateParameter("@dept_id", adSmallInt, adParamInput, , cmbSrch3.ItemData(cmbSrch3.ListIndex))
            End If
        End If
        If chkStdInv.Value = vbChecked And chkSingInv.Value = vbChecked Then
            cmd.Parameters.Append cmd.CreateParameter("@include", adSmallInt, adParamInput, , 2)
        ElseIf chkStdInv.Value = vbChecked Then
            cmd.Parameters.Append cmd.CreateParameter("@include", adSmallInt, adParamInput, , 0)
        ElseIf chkSingInv.Value = vbChecked Then
            cmd.Parameters.Append cmd.CreateParameter("@include", adSmallInt, adParamInput, , 1)
        End If
        cmd.Parameters.Append cmd.CreateParameter("@usr_id", adVarChar, adParamInput, 50, gUSRID)

        cmd.Execute
        Set cmd = Nothing
        'KC F6, 12 Aug 2008
        'View CabinID selected
        txtSQL$ = "SELECT DISTINCT 0, batch_date, batch_no, twr.trip_id, last_name + ', ' + first_name, twr.pool_code, status, creator_id, isnull(CabinName, '') " & _
            "FROM temp_waitlist_rpt twr " & _
            "LEFT JOIN fit_trip_detail_supplier ftds ON twr.trip_id = ftds.trip_id and twr.det_date = convert(datetime, convert(varchar(12), ftds.detail_date)) and twr.room_id = ftds.room_id " & _
            "LEFT JOIN trip_rooms ON trip_rooms.trip_id = twr.trip_id AND trip_rooms.room_id = twr.room_id  and convert(datetime, convert(varchar(12), trip_rooms.room_date)) = twr.det_date " & _
            "LEFT JOIN pax_list ON trip_rooms.pax_id = pax_list.pax_id AND  pax_list.trip_id = trip_rooms.trip_id " & _
            "LEFT JOIN Cabin ON twr.CabinID = Cabin.CabinID " & _
            "WHERE batch_date ='" & batch_date & "' " & _
            "ORDER BY twr.trip_id"
        clp$ = "Batch Date" & vbTab & "Batch #" & vbTab & "Res #" & vbTab & "Pax" & vbTab & "Allotment ID" & vbTab & "Status" & vbTab & "Creator" & vbTab & "Cabin"
        Call LoadHGrid(grdWait, txtSQL$, clp$)
        If Len(grdWait.TextMatrix(1, 1)) > 0 Then
            For i = 1 To grdWait.Rows - 1
                Select Case grdWait.TextMatrix(i, 6)
                Case 0:
                    grdWait.TextMatrix(i, 6) = "R"
                Case 1:
                    grdWait.TextMatrix(i, 6) = "Confirmed"
                Case 2:
                    grdWait.TextMatrix(i, 6) = "O"
                Case 3:
                    grdWait.TextMatrix(i, 6) = "Cancelled"
                Case 4:
                    grdWait.TextMatrix(i, 6) = "Waitlist"
                Case 5:
                    grdWait.TextMatrix(i, 6) = "Denied"
                Case "S1":
                    grdWait.TextMatrix(i, 6) = "Single Confirmed"
                End Select
                'KC Mod 1723
                If prev_trip > 0 And prev_trip <> grdWait.TextMatrix(i, 3) Then
                    Call send_conf_msg(prev_trip, True, prev_creator, False, "")
                End If
                prev_trip = grdWait.TextMatrix(i, 3)
                prev_creator = grdWait.TextMatrix(i, 7)
            Next
            'KC Mod 1723
            Call send_conf_msg(prev_trip, True, prev_creator, False, "")
            Call MsgBox("Waitlist Process Complete", vbOKOnly + vbInformation, GetAppTitle)
        Else
            Call MsgBox("No items could be cleared", vbOKOnly + vbInformation, GetAppTitle)
        End If
        SetMousePointer osp
       
       
        'automate message to Res
        'order by res no
                
    Case 1: 'Cancel
        Unload Me
        
    End Select

End Sub


Private Sub Form_Load()

    grdWait.Cols = 9
    optSrch(0).Value = True
    optSrch(2).enabled = False
    grdWait.ColWidth(0) = 100
    grdWait.ColWidth(1) = 2000
    grdWait.ColWidth(2) = 0
    grdWait.ColWidth(3) = 800
    grdWait.ColWidth(4) = 2000
    grdWait.ColWidth(5) = 2000
    grdWait.ColWidth(6) = 1500
    grdWait.ColWidth(7) = 0
    grdWait.ColWidth(8) = 500
    chkStdInv.Value = vbChecked

    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' ORDER BY description"
    Call LoadBox_wText(cmbInv, txtSQL$, 0, vALL)
    
    txtSQL$ = "select office_id, department_id from users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Call ChooseItem(cmbSrch1, RECSET(0)("office_id"))
    End If
End Sub

Private Sub optSrch_Click(Index As Integer)

    Select Case Index:
    Case 0: 'by office
        lbl(0).Visible = True
        lbl(1).Visible = True
        lbl(2).Visible = False
        lbl(0).Caption = "Office:"
        lbl(1).Caption = "Department:"
                
        cmbSrch1.Visible = True
        cmbSrch2.Visible = True
        cmbSrch3.Visible = False
        txt.Visible = False
        
        cmbSrch1.clear
        txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
        Call LoadBox_wText(cmbSrch1, txtSQL$, 0, "[None]")
    Case 1: 'by reservation
        lbl(0).Visible = True
        lbl(1).Visible = False
        lbl(2).Visible = False
        lbl(0).Caption = "Res #:"
        
        cmbSrch1.Visible = False
        cmbSrch2.Visible = False
        cmbSrch3.Visible = False
        txt.Visible = True
              
        cmbSrch1.clear
        txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
        Call LoadBox_wText(cmbSrch1, txtSQL$, 0, "[None]")
    Case 2: 'by tour and group
        lbl(0).Visible = True
        lbl(1).Visible = True
        lbl(2).Visible = True
        lbl(0).Caption = "Season:"
        lbl(1).Caption = "Tour:"
        lbl(2).Caption = "Group:"
        
        cmbSrch1.Visible = True
        cmbSrch2.Visible = True
        cmbSrch3.Visible = True
        txt.Visible = False
        
        cmbSrch1.clear
        txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
        Call LoadBox(cmbSrch1, txtSQL$, 0)

    End Select
    
End Sub
Private Sub wltmnu_Click(Index As Integer)
    
    Select Case Index:
    Case 0:      'select processed items by batch
            'call form with dropdown box of batches
    Case 1:      'select processed items by office
            'call form with dropdown box of offices
    Case 2:      'select processed items by tour
            'call form with dropdown box of tours.
    End Select
    
End Sub
Private Sub txt_KeyPress(KeyAscii As Integer)
    KeyAscii = cv.IntChar(KeyAscii)
End Sub
