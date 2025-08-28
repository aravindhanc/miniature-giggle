VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmMsgIn1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receive Confirmation Message"
   ClientHeight    =   9270
   ClientLeft      =   1770
   ClientTop       =   975
   ClientWidth     =   11400
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmMsgIn1.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9270
   ScaleWidth      =   11400
   ShowInTaskbar   =   0   'False
   Tag             =   "Company"
   Begin VB.CommandButton btnsel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   365
      Index           =   1
      Left            =   10200
      MaskColor       =   &H00000000&
      TabIndex        =   21
      Tag             =   "101"
      Top             =   8880
      Width           =   1092
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Save"
      Height          =   365
      Index           =   0
      Left            =   8880
      MaskColor       =   &H00000000&
      TabIndex        =   20
      Tag             =   "104"
      Top             =   8880
      Width           =   1092
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   17
      Top             =   5160
      Width           =   8295
      Begin VB.Label lbl 
         Caption         =   "RF=Request/Follow up , SF=Sent/ Follow up, C=Complete, D=Denied"
         ForeColor       =   &H00000080&
         Height          =   255
         Index           =   7
         Left            =   600
         TabIndex        =   23
         Top             =   600
         Width           =   6495
      End
      Begin VB.Label lbl 
         Caption         =   "Cmm: "
         ForeColor       =   &H00000080&
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   19
         Top             =   600
         Width           =   495
      End
      Begin VB.Label lbl 
         Caption         =   "Cnf:    R=On Request, O=Confirmed Over Allotment,  A=Confirmed From Allotment, X=Cancelled, W=Waitlist"
         ForeColor       =   &H00000080&
         Height          =   375
         Index           =   5
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   7935
      End
   End
   Begin VB.OptionButton optView 
      Caption         =   "A&ll Services"
      Height          =   255
      Index           =   1
      Left            =   7320
      TabIndex        =   4
      Top             =   120
      Width           =   1335
   End
   Begin VB.OptionButton optView 
      Caption         =   "View Services Awaiting Followup"
      Height          =   255
      Index           =   0
      Left            =   4560
      TabIndex        =   3
      Top             =   120
      Value           =   -1  'True
      Width           =   2775
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "&View Services:"
      Height          =   255
      Index           =   1
      Left            =   2760
      TabIndex        =   2
      Top             =   120
      Width           =   1575
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   11
      Top             =   6600
      Width           =   8295
   End
   Begin VB.TextBox txtItem 
      Height          =   1365
      Index           =   1
      Left            =   1200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   13
      Top             =   6960
      Width           =   9855
   End
   Begin VB.CheckBox chkAct 
      Caption         =   "Acti&ve Message"
      Height          =   375
      Left            =   6960
      TabIndex        =   9
      Top             =   6165
      Width           =   1455
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "Fro&m:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   7
      Top             =   6240
      Width           =   975
   End
   Begin VB.TextBox txtRef 
      Height          =   255
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   8
      Top             =   6240
      Width           =   5655
   End
   Begin VB.TextBox txtRN 
      Height          =   255
      Left            =   1800
      MaxLength       =   50
      TabIndex        =   1
      Text            =   "0"
      Top             =   120
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdItems 
      Height          =   4335
      Left            =   240
      TabIndex        =   6
      Top             =   720
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   7646
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.TextBox txtVch 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   285
      Index           =   6
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   16
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox txtVch 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   22
      Top             =   720
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Attachment:"
      Height          =   255
      Index           =   0
      Left            =   -120
      TabIndex        =   15
      Top             =   8400
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Su&bject:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   10
      Top             =   6600
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Message:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   12
      Top             =   6960
      Width           =   975
   End
   Begin VB.Label lblAttach 
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   1200
      TabIndex        =   14
      Top             =   8520
      Width           =   7575
   End
   Begin VB.Label lbl 
      Caption         =   "Enter &Reservation #:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Click on Column (Cnf) to Confirm an Item, Click on Column (Cmm) to Change the Communication Status:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   8415
   End
End
Attribute VB_Name = "frmMsgIn1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

'Definitions:
Dim Loading As Integer

Dim item_id() As itemType

Private Sub btnopt_Click(Index As Integer)

    Select Case Index
    Case 0:     'Find ref
        LoadVBForm frmFindRefSel
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            txtRef.Text = frmFindRefSel.grdRef.TextMatrix(frmFindRefSel.grdRef.row, 1)
            txtRef.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
        
    Case 1:     'View Sevices
        Call LoadResItems
        
    Case 2:     'Attachment
    
    End Select
    
End Sub
Sub LoadResItems()
Dim txtSQL$
Dim allot_status As String
Dim i As Integer
Dim allot_flag As Integer
Dim allot_cur As Integer
Dim allot_qty As Integer
                        
                        
    Loading = True
    'clear grid
    Call CLEARGrid(grdItems, "Cnf" & vbTab & "Cmm" & vbTab & "Date" & vbTab & "Days / Nts" & vbTab & "Service" & vbTab & "Voucher" & vbTab & "Allt" & vbTab & "Avail")
    
    ReDim item_id(0)
    
    If Val(txtRN.Text) <= 0 Then Exit Sub
    
    If optView(0).Value = True Then
        'KC 11/12/2002 - include freesale on request
        'KC 5/8/5 - include waitlist
        txtSQL$ = "SELECT supplier_id, supplier_type, detail_date, no_days, ltrim(rtrim(comments) + ' ' + rtrim(comments3)) AS comments, pool_quantity AS quantity, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, room_id AS list_id, pool_code, cstat, comments2, creator_id FROM fit_trip_detail_supplier WHERE trip_id = " & Val(txtRN.Text) & " AND cstat LIKE 'S%' AND (pool_quantity IN (0,2,3, 4) or (pool_quantity = 1 and cstat <> 'C')) ORDER BY detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity"
    Else
        txtSQL$ = "SELECT supplier_id, supplier_type, detail_date, no_days, ltrim(rtrim(comments) + ' ' + rtrim(comments3)) AS comments, pool_quantity AS quantity, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, room_id AS list_id, pool_code, cstat, comments2, creator_id FROM fit_trip_detail_supplier WHERE trip_id = " & Val(txtRN.Text) & " AND (pool_quantity IN (0,2,3, 4) or (pool_quantity = 1 and cstat <> 'C')) ORDER BY detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        grdItems.Rows = RECSET(0).RecordCount + 1
    
        ReDim item_id(1 To RECSET(0).RecordCount)
        'load grid, the first value is an ID and entered into the grid array
        grdItems.row = 0
        i = 0
        Do Until RECSET(0).EOF
            i = i + 1
            item_id(i).detail_date = RECSET(0)("detail_date")
            item_id(i).package_id = RECSET(0)("package_id")
            item_id(i).contract_id = RECSET(0)("contract_id")
            item_id(i).supplier_type = RECSET(0)("supplier_type")
            item_id(i).supplier_id = RECSET(0)("supplier_id")
            item_id(i).guest_config_id = RECSET(0)("guest_config_id")
            item_id(i).room_type_id = RECSET(0)("room_type_id")
            item_id(i).code1 = RECSET(0)("code1")
            item_id(i).room_id = RECSET(0)("list_id")
            item_id(i).no_days = RECSET(0)("no_days")
            item_id(i).pool_quantity = Val(Format(RECSET(0)("pool_quantity")))
            item_id(i).allot_id = Format(RECSET(0)("pool_code"))
            item_id(i).creator_id = RECSET(0)("creator_id")
            If Len(Trim$(Format(RECSET(0)("cstat")))) <= 0 Then
                item_id(i).cstat = "RF"
            Else
                item_id(i).cstat = RECSET(0)("cstat")
            End If
            
            'show row count in fixed column
            Select Case RECSET(0)("pool_quantity")
            Case 0:
                grdItems.TextMatrix(i, 1) = "R"
            Case 1:
                grdItems.TextMatrix(i, 1) = "A"
            Case 2:
                grdItems.TextMatrix(i, 1) = "O"
            Case 3:
                grdItems.TextMatrix(i, 1) = "X"
            Case 4:
                grdItems.TextMatrix(i, 1) = "W"
            End Select
            
            item_id(i).cnf_status = grdItems.TextMatrix(i, 1)
            
            grdItems.RowData(i) = 0 'indicate item has not been modified
            grdItems.TextMatrix(i, 2) = item_id(i).cstat
            grdItems.TextMatrix(i, 3) = Format(RECSET(0)("detail_date"), gDateFmt)
            grdItems.TextMatrix(i, 4) = RECSET(0)("no_days")
            If Not vb6IsNull(RECSET(0)("comments")) Then
                grdItems.TextMatrix(i, 5) = Trim$(RECSET(0)("comments"))
            End If
            If item_id(i).allot_id <> "ONREQUEST" And item_id(i).allot_id <> "MANUAL" And item_id(i).allot_id <> "FREESALE" Then
                txtSQL$ = "select inv_type, rep_release from inventory_view where allotment_id = '" & item_id(i).allot_id & "' and allotment_date = convert(datetime, convert(varchar(12), '" & Format(item_id(i).detail_date, gDateFmt) & "')) and allotment_date >= begin_date and allotment_date <= end_date"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(1)("inv_type") = "AR" Or (RECSET(1)("inv_type") = "AF" And RECSET(1)("rep_release") = 1) Then
                        item_id(i).inv_type = Trim$(RECSET(1)("inv_type"))
                        item_id(i).rep_release = Trim$(RECSET(1)("rep_release"))
                    End If
                    If Len(item_id(i).inv_type) = 0 Then
                        item_id(i).inv_type = ""
                        item_id(i).rep_release = 0
                    End If
                End If
                grdItems.TextMatrix(i, 6) = item_id(i).inv_type
                grdItems.TextMatrix(i, 7) = item_id(i).rep_release
            End If
'            If Not vb6IsNull(RECSET(0)("comments2")) Then
'                grdItems.TextMatrix(i, 6) = Trim$(RECSET(0)("comments2"))
'            End If
'
'            grdItems.TextMatrix(i, 7) = Format(RECSET(0)("pool_code"))
            
            'KC Mod 2428, 4 Jan 2007
            'Remove column 8
'            If Len(Trim$(RECSET(0)("pool_code"))) > 0 Then
'                allot_status = ""
'                allot_qty = 99
'                Select Case RECSET(0)("pool_code")
'                Case "FREESALE", "ONREQUEST", "MANUAL":
'                    grdItems.TextMatrix(i, 8) = ""
'                Case Else:
'                    txtSQL = "SELECT DISTINCT current_allotment, current_allotment - allotment_sold AS allot_available, allotment_status, inv_type FROM inventory_view WHERE allotment_id = '" & RECSET(0)("pool_code") & "' AND allotment_date >= '" & FormatDateTime(RECSET(0)("detail_date"), 2) & "' AND allotment_date < '" & DateAdd("d", RECSET(0)("no_days"), FormatDateTime(RECSET(0)("detail_date"), 2)) & "' ORDER BY allotment_status"
'                    If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
'                        Do Until RECSET(1).EOF
'                            Select Case RECSET(1)("allotment_status")
'                            Case "C":
'                                allot_status = "C"
'                                allot_cur = RECSET(1)("current_allotment")
'                                allot_qty = RECSET(1)("allot_available")
'                                Exit Do
'                            Case "R":
'                                If allot_status <> "O" Then
'                                    allot_status = "R"
'                                    allot_cur = RECSET(1)("current_allotment")
'                                    allot_qty = RECSET(1)("allot_available")
'                                End If
'                            Case "W":
'                                If allot_status <> "O" Then
'                                    allot_status = "W"
'                                    If RECSET(1)("allot_available") <= allot_qty Then
'                                        allot_cur = RECSET(1)("current_allotment")
'                                        allot_qty = RECSET(1)("allot_available")
'                                    End If
'                                End If
'
'                            Case Else
'                                allot_status = "O"
'                                If RECSET(1)("allot_available") <= allot_qty Then
'                                    allot_cur = RECSET(1)("current_allotment")
'                                    allot_qty = RECSET(1)("allot_available")
'                                End If
'
'                            End Select
'                            RECSET(1).MoveNext
'                        Loop
'                        RECSET(1).Close
'                    End If
'                    Select Case allot_status
'                    Case "C":
'                        grdItems.TextMatrix(i, 8) = "Closed"
'                        allot_status = "C"
'
'                    Case "O":
'                        grdItems.TextMatrix(i, 8) = "Open for Sale"
'                        allot_status = "O"
'                    Case "R":
'                        If allot_flag = 1 Then
'                            grdItems.TextMatrix(i, 8) = "No Allotment"
'                        Else
'                            grdItems.TextMatrix(i, 8) = "Open for Request"
'                        End If
'                        allot_status = "R"
'                    Case "W":
'                        grdItems.TextMatrix(i, 8) = "Wait List"
'                        allot_status = "W"
'                    End Select
'                    If Len(Trim$(allot_status)) > 0 Then
'                        Select Case allot_status
'                        Case "C":
'                            grdItems.TextMatrix(i, 8) = grdItems.TextMatrix(i, 7) & " " & allot_cur & " Avail: " & allot_qty
'                        Case "F":
'                            grdItems.TextMatrix(i, 8) = ""
'                        Case "O":
'                            grdItems.TextMatrix(i, 8) = grdItems.TextMatrix(i, 7) & " " & "Allot: " & allot_cur & " Avail: " & allot_qty
'                        Case "R":
'                            If allot_flag = 0 Then
'                                grdItems.TextMatrix(i, 8) = grdItems.TextMatrix(i, 7) & " " & "Allot: " & allot_cur & " Avail: " & allot_qty
'                            End If
'                        Case "W":
'                            grdItems.TextMatrix(i, 8) = grdItems.TextMatrix(i, 7) & " " & "Allot: " & allot_cur & " Avail: " & allot_qty
'                        End Select
'                    End If
'                End Select
'            End If
            RECSET(0).MoveNext
        Loop
    End If
    
errLG:
    'display first row
    grdItems.TopRow = 1

    'make first data cell the active cell
    grdItems.row = 1
    grdItems.col = 1

    Loading = False

    Exit Sub
    
End Sub

Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$, id$
Dim i As Integer
Dim pool As Integer
Dim allot_qty As Integer
Dim msgtype As String
Dim attachName As String
Dim mpAttach As String
Dim seq_no As Long
Dim history_action As String
Dim tmpAttach As String
Dim confirmed As Boolean
Dim denied As Boolean
Dim changed As Boolean
Dim message As String
Dim subject As String
Dim recipient As String
Dim sender As String
Dim cc As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset
Dim online_cust As Boolean
Dim res_brand As Integer
Dim department As String
Dim response As Integer
Dim last_confirmed As Integer
Dim last_denied As Integer
Dim send_conf As Boolean

    Select Case Index
    Case 0:     'Save
        last_confirmed = 1
        last_denied = 1
        send_conf = False
        If Val(txtRef.Tag) <= 0 Then
            MsgBox "Please Select a Supplier for Reference.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        'Validate Rules
        For i = 1 To grdItems.Rows - 1
            If (item_id(i).cnf_status <> grdItems.TextMatrix(i, 1)) Or (item_id(i).cstat <> grdItems.TextMatrix(i, 2)) Then
                If (grdItems.TextMatrix(i, 1) = "O" Or grdItems.TextMatrix(i, 1) = "A" Or grdItems.TextMatrix(i, 1) = "X") And (grdItems.TextMatrix(i, 2) <> "C") Then
                    MsgBox Trim(grdItems.TextMatrix(i, 5)) & " for " & Trim(grdItems.TextMatrix(i, 3)) & " must be set to 'C' for Complete.", vbOKOnly, GetAppTitle
                    Exit Sub
                ElseIf grdItems.TextMatrix(i, 1) = "W" And grdItems.TextMatrix(i, 2) = "D" Then
                    MsgBox Trim(grdItems.TextMatrix(i, 5)) & " for " & Trim(grdItems.TextMatrix(i, 3)) & " cannot be set to 'D' for Denied.", vbOKOnly, GetAppTitle
                    Exit Sub
                ElseIf (grdItems.TextMatrix(i, 1) = "W") And (grdItems.TextMatrix(i, 2) = "C") Then
                    MsgBox Trim(grdItems.TextMatrix(i, 5)) & " for " & Trim(grdItems.TextMatrix(i, 3)) & " cannot be set to 'C' for Complete.", vbOKOnly, GetAppTitle
                    Exit Sub
                End If
            End If
        Next i
        
        If Len(lblAttach.Caption) > 0 Then
            tmpAttach = lblAttach.Caption
            Do Until InStr(1, tmpAttach, ".") <= 0
                tmpAttach = Right$(tmpAttach, Len(tmpAttach) - InStr(tmpAttach, "."))
            Loop
            attachName = tmpAttach
            attachName = GetId("MSG_ATTACH") & "." & attachName
            FileCopy lblAttach.Caption, gATTACHDIR & attachName
        Else
            attachName = ""
        End If
       
        If chkAct.Value = 0 Then
            msgtype = ""
        Else
            msgtype = "O"
        End If
        
        'Store incoming message
        gDB.BeginTrans
        txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, date_sent, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source) VALUES "
        txtSQL$ = txtSQL$ & "(" & Val(txtRN.Text) & ", " & CDbl(GetId("MESSAGE")) & ", " & txtRef.Tag & ", GETDATE(), '" & msgtype & "', 'Received', '" & FixQuote(gUSRID) & "', '" & FixQuote(txtItem(0).Text) & "', '" & FixQuote(txtItem(1).Text) & "', getdate(), 1, '" & attachName & "', '" & FixQuote(txtRef.Text) & "', '', 'B')"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        
        confirmed = False
        
        'Update booking items
        For i = 1 To grdItems.Rows - 1
            If grdItems.TextMatrix(i, 2) <> item_id(i).cstat Then
                If Not (grdItems.TextMatrix(i, 1) = "A" And item_id(i).pool_quantity = 1) Then
                    send_conf = True
                End If
                changed = True
                Select Case grdItems.TextMatrix(i, 1)
                Case "A":
                    pool = 1
                    If grdItems.TextMatrix(i, 2) = "C" Then
                        history_action = "C"
                        confirmed = True
                        last_confirmed = i
                    Else
                        history_action = "U"
                    End If
                    If item_id(i).pool_quantity = 0 And item_id(i).supplier_type <> 9 Then   'Service has been confirmed from allot, cehck allotment and increase allot_sold
                        Select Case Trim$(item_id(i).allot_id)
                        Case "", "FREESALE", "ONREQUEST", "MANUAL":
                            'Do Nothing
                        Case Else:
                            allot_qty = 99
                            txtSQL = "SELECT DISTINCT current_allotment, current_allotment - allotment_sold AS allot_available, allotment_status, inv_type FROM inventory_view WHERE allotment_id = '" & item_id(i).allot_id & "' AND allotment_date >= '" & FormatDateTime(item_id(i).detail_date, 2) & "' AND allotment_date < '" & DateAdd("d", item_id(i).no_days, FormatDateTime(item_id(i).detail_date, 2)) & "' ORDER BY allotment_status"
                            If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                                Do Until RECSET(1).EOF
                                    Select Case RECSET(1)("allotment_status")
                                    Case "C":
                                        gDB.RollbackTrans
                                        MsgBox "The Allotment [" & item_id(i).allot_id & "] has been Closed for Sale.  You must Confirm Over Allotment to Continue.", vbOKOnly, GetAppTitle
                                        Exit Sub
                                    Case "W", "O":
                                        If RECSET(1)("allot_available") <= allot_qty Then
                                            allot_qty = RECSET(1)("allot_available")
                                        End If
                                    End Select
                                    RECSET(1).MoveNext
                                Loop
                                RECSET(1).Close
                                If allot_qty > 0 Then
                                    txtSQL = "UPDATE inventory_detail SET allotment_sold = allotment_sold + 1 WHERE allotment_id = '" & item_id(i).allot_id & "' AND allotment_date >= '" & FormatDateTime(item_id(i).detail_date, 2) & "' AND allotment_date < '" & DateAdd("d", item_id(i).no_days, FormatDateTime(item_id(i).detail_date, 2)) & "'"
                                    If ATTEMPT(2, TRANSACTION, txtSQL, False) < 0 Then
                                        gDB.RollbackTrans
                                        Exit Sub
                                    End If
                                Else
                                    gDB.RollbackTrans
                                    MsgBox "The Allotment [" & item_id(i).allot_id & "] has been Sold Out.  You must Confirm Over Allotment to Continue.", vbOKOnly, GetAppTitle
                                    Exit Sub
                                End If
                            End If
                        End Select
                    End If
                Case "O":
                    pool = 2
                    If grdItems.TextMatrix(i, 2) = "C" Then
                        history_action = "C"
                        'KC Mod 1808, flag confirmed item
                        confirmed = True
                        last_confirmed = i
                    Else
                        'KC Mod 1808, flag denied item
                        If grdItems.TextMatrix(i, 2) = "D" Then
                            denied = True
                            last_denied = i
                        End If
                        history_action = "U"
                    End If
                Case "R":
                    If grdItems.TextMatrix(i, 2) = "C" Then
                        gDB.RollbackTrans
                        MsgBox "An On Request item cannot have a communication status of Complete. (" & grdItems.TextMatrix(i, 5) & ")", vbOKOnly, GetAppTitle
                        Exit Sub
                    End If
                    pool = 0
                    'If grdItems.TextMatrix(i, 2) = "C" Then
                    '    history_action = "C"
                    '    'KC Mod 1808, flag confirmed item
                    '    confirmed = True
                    'Else
                        'KC Mod 1808, flag denied item
                        If grdItems.TextMatrix(i, 2) = "D" Then
                            denied = True
                            last_denied = i
                        End If
                        history_action = "U"
                    'End If
                Case "X":
                    pool = 3
                    If grdItems.TextMatrix(i, 2) = "C" Then
                        history_action = "CK"
                    Else
                        history_action = "U"
                    End If
                Case "W":
                    pool = 4
                    If grdItems.TextMatrix(i, 2) = "C" Then
                        history_action = "C"
                        'KC Mod 1808, flag confirmed item
                        confirmed = True
                        last_confirmed = i
                    Else
                        'KC Mod 1808, flag denied item
                        If grdItems.TextMatrix(i, 2) = "D" Then
                            denied = True
                            last_denied = i
                        End If
                        history_action = "U"
                    End If
                End Select
                If Len(pool) > 0 Then
                    txtSQL$ = "UPDATE fit_trip_detail_supplier SET pool_quantity = " & pool & ", cstat = '" & grdItems.TextMatrix(i, 2) & "' WHERE trip_id = " & Val(txtRN.Text) & " AND detail_date = '" & item_id(i).detail_date & "' AND supplier_type = " & item_id(i).supplier_type & " AND package_id = " & item_id(i).package_id & " AND contract_id = " & item_id(i).contract_id & " AND supplier_id = " & item_id(i).supplier_id & " AND guest_config_id = " & item_id(i).guest_config_id & " AND room_type_id = " & item_id(i).room_type_id & " AND code1 = " & item_id(i).code1 & " AND room_id = " & item_id(i).room_id
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If

                'Reduce Waitlist allotment, if Item was on Waitlist and now it has been confirmed over allotment
                If item_id(i).cnf_status = "W" And grdItems.TextMatrix(i, 1) = "O" And grdItems.TextMatrix(i, 2) = "C" Then
                    txtSQL$ = "UPDATE inventory_detail " & _
                            " SET on_waitlist = on_waitlist - 1 " & _
                            " WHERE allotment_id = '" & item_id(i).allot_id & _
                            "' AND allotment_date >= Convert(DateTime, '" & grdItems.TextMatrix(i, 3) & "')" & _
                            " AND allotment_date <  DateAdd(d, " & grdItems.TextMatrix(i, 4) & ", Convert(DateTime, '" & grdItems.TextMatrix(i, 3) & "'))"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If

                'get extra res info from which to create
                'the history item
                txtSQL$ = "SELECT detail_date, voucher, cost, price, non_commission, commission, creator_id, creation_date, comments, invoice, comments2, comments3,  currency_code, GST_net, GST, exchange, sub_package_id, office_id, department_id FROM fit_trip_detail_supplier WHERE trip_id = " & Val(txtRN.Text) & " AND detail_date = '" & item_id(i).detail_date & "' AND supplier_type = " & item_id(i).supplier_type & " AND package_id = " & item_id(i).package_id & " AND contract_id = " & item_id(i).contract_id & " AND supplier_id = " & item_id(i).supplier_id & " AND guest_config_id = " & item_id(i).guest_config_id & " AND room_type_id = " & item_id(i).room_type_id & " AND code1 = " & item_id(i).code1 & " AND room_id = " & item_id(i).room_id
                If ATTEMPT(0, QUERY, txtSQL$, False) <= 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
                If (pool <> item_id(i).pool_quantity Or grdItems.TextMatrix(i, 2) <> item_id(i).cstat) Then    'if the item has changed, update history
                    'if something has changed
                    'get max seq # for storing history item
                    txtSQL$ = "SELECT max(seq_no) as seq_no FROM fit_trip_history WHERE trip_id = " & Val(txtRN.Text)
                    If ATTEMPT(1, QUERY, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    If RECSET(1).EOF Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    If Not vb6IsNull(RECSET(1)("seq_no")) Then
                        seq_no = RECSET(1)("seq_no") + 1
                    Else
                        seq_no = 1
                    End If
                    'create history item
                    txtSQL$ = "INSERT INTO fit_trip_history (trip_id, seq_no, history_creator, history_action, detail_date, package_id, contract_id, supplier_id, guest_config_id, room_type_id, "
                    txtSQL$ = txtSQL$ & " code1, room_id, no_days, voucher, pool_code, pool_quantity, cstat, cost, price, non_commission, commission, creator_id, creation_date, comments, invoice, comments2, comments3, currency_code, GST_net, GST, exchange, sub_package_id, supplier_type, office_id, department_id) VALUES"
                    txtSQL$ = txtSQL$ & " (" & Val(txtRN.Text) & ", " & seq_no & ", '" & FixQuote(gUSRID) & "', '" & history_action & "' + '" & item_id(i).inv_type & "','" & RECSET(0)("detail_date") & "', " & item_id(i).package_id & ", " & item_id(i).contract_id & ", " & item_id(i).supplier_id & ", " & item_id(i).guest_config_id & ", " & item_id(i).room_type_id & ", " & item_id(i).code1 & ", " & item_id(i).room_id & ", " & item_id(i).no_days & ", " & RECSET(0)("voucher") & ", '" & item_id(i).allot_id & "', " & pool & ", '" & grdItems.TextMatrix(i, 2) & "', " & RECSET(0)("cost") & ","
                    txtSQL$ = txtSQL$ & RECSET(0)("price") & ", " & RECSET(0)("non_commission") & ", " & RECSET(0)("commission") & ", '" & FixQuote(RECSET(0)("creator_id")) & "', '" & RECSET(0)("creation_date") & "', '" & FixQuote(Trim(RECSET(0)("comments"))) & "', " & RECSET(0)("invoice") & ", '" & FixQuote(Trim(RECSET(0)("comments2"))) & "', '" & FixQuote(Trim(RECSET(0)("comments3"))) & "', '" & RECSET(0)("currency_code") & "', " & RECSET(0)("GST_net") & ", " & RECSET(0)("GST") & ", " & RECSET(0)("exchange") & ", " & RECSET(0)("sub_package_id") & ", " & item_id(i).supplier_type & ",  " & RECSET(0)("office_id") & ", " & RECSET(0)("department_id") & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                    If grdItems.TextMatrix(i, 2) = "C" And pool = 3 Then
                    'If confirming a cancelled item
                        'Delete Trip Rooms
                        txtSQL$ = "DELETE trip_rooms WHERE trip_id = " & Val(txtRN.Text) & " AND room_date = '" & item_id(i).detail_date & "' AND room_id = " & item_id(i).room_id
                        If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                            Call MsgBox("Error confirming cancellation", vbOKOnly, GetAppTitle)
                        End If
                        'delete fit_trip_detail_supplier
                        txtSQL$ = "DELETE fit_trip_detail_supplier WHERE trip_id = " & Val(txtRN.Text) & " AND detail_date = '" & item_id(i).detail_date & "' AND supplier_type = " & item_id(i).supplier_type & " AND package_id = " & item_id(i).package_id & " AND contract_id = " & item_id(i).contract_id & " AND supplier_id = " & item_id(i).supplier_id & " AND guest_config_id = " & item_id(i).guest_config_id & " AND room_type_id = " & item_id(i).room_type_id & " AND code1 = " & item_id(i).code1 & " AND room_id = " & item_id(i).room_id & " AND transaction_number = 0"
                        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        'KC Update trip_header using usp_trip_total
                        Set cmd = New ADODB.Command
                        cmd.ActiveConnection = gDB
                        cmd.CommandText = "EXEC usp_trip_total " & Val(txtRN.Text)
                        cmd.Parameters.Append cmd.CreateParameter("@usr_id", adVarChar, adParamInput, 50, gUSRID)
                        cmd.Execute
                        On Error GoTo label
                        Set cmd = Nothing
                        'If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        '    gDB.RollbackTrans
                        '    Exit Sub
                        'End If
                    End If
                End If
            End If
        Next i
        
        gDB.CommitTrans
        gCHANGE = True
        
        'KC Mod 1723
        If changed Then 'And Not check_charter(Val(txtRN.Text)) Then
            'Update start date (in case items were removed from the start of the reservation)
            txtSQL$ = "UPDATE trip_header set start_date = (select IsNull(min(detail_date), CONVERT(datetime, CONVERT(varchar(11), getdate()))) from fit_trip_detail_supplier WHERE trip_id = " & Val(txtRN.Text) & ") WHERE trip_id = " & Val(txtRN.Text)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            'KC Check if all confirmed items cleared and/or denied item exists.
            If send_conf Then Call send_conf_msg(Val(txtRN.Text), confirmed, item_id(last_confirmed).creator_id, denied, item_id(last_denied).creator_id)
            gCHANGE = True
            
            'flag data saved message
            Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        ElseIf Not changed Then
            Call MsgBox("No items were modified.", vbExclamation, GetAppTitle)
        End If
                    

        'Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
            
    Case 1:     'Cancel
              
    End Select
    
end_sub:
    Unload Me
    Exit Sub
    
label:
    Call MsgBox("error", vbOKOnly)
    gDB.RollbackTrans
    GoTo end_sub
    
End Sub

Private Sub Form_Activate()

    If Loading Then
        If Val(txtRN.Text) > 0 Then
            Call LoadResItems
        End If
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
    
    Loading = True
    'setup menu/buttons
    btnsel(0).enabled = False
    grdItems.Cols = 8
    grdItems.RowHeight(0) = 450
    grdItems.ColWidth(0) = 100
    
    grdItems.ColWidth(1) = 500
    grdItems.TextMatrix(0, 1) = "Cnf"
    grdItems.ColWidth(2) = 500
    grdItems.TextMatrix(0, 2) = "Cmm"
    
    grdItems.ColWidth(3) = 1000
    grdItems.TextMatrix(0, 3) = "Date"
    
    grdItems.ColWidth(4) = 475
    grdItems.TextMatrix(0, 4) = "Days / Nts"
    
    grdItems.ColWidth(5) = 8000
    grdItems.TextMatrix(0, 5) = "Service"
    grdItems.ColAlignment(5) = 1
    grdItems.ColWidth(6) = 0
    grdItems.TextMatrix(0, 6) = "Inv_type"
    grdItems.ColWidth(7) = 0
    grdItems.TextMatrix(0, 7) = "rep_release"

    
'    grdItems.ColWidth(6) = 2500
'    grdItems.TextMatrix(0, 6) = "Voucher"
'    grdItems.ColAlignment(6) = 1
'
'    grdItems.ColWidth(7) = 1000
'    grdItems.TextMatrix(0, 7) = "Allt"
    
    'KC Mod 2428, 4 Jan 2007
    'Remove column 8
'    grdItems.ColWidth(8) = 2000
'    grdItems.TextMatrix(0, 8) = "Avail"
    
    ReDim item_id(0)
    
End Sub
Private Sub grdItems_Click()
Dim txtSQL$
Dim i As Integer
    
    If Loading Then Exit Sub

    If Len(Trim$(grdItems.TextMatrix(grdItems.row, 2))) <= 0 Then Exit Sub
    
    If grdItems.col = 2 Then    'Communication Status
        Select Case grdItems.TextMatrix(grdItems.row, 2)
        Case "R", "RF":
            Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
            Case "A"
            grdItems.TextMatrix(grdItems.row, 2) = "SF"
            Case "O"
                If item_id(grdItems.row).pool_quantity = 4 Then
                    grdItems.TextMatrix(grdItems.row, 1) = "W"
                Else
                    grdItems.TextMatrix(grdItems.row, 1) = "R"
                End If
            Case "R"
            Case "W"
            Case "X"
            Case Else
                Exit Sub
            End Select
            grdItems.TextMatrix(grdItems.row, 2) = "SF"
        Case "SF":
            Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
            Case "A"
            Case "O"
            Case "R"
                grdItems.TextMatrix(grdItems.row, 1) = "O"
            Case "W"
                grdItems.TextMatrix(grdItems.row, 1) = "O"
            Case "X"
            Case Else
                Exit Sub
            End Select
            grdItems.TextMatrix(grdItems.row, 2) = "C"
        Case "C":
            Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
            Case "A"
                grdItems.TextMatrix(grdItems.row, 2) = "D"
            Case "O"
                If item_id(grdItems.row).pool_quantity = 4 Then
                    grdItems.TextMatrix(grdItems.row, 1) = "W"
                Else
                    grdItems.TextMatrix(grdItems.row, 1) = "R"
                End If
                grdItems.TextMatrix(grdItems.row, 2) = "D"
            Case "R"
                grdItems.TextMatrix(grdItems.row, 2) = "D"
            Case "X"
                'KC F116, 18 Aug 08
                'If item is cancelled, allow user to deny
                'Check history to determine if item was
                'previously confirmed from or over allotment
                txtSQL$ = "SELECT  top 1 pool_quantity, cstat FROM fit_trip_history " & _
                    " WHERE trip_id = " & Val(txtRN.Text) & " AND detail_date = '" & item_id(grdItems.row).detail_date & "' AND supplier_type = " & item_id(grdItems.row).supplier_type & " AND package_id = " & item_id(grdItems.row).package_id & " AND contract_id = " & item_id(grdItems.row).contract_id & " AND supplier_id = " & item_id(grdItems.row).supplier_id & " AND guest_config_id = " & item_id(grdItems.row).guest_config_id & " AND room_type_id = " & item_id(grdItems.row).room_type_id & " AND code1 = " & item_id(grdItems.row).code1 & " AND room_id = " & item_id(grdItems.row).room_id & _
                    " order by seq_no"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(0)("pool_quantity") = 1 Then
                        grdItems.TextMatrix(grdItems.row, 1) = "A"
                    Else
                        grdItems.TextMatrix(grdItems.row, 1) = "R"
                    End If
                    grdItems.TextMatrix(grdItems.row, 2) = RECSET(0)("cstat")
                Else
                    grdItems.TextMatrix(grdItems.row, 2) = "D"
                End If
            Case Else
                Exit Sub
            End Select
        Case "D":
            Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
            Case "A"
            Case "O"
                If item_id(grdItems.row).pool_quantity = 4 Then
                    grdItems.TextMatrix(grdItems.row, 1) = "W"
                Else
                    grdItems.TextMatrix(grdItems.row, 1) = "R"
                End If
            Case "R"
            Case "W"
            Case "X"
            Case Else
                Exit Sub
            End Select
            grdItems.TextMatrix(grdItems.row, 2) = "RF"
        End Select
    End If
        
    If Val(txtRef.Tag) <= 0 Then
        txtSQL$ = "SELECT a.name, a.third_party_id, b.name AS third_name FROM supplier AS a LEFT JOIN supplier AS b ON (a.third_party_id = b.supplier_id) WHERE a.supplier_id = " & item_id(grdItems.row).supplier_id
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("third_party_id") > 0 Then
                txtRef.Tag = RECSET(0)("third_party_id")
                txtRef.Text = Format(RECSET(0)("third_name"))
            Else
                txtRef.Tag = item_id(grdItems.row).supplier_id
                txtRef.Text = Format(RECSET(0)("name"))
            End If
        End If
    End If
    
    btnsel(0).enabled = True
    
    If Loading Then Exit Sub
    

End Sub



Private Sub optView_Click(Index As Integer)

    Call LoadResItems
    
End Sub

'Private Sub txtVch_Change(Index As Integer)
'
'    If Not Loading Then
'        If grdItems.col = 1 Then
'            If UCase(item_id(grdItems.row).cnf_status) <> UCase(txtVch(Index).Text) Then
'                If (grdItems.TextMatrix(grdItems.row, 1) = "W") And UCase(txtVch(Index).Text) <> "O" Then
'                    Call MsgBox("Must use waitlist processor to confirm.", vbOKOnly, GetAppTitle)
'                    Exit Sub
'                Else
'                    If (grdItems.TextMatrix(grdItems.row, 1) <> "O") And (txtVch(Index).Text <> UCase$(grdItems.TextMatrix(grdItems.row, Index))) Then
'                        txtVch(Index).Text = UCase$(txtVch(Index).Text)
'                        Select Case txtVch(Index).Text
'                        Case "O", "o":
'                            txtVch(Index).Text = "O"
'                            If grdItems.TextMatrix(grdItems.row, 1) = "A" Then
'                                Call MsgBox("This item is Confirmed From Allotment.  Enter C in communication status to Complete.", vbOKOnly, "Error")
'                            Else
'                                grdItems.TextMatrix(grdItems.row, 2) = "C"
'                                grdItems.RowData(grdItems.row) = 1 'indicate item has been changed
'                            End If
'                        Case "R", "r":
'                            grdItems.RowData(grdItems.row) = 1 'indicate item has been changed
'                        Case "X", "x":
'                            grdItems.RowData(grdItems.row) = 1 'indicate item has been changed
'                        Case " ":
'                        Case Else:
'                            Call MsgBox("Invalid entry.  Status must be 'O', 'R', or 'X'", vbOKOnly, GetAppTitle)
'                            Exit Sub
'                        End Select
'                    End If
'                End If
'            End If
'        'KC Mod 2428, 14 April 2007
'        'Only allow changes to be made in the second column and modify first column accordingly
'        Else
'            If (txtVch(Index).Text <> UCase$(grdItems.TextMatrix(grdItems.row, Index))) Then
'                txtVch(Index).Text = UCase$(txtVch(Index).Text)
'                Select Case txtVch(Index).Text
'                Case "RF", "R"
'                    Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
'                    Case "A"
'                    Case "O"
'                        grdItems.TextMatrix(grdItems.row, 1) = "R"
'                    Case "R"
'                    Case "W"
'                    Case "X"
'                    End Select
'                Case "SF"
'                    Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
'                    Case "A"
'                    Case "O"
'                        grdItems.TextMatrix(grdItems.row, 1) = "R"
'                    Case "R"
'                    Case "W"
'                    Case "X"
'                    End Select
'                Case "C"
'                    Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
'                    Case "A"
'                    Case "O"
'                    Case "R"
'                        grdItems.TextMatrix(grdItems.row, 1) = "O"
'                    Case "W"
'                        Call MsgBox("Warning", "This item can not be confirmed through Res Messages.  Please use the Waitlist Processor.", vbOKOnly)
'                    Case "X"
'                    End Select
'                Case "D"
'                    Select Case UCase$(grdItems.TextMatrix(grdItems.row, 1))
'                    Case "A"
'                    Case "O"
'                        grdItems.TextMatrix(grdItems.row, 1) = "R"
'                    Case "R"
'                    Case "W"
'                        Call MsgBox("Warning", "This item can not be modified through Res Messages.  Please use the Waitlist Processor.", vbOKOnly)
'                    Case "X"
'                    End Select
'                End Select
'            End If
'        End If
'
'    End If
'
'End Sub
