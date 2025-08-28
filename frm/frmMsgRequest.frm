VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMsgRequest 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7260
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8130
   Icon            =   "frmMsgRequest.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7260
   ScaleWidth      =   8130
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdoption 
      Caption         =   "&Options"
      Height          =   375
      Left            =   1200
      TabIndex        =   18
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   6720
      TabIndex        =   15
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "O&K"
      Height          =   375
      Index           =   0
      Left            =   5280
      TabIndex        =   14
      Top             =   6720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Message Type:"
      Height          =   615
      Left            =   1200
      TabIndex        =   10
      Top             =   120
      Width           =   6255
      Begin VB.OptionButton optMsgType 
         Caption         =   "Cancellation Message"
         Height          =   255
         Index           =   2
         Left            =   4080
         TabIndex        =   3
         Top             =   240
         Width           =   1935
      End
      Begin VB.OptionButton optMsgType 
         Caption         =   "Confirmation Message"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   12
         Top             =   240
         Width           =   1935
      End
      Begin VB.OptionButton optMsgType 
         Caption         =   "Request Message"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdList 
      Caption         =   "View Suppliers"
      Height          =   255
      Left            =   5160
      TabIndex        =   8
      Top             =   960
      Width           =   1455
   End
   Begin VB.ListBox lstSupp 
      Height          =   5235
      ItemData        =   "frmMsgRequest.frx":000C
      Left            =   5160
      List            =   "frmMsgRequest.frx":0013
      Style           =   1  'Checkbox
      TabIndex        =   9
      Top             =   1320
      Width           =   2775
   End
   Begin VB.ListBox lstGroup 
      Height          =   2760
      ItemData        =   "frmMsgRequest.frx":001C
      Left            =   1200
      List            =   "frmMsgRequest.frx":0023
      Style           =   1  'Checkbox
      TabIndex        =   7
      Top             =   3600
      Width           =   3015
   End
   Begin VB.CommandButton cmdTurFind 
      Caption         =   "..."
      Height          =   315
      Left            =   4680
      TabIndex        =   4
      Top             =   2760
      Width           =   255
   End
   Begin MSComCtl2.DTPicker dtpMax 
      Height          =   315
      Left            =   2760
      TabIndex        =   6
      Top             =   3180
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MMM dd yyyy"
      Format          =   61603843
      CurrentDate     =   37293
   End
   Begin MSComCtl2.DTPicker dtpMin 
      Height          =   315
      Left            =   1200
      TabIndex        =   5
      Top             =   3180
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MMM dd yyyy"
      Format          =   61603843
      CurrentDate     =   37293
   End
   Begin VB.ListBox lstService 
      Height          =   1635
      ItemData        =   "frmMsgRequest.frx":002C
      Left            =   1200
      List            =   "frmMsgRequest.frx":0033
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   960
      Width           =   3015
   End
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   2745
      Width           =   3375
   End
   Begin VB.Label Label4 
      Caption         =   "Group:"
      Height          =   255
      Left            =   600
      TabIndex        =   17
      Top             =   3600
      Width           =   495
   End
   Begin VB.Label Label3 
      Caption         =   "Season:"
      Height          =   255
      Left            =   480
      TabIndex        =   16
      Top             =   3120
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Tour:"
      Height          =   255
      Left            =   720
      TabIndex        =   13
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Service Type:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   1095
   End
End
Attribute VB_Name = "frmMsgRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public AddTxtsql As String
Public PaxStat As Byte
Private PaxTotal As Long
Private GuestArry(), paxCount(), QntyArry(), DescArry()

Private Sub cmbTour_Click()
Dim txtSQL$
    lstGroup.clear
    lstGroup.AddItem "All"
    Select Case lstService.Tag
    Case "T": ' IF Tour
        If cmbTour.ListIndex < 0 Then Exit Sub
        txtSQL = "SELECT min(tour_date) as MinDate,max(tour_date) as MaxDate FROM tour WHERE tour_id=" & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id>0"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            dtpMin.Value = Format(RECSET(0)("MinDate"), gDateFmt)
            dtpMax.Value = Format(RECSET(0)("MaxDate"), gDateFmt)
        End If
        If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
           txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 AND tour_date>='" & dtpMin.Value & "' AND tour_date <='" & dtpMax.Value & "'"
           Call LoadBox(lstGroup, txtSQL, 0)
        End If
        cmdList_Click
    Case "B": ' IF Reservation
        dtpMin.Value = Format(Now, gDateFmt)
        dtpMax.Value = Format(Now, gDateFmt)
    End Select
End Sub
Private Sub cmdList_Click()
Dim txtSQL$
Dim ServiceType As String
Dim groupId As String
Dim i%

    ServiceType = ""
    groupId = ""
    lstSupp.clear
    lstSupp.AddItem "All"
    If lstService.Selected(0) = False Then '-------Service List Selected
        For i = 1 To lstService.ListCount - 1
            If lstService.Selected(i) = True Then
                ServiceType = ServiceType & lstService.ItemData(i) & ","
            End If
        Next i
        If Len(ServiceType) > 0 Then ServiceType = mId$(ServiceType, 1, Len(ServiceType) - 1)
    Else
        ServiceType = ""
    End If
    If lstGroup.Selected(0) = False Then '-------Groups List Selected
        For i = 1 To lstGroup.ListCount - 1
            If lstGroup.Selected(i) = True Then
                groupId = groupId & lstGroup.ItemData(i) & ","
            End If
        Next i
       If Len(groupId) > 0 Then groupId = mId$(groupId, 1, Len(groupId) - 1)
    Else
        groupId = ""
    End If
    'Get Supplier Details
    Select Case lstService.Tag
    Case "T": ' From a Tour
        txtSQL = "SELECT DISTINCT supplier.supplier_id,supplier.name FROM package_detail_supplier INNER JOIN tour ON (package_detail_supplier.package_id =tour.package_id) INNER JOIN supplier ON (package_detail_supplier.supplier_id=supplier.supplier_id) WHERE tour.tour_id=" & cmbTour.ItemData(cmbTour.ListIndex) & " AND tour_date>='" & dtpMin.Value & "' AND tour_date <='" & dtpMax.Value & "'"
        If Len(ServiceType) > 0 Then
            txtSQL = txtSQL & " AND Package_detail_supplier.supplier_type in (" & ServiceType & ")"
        End If
        If Len(groupId) > 0 Then
             txtSQL = txtSQL & " AND tour.group_id in (" & groupId & ")"
        End If
    Case "B": ' From a Reservation
        txtSQL = "SELECT DISTINCT supplier.supplier_id,supplier.name FROM fit_trip_detail_supplier INNER JOIN supplier ON fit_trip_detail_supplier.supplier_id=supplier.supplier_id WHERE trip_id=" & Val(Me.Tag) & " AND supplier.supplier_id>0"
        If Len(ServiceType) > 0 Then
            txtSQL = txtSQL & " AND fit_trip_detail_supplier.supplier_type in (" & ServiceType & ")"
        End If
    End Select
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        lstSupp.Visible = False
        Call LoadBox(lstSupp, txtSQL, 0)
        lstSupp.Visible = True
    End If
End Sub
Private Sub cmdOk_Click(Index As Integer)
    If Index = 0 Then
        If lstService.Tag = "T" Then
            Call CreateTourMsg
        End If
    ElseIf Index = 1 Then
        Unload Me
    End If
End Sub
Private Sub cmdoption_Click()
    LoadVBForm frmAddMessagePax
    frmAddMessagePax.Show vbModal
End Sub

Private Sub cmdTurFind_Click()
Dim GrpIDDes$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    With cib
        .BoxCaption = "Tour"
        .BoxPromptText = "Enter Tour ID/Description:"
        .BoxDataType = ibxText
        .InputBoxValue "", GrpIDDes$, m
    End With
    If m <> vbCancel Then Call LoadTourCombo(GrpIDDes$)
End Sub

Private Sub dtpMax_CloseUp()
    Dim txtSQL$
    lstGroup.clear
    lstGroup.AddItem "All"
    If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
       txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 AND tour_date>='" & dtpMin.Value & "' AND tour_date <='" & dtpMax.Value & "'"
       Call LoadBox(lstGroup, txtSQL, 0)
    End If
    cmdList_Click
End Sub

Private Sub dtpMin_CloseUp()
Dim txtSQL$
    lstGroup.clear
    lstGroup.AddItem "All"
    If Len(cmbTour.List(cmbTour.ListIndex)) > 0 Then
       txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex) & " AND package_id > 0 AND tour_date>='" & dtpMin.Value & "' AND tour_date <='" & dtpMax.Value & "'"
       Call LoadBox(lstGroup, txtSQL, 0)
    End If
    cmdList_Click
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    If PaxStat = 0 Then Exit Sub
    txtSQL = "SELECT id, description FROM lookup WHERE type='CONTRACT TYPE' and id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox(lstService, txtSQL, 0)
    If lstService.Tag <> "T" Then ' IF Tour
        lstGroup.enabled = False
        cmbTour.enabled = False
        dtpMax.enabled = False
        dtpMin.enabled = False
        cmdTurFind.enabled = False
        cmdList_Click
    Else 'IF Reservation
        lstGroup.enabled = True
        cmbTour.enabled = True
        dtpMax.enabled = True
        dtpMin.enabled = True
        cmbTour.enabled = True
        Call LoadTourCombo(Me.Tag)
    End If
    lstService.Selected(0) = True
    lstGroup.Selected(0) = True
    lstSupp.Selected(0) = True

End Sub

'****************************************************************
'This Sub Routine Loads the Tour Combo With Tour IDs
'****************************************************************
Private Sub LoadTourCombo(ByVal SerchStr As String)
Dim txtSQL$
    Select Case lstService.Tag
    Case "T": 'If Tour
        If IsNumeric(Trim$(SerchStr)) Then
            txtSQL$ = "SELECT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE tour_id=" & Val(SerchStr) & " AND package_id = 0 order by tour_id"
        Else
            txtSQL$ = "SELECT tour_id, CONVERT(varchar(5), tour_id) + ' - ' + description FROM tour WHERE description LIKE '%" & FixQuote(SerchStr) & "%' AND package_id = 0 order by tour_id"
        End If
    Case "B":
'        If IsNumeric(Trim$(SerchStr)) Then
'            txtsql$ = "SELECT trip_id, CONVERT(varchar(5), trip_id) + ' - ' + group_name FROM trip_header WHERE trip_id=" & Val(SerchStr) & "  order by trip_id"
'        Else
'            txtsql$ = "SELECT trip_id, CONVERT(varchar(5), trip_id) + ' - ' + group_name FROM trip_header WHERE group_name LIKE '%" & FixQuote(SerchStr) & "%' order by trip_id"
'        End If
    End Select
    Call LoadBox(cmbTour, txtSQL, -1)
    cmbTour.ListIndex = cmbTour.NewIndex
End Sub
'

'****************************************************************
'This Sub Routine Creates Messages For a Group Reservation
'****************************************************************
Private Sub CreateResMsgGroup()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim mkt As Integer
Dim p As Integer
Dim saveSup As Long
Dim curSup As Long
Dim saveThird As Long
Dim e_mail As String
Dim fax As String
Dim saveType As String
Dim message As String
Dim grpName As String
Dim txtName$, txtAddress$, txtPax$, txtQty$

    If Me.Tag <= 0 Then Exit Sub
    
    gDB.BeginTrans
    ' Get Market Code
    txtSQL$ = "SELECT group_name, trip_source FROM trip_header WHERE trip_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        grpName = RECSET(0)("group_name")
        mkt = RECSET(0)("trip_source")
    End If
    If mkt = 1 Then
        For p = 1 To lstService.ListCount - 1
            If lstService.Selected(p) = True Then
                For i = 1 To lstSupp.ListCount - 1
                    If lstSupp.Selected(i) = True Then
                        'Get Supplier OR Third Party Id
                        txtSQL$ = "SELECT DISTINCT supplier_type, detail_date, rtrim(fit_trip_detail_supplier.comments) AS comments, pool_quantity AS qty, no_days, fit_trip_detail_supplier.supplier_id, room_id, fit_trip_detail_supplier.third_party_id, share_id FROM fit_trip_detail_supplier, supplier WHERE trip_id = " & Me.Tag & " supplier_type=" & lstService.ItemData(p) & " AND package_id = 1 AND supplier_type > 0 AND fit_trip_detail_supplier.supplier_id =" & lstSupp.ItemData(i) '& " ORDER BY trip_id, fit_trip_detail_supplier.supplier_id, detail_date, no_days, fit_trip_detail_supplier.comments, supplier_type, fit_trip_detail_supplier.third_party_id, room_id"
                        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                            curSup = 0
                            '
                            message = "Please Book"
                            If RECSET(0)("third_party_id") > 0 Then
                                curSup = RECSET(0)("third_party_id")
                            Else
                                curSup = RECSET(0)("supplier_id")
                            End If
                            '---Passenger Names
                            txtSQL$ = "SELECT room_id, pax_id, last_name + ', ' + first_name AS pax_name FROM pax_room_view WHERE trip_id = " & Me.Tag & " AND list_id = " & RECSET(0)("room_id")
                            If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                                j = 0
                                Do Until RECSET(2).EOF
                                    j = j + 1
                                    txtPax$ = txtPax$ & j & ". " & FixQuote(Format(RECSET(2)("pax_name"))) & vbCrLf
                                    RECSET(2).MoveNext
                                Loop
                            End If
                            txtQty$ = RECSET(0)("qty")
                            '--Create message
                            Select Case RECSET(0)("supplier_type")
                            Case 1, 10, 12:
                                If RECSET(0)("share_id") <> 0 Then
                                    message = message & vbCr & vbLf & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Passenger(s) " & RECSET(0)("comments")
                                    If Len(txtPax$) > 1 Then
                                        message = message & " For " & txtPax$
                                    End If
                                Else
                                    message = message & vbCr & vbLf & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Room(s) " & RECSET(0)("comments")
                                    If Len(txtPax$) > 1 Then
                                        message = message & " For " & txtPax$
                                    End If
                                End If
                            Case 2, 3, 4:
                                message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("comments") & "  Day(s) " & RECSET(0)("no_days") & ", " & j & " Passenger(s)"
                                If Len(txtPax$) > 1 Then
                                    message = message & " for " & txtPax$
                                End If
                            Case Else
                                message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("no_days") & "  Day(s) " & RECSET(0)("comments") & ", " & j & " Passenger(s)"
                            End Select
                            '---Get Email,Fax,Name from Supplier Table
                            txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & curSup
                            If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                                If Len(Format(RECSET(3)("e_mail"))) > 1 Then
                                    txtAddress$ = Format(RECSET(3)("e_mail"))
                                Else
                                    If Not vb6IsNull(RECSET(3)("fax")) Then
                                        txtAddress$ = RECSET(3)("fax") & gFax
                                    End If
                                End If
                                txtName$ = FixQuote(Format(RECSET(3)("name")))
                                'message = FixQuote(message)
                            '-Insert Message Into message Table
                                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & curSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Res " & Me.Tag & "  " & FixQuote(grpName) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'B')"
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            End If
                        End If
                    End If
                Next i
            End If
        Next p
    End If
    gDB.CommitTrans
End Sub

'****************************************************************
'This Sub Routine Creates Messages For a  Reservation
'****************************************************************
Private Sub CreateResMsg()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim mkt As Integer
Dim p As Integer
Dim saveSup As Long
Dim curSup As Long
Dim saveThird As Long
Dim e_mail As String
Dim fax As String
Dim saveType As String
Dim message As String
Dim grpName As String
Dim txtName$, txtAddress$, txtPax$, txtQty$

    If Me.Tag <= 0 Then Exit Sub
    gDB.BeginTrans
    'Get Market Code
    txtSQL$ = "SELECT group_name, trip_source FROM trip_header WHERE trip_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        grpName = RECSET(0)("group_name")
        mkt = RECSET(0)("trip_source")
    End If
    If mkt <> 1 Then
        For p = 1 To lstService.ListCount - 1
            If lstService.Selected(p) = True Then
                For i = 1 To lstSupp.ListCount - 1
                    If lstSupp.Selected(i) = True Then
                    'Get Supplier OR Third Party ID
                        txtSQL$ = "SELECT supplier_code AS supplier_type, detail_date, rtrim(replace(comments, '(Captains Choice)','')) AS comments, COUNT(room_id) AS qty, no_days, supplier_id, room_id, third_party_id, share_id FROM fit_trip_room_view WHERE trip_id = " & Me.Tag & " AND supplier_id=" & lstSupp.ItemData(i) & " AND supplier_type=" & lstService.ItemData(p) & " AND Supplier_type>0 GROUP BY trip_id, detail_date, no_days, comments, supplier_code, third_party_id, supplier_id, room_id "
                        If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
                            curSup = 0
                            'i = 0
                            message = "Please Book"
                            txtSQL = "SELECT third_party_id FROM Supplier WHERE supplier_id=" & RECSET(0)("supplier_id")
                            If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                                If RECSET(0)("third_party_id") <> 0 Then
                                    curSup = RECSET(1)("third_party_id")
                                Else
                                    curSup = RECSET(0)("supplier_id")
                                End If
                            End If
                            '---Passenger Names
                            txtSQL$ = "SELECT room_id, pax_id, pax_name FROM fit_room_item_view WHERE trip_id = " & Me.Tag & " AND supplier_code = " & RECSET(0)("supplier_type") & " AND detail_date >= '" & RECSET(0)("detail_date") & "' AND detail_date < '" & DateAdd("d", 1, RECSET(0)("detail_date")) & "' AND comments = '" & FixQuote(Trim$(RECSET(0)("comments"))) & "'"
                            If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                                j = 0
                                Do Until RECSET(2).EOF
                                    j = j + 1
                                    If j = 1 Then
                                        txtPax$ = FixQuote(Format(RECSET(2)("pax_name")))
                                    Else
                                        txtPax$ = txtPax$ & " / " & FixQuote(Format(RECSET(2)("pax_name")))
                                    End If
                                    RECSET(2).MoveNext
                                Loop
                            End If
                            txtQty$ = RECSET(0)("qty") '--Quantity---
                            '--Create message
                            Select Case RECSET(0)("supplier_type")
                            Case 1, 10, 12:
                                If RECSET(0)("share_id") <> 0 Then
                                    message = message & vbCr & vbLf & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Passenger(s) " & RECSET(0)("comments")
                                    If Len(txtPax$) > 1 Then
                                        message = message & " For " & txtPax$
                                    End If
                                Else
                                    message = message & vbCr & vbLf & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Room(s) " & RECSET(0)("comments")
                                    If Len(txtPax$) > 1 Then
                                        message = message & " For " & txtPax$
                                    End If
                                End If
                            Case 2, 3, 4:
                                message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("comments") & "  Day(s) " & RECSET(0)("no_days") & ", " & j & " Passenger(s)"
                                If Len(txtPax$) > 1 Then
                                    message = message & " for " & txtPax$
                                End If
                            Case Else
                                message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("no_days") & "  Day(s) " & RECSET(0)("comments") & ", " & j & " Passenger(s)"
                            End Select
                            '---Get Email,Fax,Name from Supplier Table
                            txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & curSup
                            If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                                If Len(Format(RECSET(3)("e_mail"))) > 1 Then
                                    txtAddress$ = Format(RECSET(3)("e_mail"))
                                Else
                                    If Not vb6IsNull(RECSET(3)("fax")) Then
                                        txtAddress$ = RECSET(3)("fax") & gFax
                                    End If
                                End If
                                txtName$ = FixQuote(Format(RECSET(3)("name")))
                                'message = FixQuote(message)
                                '---Inserting Message into the message Table
                                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & curSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Res " & Me.Tag & "  " & FixQuote(grpName) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'B')"
                                If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                                    gDB.RollbackTrans
                                    Exit Sub
                                End If
                            End If
                        End If
                    End If
                Next i
            End If
        Next p
    End If
   gDB.CommitTrans
End Sub

Private Sub Form_Load()
    dtpMin.Value = Format(Now, gDateFmt)
    dtpMax.Value = Format(Now, gDateFmt)
    PaxStat = 1
End Sub

Private Sub lstGroup_ItemCheck(item As Integer)
Dim i%
    If lstGroup.Selected(0) = True Then
        For i = 1 To lstGroup.ListCount - 1
            lstGroup.Selected(i) = True
        Next i
        lstGroup.ListIndex = 0
    ElseIf item = 0 Then
        For i = 1 To lstGroup.ListCount - 1
            lstGroup.Selected(i) = False
        Next i
    End If
End Sub

Private Sub lstService_ItemCheck(item As Integer)
Dim i%
    If lstService.Selected(0) = True Then
        For i = 1 To lstService.ListCount - 1
            lstService.Selected(i) = True
        Next i
        lstService.ListIndex = 0
    ElseIf item = 0 Then
        For i = 1 To lstService.ListCount - 1
            lstService.Selected(i) = False
        Next i
    End If
End Sub

Private Sub lstSupp_ItemCheck(item As Integer)
Dim i%
    If lstSupp.Selected(0) = True Then
        For i = 1 To lstSupp.ListCount - 1
            lstSupp.Selected(i) = True
        Next i
        lstSupp.ListIndex = 0
    ElseIf item = 0 Then
        For i = 1 To lstSupp.ListCount - 1
            lstSupp.Selected(i) = False
        Next i
    End If
End Sub

'****************************************************************
'This Sub Routine Creates Messages For a Tour Series
'****************************************************************
Private Sub CreateTourMsgold()
Dim txtSQL$, SupID$, message$, message1$
Dim groupId As String
Dim curSup As String
Dim txtAddress$, txtName$, grpName$, PackId$
Dim i%
Dim lastSup As Long
    groupId = ""
    SupID = ""
    
   ' If lstSupp.Selected(0) = True Then '-------Groups List Selected
     For i = 1 To lstSupp.ListCount - 1
         If lstSupp.Selected(i) = True Then
             SupID = SupID & lstSupp.ItemData(i) & ","
         End If
     Next i
    If Len(SupID) > 0 Then SupID = mId$(SupID, 1, Len(SupID) - 1)
   ' Else
     '  SupID = ""
  '  End If
     For i = 1 To lstGroup.ListCount - 1
            If lstGroup.Selected(i) = True Then
                groupId = groupId & lstGroup.ItemData(i) & ","
            End If
     Next i
    If Len(groupId) > 0 Then groupId = mId$(groupId, 1, Len(groupId) - 1)
    txtSQL = "SELECT * FROM tour WHERE tour_id = " & cmbTour.ItemData(cmbTour.ListIndex)
    If Len(groupId) > 0 Then
        txtSQL = txtSQL & " AND group_id IN (" & groupId & ")"
    End If
'    txtSQL = "SELECT * FROM package_detail_supplier  WHERE package_id IN (" & PackId & " ) "
'    If Len(SupID) > 0 Then txtSQL = txtSQL & " AND supplier_id IN (" & SupID & ") "
'    txtSQL = txtSQL & "ORDER BY supplier_id, package_detail_supplier.package_id"
'
'    If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
'        grpName = RECSET(1)("description")
'        Do Until RECSET(1).EOF
'            PackId = PackId & RECSET(1)("package_id") & ","
'            RECSET(1).MoveNext
'        Loop
'    If Len(PackId) > 0 Then PackId = Mid$(PackId, 1, Len(PackId) - 1)
'    End If
    lastSup = 0
    message = "We are requesting to block space for our above referenced tour series for the upcoming season.Required dates and (rooms/seats/tickets---or just general space) is set out below." & vbCrLf & "Please reply with specific confirmed or not available dates as soon as possible."

    gDB.BeginTrans
    txtSQL = "SELECT DISTINCT supplier_id,contract_id,group_id, DATEADD(day, start_day - 1, tour_date) AS detail_date," _
             & " supplier_type , room_type_id, code1, no_days ,tour_date From package_detail_supplier, tour Where package_detail_supplier.package_id = tour.package_id " _
           & " AND tour_id =" & cmbTour.ItemData(cmbTour.ListIndex) & " AND ((DATEADD(day, start_day - 1, tour_date) BETWEEN start_date AND end_date) OR start_date = '1/1/1900') AND group_id in (" & groupId & ") AND Supplier_id in(" & SupID & ")  ORDER BY supplier_id, contract_id, detail_date"
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        lastSup = RECSET(0)("supplier_id")
        Do Until RECSET(0).EOF
            If lastSup = RECSET(0)("supplier_id") Then 'IF its not a New Supplier
            Else ' Get Email,Fax,Name From Supplier table
                txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & RECSET(0)("supplier_id")
                If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                    If Len(Format(RECSET(4)("e_mail"))) > 1 Then
                       txtAddress$ = Format(RECSET(4)("e_mail"))
                    Else
                       If Not vb6IsNull(RECSET(4)("fax")) Then
                           txtAddress$ = RECSET(4)("fax") & gFax
                       End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(4)("name")))
                    'message = FixQuote(message)
                    '---Inserting Message into the message Table
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Tour " & Me.Tag & "  " & FixQuote(grpName) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                       gDB.RollbackTrans
                       Exit Sub
                    End If
                End If
                message = "Please Book"
                lastSup = RECSET(0)("supplier_id")
            End If
            ' Create Mesasge String
             Select Case RECSET(0)("supplier_type")
             Case 1, 10:
                 txtSQL = "SELECT a.description as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " AND b.id=" & RECSET(0)("code1") & " AND a.type='HOTEL CATEGORY' and b.type='BOARD ARRANGEMENT'"
                 If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                     message = message & vbCr & vbLf & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days") - 1, RECSET(0)("detail_date")), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code")
                 End If
             Case 3:
                 txtSQL = "SELECT a.decsription as room FROM lookup WHERE  lookup.id=" & RECSET(0)("room_type_id") & " WHERE lookup.type='GUIDE CATEGORY' "
                 If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                     message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room")
                 End If
             Case 4:
                 txtSQL = "SELECT a.decsription as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " b.id=" & RECSET(0)("code1") & " WHERE a.type='BUS CATEGORY' and b.type='FIT PRICE CATEGORY'"
                 If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                     message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code")
                 End If
             Case 2, 5, 6, 8:
                 If RECSET(0)("contract_id") > 0 Then
                     txtSQL = "SELECT description as description FROM contract WHERE contract_id=" & RECSET(0)("contract_id")
                 Else
                    ' txtSQL = "SELECT pckg_description as description FROM package_header WHERE package_id=" & RECSET(0)("package_id")
                 End If
                 If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                     message = message & vbCr & vbLf & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & "For " & RECSET(0)("no_days") & " Night(s) " & " - " & RECSET(3)("description")
                 End If
             End Select
        RECSET(0).MoveNext
        Loop
        txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
        If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
            If Len(Format(RECSET(4)("e_mail"))) > 1 Then
               txtAddress$ = Format(RECSET(4)("e_mail"))
            Else
               If Not vb6IsNull(RECSET(4)("fax")) Then
                   txtAddress$ = RECSET(4)("fax") & gFax
               End If
            End If
            txtName$ = FixQuote(Format(RECSET(4)("name")))
            'message = FixQuote(message)
            '---Inserting Message into the message Table
            txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & Val(lastSup) & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Tour " & Me.Tag & "  " & FixQuote(grpName) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
               gDB.RollbackTrans
               Exit Sub
            End If
        End If
        message = "Please Book"
        'lastSup = RECSET(0)("supplier_id")
    End If
    gDB.CommitTrans
End Sub
'****************************************************************
'This Sub Routine Creates Messages For a Tour Series
'****************************************************************
Private Sub CreateTourMsg()
Dim txtSQL$, SupID$, suptype$, message$, message1$
Dim groupId As String
Dim curSup As String
Dim txtAddress$, txtName$, grpName$, Descript$
Dim i%
Dim lastSup As Long
    groupId = ""
    message = ""
    message1 = ""
    grpName = ""
    SupID = ""

   ' If lstSupp.Selected(0) = True Then '-------Groups List Selected
    For i = 1 To lstService.ListCount - 1
        If lstService.Selected(i) = True Then
            suptype = suptype & lstService.ItemData(i) & ","
        End If
    Next i
    If Len(suptype) > 0 Then suptype = mId$(suptype, 1, Len(suptype) - 1)
    For i = 1 To lstSupp.ListCount - 1
        If lstSupp.Selected(i) = True Then
            SupID = SupID & lstSupp.ItemData(i) & ","
        End If
    Next i
    If Len(SupID) > 0 Then SupID = mId$(SupID, 1, Len(SupID) - 1)
    For i = 1 To lstGroup.ListCount - 1
           If lstGroup.Selected(i) = True Then
               groupId = groupId & lstGroup.ItemData(i) & ","
           End If
    Next i
    If Len(groupId) > 0 Then groupId = mId$(groupId, 1, Len(groupId) - 1)
    lastSup = 0
    message = "We are requesting to block space for our above referenced tour series for the upcoming season." & vbCrLf & vbCrLf & "Required dates and (rooms/seats/tickets---or just general space) is set out below.Please reply with specific confirmed or not available dates as soon as possible." & vbCrLf & vbCrLf

    gDB.BeginTrans
        If optMsgType(0).Value = True Then
            txtSQL = "SELECT DISTINCT package_detail_supplier_view2_te.supplier_id,package_detail_supplier_view2_te.contract_id,group_id,tour.description, DATEADD(day, start_day - 1, tour_date) AS detail_date,DATEADD(day, start_day+start_dayA-2, tour_date) AS detail_date1," _
                    & " package_detail_supplier_view2_te.supplier_type , package_detail_supplier_view2_te.start_day,package_detail_supplier_view2_te.start_dayA,package_detail_supplier_view2_te.sub_package_id,room_type_id, package_detail_supplier_view2_te.code1, package_detail_supplier_view2_te.no_days ,tour_date,comments,group_desc,contract.description as item_desc From package_detail_supplier_view2_te INNER JOIN tour ON (package_detail_supplier_view2_te.package_id = tour.package_id) LEFT JOIN contract ON (package_detail_supplier_view2_te.contract_id=contract.contract_id) " _
                    & " WHERE  package_detail_supplier_view2_te.supplier_type in (" & suptype & ") AND  tour_id =" & cmbTour.ItemData(cmbTour.ListIndex) & " AND ((DATEADD(day, start_day - 1, tour_date) BETWEEN package_detail_supplier_view2_te.start_date AND package_detail_supplier_view2_te.end_date) OR package_detail_supplier_view2_te.start_date = '1/1/1900') AND group_id in (" & groupId & ") AND Supplier_id in(" & SupID & ")  ORDER BY package_detail_supplier_view2_te.supplier_id,package_detail_supplier_view2_te.contract_id,group_id,detail_date,detail_date1,start_day,start_dayA"
            Call TourRequestMsg(txtSQL)
        ElseIf optMsgType(1).Value = True Then
            If Len(AddTxtsql) > 0 Then
                txtSQL = "SELECT tour_id, group_id,group_desc, tour_trips_view.description as tour_desc, fit_trip_detail_supplier.trip_id, supplier_type,min(detail_date)as dayin, max(detail_date + no_days) as dayout, supplier_id, " _
                & " fit_trip_detail_supplier.guest_config_id,comments3,last_name + '-' + first_name AS pax_name, supplier_guest_config_view.description  as guest_desc,supplier_guest_config_view.guest_config_id,supplier_guest_config_view.no_adult+ supplier_guest_config_view.no_child as no_pax," & AddTxtsql & "" _
                & " FROM fit_trip_detail_supplier inner join tour_trips_view on (fit_trip_detail_supplier.trip_id = tour_trips_view.trip_id) INNER JOIN trip_rooms ON (fit_trip_detail_supplier.trip_id = trip_rooms.trip_id " _
                & " AND fit_trip_detail_supplier.detail_date = trip_rooms.room_date AND fit_trip_detail_supplier.room_id = trip_rooms.room_id) INNER JOIN pax_list_view ON (trip_rooms.trip_id = pax_list_view.trip_id AND trip_rooms.pax_id = pax_list_view.pax_id) " _
                & " INNER JOIN supplier_guest_config_view ON (fit_trip_detail_supplier.guest_config_id = supplier_guest_config_view.guest_config_id) WHERE fit_trip_detail_supplier.supplier_type in (" & suptype & ") AND tour_trips_view.status1='O' AND tour_id =" & cmbTour.ItemData(cmbTour.ListIndex) & "  AND group_id in (" & groupId & " ) AND supplier_id in (" & SupID & ") GROUP BY supplier_id, tour_id, group_id, tour_trips_view.description, " _
                & " supplier_type, fit_trip_detail_supplier.guest_config_id,fit_trip_detail_supplier.comments3,fit_trip_detail_supplier.trip_id , supplier_guest_config_view.Description, last_name, first_name,supplier_guest_config_view.guest_config_id,supplier_guest_config_view.no_adult,supplier_guest_config_view.no_child,group_desc," & AddTxtsql & ""
            Else
                txtSQL = "SELECT tour_id, group_id, group_desc,tour_trips_view.description as tour_desc, fit_trip_detail_supplier.trip_id, supplier_type,min(detail_date)as dayin, max(detail_date + no_days) as dayout, supplier_id, " _
                & " fit_trip_detail_supplier.guest_config_id,comments3,last_name + '-' + first_name AS pax_name, supplier_guest_config_view.description as guest_desc,supplier_guest_config_view.guest_config_id,supplier_guest_config_view.no_adult + supplier_guest_config_view.no_child as no_pax " _
                & " FROM fit_trip_detail_supplier inner join tour_trips_view on (fit_trip_detail_supplier.trip_id = tour_trips_view.trip_id) INNER JOIN trip_rooms ON (fit_trip_detail_supplier.trip_id = trip_rooms.trip_id " _
                & " AND fit_trip_detail_supplier.detail_date = trip_rooms.room_date AND fit_trip_detail_supplier.room_id = trip_rooms.room_id) INNER JOIN pax_list_view ON (trip_rooms.trip_id = pax_list_view.trip_id AND trip_rooms.pax_id = pax_list_view.pax_id) " _
                & " INNER JOIN supplier_guest_config_view ON (fit_trip_detail_supplier.guest_config_id = supplier_guest_config_view.guest_config_id) WHERE fit_trip_detail_supplier.supplier_type in (" & suptype & ") AND tour_trips_view.status1='O' AND tour_id =" & cmbTour.ItemData(cmbTour.ListIndex) & "  AND group_id in (" & groupId & ") AND supplier_id in (" & SupID & ") GROUP BY supplier_id, tour_id, group_id, tour_trips_view.description, " _
                & " supplier_type, fit_trip_detail_supplier.guest_config_id,fit_trip_detail_supplier.comments3,fit_trip_detail_supplier.trip_id , supplier_guest_config_view.Description, last_name, first_name,supplier_guest_config_view.guest_config_id,supplier_guest_config_view.no_adult,supplier_guest_config_view.no_child,group_desc"
            End If
            Call TourFinalMsg(txtSQL)
        ElseIf optMsgType(2).Value = True Then
            txtSQL = "SELECT DISTINCT supplier_id,contract_id,group_id,description, DATEADD(day, start_day - 1, tour_date) AS detail_date," _
            & " supplier_type , room_type_id, code1, no_days ,tour_date,comments From package_detail_supplier, tour Where package_detail_supplier.package_id = tour.package_id " _
            & " AND package_detail_supplier.supplier_type in (" & suptype & ") AND tour_id =" & cmbTour.ItemData(cmbTour.ListIndex) & " AND ((DATEADD(day, start_day - 1, tour_date) BETWEEN start_date AND end_date) OR start_date = '1/1/1900') AND group_id in (" & groupId & ") AND Supplier_id in(" & SupID & ")  ORDER BY supplier_id,contract_id,group_id,detail_date"
            Call TourCancelMsg(txtSQL)
        End If
    gDB.CommitTrans
    'MsgBox "Message Created Successfully ", vbInformation, GetAppTitle
    Unload frmAddMessagePax
    Unload Me

End Sub
Private Sub TourRequestMsg(ByVal txtSQL As String)
Dim message As String
Dim message1 As String
Dim lastSup As Long
Dim txtAddress$, txtName$, grpName$, Descript$
Dim i%

    message = ""
    message1 = ""
    lastSup = 0
    message = "We are requesting to block space for our above referenced tour series for the upcoming season." & vbCrLf & vbCrLf & "Required dates and (rooms/seats/tickets---or just general space) is set out below.Please reply with specific confirmed or not available dates as soon as possible." & vbCrLf & vbCrLf

If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        lastSup = RECSET(0)("supplier_id")
        grpName = RECSET(0)("description")
        Do Until RECSET(0).EOF
            If lastSup = RECSET(0)("supplier_id") Then 'IF its not a New Supplier
            Else ' Get Email,Fax,Name From Supplier table
                txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
                If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                    If Len(Format(RECSET(4)("e_mail"))) > 1 Then
                       txtAddress$ = Format(RECSET(4)("e_mail"))
                    Else
                       If Not vb6IsNull(RECSET(4)("fax")) Then
                           txtAddress$ = RECSET(4)("fax") & gFax
                       End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(4)("name")))
                    message = FixQuote(message)
                    message1 = FixQuote(message1)
                    '---Inserting Message into the message Table
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                       gDB.RollbackTrans
                       Exit Sub
                    End If
                End If
                lastSup = RECSET(0)("supplier_id")
                message1 = ""
            End If
            message1 = message1 & "TS" & Me.Tag & " - " & RECSET(0)("group_desc") & " "
            Select Case RECSET(0)("supplier_type")
            Case 1, 10, 8:
                If RECSET(0)("sub_package_id") = 0 Then
                    txtSQL = "SELECT a.description as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " AND b.id=" & RECSET(0)("code1") & " AND a.type='HOTEL CATEGORY' and b.type='BOARD ARRANGEMENT'"
                    If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                        message1 = message1 & " IN " & Format(RECSET(0)("detail_date"), "d mmm") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days") - 1, RECSET(0)("detail_date")), "d mmm yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code") & vbCrLf
                    End If
                ElseIf RECSET(0)("sub_package_id") > 0 Then
                    txtSQL = "SELECT a.description as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " AND b.id=" & RECSET(0)("code1") & " AND a.type='HOTEL CATEGORY' and b.type='BOARD ARRANGEMENT'"
                    If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
                        message1 = message1 & " IN " & Format(RECSET(0)("detail_date1"), "d mmm") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days") - 1, RECSET(0)("detail_date1")), "d mmm yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code") & vbCrLf
                    End If
                End If
'            Case 3:
'                txtSQL = "SELECT a.decsription as room FROM lookup WHERE  lookup.id=" & RECSET(0)("room_type_id") & " WHERE lookup.type='GUIDE CATEGORY' "
'                If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
'                    message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & vbCrLf
'                End If
'            Case 4:
'                txtSQL = "SELECT a.decsription as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " b.id=" & RECSET(0)("code1") & " WHERE a.type='BUS CATEGORY' and b.type='FIT PRICE CATEGORY'"
'                If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
'                    message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code") & vbCrLf
'                End If
            Case 2, 3, 4, 5, 6:
              If RECSET(0)("sub_package_id") = 0 Then
                If RECSET(0)("contract_id") > 0 Then
                    If RECSET(0)("no_days") > 0 Then
                        message1 = message1 & Format(RECSET(0)("detail_date"), "d mmm yyyy") & " - " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "d mmm yyyy") & " - " & RECSET(0)("item_desc") & vbCrLf
                    Else
                        message1 = message1 & Format(RECSET(0)("detail_date"), "d mmm yyyy") & " - " & RECSET(0)("item_desc") & vbCrLf
                    End If
                Else
                    If RECSET(0)("no_days") > 0 Then
                        message1 = message1 & Format(RECSET(0)("detail_date"), "d mmm yyyy") & " - " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "d mmm yyyy") & " - " & RECSET(0)("comments") & vbCrLf
                    Else
                        message1 = message1 & Format(RECSET(0)("detail_date"), "d mmm yyyy") & " - " & RECSET(0)("comments") & vbCrLf
                    End If
                End If
              Else
                If RECSET(0)("contract_id") > 0 Then
                    If RECSET(0)("no_days") > 0 Then
                        message1 = message1 & Format(RECSET(0)("detail_date1"), "d mmm yyyy") & " - " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date1")), "d mmm yyyy") & " - " & RECSET(0)("item_desc") & vbCrLf
                    Else
                        message1 = message1 & Format(RECSET(0)("detail_date1"), "d mmm yyyy") & " - " & RECSET(0)("item_desc") & vbCrLf
                    End If
                Else
                    If RECSET(0)("no_days") > 0 Then
                        message1 = message1 & Format(RECSET(0)("detail_date1"), "d mmm yyyy") & " - " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date1")), "d mmm yyyy") & " - " & RECSET(0)("comments") & vbCrLf
                    Else
                        message1 = message1 & Format(RECSET(0)("detail_date1"), "d mmm yyyy") & " - " & RECSET(0)("comments") & vbCrLf
                    End If
                End If
              End If
            End Select
            'lastTripID = RECSET(0)("trip_id")
            'lastGuest = RECSET(0)("guest_config_id")
            RECSET(0).MoveNext
        Loop
        ' Inserting last record
        txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
        If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
            If Len(Format(RECSET(4)("e_mail"))) > 1 Then
               txtAddress$ = Format(RECSET(4)("e_mail"))
            Else
               If Not vb6IsNull(RECSET(4)("fax")) Then
                   txtAddress$ = RECSET(4)("fax") & gFax
               End If
            End If
            txtName$ = FixQuote(Format(RECSET(4)("name")))
            message = FixQuote(message)
            message1 = FixQuote(message1)
            '---Inserting Message into the message Table
            txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
               gDB.RollbackTrans
               Exit Sub
            End If
        End If
        message1 = ""
    End If
End Sub
Private Sub TourFinalMsg(ByVal txtSQL As String)
Dim message As String
Dim message1 As String
Dim message2 As String
Dim lastTripID As String
Dim PaxStr As String
Dim lastStart_Date As String
Dim lastEnd_Date
Dim lastDesc As String
Dim lastSup As Long
Dim lastGroup As Long
Dim RoomCount As Long
Dim txtAddress$, txtName$, grpName$, Descript$, total$, suptype
Dim i%, j%, k%, ShareId%, lastGuest&
Dim PaxTotal()
    message = ""
    message2 = ""
    message1 = ""
    lastSup = 0
    RoomCount = 0
    lastGroup = 0
    ReDim paxCount(0)
    ReDim GuestArry(0)
    ReDim PaxTotal(0)
    message = "Please find below our final requirement for the above referenced tour. Please release any remaining space held." & vbCrLf
    
If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        lastSup = RECSET(0)("supplier_id")
        lastGroup = RECSET(0)("group_id")
        lastTripID = RECSET(0)("trip_id")
        lastStart_Date = RECSET(0)("dayin")
        lastEnd_Date = RECSET(0)("dayout")
        lastGuest = RECSET(0)("guest_config_id")
        lastDesc = RECSET(0)("guest_desc")
        grpName = RECSET(0)("tour_desc")
        Do Until RECSET(0).EOF
            i = i + 1
            ShareId = ShareId + 1
            If lastSup = RECSET(0)("supplier_id") Then 'IF its not a New Supplier
            Else ' Get Email,Fax,Name From Supplier table
                txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
                If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                    If Len(Format(RECSET(4)("e_mail"))) > 1 Then
                       txtAddress$ = Format(RECSET(4)("e_mail"))
                    Else
                       If Not vb6IsNull(RECSET(4)("fax")) Then
                           txtAddress$ = RECSET(4)("fax") & gFax
                       End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(4)("name")))
                    message = FixQuote(message)
                    message1 = FixQuote(message1)
                   ' If RECSET(0)("supplier_type") = 1 Then message1 = message1 & "Sub Total: " & GetGuestCount(GuestArry()) & vbCrLf
                    'message1 = FixQuote(message1)
                    If RECSET(0)("supplier_type") = 1 Then
                        For k = 1 To UBound(DescArry())
                            If Val(paxCount(k)) > 0 Then
                                 message2 = message2 & " " & paxCount(k) & " " & DescArry(k) & " + "
                            End If
                        Next k
                        message2 = "TOTAL :" & mId(message2, 1, Len(message2) - 2) & " = " & UBound(PaxTotal()) & " Paxs"
                        message2 = FixQuote(message2)
                        txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & vbCrLf & message2 & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
                    Else
                        txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & vbCrLf & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
                    End If
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                       gDB.RollbackTrans
                       Exit Sub
                    End If
                End If
                lastSup = RECSET(0)("supplier_id")
                message1 = ""
                i = 1
            End If
            If message1 = "" Or lastGroup <> RECSET(0)("group_id") Then
                message1 = message1 & vbCrLf
                message1 = message1 & "TS" & Me.Tag & " - " & RECSET(0)("group_desc") & vbCrLf
                message1 = message1 & "IN " & Format(RECSET(0)("dayin"), "mmm d") & " OUT " & Format(RECSET(0)("dayOut"), "mmm d yyyy") & " For " & Split(DateDiff("d", RECSET(0)("dayout"), RECSET(0)("dayin")), "-")(1) & " Night(s) " & vbCrLf
                lastGroup = RECSET(0)("group_id")
                i = 1
            End If
            PaxStr = ""
            For j = 14 To RECSET(0).fields.count - 1
                If Len(Trim$(RECSET(0).fields(j))) > 0 Then
                    If Trim$(RECSET(0).fields(j).Name) = "guest_config_id" Then
                       PaxStr = PaxStr & RECSET(0).fields(11) & " - "
                    Else
                       PaxStr = PaxStr & RECSET(0).fields(j) & " - "
                    End If
                End If
            Next j
            If Len(PaxStr) > 0 Then PaxStr = mId(PaxStr, 1, Len(PaxStr) - 3)
            Select Case RECSET(0)("supplier_type")
            Case 1, 10:
                'txtsql = "SELECT a.description as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " AND b.id=" & RECSET(0)("code1") & " AND a.type='HOTEL CATEGORY' and b.type='BOARD ARRANGEMENT'"
                'If ATTEMPT(3, QUERY, txtsql, False) > 0 Then
                   'message1 = message1 & i & " > " & RECSET(0)("pax_name") & Space(61 - Len(Trim$(RECSET(0)("pax_name")))) & " - " & RECSET(0)("guest_desc") & " - " & RECSET(0)("trip_id") & " - " & RECSET(0)("comments3") & vbCrLf
                   message1 = message1 & i & ". " & RECSET(0)("pax_name") & " - " & RECSET(0)("guest_desc") & " - " & RECSET(0)("trip_id")
                   If Len(Trim$(RECSET(0)("comments3"))) > 0 Then
                        message1 = message1 & i & ". " & RECSET(0)("pax_name") & " - " & RECSET(0)("guest_desc") & " - " & RECSET(0)("trip_id") & " - " & RECSET(0)("comments3")
                   End If
                   If Len(Trim$(PaxStr)) > 0 Then
                        message1 = message1 & " - " & PaxStr
                   End If
                   message1 = message1 & vbCrLf
                   ReDim Preserve PaxTotal(UBound(PaxTotal()) + 1)
            Case Else:
                   message1 = message1 & i & ". " & RECSET(0)("pax_name")
                   If Len(Trim$(PaxStr)) > 0 Then
                        message1 = message1 & " - " & PaxStr
                   End If
                   message1 = message1 & vbCrLf
                'End If
'            Case 3:
'                txtSQL = "SELECT a.decsription as room FROM lookup WHERE  lookup.id=" & RECSET(0)("room_type_id") & " WHERE lookup.type='GUIDE CATEGORY' "
'                If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
'                    message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & vbCrLf
'                End If
'            Case 4:
'                txtSQL = "SELECT a.decsription as room,b.description as code FROM lookup as a,lookup as b WHERE  a.id=" & RECSET(0)("room_type_id") & " b.id=" & RECSET(0)("code1") & " WHERE a.type='BUS CATEGORY' and b.type='FIT PRICE CATEGORY'"
'                If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
'                    message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & " For " & RECSET(0)("no_days") & " Night(s) " & RECSET(3)("room") & " - " & RECSET(3)("code") & vbCrLf
'                End If
'            Case 2, 5, 6, 8:
'                If RECSET(0)("contract_id") > 0 Then
'                    txtSQL = "SELECT description as description FROM contract WHERE contract_id=" & RECSET(0)("contract_id")
'                    If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
'                        message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & "For " & RECSET(0)("no_days") & " Night(s) " & " - " & RECSET(3)("description") & vbCrLf
'                    End If
'                Else
'                    message1 = message1 & " ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & "For " & RECSET(0)("no_days") & " Night(s) " & " - " & RECSET(0)("Comments") & vbCrLf
'                End If
            End Select
            suptype = RECSET(0)("supplier_type")
            RECSET(0).MoveNext
            
                If Not RECSET(0).EOF Then
                    Select Case RECSET(0)("supplier_type")
                    Case 1:
                        If lastTripID <> RECSET(0)("trip_id") Then
                            ReDim Preserve GuestArry(UBound(GuestArry()) + 1)
                            GuestArry(UBound(GuestArry())) = lastDesc
                            message1 = message1 & vbCrLf
                            If lastStart_Date <> RECSET(0)("dayin") Or lastEnd_Date <> RECSET(0)("dayout") Then
                                message1 = message1 & "Sub Total: " & GetGuestCount(GuestArry()) & vbCrLf
                                message1 = message1 & "IN " & Format(RECSET(0)("dayin"), "mmm d") & " OUT " & Format(RECSET(0)("dayOut"), "mmm d yyyy") & " For " & Split(DateDiff("d", RECSET(0)("dayout"), RECSET(0)("dayin")), "-")(1) & " Night(s) " & vbCrLf
                                i = 0
                            End If
                            ShareId = 0
                            lastTripID = RECSET(0)("trip_id")
                            lastGuest = RECSET(0)("guest_config_id")
                            lastStart_Date = RECSET(0)("dayin")
                            lastEnd_Date = RECSET(0)("dayout")
                            lastDesc = RECSET(0)("guest_desc")
                            ' PaxTotal = PaxTotal + 1
                          ' If lastStart_Date <> RECSET(0)("dayin") Or lastEnd_Date <> RECSET(0)("dayout") Then message1 = message1 & "IN " & Format(RECSET(0)("dayin"), "mmm d") & " OUT " & Format(RECSET(0)("dayOut"), "mmm d yyyy") & " For " & Split(DateDiff("d", RECSET(0)("dayout"), RECSET(0)("dayin")), "-")(1) & " Night(s) " & vbCrLf
                        ElseIf lastGuest <> RECSET(0)("guest_config_id") Then
                            ReDim Preserve GuestArry(UBound(GuestArry()) + 1)
                            GuestArry(UBound(GuestArry())) = lastDesc
                            message1 = message1 & vbCrLf
                            If lastStart_Date <> RECSET(0)("dayin") Or lastEnd_Date <> RECSET(0)("dayout") Then
                                message1 = message1 & "Sub Total: " & GetGuestCount(GuestArry()) & vbCrLf
                                message1 = message1 & "IN " & Format(RECSET(0)("dayin"), "mmm d") & " OUT " & Format(RECSET(0)("dayOut"), "mmm d yyyy") & " For " & Split(DateDiff("d", RECSET(0)("dayout"), RECSET(0)("dayin")), "-")(1) & " Night(s) " & vbCrLf
                                i = 0
                            End If
                            ShareId = 0
                            lastTripID = RECSET(0)("trip_id")
                            lastGuest = RECSET(0)("guest_config_id")
                            lastStart_Date = RECSET(0)("dayin")
                            lastEnd_Date = RECSET(0)("dayout")
                            lastDesc = RECSET(0)("guest_desc")
                            'PaxTotal = PaxTotal + 1
                        ElseIf ShareId >= RECSET(0)("no_pax") Then
                            ReDim Preserve GuestArry(UBound(GuestArry()) + 1)
                            GuestArry(UBound(GuestArry())) = lastDesc
                            message1 = message1 & vbCrLf
                            If lastStart_Date <> RECSET(0)("dayin") Or lastEnd_Date <> RECSET(0)("dayout") Then
                                message1 = message1 & "Sub Total: " & GetGuestCount(GuestArry()) & vbCrLf
                                message1 = message1 & "IN " & Format(RECSET(0)("dayin"), "mmm d") & " OUT " & Format(RECSET(0)("dayOut"), "mmm d yyyy") & " For " & Split(DateDiff("d", RECSET(0)("dayout"), RECSET(0)("dayin")), "-")(1) & " Night(s) " & vbCrLf
                                i = 0
                            End If
                            ShareId = 0
                            lastTripID = RECSET(0)("trip_id")
                            lastGuest = RECSET(0)("guest_config_id")
                            lastStart_Date = RECSET(0)("dayin")
                            lastEnd_Date = RECSET(0)("dayout")
                            lastDesc = RECSET(0)("guest_desc")
                         End If
                    Case Else:
                         If lastTripID <> RECSET(0)("trip_id") Then
                            
                         ElseIf lastGuest <> RECSET(0)("guest_config_id") Then
                            
                         ElseIf ShareId >= RECSET(0)("no_pax") Then
                            
                         End If
                    End Select
                Else
                    ReDim Preserve GuestArry(UBound(GuestArry()) + 1)
                    GuestArry(UBound(GuestArry())) = lastDesc
                End If
        Loop
        ' Inserting last record
        txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
        If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
            If Len(Format(RECSET(4)("e_mail"))) > 1 Then
               txtAddress$ = Format(RECSET(4)("e_mail"))
            Else
               If Not vb6IsNull(RECSET(4)("fax")) Then
                   txtAddress$ = RECSET(4)("fax") & gFax
               End If
            End If
            txtName$ = FixQuote(Format(RECSET(4)("name")))
            message = FixQuote(message)
            If suptype = 1 Then message1 = message1 & "Sub Total: " & GetGuestCount(GuestArry()) & vbCrLf
            message1 = FixQuote(message1)
            If suptype = 1 Then
                For k = 1 To UBound(DescArry())
                    If Val(paxCount(k)) > 0 Then
                         message2 = message2 & " " & paxCount(k) & " " & DescArry(k) & " + "
                    End If
                Next k
                message2 = "TOTAL :" & mId(message2, 1, Len(message2) - 2) & " = " & UBound(PaxTotal()) & " Paxs"
                message2 = FixQuote(message2)
                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & vbCrLf & message2 & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
            Else
                txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " )" & "', '" & message & message1 & vbCrLf & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
            End If

            '---Inserting Message into the message Table
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
               gDB.RollbackTrans
               Exit Sub
            End If
        End If
        message1 = ""
    End If
    End Sub
Private Sub TourCancelMsg(ByVal txtSQL As String)
Dim message, message1, message2 As String
Dim lastSup As Long
Dim txtAddress$, txtName$, grpName$, Descript$, groupId$
Dim i%, k%

    message = ""
    message2 = ""
    message1 = ""
    lastSup = 0
    message = "Please release all space currently held for above referenced tour.Unfortunately this departure has not materialized." & vbCrLf & vbCrLf

If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        lastSup = RECSET(0)("supplier_id")
        grpName = RECSET(0)("description")
        Do Until RECSET(0).EOF
            If InStr(1, groupId, RECSET(0)("group_id")) = 0 Then
                groupId = groupId & "Group " & RECSET(0)("group_id") & ","
            End If
            If lastSup = RECSET(0)("supplier_id") Then 'IF its not a New Supplier
            Else ' Get Email,Fax,Name From Supplier table
                txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
                If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
                    If Len(Format(RECSET(4)("e_mail"))) > 1 Then
                       txtAddress$ = Format(RECSET(4)("e_mail"))
                    Else
                       If Not vb6IsNull(RECSET(4)("fax")) Then
                           txtAddress$ = RECSET(4)("fax") & gFax
                       End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(4)("name")))
                    message = FixQuote(message)
                    If Len(groupId) > 0 Then groupId = mId$(groupId, 1, Len(groupId) - 1)
                   '---Inserting Message into the message Table
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " ) " & groupId & "', '" & message & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                       gDB.RollbackTrans
                       Exit Sub
                    End If
                    groupId = ""
                End If
                lastSup = RECSET(0)("supplier_id")
            End If
            RECSET(0).MoveNext
        Loop
        txtSQL$ = "SELECT name, e_mail, fax FROM supplier WHERE supplier_id = " & lastSup
        If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
            If Len(Format(RECSET(4)("e_mail"))) > 1 Then
               txtAddress$ = Format(RECSET(4)("e_mail"))
            Else
               If Not vb6IsNull(RECSET(4)("fax")) Then
                   txtAddress$ = RECSET(4)("fax") & gFax
               End If
            End If
            txtName$ = FixQuote(Format(RECSET(4)("name")))
            message = FixQuote(message)
            For k = 1 To UBound(DescArry())
                If Val(paxCount(k)) > 0 Then
                    message2 = message2 & " " & paxCount(k) & "" & DescArry(k) & " + "
                End If
            Next k
            For k = 1 To UBound(paxCount())
                PaxTotal = PaxTotal + paxCount(k)
            Next k
            message2 = "TOTAL :" & mId(message2, 1, Len(message2) - 1) & " = " & PaxTotal
            If Len(groupId) > 0 Then groupId = mId$(groupId, 1, Len(groupId) - 1)
           '---Inserting Message into the message Table
            txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.Tag & ", " & CDbl(GetId("MESSAGE")) & ", " & lastSup & ", CONVERT(char(12), GETDATE(), 1), '" & FixQuote(gUSRID) & "', 'Re: " & FixQuote(grpName) & "( " & Me.Tag & " ) " & groupId & "', '" & message & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
               gDB.RollbackTrans
               Exit Sub
            End If
        End If
    End If
    
End Sub
Private Function GetGuestCount(ByRef GuestArry()) As String
Dim GuestStr, txtSQL As String
Dim j, i As Integer
    GuestStr = ""
    ReDim DescArry(0)
    ReDim QntyArry(0)
    txtSQL$ = "SELECT guest_desc from supplier_guest_config_view "
    If ATTEMPT(2, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(2).EOF
            ReDim Preserve DescArry(UBound(DescArry()) + 1)
            ReDim Preserve QntyArry(UBound(QntyArry()) + 1)
            ReDim Preserve paxCount(UBound(paxCount()) + 1)
            DescArry(UBound(DescArry())) = RECSET(2)("guest_desc")
            QntyArry(UBound(QntyArry())) = 0
        RECSET(2).MoveNext
        Loop
    End If
    For j = 1 To UBound(DescArry())
        For i = 1 To UBound(GuestArry())
            If GuestArry(i) = DescArry(j) Then
                QntyArry(j) = QntyArry(j) + 1
                paxCount(j) = paxCount(j) + 1
            End If
        Next i
    Next j
    For i = 1 To UBound(DescArry())
        If Val(QntyArry(i)) > 0 Then
            GuestStr = GuestStr & " " & QntyArry(i) & " " & DescArry(i) & ", "
        End If
    Next i
    If Len(GuestStr) > 0 Then
        GuestStr = mId(GuestStr, 1, Len(GuestStr) - 2)
    End If
   
    ReDim GuestArry(0)
    GetGuestCount = GuestStr & vbCrLf
End Function

