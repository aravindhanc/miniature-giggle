VERSION 5.00
Begin VB.Form frmBooking 
   BackColor       =   &H80000004&
   Caption         =   "Supplier Letters"
   ClientHeight    =   8385
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10305
   LinkTopic       =   "Form2"
   ScaleHeight     =   8385
   ScaleWidth      =   10305
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "List Suppliers"
      Height          =   315
      Left            =   3360
      TabIndex        =   24
      Top             =   240
      Width           =   1455
   End
   Begin VB.ListBox lstGroup 
      Height          =   1860
      Left            =   1200
      Style           =   1  'Checkbox
      TabIndex        =   22
      Top             =   5445
      Width           =   2055
   End
   Begin VB.Frame Frame3 
      Caption         =   "Transmission Type"
      Height          =   1335
      Left            =   7200
      TabIndex        =   18
      Top             =   3720
      Width           =   2895
      Begin VB.OptionButton opt3 
         Caption         =   "Email"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   21
         Top             =   960
         Width           =   2415
      End
      Begin VB.OptionButton opt3 
         Caption         =   "Fax"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   20
         Top             =   600
         Width           =   2415
      End
      Begin VB.OptionButton opt3 
         Caption         =   "Paper"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Run"
      Height          =   375
      Index           =   1
      Left            =   7080
      TabIndex        =   17
      Top             =   7800
      Width           =   1455
   End
   Begin VB.ListBox lstSupType 
      Height          =   1635
      Left            =   1200
      Style           =   1  'Checkbox
      TabIndex        =   16
      Top             =   3720
      Width           =   2055
   End
   Begin VB.ListBox lstTour 
      Height          =   2985
      Left            =   1200
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   600
      Width           =   2055
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   2
      Left            =   8760
      TabIndex        =   14
      Top             =   7800
      Width           =   1455
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "View"
      Height          =   375
      Index           =   0
      Left            =   5400
      TabIndex        =   13
      Top             =   7800
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Caption         =   "Process"
      Height          =   1095
      Left            =   7200
      TabIndex        =   8
      Top             =   2520
      Width           =   2895
      Begin VB.OptionButton opt2 
         Caption         =   "Speculative - No update"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   10
         Top             =   720
         Width           =   2055
      End
      Begin VB.OptionButton opt2 
         Caption         =   "Real - Update records"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   2415
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Letter Type"
      Height          =   1815
      Left            =   7200
      TabIndex        =   4
      Top             =   600
      Width           =   2895
      Begin VB.OptionButton opt 
         Caption         =   "Cancellation Letter"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   12
         Top             =   1320
         Width           =   1695
      End
      Begin VB.OptionButton opt 
         Caption         =   "Confirmation Letter"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   7
         Top             =   1000
         Width           =   1695
      End
      Begin VB.OptionButton opt 
         Caption         =   "Rebooking Letter"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   6
         Top             =   680
         Width           =   1695
      End
      Begin VB.OptionButton opt 
         Caption         =   "Booking Letter"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.ListBox lstSupplier 
      Height          =   6810
      ItemData        =   "frmBooking.frx":0000
      Left            =   3360
      List            =   "frmBooking.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   600
      Width           =   3615
   End
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   1200
      TabIndex        =   0
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Group"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   23
      Top             =   5445
      Width           =   975
   End
   Begin VB.Line Line1 
      BorderColor     =   &H8000000C&
      X1              =   0
      X2              =   11280
      Y1              =   7560
      Y2              =   7560
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Supplier Type"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   11
      Top             =   3720
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Tour"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Season"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   975
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
   End
   Begin VB.Menu mnu 
      Caption         =   "&Reports"
      Index           =   2
   End
End
Attribute VB_Name = "frmBooking"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean
Dim txtSQL$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub LoadSupplierList()
Dim searchStr$, searchStr2$, searchstr3$
Dim i As Integer

    'need to loop through tour listbox to get all tour id's
    'to find suppliers for. eg tour_id IN (1,2,3,4)
    
    If Loading Then Exit Sub
    lstSupplier.clear
    If lstTour.ListCount < 2 Then Exit Sub
    searchStr$ = ""
    For i = 1 To lstTour.ListCount - 1
        If lstTour.Selected(i) = True Or lstTour.Selected(0) = True Then
            'if item selected or 'ALL' selected
            searchStr$ = searchStr$ & lstTour.ItemData(i) & ", "
        End If
    Next i
    If Len(searchStr$) < 1 Then Exit Sub
    searchStr$ = mId(searchStr$, 1, Len(searchStr$) - 2)
    
    If lstSupType.ListCount < 2 Then Exit Sub
    searchStr2$ = ""
    For i = 1 To lstSupType.ListCount - 1
        If lstSupType.Selected(i) = True Or lstSupType.Selected(0) = True Then
            'if item selected or 'ALL' selected
            searchStr2$ = searchStr2$ & lstSupType.ItemData(i) & ", "
        End If
    Next i
    
    If Len(searchStr2$) < 1 Then Exit Sub
    searchStr2$ = mId(searchStr2$, 1, Len(searchStr2$) - 2)
   
    If lstGroup.ListCount < 2 Then Exit Sub
    searchstr3$ = ""
    For i = 1 To lstGroup.ListCount - 1
        If lstGroup.Selected(i) = True Or lstGroup.Selected(0) = True Then
            'if item selected or 'ALL' selected
            searchstr3$ = searchstr3$ & lstGroup.ItemData(i) & ", "
        End If
    Next i
    
    If Len(searchstr3$) < 1 Then Exit Sub
    searchstr3$ = mId(searchstr3$, 1, Len(searchstr3$) - 2)
   
    lstSupplier.AddItem "(All)"
'    txtSQL$ = "SELECT DISTINCT supplier_id, name FROM tour_board_view WHERE season = " & cmbSeason.ListIndex & " AND tour_id IN (" & searchStr$ & ") AND tour_id IN (" & searchStr2$ & ")ORDER BY name"
    txtSQL$ = "SELECT DISTINCT supplier_id, name FROM tour_board_view2 WHERE tour_id IN (" & searchStr$ & ") AND group_id IN (" & searchstr3$ & ") and supplier_type IN (" & searchStr2$ & ") ORDER BY name"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then 'if data retrieved, LoadVBForm data
        RECSET(0).MoveFirst
        Do Until RECSET(0).EOF
            If Not vb6IsNull(RECSET(0)("name")) Then
                lstSupplier.AddItem RECSET(0).fields(1).Value
                lstSupplier.ItemData(lstSupplier.NewIndex) = RECSET(0).fields(0).Value
            End If
            RECSET(0).MoveNext
        Loop
    End If
'    lstSupplier.ListIndex = Selected

End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim season As Integer
Dim pSupType As String, pSupplier As String
Dim pTour As String, pGroup As String

Dim i As Integer, j As Integer, k As Integer
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

    If cmbSeason.ListIndex < 0 Then
        MsgBox "Please select a valid Season", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    Select Case Index
    Case 0: 'view letters
'
        'initialise parameter fields
        frmTxt$ = ""
        pSupplier = ""
        pTour = ""
        pGroup = ""
        pSupType = ""

        'loop for all tours
        For i = 1 To lstTour.ListCount - 1
            If lstTour.Selected(i) = True Or lstTour.Selected(0) = True Then
                pTour = pTour & "," & lstTour.ItemData(i)
            End If
        Next i  'go to next Tour
        pTour = mId(pTour, 2, Len(pTour))
        If Len(pTour) < 1 Then
            MsgBox "Please select a valid Tour", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all groups
        For i = 1 To lstGroup.ListCount - 1
            If lstGroup.Selected(i) = True Or lstGroup.Selected(0) = True Then
                pGroup = pGroup & "," & lstGroup.ItemData(i)
            End If
        Next i  'go to next Tour
        pGroup = mId(pGroup, 2, Len(pGroup))
        If Len(pGroup) < 1 Then
            MsgBox "Please select a valid Group", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all supplier types
        For j = 1 To lstSupType.ListCount - 1
            'save as psuptype1 or psuptype2 depending
            'on what type of letter needs to be created.
            'will need to create more than one report
            'run if letters have different formats.
            If lstSupType.Selected(j) = True Or lstSupType.Selected(0) = True Then
                pSupType = pSupType & ",'" & lstSupType.List(j) & "'"
            End If
        Next j  'go to next Supplier Type
        pSupType = mId(pSupType, 2, Len(pSupType))
        If Len(pSupType) < 1 Then
            MsgBox "Please select a valid Supplier Type", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all suppliers
        For k = 1 To lstSupplier.ListCount - 1
            If lstSupplier.Selected(k) = True Or lstSupplier.Selected(0) = True Then
                pSupplier = pSupplier & "," & lstSupplier.ItemData(k)
            End If
        Next k  'go to next Supplier
        pSupplier = mId(pSupplier, 2, Len(pSupplier))
        If Len(pSupplier) < 1 Then
            MsgBox "Please select a valid Supplier", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'build selection formula
        frmTxt$ = frmTxt$ & "{tour_message_view.supplier_id} IN [" & pSupplier & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.season} IN [" & cmbSeason.ItemData(cmbSeason.ListIndex) & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.group_id} IN [" & pGroup & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.tour_id} IN [" & pTour & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.supp_type_desc} IN [" & pSupType & "]"
        frmGrpTxt$ = ""
        
        ReDim param(5)
        If lstSupplier.Selected(0) = True Then
            param(1) = ""
        Else
            param(1) = CStr(pSupplier)
        End If
        If lstTour.Selected(0) = True Then
            param(2) = ""
        Else
            param(2) = CStr(pTour)
        End If
        param(3) = CStr(cmbSeason.ItemData(cmbSeason.ListIndex))
        If lstGroup.Selected(0) = True Then
            param(4) = ""
        Else
            param(4) = CStr(pGroup)
        End If
        param(5) = CStr(pSupType)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        
        'determine correct letter type to transmit
        If opt(0).Value = True Then 'Booking Letter
            rptTitle = "Booking Letter"
            rptName = gRPTDIR & "booking_letter1912.rpt"
        ElseIf opt(1).Value = True Then 'Rebooking letter
            rptTitle = "ReBooking Letter"
            rptName = gRPTDIR & "rebooking_letter1912.rpt"
        ElseIf opt(2).Value = True Then 'Confirmation Letter
            rptTitle = "Confirmation Letter"
            rptName = gRPTDIR & "confirmation_letter1912.rpt"
        ElseIf opt(3).Value = True Then 'Cancellation Letter
            frmTxt$ = frmTxt$ & "AND {tour_message_view.group_allotment} = 0 AND {tour_message_view.prev_requested} > 0 "
            rptTitle = "Cancellation Letter"
            rptName = gRPTDIR & "cancellation_letter1912.rpt"
        Else
            Call MsgBox("Please select a Letter Type.", vbOKOnly + vbExclamation, GetAppTitle)
            Exit Sub
        End If

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())

    Case 1:     'Print letters
'
        'initialise parameter fields
        frmTxt$ = ""
        pSupplier = ""
        pTour = ""
        pGroup = ""
        pSupType = ""

        'loop for all tours
        For i = 1 To lstTour.ListCount - 1
            If lstTour.Selected(i) = True Or lstTour.Selected(0) = True Then
                pTour = pTour & "," & lstTour.ItemData(i)
            End If
        Next i  'go to next Tour
        pTour = mId(pTour, 2, Len(pTour))
        If Len(pTour) < 1 Then
            MsgBox "Please select a valid Tour", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all groups
        For i = 1 To lstGroup.ListCount - 1
            If lstGroup.Selected(i) = True Or lstGroup.Selected(0) = True Then
                pGroup = pGroup & "," & lstGroup.ItemData(i)
            End If
        Next i  'go to next Tour
        pGroup = mId(pGroup, 2, Len(pGroup))
        If Len(pGroup) < 1 Then
            MsgBox "Please select a valid Group", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all supplier types
        For j = 1 To lstSupType.ListCount - 1
            'save as psuptype1 or psuptype2 depending
            'on what type of letter needs to be created.
            'will need to create more than one report
            'run if letters have different formats.
            If lstSupType.Selected(j) = True Or lstSupType.Selected(0) = True Then
                pSupType = pSupType & ",'" & lstSupType.List(j) & "'"
            End If
        Next j  'go to next Supplier Type
        pSupType = mId(pSupType, 2, Len(pSupType))
        If Len(pSupType) < 1 Then
            MsgBox "Please select a valid Supplier Type", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'loop for all suppliers
        For k = 1 To lstSupplier.ListCount - 1
            If lstSupplier.Selected(k) = True Or lstSupplier.Selected(0) = True Then
                pSupplier = pSupplier & "," & lstSupplier.ItemData(k)
            End If
        Next k  'go to next Supplier
        pSupplier = mId(pSupplier, 2, Len(pSupplier))
        If Len(pSupplier) < 1 Then
            MsgBox "Please select a valid Supplier", vbOKOnly, GetAppTitle
            Exit Sub
        End If

        'build selection formula
        frmTxt$ = frmTxt$ & "{tour_message_view.supplier_id} IN [" & pSupplier & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.season} IN [" & cmbSeason.ItemData(cmbSeason.ListIndex) & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.group_id} IN [" & pGroup & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.tour_id} IN [" & pTour & "] AND "
        frmTxt$ = frmTxt$ & "{tour_message_view.supp_type_desc} IN [" & pSupType & "] "

        ReDim param(5)
        If lstSupplier.Selected(0) = True Then
            param(1) = ""
        Else
            param(1) = CStr(pSupplier)
        End If
        If lstTour.Selected(0) = True Then
            param(2) = ""
        Else
            param(2) = CStr(pTour)
        End If
        param(3) = CStr(cmbSeason.ItemData(cmbSeason.ListIndex))
        If lstGroup.Selected(0) = True Then
            param(4) = ""
        Else
            param(4) = CStr(pGroup)
        End If
        param(5) = CStr(pSupType)
        
        'determine correct letter type to transmit
        If opt(0).Value = True Then 'Booking Letter
            rptTitle = "Booking Letter"
            rptName = gRPTDIR & "booking_letter1912.rpt"
        ElseIf opt(1).Value = True Then 'Rebooking letter
            rptTitle = "Rebooking Letter"
            rptName = gRPTDIR & "rebooking_letter1912.rpt"
        ElseIf opt(2).Value = True Then 'Confirmation Letter
            rptTitle = "Confirmation Letter"
            rptName = gRPTDIR & "confirmation_letter1912.rpt"
        ElseIf opt(3).Value = True Then 'Cancellation Letter
            frmTxt$ = frmTxt$ & "{tour_message_view.group_allotment} = 0 AND {tour_message_view.prev_requested} > 0 "
            rptTitle = "Cancellation Letter"
            rptName = gRPTDIR & "cancellation_letter.rpt"
        Else
            Call MsgBox("Please select a Letter Type.", vbOKOnly + vbExclamation, GetAppTitle)
            Exit Sub
        End If

        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
        
        'update previously requested inventory
        'this will have to cycle through all items again!
        If opt2(0).Value = True And _
           (opt(0).Value = True Or opt(1).Value = True) Then
           'if DB update requested and is booking or rebooking letter
            txtSQL$ = "SELECT allotment_id, allotment_date, tour_id, group_ID FROM tour_message_view WHERE "
            txtSQL$ = txtSQL$ & "tour_message_view.supplier_id IN (" & pSupplier & ") AND "
            txtSQL$ = txtSQL$ & "tour_message_view.tour_id IN (" & pTour & ") AND "
            txtSQL$ = txtSQL$ & "tour_message_view.group_id IN (" & pGroup & ") AND "
            txtSQL$ = txtSQL$ & "tour_message_view.supp_type_desc IN (" & pSupType & ")"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                 Do While Not RECSET(0).EOF
                    txtSQL$ = "UPDATE inventory_detail_group "
                    txtSQL$ = txtSQL$ & "SET prev_requested = group_allotment,"
                    txtSQL$ = txtSQL$ & " confirmed = 0"
                    txtSQL$ = txtSQL$ & " WHERE allotment_id = '" & RECSET(0)("allotment_id") & "'"
                    txtSQL$ = txtSQL$ & " AND allotment_date = '" & Format(RECSET(0)("allotment_date"), gDateFmt) & "'"
                    txtSQL$ = txtSQL$ & " AND tour_id = " & RECSET(0)("tour_id")
                    txtSQL$ = txtSQL$ & " AND group_ID = " & RECSET(0)("group_id")
                    If Not (ATTEMPT(1, TRANSACTION, txtSQL$, True) > 0) Then
                        MsgBox "Inventory transmission failed to successfully update records.", vbOKOnly, GetAppTitle
                        Exit Do
                        'print to an error log
                        'do not put msgbox here
                        'flag an error has occured
                        'print msgbox at end to check log
                        'if error flag set
                    End If
                    RECSET(0).MoveNext
                Loop
                MsgBox "Inventory transmission successfully recorded.", vbOKOnly, GetAppTitle
            End If
        ElseIf opt(3).Value = True Then 'if cancellation letter
            'retotal inventory_detail_group iff
            'inventory was previously confirmed.
            'need to actually subtract the amount here
            'from the available inventory_detail record
            'this raises the issue that the remaining
            'inv_Det_group rcds <> inv_detail
        Else
            MsgBox "Process has successfully completed.  No update has been made to the Database.", vbOKOnly, GetAppTitle
        End If

    Case 2:     'Cancel
        Unload Me
    End Select

End Sub
Private Sub Command1_Click()
    Call LoadSupplierList
End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If

End Sub

Private Sub Form_Load()

    Loading = True
'    cmbSeason.clear
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
    
'    lstSupType.clear
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'CONTRACT TYPE' AND id NOT IN (0, 3, 6, 9, 11) ORDER BY description"
    Call LoadBox_wText(lstSupType, txtSQL$, 0, "(All)")
    lstSupType.Selected(0) = True
        
    opt2(1).Value = True
       
    Loading = False
    
    Call InitForm(Me)
    
End Sub


Private Sub cmbSeason_Click()
    txtSQL$ = "SELECT distinct tour_id, description FROM tour WHERE group_id <> 0 AND season = " & cmbSeason.ItemData(cmbSeason.ListIndex) & " ORDER BY description"   'kc TP
    Call LoadBox_wText(lstTour, txtSQL$, 1, "(All)") 'kc TP

    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstGroup_Click()
Dim i As Integer

    If lstGroup.ListIndex = 0 Then
        For i = 1 To lstGroup.ListCount - 1
            lstGroup.Selected(i) = False
        Next i
    ElseIf lstGroup.Selected(lstGroup.ListIndex) = True And lstGroup.Selected(0) = True Then
        lstGroup.Selected(0) = False
    End If
End Sub

Private Sub lstSupplier_Click()
Dim i As Integer

    If lstSupplier.ListIndex = 0 Then
        For i = 1 To lstSupplier.ListCount - 1
            lstSupplier.Selected(i) = False
        Next i
    ElseIf lstSupplier.Selected(lstSupplier.ListIndex) = True And lstSupplier.Selected(0) = True Then
        lstSupplier.Selected(0) = False
    End If
End Sub

Private Sub lstSupType_Click()
Dim i As Integer

    If lstSupType.ListIndex = 0 Then
        For i = 1 To lstSupType.ListCount - 1
            lstSupType.Selected(i) = False
        Next i
    ElseIf lstSupType.Selected(lstSupType.ListIndex) = True And lstSupType.Selected(0) = True Then
        lstSupType.Selected(0) = False
    End If

End Sub

Private Sub lstTour_Click()
Dim searchStr$
Dim i As Integer

    lstGroup.clear
    searchStr$ = ""
    
    If lstTour.ListCount > 1 Then
        If lstTour.ListIndex = 0 Then
            For i = 1 To lstTour.ListCount - 1
                lstTour.Selected(i) = False
            Next i
        ElseIf lstTour.Selected(lstTour.ListIndex) = True And lstTour.Selected(0) = True Then
            lstTour.Selected(0) = False
        End If
    End If
    For i = 1 To lstTour.ListCount - 1
        If lstTour.Selected(i) = True Or lstTour.Selected(0) = True Then
            'if item selected or 'ALL' selected
            searchStr$ = searchStr$ & lstTour.ItemData(i) & ", "
        End If
    Next i
    If Len(searchStr$) < 1 Then Exit Sub
    searchStr$ = mId(searchStr$, 1, Len(searchStr$) - 2)
    
    txtSQL$ = "SELECT distinct group_id, group_desc FROM tour WHERE group_id <> 0 AND tour_id IN (" & searchStr$ & ") ORDER BY group_id"   'kc TP
    Call LoadBox_wText(lstGroup, txtSQL$, 1, "(All)") 'kc TP

    
End Sub
