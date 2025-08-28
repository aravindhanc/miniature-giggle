VERSION 5.00
Begin VB.Form frmCCRoomingList 
   Caption         =   "Captain's Choice Rooming Lists"
   ClientHeight    =   8130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4395
   LinkTopic       =   "Form1"
   ScaleHeight     =   8130
   ScaleWidth      =   4395
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkPastDates 
      Caption         =   "Include Past Tour Series"
      Height          =   375
      Left            =   2160
      TabIndex        =   16
      Top             =   480
      Width           =   2055
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Clear Selections"
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   15
      Top             =   2400
      Width           =   1575
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Select All"
      Height          =   375
      Index           =   0
      Left            =   1560
      TabIndex        =   14
      Top             =   2400
      Width           =   975
   End
   Begin VB.CheckBox chkRelease 
      Caption         =   "Release Final Allotment"
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   6840
      Width           =   2295
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Generate Supplier Messages"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   7320
      Width           =   2775
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Print Report"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   11
      Top             =   7680
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Load Suppliers"
      Height          =   375
      Index           =   2
      Left            =   2520
      TabIndex        =   2
      Top             =   1680
      Width           =   1695
   End
   Begin VB.ComboBox cmbTour 
      Height          =   315
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Width           =   3135
   End
   Begin VB.CheckBox chkStatus 
      Caption         =   "Include Confrimed Over Allotment"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   5
      Top             =   6120
      Value           =   1  'Checked
      Width           =   3735
   End
   Begin VB.CheckBox chkStatus 
      Caption         =   "Include Waitlist"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   5760
      Width           =   3375
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   3240
      TabIndex        =   7
      Top             =   7680
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Run"
      Height          =   375
      Index           =   0
      Left            =   2400
      TabIndex        =   6
      Top             =   7680
      Width           =   735
   End
   Begin VB.ListBox lstSupplier 
      Height          =   2760
      Left            =   240
      Style           =   1  'Checkbox
      TabIndex        =   3
      Top             =   2880
      Width           =   3975
   End
   Begin VB.ComboBox cmbGroup 
      Height          =   315
      Left            =   1080
      TabIndex        =   1
      Top             =   960
      Width           =   3135
   End
   Begin VB.Label lbl 
      Caption         =   "Supplier:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   10
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label lbl 
      Caption         =   "Group:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "Tour:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmCCRoomingList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season

Option Explicit
Dim Loading As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' dc-mod #1541
Dim sKeyword As String
Private Sub chkPastDates_Click()
    If Len(sKeyword) > 0 Then
        cmbTour.Text = sKeyword
    End If
    cmbTour_LostFocus
End Sub
' end

Private Sub btnsel_Click(Index As Integer)
Dim i   As Integer
    
    If lstSupplier.ListCount < 1 Then Exit Sub
    Select Case Index
    Case 0: 'Select All
        For i = 0 To lstSupplier.ListCount - 1
            lstSupplier.Selected(i) = True
        Next i
    Case 1: 'Clear Selections
        For i = 0 To lstSupplier.ListCount - 1
            lstSupplier.Selected(i) = False
        Next i
    End Select
    
End Sub

Private Sub cmd_Click(Index As Integer)
Dim txtSQL$
Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass

    Select Case Index
    Case 0: 'Run Rooming lists
        Screen.MousePointer = vbHourglass
        Call CreateRoomingList
        If chkRelease.Value = vbChecked Then
            Call Release_Rooms
        End If
        Screen.MousePointer = vbDefault
    Case 1: 'Unload Me
        Unload Me
    Case 2: 'List Suppliers
        lstSupplier.clear
        If cmbTour.listIndex < 0 Then
            Call MsgBox("Please select a Tour.", vbOKOnly, "Warning")
            Exit Sub
        End If
        If cmbGroup.listIndex < 0 Then
            Call MsgBox("Please select a Departure Date.", vbOKOnly, "Warning")
            Exit Sub
        End If
        txtSQL$ = "select distinct s.supplier_id, name " & _
                "from package_detail_Supplier_view2_te pds " & _
                "left join supplier s on pds.supplier_id = s.supplier_id " & _
                "where package_id in " & _
                "(select package_id from tour where tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " and group_id = " & cmbGroup.ItemData(cmbGroup.listIndex) & ")" & _
                " and supplier_type in (1,10,12)"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do While Not RECSET(0).EOF
                If Not vb6IsNull(RECSET(0)("name")) Then
                    lstSupplier.AddItem RECSET(0).fields(1).Value
                    lstSupplier.ItemData(lstSupplier.NewIndex) = RECSET(0).fields(0).Value
                End If
                RECSET(0).MoveNext
            Loop
        End If
    End Select
    
    SetMousePointer osp
End Sub

Private Sub Form_Load()
    Dim txtSQL$

    Call InitForm(Me)
    
End Sub


Private Sub cmbTour_Click()
Dim txtSQL$
  cmbGroup.clear
 If Len(cmbTour.List(cmbTour.listIndex)) > 0 Then
    txtSQL$ = "SELECT DISTINCT group_id, group_desc FROM dbo.tour (nolock) WHERE tour_id = " & cmbTour.ItemData(cmbTour.listIndex) & " AND package_id > 0 "
    Call LoadBox(cmbGroup, txtSQL, 0)
 End If
End Sub

Private Sub cmbTour_KeyPress(KeyAscii As Integer)
Dim txtSQL$
If KeyAscii = vbKeyReturn Then
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If
End If

End Sub

Private Sub cmbTour_LostFocus()
Dim txtSQL$
    If Loading Then Exit Sub
    
    If cmbTour.listIndex >= 0 Then Exit Sub
    If Len(Trim(cmbTour.Text)) <= 0 Then Exit Sub
    If IsNumeric(cmbTour.Text) = True Then
        txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE tour_id = " & Val(cmbTour.Text) & " ORDER BY description"
    Else
        ' dc-mod #1541
        sKeyword = cmbTour.Text
        ' end
        If chkPastDates.Value = vbChecked Then
            txtSQL = "SELECT DISTINCT tour_id, description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' ORDER BY description, tour_id"
        Else
            txtSQL = "SELECT DISTINCT tour_id, max(description) as description FROM dbo.tour (nolock) WHERE description like '" & Trim(FixQuote(cmbTour.Text)) & "%' GROUP BY tour_id HAVING MAX(tour_date) >= DateAdd(m, -6, getdate()) ORDER BY description, tour_id"
        End If
    End If
    cmbTour.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        Do Until RECSET(0).EOF
            cmbTour.AddItem RECSET(0)("tour_id") & " - " & RECSET(0)("description")
            cmbTour.ItemData(cmbTour.NewIndex) = RECSET(0)("tour_id")
        RECSET(0).MoveNext
        Loop
        ' dc-mod #1541
        ChooseText_wTourId cmbTour, cmbTour.Text
        ' end
    End If

End Sub

Private Sub CreateRoomingList()
Dim txtSQL$
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subrpt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
Dim i
Dim email As String, subject As String, attach As String
Dim message As String
Dim txtAddress$, txtName$
Dim premsg As String
Dim sup_list As String

frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subrpt(0)

    If cmbTour.listIndex < 0 Then
        Call MsgBox("Please select a Tour.", vbOKOnly, "Warning")
        Exit Sub
    End If
    If cmbGroup.listIndex < 0 Then
        Call MsgBox("Please select a Departure Date.", vbOKOnly, "Warning")
        Exit Sub
    End If
    
    sup_list = "("
    For i = 0 To lstSupplier.ListCount - 1
        If lstSupplier.Selected(i) = True Then
            sup_list = sup_list & lstSupplier.ItemData(i) & ", "
        End If
    Next

    If Len(sup_list) <= 1 Then
        Call MsgBox("Please select a Supplier from the list.", vbOKOnly, "Notice")
        Exit Sub
    End If
    sup_list = Left(sup_list, Len(sup_list) - 2) & ")"
    
                'Create message to supplier
                'email or fax address - use same code as request messages

    txtSQL$ = "SELECT supplier_id,third_party_id, name, " & _
                "case when third_party_id > 0 " & _
                     "then (select reservation_email from supplier where supplier.supplier_id = s.third_party_id) " & _
                     "Else reservation_email " & _
                 "end as reservation_email, " & _
                 "case when third_party_id > 0 " & _
                     "then (select reservation_fax from supplier where supplier.supplier_id = s.third_party_id) " & _
                     "Else reservation_fax " & _
                 "end as reservation_fax, country_id " & _
                 "FROM supplier s " & _
                 "WHERE supplier_id in " & sup_list & _
                 "ORDER BY third_party_id"
    If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
        Do While Not RECSET(3).EOF
                ReDim param(5)
                param(1) = cmbTour.ItemData(cmbTour.listIndex)
                param(2) = cmbGroup.ItemData(cmbGroup.listIndex)
                param(3) = RECSET(3)("supplier_id")
                If chkStatus(0).Value = vbChecked Then
                    param(4) = 1
                Else
                    param(4) = 0
                End If
                If chkStatus(1).Value = vbChecked Then
                    param(5) = 1
                Else
                    param(5) = 0
                End If
             
                rptName = gRPTDIR & "rlist_CC.rpt"
                attach = "CR" & cmbTour.ItemData(cmbTour.listIndex) & "_" & cmbGroup.ItemData(cmbGroup.listIndex) & "_" & RECSET(3)("supplier_id") & "_" & Format(Now(), "dMMMyyyyhhmmss") & ".rtf"
                If Check1.Value = vbChecked Then
                    Call SaveReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt$, subrpt(), email, subject, attach)
                    'KC 12/12/2002 - update inventory_detail with new release_action.
                    
                    'check if same third party.
                    message = ""
                    If Len(Format(RECSET(3)("reservation_email"))) > 1 Then
                        txtAddress$ = "SMTP:" & Format(RECSET(3)("reservation_email"))
                    Else
                        If Not vb6IsNull(RECSET(3)("reservation_fax")) Then
                            txtAddress$ = "fax:@" & RECSET(3)("reservation_fax")
                        End If
                    End If
                    txtName$ = FixQuote(Format(RECSET(3)("name")))
                    subject = "Rooming List for " & RECSET(3)("name")
                     'get user name
                     'get user company
                    'include fax server address
                    txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, a.office_name, a.office_id, a.department_id, department, a.fax, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, fax_address FROM users, company, department_view as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
                    If ATTEMPT(2, QUERY, txtSQL$, True) > 0 Then
                         If Left(txtAddress$, 3) = "fax" Then
                            If Len(RECSET(2)("fax_address")) > 0 Then
                                txtAddress$ = "SMTP:" & RECSET(2)("fax_address")
                                subject = premsg & "Rooming List for " & RECSET(3)("name")
                                message = "::p=high"
                                message = message & vbCr & vbLf & "::Reservation Manager," & Trim(Left(RECSET(3)("name"), 28))
                                message = message & "," & RECSET(3)("reservation_fax")
                            Else
                                message = "<~company=" & RECSET(3)("name") & "><~attention=Reservation Manager><~ref=Rooming List for " & RECSET(3)("name") & "><~sender=" & RECSET(2)("user_name") & ">"
                                message = message & "<~priority=20>"
                            End If
                        End If
                        message = message & vbCr & vbLf & vbCr & vbLf & vbCr & vbLf & "Please find attached " & premsg & "Rooming List for " & RECSET(3)("name")
                        
                        message = message & vbCr & vbLf & vbCr & vbLf & "Thanks & Regards,"
                        message = message & vbCr & vbLf & vbCr & vbLf & RECSET(2)("user_name")
                        message = message & vbCr & vbLf & RECSET(2)("company_name") & vbCr & vbLf & RECSET(2)("department")
                        message = message & vbCr & vbLf & "Phone: " & RECSET(2)("phone")
                        message = message & vbCr & vbLf & "Fax: " & RECSET(2)("fax")
                        message = message & vbCr & vbLf & vbCr & vbLf & RECSET(2)("address_1")
                        If Len(RECSET(2)("address_2")) > 0 Then
                            message = message & vbCr & vbLf & RECSET(2)("address_2")
                        End If
                        If Len(RECSET(2)("address_3")) > 0 Then
                            message = message & vbCr & vbLf & RECSET(2)("address_3")
                        End If
                        message = message & vbCr & vbLf & RECSET(2)("city") & "   " & RECSET(2)("state_name") & "   " & RECSET(2)("zip")
                        'message = message & vbCr & vbLf & RECSET(2)("state_name")
                        message = message & vbCr & vbLf & RECSET(2)("country_name")
                    End If
                    
                    message = FixQuote(message)
                    
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source, attachment_name) Values (" & cmbTour.ItemData(cmbTour.listIndex) & ", " & CDbl(GetId("MESSAGE")) & ", " & lstSupplier.ItemData(lstSupplier.listIndex) & ", convert(datetime,GETDATE(),1), '" & FixQuote(gUSRID) & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & txtName$ & "', '" & txtAddress$ & "', 'T', '" & attach & "')"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        Exit Sub
                    End If
            Else
                Call ViewReport(rptTitle, rptName, frmTxt$, param(), sort(), frmGrpTxt, subrpt())
            End If
            
            RECSET(3).MoveNext
        Loop
    End If

End Sub

Private Sub Release_Rooms()
Dim txtSQL$
Dim sup_list As String
Dim i As Integer    'loop counter

    sup_list = ""
    For i = 0 To lstSupplier.ListCount - 1
        If lstSupplier.Selected(i) = True Then
            sup_list = sup_list & lstSupplier.ItemData(i) & ","
        End If
    Next
    If Len(sup_list) <= 1 Then
        Call MsgBox("Please select a Supplier from the list.", vbOKOnly, "Notice")
        Exit Sub
    End If

                
        txtSQL$ = "exec usp_release_final " & cmbTour.ItemData(cmbTour.listIndex) & ", " & cmbGroup.ItemData(cmbGroup.listIndex) & ", '" & sup_list & "'"
        If ATTEMPT(0, STOREDPROC, txtSQL$, True) > 0 Then
            Call MsgBox("Failed to release Inventory.", vbOKOnly, "Error")
            Exit Sub
        End If

End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub
