VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAddMessage 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Message"
   ClientHeight    =   10650
   ClientLeft      =   1455
   ClientTop       =   885
   ClientWidth     =   11085
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10650
   ScaleWidth      =   11085
   ShowInTaskbar   =   0   'False
   Begin MSFlexGridLib.MSFlexGrid grdAttachment 
      Height          =   1935
      Left            =   120
      TabIndex        =   31
      Top             =   7920
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   3413
      _Version        =   393216
      WordWrap        =   -1  'True
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton cmdCruise 
      Caption         =   "Add Cruise Requests"
      Height          =   375
      Left            =   2280
      TabIndex        =   28
      Top             =   1680
      Width           =   1815
   End
   Begin VB.CommandButton cmdBilling 
      Caption         =   "Add Billing"
      Height          =   375
      Left            =   6360
      TabIndex        =   30
      Top             =   1680
      Width           =   1815
   End
   Begin VB.CommandButton cmdSign 
      Caption         =   "Add Signature"
      Height          =   375
      Left            =   4320
      TabIndex        =   29
      Top             =   1680
      Width           =   1815
   End
   Begin VB.CommandButton cmdHot 
      Caption         =   "Add Hotel Requests"
      Height          =   375
      Left            =   240
      TabIndex        =   27
      Top             =   1680
      Width           =   1815
   End
   Begin VB.OptionButton optview 
      Caption         =   "On Waitlist"
      Height          =   195
      Index           =   2
      Left            =   5400
      TabIndex        =   26
      Top             =   5280
      Width           =   1455
   End
   Begin VB.ComboBox cmbcontact 
      Height          =   315
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   6615
   End
   Begin VB.OptionButton optview 
      Caption         =   "All Services"
      Height          =   195
      Index           =   1
      Left            =   3840
      TabIndex        =   17
      Top             =   5280
      Width           =   1455
   End
   Begin VB.OptionButton optview 
      Caption         =   "To Be Requested"
      Height          =   195
      Index           =   0
      Left            =   2040
      TabIndex        =   16
      Top             =   5280
      Value           =   -1  'True
      Width           =   1935
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "View"
      Height          =   255
      Left            =   10200
      TabIndex        =   20
      Top             =   7560
      Width           =   735
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ref # Info"
      Height          =   1455
      Left            =   7920
      TabIndex        =   8
      Top             =   120
      Width           =   2775
      Begin VB.CheckBox chkAct 
         Alignment       =   1  'Right Justify
         Caption         =   "Active Message:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1080
         Value           =   1  'Checked
         Width           =   1575
      End
      Begin VB.TextBox txtitem 
         Height          =   285
         Index           =   3
         Left            =   720
         TabIndex        =   12
         Tag             =   "recipient_name"
         Text            =   "0"
         Top             =   720
         Width           =   1815
      End
      Begin VB.ComboBox cmbRef 
         Height          =   315
         Left            =   720
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Ref #:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   11
         Top             =   720
         Width           =   495
      End
   End
   Begin VB.ComboBox cmbAdd 
      Height          =   315
      Left            =   960
      TabIndex        =   5
      Text            =   "cmbAdd"
      Top             =   960
      Width           =   6615
   End
   Begin MSComDlg.CommonDialog CMD1 
      Left            =   10080
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton btnAttach 
      Caption         =   "Attachment:"
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   7560
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   11085
      TabIndex        =   23
      Top             =   10035
      Width           =   11085
      Begin VB.CommandButton btnHelp 
         Caption         =   "Help"
         Height          =   375
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   2
         Left            =   6480
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   4
         Left            =   7800
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   120
         Width           =   1095
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdItems 
      Height          =   1935
      Left            =   120
      TabIndex        =   18
      Top             =   5520
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   3413
      _Version        =   393216
      WordWrap        =   -1  'True
      SelectionMode   =   1
      AllowUserResizing=   3
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "To ..."
      Height          =   255
      Index           =   0
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   615
   End
   Begin VB.TextBox txtitem 
      Height          =   285
      Index           =   2
      Left            =   960
      TabIndex        =   1
      Tag             =   "recipient_name"
      Top             =   240
      Width           =   6615
   End
   Begin VB.TextBox txtitem 
      Height          =   285
      Index           =   0
      Left            =   960
      MaxLength       =   100
      TabIndex        =   7
      Tag             =   "message_subject"
      Top             =   1320
      Width           =   6615
   End
   Begin VB.TextBox txtitem 
      BackColor       =   &H00FFFFFF&
      Height          =   3015
      Index           =   1
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   14
      Tag             =   "message_content"
      Top             =   2160
      Width           =   10815
   End
   Begin VB.Label Label1 
      Caption         =   "Contact:"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
   Begin VB.Label lblAttach 
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   1320
      TabIndex        =   24
      Top             =   7560
      Width           =   8775
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Address:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "&Reservation Items"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   15
      Top             =   5280
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Subject:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   6
      Top             =   1320
      Width           =   615
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Find Reference"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   4
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu editmnu 
         Caption         =   "&Copy"
         Index           =   0
         Shortcut        =   ^C
      End
      Begin VB.Menu editmnu 
         Caption         =   "Cu&t"
         Index           =   1
         Shortcut        =   ^X
      End
      Begin VB.Menu editmnu 
         Caption         =   "&Paste"
         Index           =   2
         Shortcut        =   ^V
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "Insert &Res Item"
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Insert Pax List"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Insert Air Item"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmAddMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1463 2013-06-05 Add wording "Hello," for all outgoing message.
' dc-mod #1670 2014-05-13 Add Email Attachments in Messages via the Booking

Option Explicit

'Definitions:
'Me.Tag = trip_id
'lbl(0).Tag = message_source :'B'=Booking; 'P'=Package; 'T'=Tour Series; 'S'=Supplier
'lbl(1).Tag = message_id
'lbl(2).Tag = message_status :'Pending', 'Sent', 'Received'
'btnSel(0).Tag = message_code :1=supplier_id; 2=customer_id; 0=manual entry

Dim Loading As Boolean
Dim third As Integer
Dim trip_source As Integer
Dim contactstat As Byte
Dim item_id() As itemType
Dim total_rooms As Integer
Dim arrFax()
Dim arrEmail()

Private Sub LoadContactDetails(ByVal contactID As String, ByVal defAddress As String, ByVal vMessage_Contact_Id As Integer)
Dim txtSQL$
Dim i As Integer
Dim flag As Integer
Dim arrContacts()
    
    'pgh mod1776 03.02.2006 - This procedure sets up the cmbcontact and cmbAdd boxes
    'with contact details from the supplier or customer.
    cmbAdd.clear
    cmbcontact.clear

    Select Case btnSel(0).Tag
    Case 1:     'Supplier
        txtSQL = "SELECT name, reservation_email, reservation_fax, sales_email, sales_fax, general_email, general_fax, accounts_email, accounts_fax, other_email, other_fax FROM dbo.supplier WHERE supplier_id = " & contactID
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
            arrContacts() = Array("Reservation", "FIT", "Location", "Accounts", "Other")
            txtItem(2).Text = RECSET(1)("name")
            txtItem(2).Tag = contactID
            
            ReDim arrEmail(UBound(arrContacts))
            ReDim arrFax(UBound(arrContacts))
            flag = -1
            For i = 0 To UBound(arrContacts)
                If i = 1 Then
                    arrEmail(i) = "SMTP:" & RECSET(1)("sales_email")
                ElseIf i = 2 Then
                    arrEmail(i) = "SMTP:" & RECSET(1)("general_email")
                Else
                    arrEmail(i) = "SMTP:" & RECSET(1)(LCase(arrContacts(i)) & "_email")
                End If
                If StrComp(arrEmail(i), defAddress, 1) = 0 Then flag = i
                If i = 1 Then
                    arrFax(i) = "fax:@" & RECSET(1)("sales_fax")
                ElseIf i = 2 Then
                    arrFax(i) = "fax:@" & RECSET(1)("general_fax")
                Else
                    arrFax(i) = "fax:@" & RECSET(1)(LCase(arrContacts(i)) & "_fax")
                End If
                If StrComp(arrFax(i), defAddress, 1) = 0 Then flag = i
                If i = 1 Then
                    cmbcontact.AddItem "FIT Reservations"
                ElseIf i = 4 Then
                    cmbcontact.AddItem arrContacts(i) & " Reservations"
                Else
                    cmbcontact.AddItem arrContacts(i) & " Manager"
                End If
            Next i
            cmbcontact.AddItem ""
            cmbcontact.ListIndex = vMessage_Contact_Id
            
            If Len(defAddress) > 0 Then
                If flag >= 0 Then
                    'cmbcontact.ListIndex = flag
                    cmbcontact.ListIndex = vMessage_Contact_Id
                    If UCase(Left(defAddress, 4)) = "SMTP" Then
                        cmbAdd.AddItem arrEmail(flag)
                        cmbAdd.ListIndex = cmbAdd.NewIndex
                        If Len(arrFax(flag)) > 5 Then cmbAdd.AddItem arrFax(flag)
                    Else
                        If Len(arrEmail(flag)) > 5 Then cmbAdd.AddItem arrEmail(flag)
                        cmbAdd.AddItem arrFax(flag)
                        cmbAdd.ListIndex = cmbAdd.NewIndex
                    End If
                Else
                    cmbAdd.AddItem defAddress
                    cmbAdd.ListIndex = cmbAdd.ListCount - 1
                End If
            Else
                For i = 0 To UBound(arrEmail)
                    If Len(arrEmail(i)) > 5 Then
                        cmbAdd.AddItem arrEmail(i)
                        cmbAdd.ListIndex = cmbAdd.NewIndex
                        If Len(arrFax(i)) > 5 Then cmbAdd.AddItem arrFax(i)
                        Exit For
                    ElseIf Len(arrFax(i)) > 5 Then
                        If Len(arrEmail(i)) > 5 Then cmbAdd.AddItem arrEmail(i)
                        cmbAdd.AddItem arrFax(i)
                        cmbAdd.ListIndex = cmbAdd.NewIndex
                        Exit For
                    End If
                Next i
                
                cmbcontact.ListIndex = i
            End If
        End If

    Case 2:     'Customer
        txtSQL = "SELECT isnull(e_mail, '') As email, isnull(fax, '') As fax FROM dbo.customer WHERE customer_id = " & contactID
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
            
            If Len(RECSET(1)("email")) > 0 Then
                cmbAdd.AddItem RECSET(1)("email")
            End If
            If Len(RECSET(1)("fax")) > 0 Then
                cmbAdd.AddItem "fax:@" & RECSET(1)("fax")
            End If
            
            If Len(defAddress) > 0 Then
                cmbAdd.ListIndex = -1
                For i = 0 To cmbAdd.ListCount - 1
                    If StrComp(cmbAdd.List(i), defAddress, 1) = 0 Then
                        cmbAdd.ListIndex = i
                        Exit For
                    End If
                Next i
                If cmbAdd.ListIndex = -1 Then
                    cmbAdd.AddItem defAddress
                    cmbAdd.ListIndex = cmbAdd.ListCount - 1
                End If
            Else
                If cmbAdd.ListCount > 0 Then cmbAdd.ListIndex = 0
            End If
        End If
        
    Case Else:      'Manually Entered Address
        If Len(defAddress) > 0 Then
            cmbAdd.AddItem defAddress
            cmbAdd.ListIndex = cmbAdd.NewIndex
        End If
    
    End Select
End Sub

Private Sub btnAttach_Click()

    CMD1.fileName = ""
    CMD1.DialogTitle = "Attach Document to Message..."
    CMD1.InitDir = "C:\"
    CMD1.Filter = "All Files (*.*)|*.*"
    CMD1.ShowOpen
    If Len(CMD1.fileName) Then
        lblAttach.Caption = CMD1.fileName
    End If
    
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub
Private Sub chkAct_Click()
    If Not Loading Then
        flemnu(2).enabled = True
        btnSel(2).enabled = True
    End If
End Sub
Private Sub cmbAdd_Change()
    If Not Loading Then
        flemnu(2).enabled = True
        btnSel(2).enabled = True
    End If
End Sub
Private Sub cmbAdd_Click()
    If Not Loading Then
        flemnu(2).enabled = True
        btnSel(2).enabled = True
    End If
End Sub
Private Sub cmbcontact_Click()
 If Loading Then Exit Sub
 Dim txtSQL$

    flemnu(2).enabled = True
    btnSel(2).enabled = True
    
    cmbAdd.clear
    If cmbcontact.ListIndex < cmbcontact.ListCount - 1 Then
        If Len(arrEmail(cmbcontact.ListIndex)) > 5 Then cmbAdd.AddItem arrEmail(cmbcontact.ListIndex)
        If Len(arrFax(cmbcontact.ListIndex)) > 5 Then cmbAdd.AddItem arrFax(cmbcontact.ListIndex)
        
        If cmbAdd.ListCount > 0 Then
            cmbAdd.ListIndex = 0
        Else
            Call MsgBox("No Email/Fax Address. Please select another contact.", vbOKOnly, GetAppTitle)
        End If
    End If
End Sub
Private Sub cmbRef_Change()
    If Not Loading Then
        btnSel(2).enabled = True
        flemnu(2).enabled = True
    End If
End Sub
Private Sub cmbRef_Click()
    Select Case cmbRef.ListIndex
    Case 0:
        lbl(0).Tag = "B"
    Case 1:
        lbl(0).Tag = "P"
    Case 2:
        lbl(0).Tag = "T"
    Case 3:
        lbl(0).Tag = "S"
    End Select
End Sub

Private Sub cmdBilling_Click()
Dim txtSQL As String

If IsNumeric(txtItem(2).Tag) Then
    If gOffID <> 18 And gOffID <> 19 Then
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf
        
        If gOffID = 14 Then
            'Topdeck Office
            txtItem(1).Text = txtItem(1).Text & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Topdeck Tours Pty Ltd, PO Box 10306, Adelaide Street, BRISBANE QLD 4000 AUSTRALIA or email to accounts@topdeck.travel or fax to +61 7 3041 8199."
        Else
            txtItem(1).Text = txtItem(1).Text & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Australian Pacific Touring Pty Ltd, PO Box 850, MOORABBIN VIC 3189 AUSTRALIA or email to accpay@aptouring.com.au or fax to +61 3 8526 1780."
        End If
        
        txtItem(1).Text = txtItem(1).Text & "  Please note: any amendments to this advice (additional bookings or cancellations) should also be provided with your invoice."
    End If
Else
    Call MsgBox("A supplier must be selected.", vbOKOnly, GetAppTitle)
End If
    
End Sub

Private Sub cmdCruise_Click()
Dim txtSQL$
Dim rcds&
    txtSQL$ = "select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.cruise_comments as pax_description" & _
                " from dbo.pax_list (nolock) as pl " & _
                " where pl.trip_id = " & Me.Tag & _
                " and len(pl.cruise_comments) > 0 " & _
                " order by trip_id, pax_id"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If Not (rcds& < 0) Then
        If rcds& <> 0 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf
            Do While Not RECSET(0).EOF
                txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(0)("pax_description") & " - " & RECSET(0)("pax_name")
                RECSET(0).MoveNext
            Loop
        Else
            Call MsgBox("No passenger cruise request details.", vbOKOnly, GetAppTitle)
        End If
    Else
        Call MsgBox("Error retrieving passenger cruise request details.", vbOKOnly, GetAppTitle)
    End If
End Sub

Private Sub cmdHot_Click()
Dim txtSQL$
Dim rcds&
    txtSQL$ = "select prv.trip_id, prv.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, prv.description as pax_description, 1 as pax_description_type" & _
                " from dbo.udf_pax_request_view1(" & Me.Tag & ") as prv " & _
                " left join dbo.pax_list (nolock) as pl on prv.trip_id = pl.trip_id " & _
                                                    " and prv.pax_id = pl.pax_id " & _
                " where prv.Type = 2 " & _
                " UNION " & _
                "select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.hotel_comments as pax_description, 2 as pax_description_type" & _
                " from dbo.pax_list (nolock) as pl " & _
                " where pl.trip_id = " & Me.Tag & _
                " and len(pl.hotel_comments) > 0 " & _
                " order by trip_id, pax_id, pax_description_type"
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If Not (rcds& < 0) Then
        If rcds& <> 0 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf
            Do While Not RECSET(0).EOF
                txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(0)("pax_description") & " - " & RECSET(0)("pax_name")
                RECSET(0).MoveNext
            Loop
        Else
            Call MsgBox("No passenger hotel request details.", vbOKOnly, GetAppTitle)
        End If
    Else
        Call MsgBox("Error retrieving passenger hotel request details.", vbOKOnly, GetAppTitle)
    End If
End Sub

Private Sub cmdSign_Click()
Dim txtSQL$

    'get user name
    'get user company
    txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, office_name, a.department_id, department, a.fax, email, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, users.office_id FROM users, company, department_view as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
    If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & "Please confirm."
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & vbCr & vbLf & "Thanks & regards" & vbCr & vbLf & vbCr & vbLf & RECSET(1)("user_name")
        'Connections (display office name)
        If RECSET(1)("office_id") = 14 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("office_name") & vbCr & vbLf & RECSET(1)("department")
        ElseIf RECSET(1)("office_id") = 8 And (RECSET(1)("department_id") = 57 Or RECSET(1)("department_id") = 59) Then  'Top Deck Travel
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & "Top Deck Travel" & vbCr & vbLf & RECSET(1)("department")
        ElseIf RECSET(1)("office_id") = 3 And (RECSET(1)("department_id") = 58) Then   'Billy Can/Sahara
            txtItem(1) = txtItem(1) & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(1)("department")
        ElseIf RECSET(1)("office_id") = 18 Then
            txtItem(1) = txtItem(1) & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(1)("department")
        ElseIf RECSET(1)("office_id") = 19 Then
            txtItem(1) = txtItem(1) & vbCr & vbLf & "GW Travel Limited" & vbCr & vbLf & RECSET(1)("department")
        Else
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("company_name") & vbCr & vbLf & RECSET(1)("department")
        End If
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & "Phone: " & RECSET(1)("phone")
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & "Fax: " & RECSET(1)("fax")
        'KC 20/5/2003 - include email for Kangaroo Island
        If RECSET(1)("office_id") = 13 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & "Email:  " & RECSET(1)("email")
        End If
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & vbCr & vbLf & RECSET(1)("address_1")
        If Len(RECSET(1)("address_2")) > 0 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("address_2")
        End If
        If Len(RECSET(1)("address_3")) > 0 Then
            txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("address_3")
        End If
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("city") & "   " & RECSET(1)("state_name") & "   " & RECSET(1)("zip")
        'txtitem(1).Text = txtitem(1).Text & vbCr & vbLf & RECSET(1)("state_name")
        txtItem(1).Text = txtItem(1).Text & vbCr & vbLf & RECSET(1)("country_name")
    End If

End Sub

Private Sub cmdView_Click()
Dim Scr_hDC As Long
Dim StartDoc As Long
Dim msg As String
Dim AttachDir As String
      
Const SE_ERR_FNF = 2&
Const SE_ERR_PNF = 3&
Const SE_ERR_ACCESSDENIED = 5&
Const SE_ERR_OOM = 8&
Const SE_ERR_DLLNOTFOUND = 32&
Const SE_ERR_SHARE = 26&
Const SE_ERR_ASSOCINCOMPLETE = 27&
Const SE_ERR_DDETIMEOUT = 28&
Const SE_ERR_DDEFAIL = 29&
Const SE_ERR_DDEBUSY = 30&
Const SE_ERR_NOASSOC = 31&
Const ERROR_BAD_FORMAT = 11&
Const SW_SHOWNORMAL = 1

    ' dc-mod #1670
    If grdAttachment.RowData(grdAttachment.row) <> 0 Then
        Dim txtSQL$
        Dim txtFileLoc$
        txtSQL$ = "SELECT document_name, document_content FROM dbo.message_content_view (nolock) WHERE message_id = " & grdAttachment.RowData(grdAttachment.row) & " AND id = " & grdAttachment.TextMatrix(grdAttachment.row, 1)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtFileLoc$ = gATTACHDIR & RECSET(0)("document_name")
            BlobToFile RECSET(0)("document_content"), txtFileLoc$, RECSET(0)("document_content").ActualSize
            lblAttach.Caption = RECSET(0)("document_name")
        End If
    End If
    ' end
 
    If Len(lblAttach.Caption) <= 0 Then Exit Sub
    
    Scr_hDC = GetDesktopWindow()
    StartDoc = ShellExecute(Scr_hDC, "Open", gATTACHDIR & lblAttach.Caption, "", "C:\", SW_SHOWNORMAL)
    Do While StartDoc = 0
        DoEvents
    Loop
        
    If StartDoc <= 32 Then              'There was an error
        Select Case StartDoc
        Case SE_ERR_FNF
            msg = "File not found"
        Case SE_ERR_PNF
            msg = "Path not found"
        Case SE_ERR_ACCESSDENIED
            msg = "Access denied"
        Case SE_ERR_OOM
            msg = "Out of memory"
        Case SE_ERR_DLLNOTFOUND
            msg = "DLL not found"
        Case SE_ERR_SHARE
            msg = "A sharing violation occurred"
        Case SE_ERR_ASSOCINCOMPLETE
            msg = "Incomplete or invalid file association"
        Case SE_ERR_DDETIMEOUT
            msg = "DDE Time out"
        Case SE_ERR_DDEFAIL
            msg = "DDE transaction failed"
        Case SE_ERR_DDEBUSY
            msg = "DDE busy"
        Case SE_ERR_NOASSOC
            msg = "No association for file extension"
        Case ERROR_BAD_FORMAT
            msg = "Invalid EXE file or error in EXE image"
        Case Else
            msg = "Unknown error"
        End Select
        Call MsgBox(msg, vbExclamation, GetAppTitle)
    End If
    
End Sub

Private Sub editmnu_Click(Index As Integer)
    
    Select Case Index
    Case 0:         'copy
        Clipboard.clear
        Clipboard.SetText txtItem(1).SelText
    Case 1:         'cut
        Clipboard.clear
        Clipboard.SetText txtItem(1).SelText
        txtItem(1).SelText = ""
    Case 2:         'paste
        txtItem(1).SelText = Clipboard.GetText()
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim attachName As String
Dim i As Integer
Dim eml$, fax$, act$
Dim txtAddress$
Dim message As String
Dim msg_attention As String
Dim contactID As Integer

    gSAVEAS = False
    
    Select Case Index
    Case 0:     'Find reference
        gCHANGE = False
        LoadVBForm frmFindRefSel
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            txtItem(2).Text = frmFindRefSel.grdRef.TextMatrix(frmFindRefSel.grdRef.row, 1)
            txtItem(2).Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            If frmFindRefSel.optRef(0).Value = True Then    'Customer
                btnSel(0).Tag = 2
            Else    'Supplier
                btnSel(0).Tag = 1
            End If
            LoadContactDetails txtItem(2).Tag, "", 0
            flemnu(2).enabled = True
            btnSel(2).enabled = True
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
        
    Case 2:  'save
        If Len(Trim$(txtItem(0).Text)) < 1 And Len(Trim$(txtItem(1).Text)) < 1 Then
            Call MsgBox("You must enter a subject or message.", vbInformation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim$(cmbAdd.Text)) < 2 Then
            Call MsgBox("Address must be filled out.", vbInformation, GetAppTitle)
            Exit Sub
        End If
        
        If IsNumeric(txtItem(3).Text) Then
            If txtItem(3).Text <= 0 Then
                Call MsgBox("The Ref # must be greater than 0.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("A number must be entered for the Ref #.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If chkAct.Value = 1 Then
            act$ = "O"
        Else
            act$ = ""
        End If
        
        'pgh mod 1776 01.02.2006
        If lblAttach.Tag <> lblAttach.Caption Then  'Attachment has been added/updated
            If Len(lblAttach.Tag) > 0 Then  'Attachment changed. Delete old attachment.
                If frmMessage.FileExists(gATTACHDIR & lblAttach.Tag) Then
                    Kill gATTACHDIR & lblAttach.Tag
                End If
            End If
            attachName = Right(lblAttach.Caption, Len(lblAttach.Caption) - InStr(lblAttach.Caption, "."))
            attachName = GetId("MSG_ATTACH") & "." & attachName
            FileCopy lblAttach.Caption, gATTACHDIR & attachName
        Else
            attachName = lblAttach.Caption
        End If
        
        msg_attention = ""
        contactID = 0
        If lbl(0).Tag = "S" Then            'Message is for a supplier
            contactID = 0   'Default to Reservations Manager Title
            txtSQL$ = "select general_title, sales_title, reservation_title, accounts_title, other_title from dbo.supplier where supplier_id = " & Val(Me.Tag)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If cmbcontact.ListIndex = 0 Then    'Reservations
                    If Trim(RECSET(0)("reservation_title")) <> "" Then
                        msg_attention = Trim(RECSET(0)("reservation_title"))
                    End If
                    contactID = 0
                ElseIf cmbcontact.ListIndex = 1 Then    'FIT
                    If Trim(RECSET(0)("sales_title")) <> "" Then
                        msg_attention = Trim(RECSET(0)("sales_title"))
                    End If
                    contactID = 1
                ElseIf cmbcontact.ListIndex = 2 Then    'Location
                    If Trim(RECSET(0)("general_title")) <> "" Then
                        msg_attention = Trim(RECSET(0)("general_title"))
                    End If
                    contactID = 2
                ElseIf cmbcontact.ListIndex = 3 Then    'Accounts
                    If Trim(RECSET(0)("accounts_title")) <> "" Then
                        msg_attention = Trim(RECSET(0)("accounts_title"))
                    End If
                    contactID = 3
                ElseIf cmbcontact.ListIndex = 4 Then    'Other
                    If Trim(RECSET(0)("other_title")) <> "" Then
                        msg_attention = Trim(RECSET(0)("other_title"))
                    End If
                    contactID = 4
                End If
            End If
        End If
        If Trim(msg_attention) = "" Then
            msg_attention = Trim(cmbcontact.List(cmbcontact.ListIndex))
        End If
        
        'KC Mod 1458 5/5/04
        'Cater for FaxMaker
        txtSQL$ = "SELECT fax_address, department_id FROM users LEFT JOIN office ON users.office_id = office.office_id WHERE usr_id = '" & FixQuote(gUSRID) & "'"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtAddress$ = cmbAdd.Text
            If Left(cmbAdd.Text, 5) = "fax:@" Then
                If Len(RECSET(0)("fax_address")) > 0 Then
                    txtAddress$ = "SMTP:" & RECSET(0)("fax_address")
                    If Left(txtItem(1).Text, 2) <> "::" Then    'Fax information doesn't already exist
                        message = "::p=high"
                        'pgh mod1860 - Add Topdeck Letterhead for Topdeck users
                        If RECSET(0)("department_id") = 57 Or RECSET(0)("department_id") = 59 Or RECSET(0)("department_id") = 61 Then
                            message = message & ",c=topdeckcover"
                        End If
                        
                        message = message & vbCrLf & ":: " & Left(msg_attention, 28) & "," & FixQuote(Trim(Left(txtItem(2).Text, 28)))
                        If Left(cmbAdd.Text, 5) = "fax:@" Then
                            message = message & "," & FixPhone(Right(cmbAdd.Text, Len(cmbAdd.Text) - 5))
                        End If
                        message = message & vbCrLf & vbCrLf
                    End If
                Else
                    txtAddress$ = cmbAdd.Text
                    message = "<~company=" & txtItem(2).Text & ">"
                    message = message & "<~attention=" & msg_attention & ">"
                    message = message & "<~ref=" & txtItem(0).Text & " >"
                    message = message & "<~sender=" & FixQuote(gUSRID) & ">"
                    message = message & "<~priority=20>" & vbCrLf & vbCrLf
                End If
            End If
        Else
            If Left(cmbAdd.Text, 5) = "fax:@" Then
                txtAddress$ = cmbAdd.Text
                message = "<~company=" & txtItem(2).Text & ">"
                message = message & "<~attention=" & msg_attention & ">"
                message = message & "<~ref=" & txtItem(0).Text & " >"
                message = message & "<~sender=" & FixQuote(gUSRID) & ">"
                message = message & "<~priority=20>" & vbCrLf & vbCrLf
            End If
        End If
        message = message & FixQuote(txtItem(1).Text)
        gDB.BeginTrans
        If gMODIFY Then
            txtSQL$ = "UPDATE message SET trip_id = " & Val(txtItem(3).Text) & _
                ", message_code = " & Val(btnSel(0).Tag) & _
                ", message_status = '" & lbl(2).Tag & _
                "', message_subject = '" & FixQuote(txtItem(0).Text) & _
                "', message_content = '" & message & _
                "', supplier_id = " & Val(txtItem(2).Tag) & _
                ", recipient_name = '" & FixQuote(txtItem(2).Text) & _
                "', recipient_address = '" & txtAddress$ & _
                "', attachment_name = '" & attachName & _
                "', message_type = '" & act$ & _
                "', message_contact_id = " & contactID & _
                " WHERE message_id = " & lbl(1).Tag
        Else
            txtSQL$ = "INSERT INTO message (trip_id, message_id, " & _
                "message_code, creation_date, date_sent, " & _
                "message_status, usr_id, message_subject, " & _
                "message_content, supplier_id, recipient_name, " & _
                "recipient_address, attachment_name, " & _
                "message_source, message_type, message_contact_id) VALUES ("
            txtSQL$ = txtSQL$ & _
                txtItem(3).Text & ", " & _
                CDbl(GetId("MESSAGE")) & ", " & _
                Val(btnSel(0).Tag) & _
                ", GETDATE(), NULL, '" & _
                lbl(2).Tag & "', '" & _
                FixQuote(gUSRID) & "', '" & _
                FixQuote(txtItem(0).Text) & "', '" & _
                FixQuote(message) & "', " & _
                Val(txtItem(2).Tag) & ", '" & _
                FixQuote(txtItem(2).Text) & "', '" & _
                FixQuote(txtAddress$) & "', '" & _
                attachName & "', '" & _
                lbl(0).Tag & "', '" & act$ & "', " & contactID & ")"
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Exit Sub
        End If
        
        For i = 1 To UBound(item_id)
            If (item_id(i).cstat = "RF" Or item_id(i).cstat = "D") And grdItems.RowData(i) = -1 And trip_source <> 1 Then
                txtSQL$ = "UPDATE fit_trip_detail_supplier " & _
                    "SET cstat = 'SF' WHERE " & _
                    "trip_id = " & txtItem(3).Text & _
                    " AND detail_date = '" & item_id(i).detail_date & _
                    "' AND package_id = " & item_id(i).package_id & _
                    " AND contract_id = " & item_id(i).contract_id & _
                    " AND supplier_type = " & item_id(i).supplier_type & _
                    " AND supplier_id = " & item_id(i).supplier_id & _
                    " AND guest_config_id = " & item_id(i).guest_config_id & _
                    " AND room_type_id = " & item_id(i).room_type_id & _
                    " AND code1 = " & item_id(i).code1
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
           
            ElseIf item_id(i).cstat = "R" And grdItems.RowData(i) = -1 And trip_source <> 1 Then
                txtSQL$ = "UPDATE fit_trip_detail_supplier " & _
                    "SET cstat = 'C' WHERE " & _
                    "trip_id = " & txtItem(3).Text & _
                    " AND detail_date = '" & item_id(i).detail_date & _
                    "' AND package_id = " & item_id(i).package_id & _
                    " AND contract_id = " & item_id(i).contract_id & _
                    " AND supplier_type = " & item_id(i).supplier_type & _
                    " AND supplier_id = " & item_id(i).supplier_id & _
                    " AND guest_config_id = " & item_id(i).guest_config_id & _
                    " AND room_type_id = " & item_id(i).room_type_id & _
                    " AND code1 = " & item_id(i).code1
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If
            
        Next i
                
        gDB.CommitTrans
        gCHANGE = True
        Call MsgBox("Your data has been successfully Saved.", vbOKOnly + vbInformation, GetAppTitle)
        Unload Me
        
    Case 4:   'cancel
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim eml$, fax$, cont$
Dim i   As Integer
Dim flag As Integer
Dim contstat As Integer
Dim arrContacts()

    If Loading Then
        Select Case lbl(0).Tag
        Case "B":     'Reservations
            cmbRef.ListIndex = 0
            grdItems.enabled = True
            lbl(0).enabled = True
            Call LoadResItems
            
        Case "P":     'Packages
            cmbRef.ListIndex = 1
            grdItems.enabled = False
            lbl(0).enabled = False
            
        Case "T":   'Tour Series
            cmbRef.ListIndex = 2
            grdItems.enabled = False
            lbl(0).enabled = False
            
        Case "S":   'Supplier
            cmbRef.ListIndex = 3
            grdItems.enabled = True
            lbl(0).enabled = True
            optView(2).Value = True
            Call LoadResItemsSupp
            
        End Select
            
        If gMODIFY Then     'Load Exisiting Message Details
            cmdView.Visible = True
            flag = 0
            
            For i = 0 To txtItem.count - 1
                txtItem(i).Text = ""
            Next i
            cmbAdd.clear
            cmbcontact.clear
            
            txtSQL$ = "SELECT message_subject, isnull(message_content, '') [message_content], name, recipient_address, supplier_id, message_type, message_code, message_status, attachment_name, email, fax, message_contact_id FROM dbo.message_view WHERE trip_id = " & Me.Tag & " and message_id = " & lbl(1).Tag & ""
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                
                txtItem(0).Text = RECSET(0)("message_subject")  'Subject
                txtItem(1).Text = RECSET(0)("message_content")  'Content
                txtItem(2).Text = RECSET(0)("name")  'Contact Name
                txtItem(2).Tag = RECSET(0)("supplier_id")
                txtItem(3).Text = Me.Tag
                lblAttach.Caption = Format(RECSET(0)("attachment_name"))
                lblAttach.Tag = Format(RECSET(0)("attachment_name"))    'Used to check if attchment has been changed
                btnSel(0).Tag = RECSET(0)("message_code")
                lbl(2).Tag = RECSET(0)("message_status")
                If RECSET(0)("message_type") = "O" Then
                    chkAct.Value = 1
                Else
                    chkAct.Value = 0
                End If
                
                ' dc-mod #1670
                Dim txtGridCol$
                txtSQL$ = "SELECT      0 as [ID], " & _
                            "          0 [document_id], " & _
                            "          attachment_name [document] " & _
                            "FROM message_view " & _
                            "WHERE trip_id = " & Me.Tag & " AND message_id = " & lbl(1).Tag & " AND attachment_name <> '' " & _
                            "UNION ALL " & _
                            "SELECT     message_id as [ID], " & _
                            "           id [document_id], " & _
                            "           document_name [document] " & _
                            "FROM message_content_view (nolock) " & _
                            "WHERE message_id = " & lbl(1).Tag
                            
                txtGridCol$ = "Id" & vbTab & _
                              "Document" & vbTab & _
                              "Description"
            
                Call CLEARGrid(grdAttachment, txtGridCol$)
                Call LoadGrid(grdAttachment, txtSQL$, txtGridCol$)
                ' end
                
                LoadContactDetails RECSET(0)("supplier_id"), RECSET(0)("recipient_address"), RECSET(0)("message_contact_id")
            End If
        Else
            cmdView.Visible = False
            lbl(2).Tag = "Pending"
            If lbl(0).Tag = "S" Then
                txtItem(3).Text = Me.Tag
                btnSel(0).Tag = 1
                LoadContactDetails Me.Tag, "", 0
                txtItem(0).Text = "RE: " & "Supplier: " & Me.Tag
                txtItem(1).Text = "Please increase allotment by " & vbCr & vbLf
            Else
                btnSel(0).Tag = 0
                'KC F164, 7 Oct 2009
                'Include reservation number in message
                'dc-mod #1463
                txtItem(1).Text = "Hello," & vbCrLf & vbCrLf & "Reference: " & Me.Tag & vbCr & vbLf
            End If
        End If
        Loading = False
    End If

End Sub

Private Sub Form_Load()
    
    Loading = True

    'setup menu/buttons
    flemnu(2).enabled = False
    btnSel(2).enabled = False
   
    trip_source = 0
    
    grdItems.Cols = 8
    grdItems.ColWidth(0) = 0
    grdItems.ColWidth(1) = 750
    grdItems.TextMatrix(0, 1) = "Res#"
    grdItems.ColWidth(2) = 1200
    grdItems.TextMatrix(0, 2) = "Date"
    grdItems.ColWidth(3) = 5000
    grdItems.TextMatrix(0, 3) = "Service"
    grdItems.ColAlignment(3) = 1
    grdItems.ColWidth(4) = 750
    grdItems.TextMatrix(0, 4) = "Qty"
    grdItems.ColWidth(5) = 750
    grdItems.TextMatrix(0, 5) = "Days/Nts"
    grdItems.ColWidth(6) = 750
    grdItems.TextMatrix(0, 5) = "Status"
    grdItems.ColWidth(7) = 750
    grdItems.TextMatrix(0, 5) = "Comm Stat"
            
    cmbAdd.clear
    cmbRef.clear
    cmbRef.AddItem "Reservation", 0
    cmbRef.AddItem "Package", 1
    cmbRef.AddItem "Tour Series", 2
    cmbRef.AddItem "Supplier", 3
    cmbRef.ListIndex = 0
    
    grdAttachment.Cols = 3
    grdAttachment.ColWidth(0) = 100
    grdAttachment.ColWidth(1) = 500
    grdAttachment.ColWidth(2) = 3500

    ReDim item_id(0)
    
End Sub
Private Sub grdItems_DblClick()
    Call optmnu_Click(0)
End Sub
Private Sub grdItems_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu mnu(2)
    End If
End Sub
Private Sub lblAttach_Change()
    If Not Loading Then
        flemnu(2).enabled = True
        btnSel(2).enabled = True
    End If
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$, pax_names$, msg$, sair$
Dim i As Integer
Dim eml$, fax$
Dim Status As String

    Select Case Index
    Case 0:     'Insert Res Item
        If grdItems.row > 0 And UBound(item_id) > 0 Then
            If item_id(grdItems.row).supplier_type = 9 Then 'Air
                txtSQL$ = "Select trip_air.trip_id, trip_air.pnr, airport_1.air_code + '/' + airport_2.air_code as airports,"
                txtSQL$ = txtSQL$ & " airline_code, CONVERT(char(4),flight_no) as flight, departure_date, departure_time,"
                txtSQL$ = txtSQL$ & " arrival_date , arrival_time, trip_air.comments, class_of_service, status, no_seats"
                txtSQL$ = txtSQL$ & " From trip_air LEFT JOIN supplier_air ON trip_air.supplier_id = supplier_air.supplier_id"
                txtSQL$ = txtSQL$ & " LEFT JOIN airport as airport_1 ON (airport_1.airport_id = trip_air.originating_airport_id)"
                txtSQL$ = txtSQL$ & " LEFT JOIN airport as airport_2 ON (airport_2.airport_id = trip_air.destination_airport_id)"
                txtSQL$ = txtSQL$ & " INNER JOIN fit_trip_supplier_view ON (trip_air.trip_id = fit_trip_supplier_view.trip_id AND trip_air.pnr = fit_trip_supplier_view.pool_code) "
                txtSQL$ = txtSQL$ & " WHERE trip_air.trip_id = " & Me.Tag & " AND pool_code = '" & item_id(grdItems.row).allot_id & "'"
                txtSQL$ = txtSQL$ & " ORDER BY departure_date, CONVERT(datetime, departure_time)"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    sair$ = ""
                    Do While RECSET(1).EOF = False
                        sair$ = sair$ & "Dep: " & Format(RECSET(1)("departure_date"), "d MMM yy") & " " & RECSET(1)("departure_time") & "   " & RECSET(1)("airline_code") & "-" & RECSET(1)("flight") & "   " & RECSET(1)("airports") & "  Arr: " & Format(RECSET(1)("arrival_date"), "d MMM yy") & " " & RECSET(1)("arrival_time") & "   Seats #:" & RECSET(1)("no_seats") & vbCrLf
                        RECSET(1).MoveNext
                    Loop
                End If
            Else
                pax_names = ""
                txtSQL$ = "SELECT DISTINCT pax_id, pax_name, pax_type_desc, discount_card_no FROM dbo.fit_room_item_view (nolock) WHERE trip_id = " & Me.Tag   'AND detail_date >= '" & grdItems.TextMatrix(grdItems.Row, 1) & "' AND detail_date < '" & DateAdd("d", 1, Format(grdItems.TextMatrix(grdItems.Row, 1))) & "'"
                txtSQL$ = txtSQL$ & " AND detail_date = '" & item_id(grdItems.row).detail_date & "'"
                txtSQL$ = txtSQL$ & " AND package_id = " & item_id(grdItems.row).package_id
                txtSQL$ = txtSQL$ & " AND contract_id = " & item_id(grdItems.row).contract_id
                txtSQL$ = txtSQL$ & " AND supplier_code = " & item_id(grdItems.row).supplier_type
                txtSQL$ = txtSQL$ & " AND supplier_id = " & item_id(grdItems.row).supplier_id
                txtSQL$ = txtSQL$ & " AND guest_config_id = " & item_id(grdItems.row).guest_config_id
                txtSQL$ = txtSQL$ & " AND room_type_id = " & item_id(grdItems.row).room_type_id
                txtSQL$ = txtSQL$ & " AND code1 = " & item_id(grdItems.row).code1
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    i = 0
                    Do Until RECSET(0).EOF
                        i = i + 1
                        If i = 1 Then
                            pax_names = Format(RECSET(0)("pax_name")) & " (" & RECSET(0)("pax_type_desc") & ")"
                        Else
                            pax_names = pax_names & " / " & Format(RECSET(0)("pax_name")) & " (" & RECSET(0)("pax_type_desc") & ")"
                        End If
                        'Show Pensioner/Senior Card#
                        'Supplier# 203 (TT-Line Company Pty Ltd) or # 2703 (Queensland Rail)
                        'Department is either Tour Services (# 16) or Documentation (# 5)
                        If Trim(RECSET(0)("discount_card_no")) <> "" And (CInt(item_id(grdItems.row).supplier_id) = 203 Or CInt(item_id(grdItems.row).supplier_id) = 2703) And (CInt(item_id(grdItems.row).department_id) = 5 Or CInt(item_id(grdItems.row).department_id) = 16) Then
                            pax_names = pax_names & "# " & Trim(RECSET(0)("discount_card_no"))
                        End If
                        RECSET(0).MoveNext
                    Loop
                End If
            End If
            
            If item_id(grdItems.row).pool_quantity = 3 Then    'Cancelled
                Status = "Please cancel - "
            ElseIf item_id(grdItems.row).pool_quantity = 0 Then
                Status = "Please book - "
            End If
            Select Case item_id(grdItems.row).supplier_type
            Case 1, 10, 12:       ' hotel
                If item_id(grdItems.row).share_id <> 0 Then
                    txtItem(1).Text = txtItem(1).Text & vbCrLf & Status & "IN " & Format(grdItems.TextArray(grdItems.row * grdItems.Cols + 2), "mmm d") & " OUT " & Format(DateAdd("d", grdItems.TextMatrix(grdItems.row, 5), grdItems.TextArray(grdItems.row * grdItems.Cols + 2)), "mmm d yyyy") & " for " & grdItems.TextMatrix(grdItems.row, 5) & " Night(s) - " & grdItems.TextArray(grdItems.row * grdItems.Cols + 4) & " Passenger(s) " & Replace(grdItems.TextArray(grdItems.row * grdItems.Cols + 3), "(0.00)", "") & ""
                    If Len(pax_names) > 0 Then
                        txtItem(1).Text = txtItem(1).Text & " for " & pax_names
                    End If
                Else
                    txtItem(1).Text = txtItem(1).Text & vbCrLf & Status & "IN " & Format(grdItems.TextArray(grdItems.row * grdItems.Cols + 2), "mmm d") & " OUT " & Format(DateAdd("d", grdItems.TextMatrix(grdItems.row, 5), grdItems.TextArray(grdItems.row * grdItems.Cols + 2)), "mmm d yyyy") & " for " & grdItems.TextMatrix(grdItems.row, 5) & " Night(s) - " & grdItems.TextArray(grdItems.row * grdItems.Cols + 4) & " Room(s) " & Replace(grdItems.TextArray(grdItems.row * grdItems.Cols + 3), "(0.00)", "") & ""
                    If Len(pax_names) > 0 Then
                        txtItem(1).Text = txtItem(1).Text & " for " & pax_names
                    End If
                End If
            Case 8:     ' foreign operator
                txtItem(1).Text = txtItem(1).Text & vbCrLf & Status & "IN " & Format(grdItems.TextArray(grdItems.row * grdItems.Cols + 2), "mmm d") & " OUT " & Format(DateAdd("d", grdItems.TextMatrix(grdItems.row, 5), grdItems.TextArray(grdItems.row * grdItems.Cols + 2)), "mmm d yyyy") & " for " & grdItems.TextMatrix(grdItems.row, 5) & " Night(s) - " & grdItems.TextArray(grdItems.row * grdItems.Cols + 4) & " Passenger(s) " & Replace(grdItems.TextArray(grdItems.row * grdItems.Cols + 3), "(0.00)", "") & ""
                If Len(pax_names) > 0 Then
                    txtItem(1).Text = txtItem(1).Text & " for " & pax_names
                End If
            Case 2, 3, 4:
                txtItem(1).Text = txtItem(1).Text & vbCrLf & Status & "ON " & Format(grdItems.TextMatrix(grdItems.row, 2), "mmm d yyyy") & " - " & grdItems.TextMatrix(grdItems.row, 5) & "  Day(s) " & Replace(grdItems.TextMatrix(grdItems.row, 3), "(0.00)", "") & ", " & i & " Passenger(s)"
                If Len(pax_names) > 0 Then
                    txtItem(1).Text = txtItem(1).Text & " for " & pax_names
                End If
            Case 9: 'air
                txtItem(1).Text = txtItem(1).Text & vbCrLf & sair$
            Case Else:
                txtItem(1).Text = txtItem(1).Text & vbCrLf & Status & "ON " & Format(grdItems.TextMatrix(grdItems.row, 2), "mmm d yyyy") & " - " & grdItems.TextMatrix(grdItems.row, 5) & "  Day(s) " & Replace(grdItems.TextMatrix(grdItems.row, 3), "(0.00)", "") & ", " & i & " Passenger(s)"
                If Len(pax_names) > 0 Then
                    txtItem(1).Text = txtItem(1).Text & " for " & pax_names
                End If
            End Select
            'Tag Row as being Sent
            grdItems.RowData(grdItems.row) = -1
            
            'pgh 02.03.2006 Load Supplier Details
            btnSel(0).Tag = 1
            LoadContactDetails item_id(grdItems.row).supplier_id, "", 0
        End If
    Case 2:     'Insert Pax Info
            LoadVBForm frmAddMessagePax
            frmAddMessagePax.Tag = Me.Tag
            frmAddMessagePax.Show vbModal
            If gCHANGE Then
                txtItem(1).Text = txtItem(1).Text & vbCrLf & frmAddMessagePax.btnOK.Tag
                If frmAddMessagePax.chkTot.Value = 1 Then
                    txtItem(1).Text = txtItem(1).Text & vbCrLf & frmAddMessagePax.chkTot.Tag
                End If
                If frmAddMessagePax.chkHotel.Value = 1 Then
                    txtItem(1).Text = txtItem(1).Text & vbCrLf & vbCrLf & frmAddMessagePax.chkHotel.Tag
                End If
                Unload frmAddMessagePax
                Set frmAddMessagePax = Nothing
           End If
    Case 4:
            LoadVBForm FrmAddAirItem
            FrmAddAirItem.Tag = Me.Tag
            FrmAddAirItem.Show vbModal
    End Select
    
End Sub
Private Sub optView_Click(Index As Integer)
    If lbl(0).Tag <> "S" Then
        LoadResItems
    Else
        LoadResItemsSupp
    End If
End Sub

Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then
        flemnu(2).enabled = True
        btnSel(2).enabled = True
    End If
End Sub
Private Sub LoadResItems()
Dim txtSQL$
Dim i As Integer

    Call CLEARGrid(grdItems, "Res#" & vbTab & "Date" & vbTab & "Service" & vbTab & "Qty" & vbTab & "Days/Nts" & vbTab & "Status" & vbTab & "Comm Stat")
    If optView(0).Value = True Then 'if request items
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date " & _
                        ", comments = case " & _
                            " when pool_quantity = 3 then " & _
                                    " case " & _
                                    " when dbo.rat('(', comments, 1) > 0 and dbo.rat(')', comments, 1) > 1 then " & _
                                            " rtrim(left(replace(comments, '(Captains Choice)',''), dbo.rat('(', comments, 1) - 1)) " & _
                                    " else " & _
                                            " rtrim(replace(comments, '(Captains Choice)','')) " & _
                                    " end " & _
                            " else " & _
                                    " rtrim(replace(comments, '(Captains Choice)','')) " & _
                            " end, " & _
                        "quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE trip_id = " & Me.Tag & " and cstat like 'R%' and pool_quantity IN (0, 1, 3) ORDER BY trip_id, detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    ElseIf optView(2).Value = True Then 'if waitlist items
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date " & _
                        ", comments = case " & _
                            " when pool_quantity = 3 then " & _
                                    " case " & _
                                    " when dbo.rat('(', comments, 1) > 0 and dbo.rat(')', comments, 1) > 1 then " & _
                                            " rtrim(left(replace(comments, '(Captains Choice)',''), dbo.rat('(', comments, 1) - 1)) " & _
                                    " else " & _
                                            " rtrim(replace(comments, '(Captains Choice)','')) " & _
                                    " end " & _
                            " else " & _
                                    " rtrim(replace(comments, '(Captains Choice)','')) " & _
                            " end, " & _
                        "quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE trip_id = " & Me.Tag & " and pool_quantity = 4  ORDER BY trip_id, detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    Else    'all services
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date " & _
                        ", comments = case " & _
                            " when pool_quantity = 3 then " & _
                                    " case " & _
                                    " when dbo.rat('(', comments, 1) > 0 and dbo.rat(')', comments, 1) > 1 then " & _
                                            " rtrim(left(replace(comments, '(Captains Choice)',''), dbo.rat('(', comments, 1) - 1)) " & _
                                    " else " & _
                                            " rtrim(replace(comments, '(Captains Choice)','')) " & _
                                    " end " & _
                            " else " & _
                                    " rtrim(replace(comments, '(Captains Choice)','')) " & _
                            " end, " & _
                        "quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE trip_id = " & Me.Tag & "  ORDER BY trip_id, detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    End If
       
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        grdItems.Rows = RECSET(0).RecordCount + 1
    
        ReDim item_id(1 To RECSET(0).RecordCount)
        'load grid, the first value is an ID and entered into the grid array
        grdItems.row = 0
        i = 0
        Do Until RECSET(0).EOF
            i = i + 1
            'show row count in fixed column
            grdItems.TextMatrix(i, 1) = RECSET(0)("trip_id")
            grdItems.TextMatrix(i, 2) = Format(RECSET(0)("detail_date"), gDateFmt)
            grdItems.TextMatrix(i, 3) = "" & Trim(RECSET(0)("comments"))
            grdItems.TextMatrix(i, 4) = RECSET(0)("quantity")
            grdItems.TextMatrix(i, 5) = RECSET(0)("no_days")
            grdItems.TextMatrix(i, 6) = RECSET(0)("pool_quantity")
            grdItems.TextMatrix(i, 7) = RECSET(0)("cstat")
            
            item_id(i).trip_id = RECSET(0)("trip_id")
            item_id(i).detail_date = RECSET(0)("detail_date")
            item_id(i).package_id = RECSET(0)("package_id")
            item_id(i).contract_id = RECSET(0)("contract_id")
            item_id(i).supplier_type = RECSET(0)("supplier_type")
            item_id(i).supplier_id = RECSET(0)("supplier_id")
            item_id(i).guest_config_id = RECSET(0)("guest_config_id")
            item_id(i).room_type_id = RECSET(0)("room_type_id")
            item_id(i).code1 = RECSET(0)("code1")
            item_id(i).room_id = RECSET(0)("list_id")
            item_id(i).pool_quantity = Val(Format(RECSET(0)("pool_quantity")))
            item_id(i).allot_id = Format(RECSET(0)("pool_code"))
            If Len(Trim(Format(RECSET(0)("cstat")))) <= 0 Then
                item_id(i).cstat = "R"
            Else
                item_id(i).cstat = Format(RECSET(0)("cstat"))
            End If
            item_id(i).share_id = Format(RECSET(0)("share_id"))
            item_id(i).office_id = Format(RECSET(0)("office_id"))
            item_id(i).department_id = Format(RECSET(0)("department_id"))
            grdItems.RowData(i) = 0
            
            RECSET(0).MoveNext
        Loop
    Else
        ReDim item_id(0)
    End If
    
errLG:
    'display first row
    grdItems.TopRow = 1
    'make first data cell the active cell
    grdItems.row = 1
    grdItems.col = 1
    
    Exit Sub

End Sub
Private Sub LoadResItemsSupp()
Dim txtSQL$
Dim i As Integer

    'clear grid
    Call CLEARGrid(grdItems, "Res #" & vbTab & "Date" & vbTab & "Service" & vbTab & "Qty" & vbTab & "Days/Nts" & vbTab & "Status" & vbTab & "Comm Stat")

    If optView(0).Value = True Then
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date, comments, quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE supplier_id = " & Me.Tag & " and cstat like'R%' ORDER BY trip_id, detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    ElseIf optView(2).Value = True Then 'if waitlist items
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date, comments, quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE supplier_id = " & Me.Tag & " and pool_quantity = 4 ORDER BY detail_date, trip_id, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    Else
        txtSQL$ = "SELECT trip_id, supplier_id, supplier_type, detail_date, comments, quantity, no_days, package_id, contract_id, guest_config_id, room_type_id, code1, pool_quantity, 0 AS list_id, pool_code, cstat, share_id, office_id, department_id FROM dbo.fit_trip_supplier_view (nolock) WHERE supplier_id = " & Me.Tag & "  ORDER BY trip_id, detail_date, no_days, comments, supplier_id, package_id, contract_id, guest_config_id, room_type_id, code1, quantity, pool_quantity"
    End If
       
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        grdItems.Rows = RECSET(0).RecordCount + 1
    
        ReDim item_id(1 To RECSET(0).RecordCount)
        'load grid, the first value is an ID and entered into the grid array
        grdItems.row = 0
        i = 0
        total_rooms = 0
        Do Until RECSET(0).EOF
            i = i + 1
            'show row count in fixed column
            grdItems.TextMatrix(i, 1) = RECSET(0)("trip_id")
            grdItems.TextMatrix(i, 2) = Format(RECSET(0)("detail_date"), gDateFmt)
            grdItems.TextMatrix(i, 3) = "" & Trim(RECSET(0)("comments"))
            grdItems.TextMatrix(i, 4) = RECSET(0)("quantity")
            grdItems.TextMatrix(i, 5) = RECSET(0)("no_days")
            grdItems.TextMatrix(i, 6) = RECSET(0)("pool_quantity")
            grdItems.TextMatrix(i, 7) = RECSET(0)("cstat")
            total_rooms = total_rooms + RECSET(0)("quantity")
            
            item_id(i).trip_id = RECSET(0)("trip_id")
            item_id(i).detail_date = RECSET(0)("detail_date")
            item_id(i).package_id = RECSET(0)("package_id")
            item_id(i).contract_id = RECSET(0)("contract_id")
            item_id(i).supplier_type = RECSET(0)("supplier_type")
            item_id(i).supplier_id = RECSET(0)("supplier_id")
            item_id(i).guest_config_id = RECSET(0)("guest_config_id")
            item_id(i).room_type_id = RECSET(0)("room_type_id")
            item_id(i).code1 = RECSET(0)("code1")
            item_id(i).room_id = RECSET(0)("list_id")
            item_id(i).pool_quantity = Val(Format(RECSET(0)("pool_quantity")))
            item_id(i).allot_id = Format(RECSET(0)("pool_code"))
            If Len(Trim(Format(RECSET(0)("cstat")))) <= 0 Then
                item_id(i).cstat = "R"
            Else
                item_id(i).cstat = Format(RECSET(0)("cstat"))
            End If
            item_id(i).share_id = Format(RECSET(0)("share_id"))
            item_id(i).office_id = Format(RECSET(0)("office_id"))
            item_id(i).department_id = Format(RECSET(0)("department_id"))
            grdItems.RowData(i) = 0
            
            RECSET(0).MoveNext
        Loop
    Else
        ReDim item_id(0)
    End If
    
errLG:
    'display first row
    grdItems.TopRow = 1
    'make first data cell the active cell
    grdItems.row = 1
    grdItems.col = 1
    
    Exit Sub

End Sub
Private Sub txtitem_MouseDown(Index As Integer, Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Index = 1 And Button = vbRightButton Then
        PopupMenu mnu(1)
    End If
End Sub


