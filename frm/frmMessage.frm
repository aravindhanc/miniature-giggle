VERSION 5.00
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMessage 
   Caption         =   "Messages"
   ClientHeight    =   8850
   ClientLeft      =   1365
   ClientTop       =   1275
   ClientWidth     =   12930
   Icon            =   "frmMessage.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8850
   ScaleWidth      =   12930
   Begin VB.TextBox tagData 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   4080
      TabIndex        =   10
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSComctlLib.ListView lstMsg 
      Height          =   3255
      Left            =   2400
      TabIndex        =   9
      Top             =   360
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   5741
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      Icons           =   "img1"
      SmallIcons      =   "img1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.ImageList img1 
      Left            =   6960
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMessage.frx":000C
            Key             =   "attach"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView trvMessage 
      Height          =   7215
      Left            =   120
      TabIndex        =   8
      Top             =   360
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   12726
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   88
      Style           =   3
      ImageList       =   "img2"
      Appearance      =   1
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   12930
      TabIndex        =   3
      Top             =   8235
      Width           =   12930
      Begin VB.CommandButton btnsel 
         Caption         =   "Close"
         Height          =   375
         Index           =   7
         Left            =   11400
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Key for Ref #:  B = Res   P = Pkg   T = Tour Series  S = Supplier"
         Height          =   255
         Index           =   2
         Left            =   2160
         TabIndex        =   7
         Top             =   240
         Width           =   4815
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   3
         X1              =   0
         X2              =   12840
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000005&
         Index           =   2
         X1              =   0
         X2              =   11160
         Y1              =   15
         Y2              =   0
      End
   End
   Begin VB.CommandButton btnAttach 
      Caption         =   "View ..."
      Height          =   375
      Left            =   11280
      TabIndex        =   5
      Top             =   7800
      Width           =   1335
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   3855
      Index           =   0
      Left            =   2400
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   3720
      Width           =   10335
   End
   Begin MSComctlLib.ImageList img2 
      Left            =   6360
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMessage.frx":0460
            Key             =   "pending"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMessage.frx":08B4
            Key             =   "sent"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMessage.frx":0D08
            Key             =   "received"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMessage.frx":115C
            Key             =   "trip"
         EndProperty
      EndProperty
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   8160
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      AddressEditFieldCount=   1
      AddressModifiable=   -1  'True
      AddressResolveUI=   -1  'True
      FetchSorted     =   0   'False
      FetchUnreadOnly =   0   'False
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   7560
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      Index           =   1
      X1              =   0
      X2              =   12720
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   12720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lblAttach 
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   7800
      Width           =   10935
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbl 
      Caption         =   "List of Messages:"
      Height          =   255
      Index           =   1
      Left            =   2400
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "Message Type:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open Messages"
         Index           =   0
         Begin VB.Menu opmmnu 
            Caption         =   "&Reservation"
            Index           =   0
         End
         Begin VB.Menu opmmnu 
            Caption         =   "&Packages"
            Index           =   1
         End
         Begin VB.Menu opmmnu 
            Caption         =   "&Tour Series"
            Index           =   2
         End
         Begin VB.Menu opmmnu 
            Caption         =   "&Supplier"
            Index           =   3
         End
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close &Messages"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Send Message"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Receive Messages"
         Index           =   5
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   7
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "Add &Message "
         Index           =   0
         Begin VB.Menu msgmnu 
            Caption         =   "Add &Incoming Message ..."
            Index           =   0
         End
         Begin VB.Menu msgmnu 
            Caption         =   "Add &Outgoing Message ..."
            Index           =   1
         End
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete Message(s)"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify Message ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&View Attachment ..."
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Generate Req and Canx Messages"
         Index           =   6
      End
      Begin VB.Menu optmnu 
         Caption         =   "Generate &Rooming Lists"
         Index           =   7
      End
      Begin VB.Menu optmnu 
         Caption         =   "Generate &Transfer Messages"
         Index           =   8
      End
      Begin VB.Menu optmnu 
         Caption         =   "Generate &Miscellaneous Messages"
         Index           =   9
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu optmnu 
         Caption         =   "Tag As &Active"
         Index           =   11
      End
   End
End
Attribute VB_Name = "frmMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1463 2013-06-05 Add new wording and move the vendor note for all request messages.
' dc-mod #1463 2013-06-05 Add the word "Meal Plan" whenever a meal basis display for all req and canx messages.
' dc-mod #1670 2014-05-13 Add Email Attachments in Messages via the Booking
' kt-mod APP-1625 2015-11-30 On Request Message to include Health & Mobility comments
' kt-mod APP-3771 2016-07-14 Res Message - Minor change to canx message wording
Option Explicit

Dim Loading             As Integer
Dim bToggle             As Boolean
Dim mesNode             As MSComctlLib.Node
Dim tripNode            As MSComctlLib.Node
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim cmd                 As ADODB.Command
Dim bMultipleAttach     As Boolean
    
Const title As String = "Messages"

Private Function StartDoc(DocName As String) As Long
Dim Scr_hDC As Long
Dim msg As String
      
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
 
    Scr_hDC = GetDesktopWindow()
    StartDoc = ShellExecute(Scr_hDC, "Open", DocName, "", "C:\", SW_SHOWNORMAL)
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
 
End Function

Public Function FileExists(fileName As String) As Boolean
    On Error GoTo FileNameError
    
    'Test that fileName isn't a directory path and isn't empty
    If (GetAttr(fileName) And vbDirectory) <> vbDirectory Then
        FileExists = CBool(Len(Dir(fileName)) > 0)
    Else
        FileExists = False
    End If

    Exit Function
    
FileNameError:
    FileExists = False
    Exit Function

End Function

Private Sub btnAttach_Click()
    Call optmnu_Click(4)
End Sub

Private Sub btnsel_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub





Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim i       As Integer
Dim Name$
Dim fax_no  As String
Dim sent    As Boolean
Dim eNm     As Long
Dim eTXT    As String
Dim arrRecipientAddress() As String
Dim j As Integer

    Select Case Index
    Case 2:     'Close Messages
        If trvMessage.SelectedItem Is Nothing Then Exit Sub
        
        If trvMessage.SelectedItem.Index > 4 Then
            If InStr(1, trvMessage.SelectedItem.Key, "O") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "Se") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "R") > 0 Then
                trvMessage.Nodes.Remove (trvMessage.SelectedItem.Parent.Index)
            Else
                trvMessage.Nodes.Remove (trvMessage.SelectedItem.Index)
            End If
        Else
            Call MsgBox("Active Messages can not be deleted.", vbCritical, GetAppTitle)
            Exit Sub
        End If
    Case 4:     'Send Message
        If lstMsg.SelectedItem Is Nothing Then Exit Sub
        If InStr(1, trvMessage.SelectedItem.Key, "O") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "Se") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "R") > 0 Then
            
            On Error GoTo msgerr
            
            sent = False
            'If Right$(trvMessage.SelectedItem.key, 2) = "S" Then
            If InStr(2, trvMessage.SelectedItem.Key, "Se") > 0 Then
                If MsgBox("This message has already been sent.  Would you like to send it again?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
                sent = True
            End If
            
            txtSQL$ = "SELECT message_subject, message_content, email, name, attachment_name FROM message_view WHERE trip_id= " & Me.tagData & " AND message_id= " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                With MAPISession1
                    .DownLoadMail = False
                    .UserName = gUSRID
                    .Password = ""
                    .SignOn
                End With
                With MAPIMessages1
                    .SessionID = MAPISession1.SessionID
                    .Compose
                    .MsgSubject = Format(RECSET(0).fields(0).Value)
                    If Not vb6IsNull(RECSET(0).fields(1).Value) Then
                        .MsgNoteText = RECSET(0).fields(1).Value
                    End If
                    
                    arrRecipientAddress = Split(Format(RECSET(0).fields(2).Value), ";")

                    For j = 0 To UBound(arrRecipientAddress)
                        .RecipIndex = j
                        If Right$(trvMessage.SelectedItem.Key, 1) = "R" Then
                            .RecipDisplayName = "Enter Recipient"
                        Else
                            .RecipDisplayName = arrRecipientAddress(j)
                            .RecipAddress = arrRecipientAddress(j)
                        End If
                        .AddressResolveUI = False
                        If UCase(Left$(.RecipAddress, 5)) = "SMTP:" Then
                            .RecipAddress = Right$(.RecipAddress, Len(.RecipAddress) - 5)
                            .RecipDisplayName = .RecipAddress
                            .msgtype = "SMTP"
                        Else
                            .RecipDisplayName = .RecipAddress
                            .msgtype = "SMTP"
                        End If
                        .ResolveName
                    Next
                                        
                    If FileExists(gATTACHDIR & RECSET(0)("attachment_name")) Then
                        .AttachmentIndex = 0
                        .AttachmentPosition = Len(.MsgNoteText) - 1
                        .AttachmentPathName = gATTACHDIR & RECSET(0)("attachment_name")
                    End If
                    .Send True
                End With
                MAPISession1.SignOff
                If Right$(trvMessage.SelectedItem.Key, 1) <> "R" Then
                    If sent = True Then
                        txtSQL$ = "INSERT message (trip_id, message_id, supplier_id, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source) "
                        txtSQL$ = txtSQL$ & "(SELECT trip_id, " & CDbl(GetId("MESSAGE")) & ", supplier_id, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source "
                        txtSQL$ = txtSQL$ & " FROM message where message_id= " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1)) & ")"
                        txtSQL$ = txtSQL$ & "; UPDATE message SET date_sent = getdate(), message_status = 'Sent', usr_id = '" & FixQuote(gUSRID) & "'  WHERE message_id= (select max(message_id)from message)"
                    Else
                        txtSQL$ = "UPDATE message SET date_sent = getdate(), message_status = 'Sent', usr_id = '" & FixQuote(gUSRID) & "' WHERE message_id= " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
                    End If
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
                        Call trvMessage_NodeClick(trvMessage.SelectedItem)
                    End If
                End If
            End If
        End If
        
    Case 5:     'Receive Messages
        gMODIFY = False
        gCHANGE = False
        LoadVBForm frmMsgIn
        If IsLoaded("frmMsgIn") Then
            frmMsgIn.lbl(0).Tag = lbl(0).Tag
            frmMsgIn.Tag = 0
            frmMsgIn.Show vbModal
            If gCHANGE Then
                Call trvMessage_NodeClick(trvMessage.SelectedItem)
            End If
            LV_DateCol = 4  'date is 4th column
        End If
    Case 7:     'Close
        Unload Me
        Exit Sub
        
    End Select

msgerr:
    If Err Then
        MsgBox ("The message was not sent. " & MAPIMessages1.RecipAddress)
        If MAPISession1.SessionID > 0 Then
            MAPISession1.SignOff
        End If
        Exit Sub
    End If
            
End Sub

Private Sub Form_Activate()
Dim tmpNode As MSComctlLib.Node

    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete

    If Loading Then
        trvMessage.Nodes.clear
        Set tripNode = trvMessage.Nodes.Add(, , "B0", "Active Messages", "trip", "trip")
        tripNode.Expanded = True
        Set tmpNode = tripNode
        
        Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "O", "Outgoing", "pending", "pending")
        Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "S", "Sent", "sent", "sent")
        Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "R", "Received", "received", "received")
        
        trvMessage.SelectedItem = trvMessage.Nodes.item(2)
                
        If Len(lbl(0).Tag) > 0 Then
            Select Case lbl(0).Tag
            Case "B":   'FIT Reservations
                If Val(Me.tagData) <= 0 Then
                    Me.Caption = title
                Else
                    Me.Caption = title & " Reservation [#" & Me.tagData & "]"
                    mnu(1).enabled = True
                End If
           
            Case "G":   'Group Reservations
                If Val(Me.tagData) <= 0 Then
                    Me.Caption = title
                Else
                    Me.Caption = title & " Reservation [#" & Me.tagData & "]"
                    mnu(1).enabled = True
                    Call openMsg("B", Me.tagData, "Res")
                End If
                lbl(0).Tag = "B"
                
            Case "P":       'Package
                optmnu(6).enabled = False
                If Val(Me.tagData) <= 0 Then
                    Me.Caption = title
                Else
                    Me.Caption = title & " Package [#" & Me.tagData & "]"
                    mnu(1).enabled = True
                End If
                flemnu(0).enabled = False
                Call openMsg("P", Me.tagData, "Pkg")
                
            Case "T":       'Tour
                optmnu(6).enabled = False
                If Val(Me.tagData) <= 0 Then
                    Me.Caption = title
                Else
                    Me.Caption = title & "Tour [#" & Me.tagData & "]"
                    mnu(1).enabled = True
                End If
                If Val(Me.tagData) > 0 Then
                    Call openMsg("T", Me.tagData, "TS")
                End If
                        
            End Select
        End If
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim clp1$, clp2$

    Loading = True
    Me.tagData = 0

    clp1$ = "From" & vbTab & "Subject" & vbTab & "Received"
    clp2$ = "To" & vbTab & "Date" & vbTab & "Sent"
    
    lstMsg.view = lvwReport
    LV_Order = 1    'Set default to ascending
    LV_DateCol = 4  'date is 4th column
    
End Sub

Private Sub lstMsg_BeforeLabelEdit(Cancel As Integer)

    Cancel = True
    
End Sub

Private Sub lstMsg_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim strName As String
Dim dDate As Date
Dim lngItem As Long

    'Handle User click on column header
    If ColumnHeader.Index <> 5 Then 'User clicked on Name header
        lstMsg.Sorted = True        'Use default sorting to sort the
        lstMsg.SortKey = 0          'items in the list
        lstMsg.SortKey = ColumnHeader.SubItemIndex
        If lstMsg.SortOrder = lvwAscending Then
            lstMsg.SortOrder = lvwDescending
        Else
            lstMsg.SortOrder = lvwAscending
        End If
    Else
        lstMsg.Sorted = False       'User clicked on the Date header
                                    'Use our sort routine to sort
                                    'by date
        SendMessage lstMsg.hwnd, LVM_SORTITEMS, lstMsg.hwnd, AddressOf CompareDates
        
        'Refresh the ListView before writing the data
        lstMsg.Refresh
        
        'Loop through the items in the List to print them out in
        'sorted order.
        'NOTE: You are looping through the ListView control because when _
        'sorting by date the ListItems collection won't be sorted.
        For lngItem = 0 To lstMsg.ListItems.count - 1
            ListView_GetListItem lngItem, lstMsg.hwnd, strName, dDate
        Next
        If LV_Order = 1 Then
            LV_Order = 2
        Else
            LV_Order = 1
        End If
    End If
    
End Sub

Private Sub lstMsg_DblClick()

    Call optmnu_Click(2)
    
End Sub

Private Sub lstMsg_ItemClick(ByVal item As MSComctlLib.ListItem)
Dim txtSQL$

    'MsgBox item.key
    'MsgBox lstMsg.SelectedItem.key
    
    txtItem(0).Text = ""
    btnAttach.Visible = False
    lblAttach.Caption = ""
    btnAttach.Tag = ""
    bMultipleAttach = False
        
    ' dc-mod #1670
    txtSQL$ = "SELECT message_content, attachment_name, trip_id, isnull((select top 1 document_name from message_content_view where message_content_view.message_id = message.message_id),'') [attachment_name2], isnull((select count(document_name) from message_content_view where message_content_view.message_id = message.message_id),'') [attachment_name2_counts] FROM message WHERE message_id = " & Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1)
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If Not vb6IsNull(RECSET(0).fields(0).Value) Then
            txtItem(0).Text = RECSET(0).fields(0).Value
        Else
            txtItem(0).Text = ""
        End If
        If Len(RECSET(0).fields(1).Value) > 1 Then
            btnAttach.Visible = True
            lblAttach.Caption = "Attachment: " & RECSET(0).fields(1).Value
            btnAttach.Tag = RECSET(0).fields(1).Value
        ElseIf Len(RECSET(0).fields(3).Value) > 1 Then
            If CInt(RECSET(0).fields(4).Value) > 1 Then
                lblAttach.Caption = "Attachment: Multiple Attachments"
            Else
                lblAttach.Caption = "Attachment: " & RECSET(0).fields(3).Value
            End If
            btnAttach.Visible = True
            btnAttach.Tag = RECSET(0).fields(3).Value
            bMultipleAttach = True
        End If
        If Me.tagData = 0 Then
            Me.tagData = RECSET(0)("trip_id")
        End If
    End If
    ' end
    
End Sub

Private Sub lstMsg_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then
        Call optmnu_Click(1)
    End If
    
End Sub

Private Sub lstMsg_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    If Button = vbRightButton Then
        lstMsg.SelectedItem = lstMsg.HitTest(x, Y)
        PopupMenu mnu(1)
    End If
    
End Sub

Private Sub msgmnu_Click(Index As Integer)
            
On Error GoTo msgerr
    Select Case Index
    Case 0:     ' Incoming Message
        gMODIFY = False
        gCHANGE = False
        LoadVBForm frmMsgIn
        frmMsgIn.Caption = "Add Incoming " & Me.Caption
        frmMsgIn.lbl(0).Tag = lbl(0).Tag
        frmMsgIn.Tag = Me.tagData
        frmMsgIn.Show vbModal
        If gCHANGE Then
            Call trvMessage_NodeClick(trvMessage.SelectedItem)
        End If
        LV_DateCol = 4  'date is 4th column
        
    Case 1:     ' Outgoing Message
        gMODIFY = False
        LoadVBForm frmAddMessage
        frmAddMessage.Caption = "Add Outgoing " & Me.Caption
        frmAddMessage.lbl(0).Tag = lbl(0).Tag
        frmAddMessage.Tag = Me.tagData
        frmAddMessage.txtItem(3).Text = Me.tagData
        frmAddMessage.Show vbModal
        If gCHANGE Then
            Call trvMessage_NodeClick(trvMessage.SelectedItem)
        End If
        
    End Select
    
    Exit Sub
    
msgerr:
    MsgBox ("Unable to gain access to your Outlook profile.")
    Exit Sub
    
End Sub

Private Sub opmmnu_Click(Index As Integer)
Dim Txt$, Key$, rcom$, abr$, txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
    Case 0:     'Reservations
        Txt$ = "Reservation"
        abr$ = "Res"
        Key$ = "B"
        
    Case 1:     'Packages
        Txt$ = "Package"
        abr$ = "Pkg"
        Key$ = "P"
        
    Case 2:     'Tour Series
        Txt$ = "Tour Series"
        abr$ = "TS"
        Key$ = "T"
        
    Case 3:     'Supplier
        Txt$ = "Supplier"
        abr$ = "Sup"
        Key$ = "S"
        
        'ph Mod1398 11.03.2005 Want to open a supplier search form rather than just ask for supplier id.
        LoadVBForm frmFindRefSel
        gCHANGE = False
        frmFindRefSel.optRef(1).Value = True
        frmFindRefSel.optRef(0).enabled = False
        frmFindRefSel.opt(7).Value = True
        frmFindRefSel.Show vbModal
        If gCHANGE = True Then
            mnu(1).enabled = True
            Call openMsg(Key$, frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row), abr$)
        End If
        Unload frmFindRefSel
        Set frmFindRefSel = Nothing
        
        Exit Sub
    
    End Select
    
    On Error GoTo dropErr
    
    With cib
        .BoxCaption = "Open " & Txt$ & " Messages"
        .BoxPromptText = "Enter " & Txt$ & " Number:"
        .BoxDataType = ibxLongInteger
        .InputBoxValue "", rcom$, m
    End With
    If m <> vbCancel Then
        mnu(1).enabled = True
        Call openMsg(Key$, rcom$, abr$)
    End If

    Exit Sub
    
dropErr:
    If Err.Number = 35602 Then
        MsgBox Txt$ & " #" & rcom$ & " has already been added.", vbExclamation, GetAppTitle
    End If
    
End Sub

Private Sub openMsg(ByVal Key As String, rcom As String, abr As String)
Dim tmpNode As MSComctlLib.Node
Dim txtSQL$

    On Error Resume Next
    
    'KC Mod 360, 28 Dec 2006
    'If Option reservation, label as such.
    If Key = "B" Then
        txtSQL$ = "SELECT status1 FROM trip_header WHERE trip_id = " & rcom
        If ATTEMPT(1, QUERY, txtSQL$, True) Then
            If Right(RECSET(1)("status1"), 1) = "U" Then
                abr = "OPT " & abr
            End If
        End If
    End If
    Set tripNode = trvMessage.Nodes.Add(, , Key & rcom, abr & " #" & rcom, "trip", "trip")
    tripNode.Expanded = True
    Set tmpNode = tripNode
    Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "O", "Outgoing", "pending", "pending")
    Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "Se", "Sent", "sent", "sent")
    Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "R", "Received", "received", "received")
    Set mesNode = trvMessage.Nodes.Add(tmpNode, tvwChild, tripNode.Key & "ss", "", "", "")
    trvMessage.SelectedItem = trvMessage.Nodes.item(trvMessage.Nodes.count - 2)
    Call trvMessage_NodeClick(trvMessage.SelectedItem)

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i As Long
Dim flt$, dte$
Dim rval&
Dim txtSQL$
Dim r As Long
Dim delString As String

    Select Case Index
    Case 1:   'delete row
        
        'pgh mod1776 01.02.2006 - Check and Delete Multiple Messages
        delString = ""
        For i = 1 To lstMsg.ListItems.count
            If lstMsg.ListItems(i).checked = True Then
                delString = delString & ", " & Format(Right$(lstMsg.ListItems(i).Key, Len(lstMsg.ListItems(i).Key) - 1))
            End If
        Next i
        If Len(delString) <= 0 Then
            If lstMsg.SelectedItem Is Nothing Then
                Exit Sub
            Else
                delString = Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
            End If
        Else
            delString = Right(delString, Len(delString) - 2)
        End If
        
        
        If MsgBox("Are you absolutely sure you want to DELETE these messages?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
        txtSQL$ = "SELECT attachment_name FROM message WHERE message_id IN (" & delString & ")"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If FileExists(gATTACHDIR & RECSET(0).fields(0).Value) Then
                    Kill gATTACHDIR & RECSET(0).fields(0).Value
                End If
                RECSET(0).MoveNext
            Loop
        End If
        txtSQL$ = "DELETE FROM message WHERE message_id IN (" & delString & ")"
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        Call trvMessage_NodeClick(trvMessage.SelectedItem)
        
    Case 2:   'gMODIFY row
        If lstMsg.SelectedItem Is Nothing Then Exit Sub
        
        txtSQL$ = "SELECT trip_id, message_code, message_status FROM message WHERE message_id = " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            gMODIFY = True
            LoadVBForm frmAddMessage
            
            'assign id's for trip and pax
            If Me.tagData = 0 Then
                frmAddMessage.Tag = RECSET(0)("trip_id")  'trip_id
            Else
                Me.tagData = RECSET(0)("trip_id")
                frmAddMessage.Tag = Me.tagData  'trip_id
            End If
            frmAddMessage.lbl(0).Tag = lbl(0).Tag
            frmAddMessage.lbl(1).Tag = Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))   'message_id
            frmAddMessage.lbl(2).Tag = RECSET(0)("message_status")
            frmAddMessage.btnsel(0).Tag = RECSET(0)("message_code")
            frmAddMessage.Caption = "Modify " & Me.Caption
            frmAddMessage.Show vbModal  'modal
            If gCHANGE Then
                Call trvMessage_NodeClick(trvMessage.SelectedItem)
            End If
        End If
    Case 4:     'View Attachment
        If lstMsg.SelectedItem Is Nothing Then Exit Sub
        
        ' dc-mod #1670
        If bMultipleAttach Then
            If lblAttach.Caption = "Attachment: Multiple Attachments" Then
                optmnu_Click (2)
            Else
                Dim txtFileLoc$
                txtSQL$ = "SELECT document_name, document_content FROM dbo.message_content_view (nolock) WHERE message_id = " & Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1) & " AND document_name = '" & btnAttach.Tag & "'"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtFileLoc$ = gATTACHDIR & RECSET(0)("document_name")
                    BlobToFile RECSET(0)("document_content"), txtFileLoc$, RECSET(0)("document_content").ActualSize
                End If
                 r = StartDoc(gATTACHDIR & btnAttach.Tag)
            End If
        Else
            r = StartDoc(gATTACHDIR & btnAttach.Tag)
        End If
        ' end
    Case 6:     'Generate Request Messages
        If Left$(trvMessage.SelectedItem.Key, 1) = "B" And trvMessage.SelectedItem.Index > 4 Then
            Call createMsg
        Else
            Call MsgBox("Request messages can only be done on Reservation Messages.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
    Case 7:     'Generate Rooming Lists
        LoadVBForm frmRooming
'        frmRooming.lbl(0).Tag = 1
        frmRooming.Show vbModal
        Unload frmRooming
        
    Case 8:     'Generate Transfer Messages
        frmGenTransfer.Show vbModal
        
    Case 9:     'Generate Transfer Messages
        frmGenMisc.Show vbModal
        
    Case 11:     'Active Message Tag
        If lstMsg.SelectedItem Is Nothing Then Exit Sub
        
        If InStr(1, trvMessage.SelectedItem.Key, "O") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "Se") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "R") > 0 Then
            If trvMessage.SelectedItem.Index <= 4 Then
                txtSQL$ = "UPDATE message SET message_type = '' WHERE message_id = " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                    Call MsgBox("Message is no longer active.", vbOKOnly, GetAppTitle)
                    Call trvMessage_NodeClick(trvMessage.SelectedItem)
                End If
            Else
                txtSQL$ = "UPDATE message SET message_type = 'O' WHERE message_id = " & Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1))
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) > 0 Then
                    Call MsgBox("Message has been tagged Active.", vbOKOnly, GetAppTitle)
                End If
            End If
        End If
        
    End Select

End Sub
Private Sub trvMessage_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub
Private Sub trvMessage_KeyDown(KeyCode As Integer, Shift As Integer)
    If trvMessage.SelectedItem Is Nothing Then Exit Sub
    If KeyCode = vbKeyDelete Then
        Call flemnu_Click(2)
    End If
End Sub
Private Sub trvMessage_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    If Button = vbRightButton Then
        trvMessage.SelectedItem = trvMessage.HitTest(x, Y)
        Call trvMessage_NodeClick(trvMessage.SelectedItem)
        PopupMenu optmnu(0)
    End If
    
End Sub

Private Sub trvMessage_NodeClick(ByVal Node As MSComctlLib.Node)
Dim tmpString As String
Dim txtSQL$

    If trvMessage.SelectedItem Is Nothing Then Exit Sub
    If InStr(1, trvMessage.SelectedItem.Key, "O") > 0 Or InStr(2, trvMessage.SelectedItem.Key, "Se") > 0 Or InStr(1, trvMessage.SelectedItem.Key, "R") > 0 Then
        If InStr(2, trvMessage.SelectedItem.Key, "Se") Then
            tmpString = Left$(trvMessage.SelectedItem.Key, Len(trvMessage.SelectedItem.Key) - 2)
        Else
            tmpString = Left$(trvMessage.SelectedItem.Key, Len(trvMessage.SelectedItem.Key) - 1)
        End If
        Me.tagData = Val(Right$(tmpString, Len(tmpString) - 1))
        lbl(0).Tag = Left$(trvMessage.SelectedItem.Key, 1)
        
        lstMsg.ListItems.clear
        lstMsg.ColumnHeaders.clear
        lstMsg.ColumnHeaders.Add , , , 500
        txtItem(0).Text = ""
        btnAttach.Visible = False
        lblAttach.Caption = ""
        btnAttach.Tag = ""
        
        'dc-mod #1670
        'Select Case Right$(trvMessage.SelectedItem.key, 2)
        If Right$(trvMessage.SelectedItem.Key, 1) = "O" Then
        'Case "O":     'Outgoing messages
            msgmnu(0).enabled = False
            msgmnu(1).enabled = True
            lstMsg.ColumnHeaders.Add , , "Ref #", 800
            lstMsg.ColumnHeaders.Add , , "To", 1500
            lstMsg.ColumnHeaders.Add , , "Subject", 5300
            lstMsg.ColumnHeaders.Add , , "Created On", 1300, lvwColumnRight
            lstMsg.ColumnHeaders.Add , , "By", 900
            If Me.tagData = 0 Then
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, creation_date, usr_id, attachment_name, '' [attachment_name2], message_source FROM message_view WHERE message_status = 'Pending' AND usr_id = '" & FixQuote(gUSRID) & "' AND message_type = 'O' ORDER BY creation_date DESC"
            Else
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, creation_date, usr_id, attachment_name, '' [attachment_name2], message_source FROM message_view WHERE message_source = '" & lbl(0).Tag & "' AND trip_id = " & Me.tagData & " AND message_status = 'Pending' ORDER BY creation_date DESC"
            End If
        ElseIf Right$(trvMessage.SelectedItem.Key, 2) = "Se" Then
        'Case "S":    'Sent Items
            msgmnu(0).enabled = False
            msgmnu(1).enabled = True
            lstMsg.ColumnHeaders.Add , , "Ref #", 800
            lstMsg.ColumnHeaders.Add , , "To", 1500
            lstMsg.ColumnHeaders.Add , , "Subject", 5300
            lstMsg.ColumnHeaders.Add , , "Sent", 1300, lvwColumnRight
            lstMsg.ColumnHeaders.Add , , "By", 900
            If Me.tagData = 0 Then
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, date_sent, usr_id, attachment_name, isnull((select top 1 document_name from message_content_view where message_content_view.message_id = message_view.message_id),'') [attachment_name2], message_source FROM message_view WHERE message_status = 'Sent' AND usr_id = '" & FixQuote(gUSRID) & "' AND message_type = 'O' ORDER BY date_sent DESC"
            Else
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, date_sent, usr_id, attachment_name, isnull((select top 1 document_name from message_content_view where message_content_view.message_id = message_view.message_id),'') [attachment_name2], message_source FROM message_view WHERE message_source = '" & lbl(0).Tag & "' AND trip_id = " & Me.tagData & " AND message_status = 'Sent' ORDER BY date_sent DESC"
            End If
        ElseIf Right$(trvMessage.SelectedItem.Key, 1) = "R" Then
        'Case "R":     'Received Items
            msgmnu(0).enabled = True
            msgmnu(1).enabled = False
            lstMsg.ColumnHeaders.Add , , "Ref #", 800
            lstMsg.ColumnHeaders.Add , , "From", 1500
            lstMsg.ColumnHeaders.Add , , "Subject", 5300
            lstMsg.ColumnHeaders.Add , , "Received", 1300, lvwColumnRight
            lstMsg.ColumnHeaders.Add , , "By", 900
            If Me.tagData = 0 Then
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, date_sent, usr_id, attachment_name, isnull((select top 1 document_name from message_content_view where message_content_view.message_id = message_view.message_id),'') [attachment_name2], message_source FROM message_view WHERE (message_status = 'Received' OR message_status = 'FIT') AND usr_id = '" & FixQuote(gUSRID) & "' AND message_type = 'O' ORDER BY date_sent DESC"
            Else
                txtSQL$ = "SELECT DISTINCT message_id, trip_id, name, message_subject, date_sent, usr_id, attachment_name, isnull((select top 1 document_name from message_content_view where message_content_view.message_id = message_view.message_id),'') [attachment_name2], message_source FROM message_view WHERE message_source = '" & lbl(0).Tag & "' AND trip_id = " & Me.tagData & " AND (message_status = 'Received' OR message_status = 'FIT') ORDER BY date_sent DESC"
            End If
        End If
        'End Select
        ' end
    
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If Len(Trim$(RECSET(0)("attachment_name"))) > 0 Then
                    lstMsg.ListItems.Add , "m" & RECSET(0)("message_id"), , "attach", "attach"
                ElseIf Len(Trim$(RECSET(0)("attachment_name2"))) > 0 Then
                    lstMsg.ListItems.Add , "m" & RECSET(0)("message_id"), , "attach", "attach"
                Else
                    lstMsg.ListItems.Add , "m" & RECSET(0)("message_id"), ""
                End If
                lstMsg.ListItems(lstMsg.ListItems.count).subItems(1) = RECSET(0)("message_source") & RECSET(0)("trip_id")
                If Not vb6IsNull(RECSET(0)("name")) Then
                    lstMsg.ListItems(lstMsg.ListItems.count).subItems(2) = RECSET(0)("name")
                Else
                    lstMsg.ListItems(lstMsg.ListItems.count).subItems(2) = ""
                End If
                lstMsg.ListItems(lstMsg.ListItems.count).subItems(3) = RECSET(0)("message_subject")
                If InStr(1, trvMessage.SelectedItem.Key, "O") > 0 Then
                    lstMsg.ListItems(lstMsg.ListItems.count).subItems(4) = Format(RECSET(0)("creation_Date"), "mmm d yyyy h:nn AM/PM")
                Else
                    lstMsg.ListItems(lstMsg.ListItems.count).subItems(4) = Format(RECSET(0)("date_sent"), "mmm d yyyy h:nn AM/PM")
                End If
                lstMsg.ListItems(lstMsg.ListItems.count).subItems(5) = RECSET(0)("usr_id")
                RECSET(0).MoveNext
            Loop
            If lstMsg.ListItems.count > 0 Then
                'bToggle = True
                Call lstMsg_ItemClick(lstMsg.ListItems(1))
            End If
        End If
    Else
        Me.tagData = Val(Right$(trvMessage.SelectedItem.Key, Len(trvMessage.SelectedItem.Key) - 1))
        lbl(0).Tag = Left$(trvMessage.SelectedItem.Key, 1)
        
        lstMsg.ListItems.clear
        lstMsg.ColumnHeaders.clear
        lstMsg.ColumnHeaders.Add , , , 50
        txtItem(0).Text = ""
        btnAttach.Visible = False
        lblAttach.Caption = ""
        btnAttach.Tag = ""
        msgmnu(0).enabled = True
        msgmnu(1).enabled = True
    End If
    If trvMessage.SelectedItem.Index <= 4 Then
        optmnu(11).Caption = "&Un-tag As Active"
    Else
        optmnu(11).Caption = "&Tag As Active"
    End If
    If lstMsg.SelectedItem Is Nothing Then
        optmnu(11).enabled = False
    Else
        optmnu(11).enabled = True
    End If
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)

    KeyAscii = 0
    
End Sub

Private Sub createMsg()
Dim txtSQL$
Dim i  As Integer, j  As Integer, mkt As Integer
Dim saveSup As Long, curSup As Long, saveThird As Long, origSup As Long
Dim e_mail As String, fax As String, saveType As String, message As String, grpName As String
Dim txtName$, txtAddress$, txtPax$, txtQty$
Dim tmpsupcode As Integer, tmpdetdate As Date, tmpcomm As String, tmpqty As Integer, tmpDays As Integer
Dim tmpOffice As Integer, tmpDept As Integer
Dim txtSubject As String, Status As String
Dim inclPaxReq As Boolean, voucher As Boolean
Dim extra_text As String
Dim cruise_flag As Boolean
Dim brand As String
Dim last_name As String
Dim msgtype As String
Dim txtPaxNo As String
Dim showPaxWeights As Boolean
Dim msgPaxWeight As String
Dim smokeFlag As Boolean
Dim sPickupInfo As String
Dim sDropoffInfo    As String
Dim sCurrentPickupInfo As String
Dim sCurrentDropoffInfo    As String

    If Me.tagData <= 0 Then Exit Sub
    inclPaxReq = False
    cruise_flag = False
    showPaxWeights = False
    smokeFlag = False
    
    txtSQL$ = "SELECT th.group_name, th.market_code, pl.last_name " & _
            " FROM dbo.trip_header (nolock) as th " & _
            " INNER JOIN dbo.pax_list (nolock) as pl on th.trip_id = pl.trip_id " & _
            " WHERE th.trip_id = " & Me.tagData & _
            "  AND pl.pax_id = 1"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        grpName = RECSET(0)("group_name")
        mkt = RECSET(0)("market_code")
        last_name = RECSET(0)("last_name")
    End If
    
    gDB.BeginTrans
    
    ' dc-mod #1463
    txtSQL$ = "SELECT max(fit.from_allot) as from_Allot, fit.supplier_code AS supplier_type, fit.detail_date " & _
                ", comments = case " & _
                            " when fit.pool_quantity = 3 then " & _
                                    " case " & _
                                    " when dbo.rat('(', fit.comments, 1) > 0 and dbo.rat(')', fit.comments, 1) > 1 then " & _
                                            " rtrim(left(replace(fit.comments, '(Captains Choice)',''), dbo.rat('(', fit.comments, 1) - 1)) " & _
                                    " else " & _
                                            " rtrim(replace(fit.comments, '(Captains Choice)','')) " & _
                                    " end " & _
                            " else " & _
                                    " rtrim(replace(fit.comments, '(Captains Choice)','')) " & _
                            " end, " & _
                " COUNT(distinct fit.room_id) AS qty, " & _
                " fit.no_days, fit.supplier_id, fit.third_party_id, fit.pool_quantity, fit.package_id, fit.room_type_id, fit.code1, " & _
                " fit.guest_config_id, fit.contract_id, fit.supplier_id, fit.cstat, fit.brand, fit.description, fit.orig_sup, fit.share_id, " & _
                " fit.voucher, fit.office_id, fit.department_id, isnull(cnt.pax_weight, 0) as pax_weight, " & _
                " case when lkp.id in (0, 18) then 0 else 1 end as is_meals_provided, lkp.description as meals_code, " & _
                " 'Meal Plan ' + lkp.description + ' - ' as new_meals_code " & _
                " FROM dbo.fit_trip_room_view (nolock) as fit " & _
                " LEFT JOIN dbo.contract (nolock) as cnt ON fit.contract_id = cnt.contract_id " & _
                " LEFT JOIN dbo.lookup (nolock) as lkp on lkp.id = fit.code1 and lkp.type = 'BOARD ARRANGEMENT' " & _
                " WHERE fit.trip_id = " & Me.tagData & " and ((fit.pool_quantity IN (0,3) and fit.cstat in ('RF')) OR (fit.pool_quantity = 1 AND fit.cstat = 'RF'))" & _
                " GROUP BY fit.trip_id, fit.supplier_id, fit.pool_quantity, fit.detail_date, fit.no_days, fit.supplier_code, fit.comments, fit.package_id, fit.room_type_id, fit.code1, fit.guest_config_id, fit.contract_id, fit.supplier_id, fit.cstat, fit.brand, fit.description, fit.third_party_id, fit.orig_sup, fit.share_id, fit.voucher, fit.office_id, fit.department_id, cnt.pax_weight, lkp.id, lkp.description"
    ' end

    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        saveSup = 0
        tmpsupcode = 0
        tmpdetdate = 0
        tmpcomm = 0
        tmpqty = 0
        tmpDays = 0
        tmpOffice = 0
        tmpDept = 0
                
        brand = RECSET(0)("brand")
        
        msgtype = ""
        txtSQL$ = "SELECT distinct pool_quantity FROM dbo.fit_trip_room_view (nolock) WHERE trip_id = " & Me.tagData & " and supplier_id = " & RECSET(0)("supplier_id") & " and ((pool_quantity IN (0,3) and cstat in ('RF')) OR (pool_quantity = 1 AND cstat = 'RF')) "
        If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
            If RECSET(1).RecordCount > 0 Then
                If RECSET(1).RecordCount = 1 Then
                    If RECSET(1)("pool_quantity") = 3 Then
                        msgtype = "Cancellation"
                    Else
                        msgtype = "New Request"
                    End If
                Else
                    msgtype = "Amendment"
                End If
            End If
        End If
                                
        i = 0
        
        'Get subject details
        If vb6IsNull(RECSET(0)("description")) Then
            txtSubject = brand & " Ref # " & Me.tagData & " - FIT - " & UCase(Trim(last_name)) & IIf(msgtype <> "", " - " & msgtype, "")
        Else
            txtSubject = brand & " Ref # " & Me.tagData & " - Tour " & Trim(RECSET(0)("description")) & " - " & UCase(last_name) & IIf(msgtype <> "", " - " & msgtype, "")
        End If
        message = "Hello," & vbCr & vbLf & vbCr & vbLf & brand & " Reference # " & Me.tagData & vbCr & vbLf

        If msgtype = "New Request" Then
            message = message & vbCr & vbLf & "Please confirm the following new request(s)."
        ElseIf msgtype = "Cancellation" Then
            message = message & vbCr & vbLf & "Please cancel the following." ' APP-3771
        ElseIf msgtype = "Amendment" Then
            message = message & vbCr & vbLf & "Please confirm the following amendment(s)."
        End If
        
        Do Until RECSET(0).EOF
            i = i + 1
            brand = RECSET(0)("brand")
            
            If RECSET(0)("third_party_id") > 0 Then
                curSup = RECSET(0)("third_party_id")
                origSup = RECSET(0)("orig_sup")
            Else
                curSup = RECSET(0)("supplier_id")
                origSup = RECSET(0)("supplier_id")
            End If
            
            If Not (curSup = RECSET(0)("supplier_id") And tmpsupcode = RECSET(0)("supplier_type") And tmpdetdate = RECSET(0)("detail_date") And tmpcomm = RECSET(0)("comments") And tmpqty = RECSET(0)("qty") And tmpDays = RECSET(0)("no_days")) Then
                'kc ensure we only print 1 line item pre required item.
                If saveSup <> curSup Then
                    If i > 1 Then
                        If saveThird > 0 Then
                            saveSup = saveThird
                        End If
                             
                        txtSQL$ = "SELECT name, e_mail, fax, country_id FROM dbo.supplier_message_view (nolock) WHERE supplier_id = " & saveSup
                        If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                            If Len(Format(RECSET(3)("e_mail"))) > 1 Then
                                txtAddress$ = "SMTP:" & Format(RECSET(3)("e_mail"))
                            Else
                                If Not vb6IsNull(RECSET(3)("fax")) Then
                                    txtAddress$ = "fax:@" & RECSET(3)("fax")
                                End If
                            End If
                        End If
                         
                        txtName$ = Trim$(RECSET(3)("name"))
                        'KC Insert pax hotel requests/comments
                        'don't inculde hotel and pax details for Captain's Choice
                        If inclPaxReq Then
                            If cruise_flag = True Then
                                txtSQL$ = "select prv.trip_id, prv.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, prv.description as pax_description, 1 as pax_description_type" & _
                                        " from dbo.udf_pax_request_view1(" & Me.tagData & ") as prv " & _
                                        " left join dbo.pax_list (nolock) as pl on prv.trip_id = pl.trip_id " & _
                                                                            " and prv.pax_id = pl.pax_id " & _
                                        " where prv.type = 2 " & _
                                        " UNION " & _
                                        " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.hotel_comments as pax_description, 2 as pax_description_type" & _
                                        " from dbo.pax_list (nolock) as pl " & _
                                        " where pl.trip_id = " & Me.tagData & _
                                        " and len(pl.hotel_comments) > 0 " & _
                                        " UNION " & _
                                        " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.cruise_comments as pax_description, 3 as pax_description_type" & _
                                        " from pax_list (nolock) as pl " & _
                                        " where pl.trip_id = " & Me.tagData & _
                                        " and len(pl.cruise_comments) > 0 " & _
                                        " order by trip_id, pax_id, pax_description_type"
                            Else
                                txtSQL$ = "select prv.trip_id, prv.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, prv.description as pax_description, 1 as pax_description_type" & _
                                        " from dbo.udf_pax_request_view1(" & Me.tagData & ") as prv " & _
                                        " left join dbo.pax_list (nolock) as pl on prv.trip_id = pl.trip_id " & _
                                                                            " and prv.pax_id = pl.pax_id " & _
                                        " where prv.type = 2 " & _
                                        " UNION " & _
                                        " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.hotel_comments as pax_description, 2 as pax_description_type" & _
                                        " from dbo.pax_list (nolock) as pl " & _
                                        " where pl.trip_id = " & Me.tagData & _
                                        " and len(pl.hotel_comments) > 0 " & _
                                        " order by trip_id, pax_id, pax_description_type"
                            End If
                            If Not (ATTEMPT(1, QUERY, txtSQL$, True) < 0) Then
                                message = message & vbCr & vbLf
                                Do While Not RECSET(1).EOF
                                    If CInt(RECSET(1)("pax_description_type")) = 2 Then 'Hotel Comments
                                        If tmpOffice <> 18 Then 'Not Captains Choice
                                            message = message & vbCr & vbLf & RECSET(1)("pax_description") & " - " & RECSET(1)("pax_name")
                                        End If
                                    Else
                                        message = message & vbCr & vbLf & RECSET(1)("pax_description") & " - " & RECSET(1)("pax_name")
                                    End If
                                    RECSET(1).MoveNext
                                Loop
                            End If
                            cruise_flag = False
                        End If
                        
                        If msgtype <> "Cancellation" And showPaxWeights = True Then
                            message = message & vbCr & vbLf & vbCr & vbLf & msgPaxWeight
                            showPaxWeights = False
                        End If
                         
                        ' APP-1625 - On Request Message to include Health & Mobility comments
                        If msgtype <> "Cancellation" Then
                            txtSQL$ = "select Health_Mobility, first_name + ' ' + last_name as pax_name from pax_list where Health_Mobility <> '' and trip_id = " & Me.tagData
                            If Not (ATTEMPT(1, QUERY, txtSQL$, True) < 0) Then
                                'message = message & vbCr & vbLf
                                Do While Not RECSET(1).EOF
                                    message = message & vbCr & vbLf & "Medical and Mobility Comments: " & RECSET(1)("Health_Mobility") & " - " & RECSET(1)("pax_name")
                                    RECSET(1).MoveNext
                                Loop
                            End If
                        End If
                        'get user name
                        'get user company
                        txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, office_name, company_name, a.department_id, department, a.fax, phone, email, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, users.office_id FROM dbo.users (nolock), dbo.company (nolock), dbo.department_view (nolock) as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
                        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                            'Don't display payment info for Captain's Choice users.
                            'Don't dispay payment info if there are only cancellation items on this message
                            ' dc-mod #1463
                            If msgtype <> "Cancellation" Then
                                message = message & vbCr & vbLf
                                If smokeFlag = True Then
                                    message = message & vbCr & vbLf
                                    message = message & "Please allocate non smoking rooms unless otherwise stated."
                                End If
                                smokeFlag = False   'reset flag
                                message = message & vbCr & vbLf
                                message = message & "Please provide your booking/confirmation number for our records."
                            End If
                            
                            message = message & vbCr & vbLf & vbCr & vbLf & "Thanks & Regards,"
                            message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("user_name")
                            
                            'Connections (display office name)
                            If RECSET(1)("office_id") = 14 Then
                                message = message & vbCr & vbLf & RECSET(1)("office_name") & vbCr & vbLf & RECSET(1)("department")
                            ElseIf RECSET(1)("office_id") = 8 And (RECSET(1)("department_id") = 57 Or RECSET(1)("department_id") = 59) Then  'Top Deck Travel
                                message = message & vbCr & vbLf & "Top Deck Travel" & vbCr & vbLf & RECSET(1)("department")
                            ElseIf RECSET(1)("office_id") = 3 And (RECSET(1)("department_id") = 58) Then   'Billy Can/Sahara
                                message = message & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(1)("department")
                            ElseIf RECSET(1)("office_id") = 18 Then
                                message = message & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(1)("department")
                            ElseIf RECSET(1)("office_id") = 19 Then
                                message = message & vbCr & vbLf & "GW Travel Limited" & vbCr & vbLf & RECSET(1)("department")
                            Else
                                message = message & vbCr & vbLf & RECSET(1)("company_name") & vbCr & vbLf & RECSET(1)("department")
                            End If
                            message = message & vbCr & vbLf & "Phone: " & RECSET(1)("phone")
                            message = message & vbCr & vbLf & "Fax: " & RECSET(1)("fax")
                            If RECSET(1)("office_id") = 13 Then
                                message = message & vbCr & vbLf & "Email:  " & RECSET(1)("email")
                            End If
                            message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("address_1")
                            If Len(RECSET(1)("address_2")) > 0 Then
                                message = message & vbCr & vbLf & RECSET(1)("address_2")
                            End If
                            If Len(RECSET(1)("address_3")) > 0 Then
                                message = message & vbCr & vbLf & RECSET(1)("address_3")
                            End If
                            message = message & vbCr & vbLf & RECSET(1)("city") & "   " & RECSET(1)("state_name") & "   " & RECSET(1)("zip")
                            message = message & vbCr & vbLf & Trim(RECSET(1)("country_name"))
                        End If
                        
                        ' dc-mod #1463
                        If msgtype <> "Cancellation" Then
                            If Not (tmpOffice = 8 And (tmpDept = 57 Or tmpDept = 59)) And tmpOffice <> 18 And tmpOffice <> 19 Then
                                message = message & vbCr & vbLf & vbCr & vbLf
                                
                                If tmpOffice = 14 Then
                                    'Topdeck Office
                                    message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Topdeck Tours Pty Ltd, PO Box 10306, Adelaide Street, BRISBANE QLD 4000 AUSTRALIA or email to accounts@topdeck.travel or fax to +61 7 3041 8199."
                                Else
                                    message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Australian Pacific Touring Pty Ltd, PO Box 850, MOORABBIN VIC 3189 AUSTRALIA or email to accpay@aptouring.com.au or fax to +61 3 8526 1780."
                                End If
                                
                                message = message & "  Please note: any amendments to this advice (additional bookings or cancellations) should also be provided with your invoice."
                            End If
                        End If
                        ' end
                         
                        txtSQL$ = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, creation_date, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.tagData & ", " & CDbl(GetId("MESSAGE")) & ", " & saveSup & ", convert(datetime,GETDATE(),1), '" & FixQuote(gUSRID) & "', '" & FixQuote(txtSubject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & FixQuote(txtName$) & "', '" & txtAddress$ & "', 'B')"
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            Exit Sub
                        End If
                        
                        showPaxWeights = False
                                                     
                        msgtype = ""
                        txtSQL$ = "SELECT distinct pool_quantity FROM dbo.fit_trip_room_view (nolock) WHERE trip_id = " & Me.tagData & " and supplier_id = " & RECSET(0)("supplier_id") & " and ((pool_quantity IN (0,3) and cstat in ('RF')) OR (pool_quantity = 1 AND cstat = 'RF')) "
                        If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                            If RECSET(1).RecordCount > 0 Then
                                If RECSET(1).RecordCount = 1 Then
                                    If RECSET(1)("pool_quantity") = 3 Then
                                        msgtype = "Cancellation"
                                    Else
                                        msgtype = "New Request"
                                    End If
                                Else
                                    msgtype = "Amendment"
                                End If
                            End If
                        End If
                        
                        'Get subject details
                        If vb6IsNull(RECSET(0)("description")) Then
                            txtSubject = brand & " Ref # " & Me.tagData & " - FIT - " & UCase(Trim(last_name)) & IIf(msgtype <> "", " - " & msgtype, "")
                        Else
                            txtSubject = brand & " Ref # " & Me.tagData & " - Tour " & Trim(RECSET(0)("description")) & " - " & UCase(last_name) & IIf(msgtype <> "", " - " & msgtype, "")
                        End If
                        
                        message = "Hello," & vbCr & vbLf & vbCr & vbLf & brand & " Reference # " & Me.tagData & vbCr & vbLf
                        
                        If msgtype = "New Request" Then
                            message = message & vbCr & vbLf & "Please confirm the following new request(s)."
                        ElseIf msgtype = "Cancellation" Then
                            message = message & vbCr & vbLf & "Please cancel the following." ' APP-3771
                        ElseIf msgtype = "Amendment" Then
                            message = message & vbCr & vbLf & "Please confirm the following amendment(s)."
                        End If
                    End If
                End If
                saveSup = curSup
                    
                txtPax$ = ""
                txtPaxNo = ""
                j = 0
                
                txtSQL$ = "SELECT DISTINCT pax_id, pax_name, pax_type_desc, discount_card_no, age"
                txtSQL$ = txtSQL$ & " FROM  ("
                txtSQL$ = txtSQL$ & " SELECT DISTINCT pax_id, pax_name, pax_type_desc, discount_card_no, age"
                txtSQL$ = txtSQL$ & " , comments = case"
                txtSQL$ = txtSQL$ & " when pool_quantity = 3 then"
                txtSQL$ = txtSQL$ & " case"
                txtSQL$ = txtSQL$ & " when dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) > 0 and dbo.rat(')', rtrim(comments) + ' ' + rtrim(comments3), 1) > 1 then"
                txtSQL$ = txtSQL$ & " rtrim(left(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''), dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) - 1))"
                txtSQL$ = txtSQL$ & " else"
                txtSQL$ = txtSQL$ & " rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))"
                txtSQL$ = txtSQL$ & " end"
                txtSQL$ = txtSQL$ & " else"
                txtSQL$ = txtSQL$ & " rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))"
                txtSQL$ = txtSQL$ & " end"
                txtSQL$ = txtSQL$ & " FROM dbo.fit_room_item_view(nolock)"
                ' F632 KT 5/6/12 Have to match on exact date/time, not the complete day
'                txtSQL$ = txtSQL$ & " WHERE trip_id = " & Me.tagData & " AND supplier_code = " & RECSET(0)("supplier_type") & " AND detail_date >= '" & RECSET(0)("detail_date") & "'"
'               txtSQL$ = txtSQL$ & " AND detail_date < '" & DateAdd("d", 1, RECSET(0)("detail_date")) & "'"
                txtSQL$ = txtSQL$ & " WHERE trip_id = " & Me.tagData & " AND supplier_code = " & RECSET(0)("supplier_type") & " AND detail_date = '" & RECSET(0)("detail_date") & "'"
                
                txtSQL$ = txtSQL$ & " AND ((pool_quantity IN (0,3) and cstat in ('RF')) OR (pool_quantity = 1 AND cstat = 'RF'))"
                txtSQL$ = txtSQL$ & " AND pool_quantity = " & RECSET(0)("pool_quantity")
                txtSQL$ = txtSQL$ & " ) as tmp01"
                txtSQL$ = txtSQL$ & " WHERE rtrim(comments) = '" & FixQuote(Trim$(RECSET(0)("comments"))) & "'"
                'txtSQL$ = "SELECT DISTINCT pax_id, pax_name, pax_type_desc, discount_card_no, age FROM dbo.fit_room_item_view (nolock) WHERE trip_id = " & Me.tagData & " AND supplier_code = " & RECSET(0)("supplier_type") & " AND detail_date >= '" & RECSET(0)("detail_date") & "' AND detail_date < '" & DateAdd("d", 1, RECSET(0)("detail_date")) & "' AND rtrim(replace(comments, '(Captains Choice)','')) + ' ' + rtrim(comments3) = '" & FixQuote(Trim$(RECSET(0)("comments"))) & "'"
                'txtSQL$ = txtSQL$ & "and ((pool_quantity IN (0,3) and cstat in ('RF')) OR (pool_quantity = 1 AND cstat = 'RF')) and pool_quantity = " & RECSET(0)("pool_quantity")
                txtSQL$ = Replace(txtSQL$, vbCr, "", 1)
                txtSQL$ = Replace(txtSQL$, vbLf, "", 1)
                If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                    Do Until RECSET(2).EOF
                        j = j + 1
                        If j = 1 Then
                            txtPax$ = Format(RECSET(2)("pax_name")) & " (" & RECSET(2)("pax_type_desc") & IIf(RECSET(2)("age") > 0, " " & CStr(RECSET(2)("age")) & "yrs", "") & ")"
                            txtPaxNo = RECSET(2)("pax_id")
                        Else
                            txtPax$ = txtPax$ & " / " & Format(RECSET(2)("pax_name")) & " (" & RECSET(2)("pax_type_desc") & IIf(RECSET(2)("age") > 0, " " & CStr(RECSET(2)("age")) & "yrs", "") & ")"
                            txtPaxNo = txtPaxNo & "," & RECSET(2)("pax_id")
                        End If
                        'Show Pensioner/Senior Card#
                        'Supplier# 203 (TT-Line Company Pty Ltd) or # 2703 (Queensland Rail)
                        'Department is either Tour Services (# 16) or Documentation (# 5)
                        If Trim(RECSET(2)("discount_card_no")) <> "" And (curSup = 203 Or curSup = 2703) And (RECSET(0)("department_id") = 5 Or RECSET(0)("department_id") = 16) Then
                            txtPax$ = txtPax$ & "# " & Trim(RECSET(2)("discount_card_no"))
                        End If
                        RECSET(2).MoveNext
                    Loop
                End If
               
                txtQty$ = RECSET(0)("qty")
               
               
                If CInt(RECSET(0)("pax_weight")) = 1 Then
                    showPaxWeights = True
                    
                    txtSQL$ = "SELECT DISTINCT pax_id, first_name, last_name, pax_weight, pax_weight_type " & _
                            " FROM dbo.fit_room_item_view (nolock) " & _
                            " WHERE trip_id = " & Me.tagData & _
                            " AND supplier_code = " & RECSET(0)("supplier_type") & _
                            " AND detail_date = '" & RECSET(0)("detail_date") & _
                            "' AND package_id = " & RECSET(0)("package_id") & _
                            " AND contract_id = " & RECSET(0)("contract_id") & _
                            " AND supplier_id = " & RECSET(0)("supplier_id") & _
                            " AND guest_config_id = " & RECSET(0)("guest_config_id") & _
                            " AND room_type_id = " & RECSET(0)("room_type_id") & _
                            " AND code1 = " & RECSET(0)("code1")
                    
                    If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                        msgPaxWeight = ""
                        Do Until RECSET(2).EOF
                            If RECSET(2)("pax_weight") = 0 Then
                                msgPaxWeight = msgPaxWeight & "Pax Weight TBA - " & RECSET(2)("first_name") & " " & RECSET(2)("last_name") & vbCr & vbLf
                            Else
                                msgPaxWeight = msgPaxWeight & "Pax Weight " & RECSET(2)("pax_weight") & " " & RECSET(2)("pax_weight_type") & " - " & RECSET(2)("first_name") & " " & RECSET(2)("last_name") & vbCr & vbLf
                            End If
                            RECSET(2).MoveNext
                        Loop
                    End If
                End If
               
                'check pool_qty - set to "" if request else "cancel"
                'if inv_type is AR or AF, modify message
                If RECSET(0)("from_allot") = 1 Then
                    extra_text = "from our allotment/charter "
                Else
                    extra_text = ""
                End If
                If RECSET(0)("pool_quantity") = 3 Then
                    message = message & vbCr & vbLf
                    Status = "Please Cancel " & extra_text & "- "
                Else
                    message = message & vbCr & vbLf
                    Status = "Please Book " & extra_text & "- "
                    inclPaxReq = True
                End If
                
                ' dc-mod #1463
                Dim newComments
                newComments = Replace(RECSET(0)("comments"), "(0.00)", "")
                
                If RECSET(0)("is_meals_provided") = 1 Then
                    newComments = Replace(newComments, RECSET(0)("meals_code"), RECSET(0)("new_meals_code"))
                End If
                
                Select Case RECSET(0)("supplier_type")
                Case 1, 10, 12:
                    If RECSET(0)("share_id") Then
                        message = message & vbCr & vbLf & Status & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Passenger(s) " & newComments
                        If Len(txtPax$) > 1 Then
                            message = message & " For " & txtPax$
                        End If
                    Else
                        message = message & vbCr & vbLf & Status & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Room(s) " & newComments
                        If Len(txtPax$) > 1 Then
                            message = message & " For " & txtPax$
                        End If
                    End If
                    If RECSET(0)("pool_quantity") <> 3 And RECSET(0)("supplier_type") = 10 Then
                        txtSQL$ = "SELECT contract.description, fit.pax_id, fit.first_name, fit.last_name " & _
                                " FROM dbo.fit_room_item_view (nolock) as fit " & _
                                " INNER JOIN dbo.contract (nolock) on fit.contract_id = contract.contract_id " & _
                                " WHERE trip_id = " & Me.tagData & _
                                " AND convert(datetime, convert(varchar(11), fit.detail_date, 106)) = convert(datetime, '" & Format(RECSET(0)("detail_date"), gDateFmt) & "')" & _
                                " AND fit.supplier_code = 5 " & _
                                " AND fit.room_type_id = 360 " & _
                                " AND fit.pax_id in (" & txtPaxNo & ") " & _
                                " ORDER BY fit.pax_id "
                        If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                            Do While Not RECSET(3).EOF
                                message = message & vbCr & vbLf & vbCr & vbLf & "Dining - " & RECSET(3)("description") & " - " & Trim(RECSET(3)("first_name")) & " " & Trim(RECSET(3)("last_name"))
                                RECSET(3).MoveNext
                            Loop
                        End If
                    End If
                    smokeFlag = True
                Case 8:
                    message = message & vbCr & vbLf & Status & "IN " & Format(RECSET(0)("detail_date"), "mmm d") & " OUT " & Format(DateAdd("d", RECSET(0)("no_days"), RECSET(0)("detail_date")), "mmm d yyyy") & " - " & txtQty$ & " Passenger(s) " & newComments
                    If Len(txtPax$) > 1 Then
                        message = message & " For " & txtPax$
                    End If
                    smokeFlag = True
                Case 2, 3, 4:
                    If j = 0 Then
                        j = txtQty$
                    End If
                    message = message & vbCr & vbLf & Status & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("no_days") & " day(s), " & newComments & ", " & j & " Passenger(s)"
                    If Len(txtPax$) > 1 Then
                        message = message & " for " & txtPax$
                    End If
                Case Else
                    message = message & vbCr & vbLf & Status & "ON " & Format(RECSET(0)("detail_date"), "mmm d yyyy") & " - " & RECSET(0)("no_days") & "  Day(s) " & newComments & ", " & j & " Passenger(s)"
                    If Len(txtPax$) > 1 Then
                         message = message & " for " & txtPax$
                    End If
                End Select
                ' end
            End If

            tmpsupcode = RECSET(0)("supplier_type")
            tmpdetdate = RECSET(0)("detail_date")
            tmpcomm = RECSET(0)("comments")
            tmpqty = RECSET(0)("qty")
            tmpDays = RECSET(0)("no_days")
            tmpOffice = RECSET(0)("office_id")
            tmpDept = RECSET(0)("department_id")
            
            ' Check if we have to print any Packup and Dropoff information in the email
            txtSQL$ = "select distinct destination_id, supplier_id, pool_code from dbo.fit_trip_detail_supplier where trip_id = " & Me.tagData & " and detail_date = '" & Format$(RECSET(0)("detail_date"), "dd mmm yyyy HH:MM:SS") & "' and supplier_type = 2 and Cstat = 'RF' and pool_quantity <> 3"
            If ATTEMPT(4, QUERY, txtSQL$, False) > 0 Then
               Do Until RECSET(4).EOF
                    txtSQL$ = "usp_Process_Transfers7"
                    Set cmd = SetSQLStoredProc(txtSQL$, gDB, _
                        "@input_cutoff", 0, _
                        "@input_office", tmpOffice, _
                        "@input_dept", tmpDept, _
                        "@input_city", RECSET(4)("destination_id"), _
                        "@input_supplier", RECSET(4)("supplier_id"), _
                        "@input_date", Format(tmpdetdate, "dd mmm yyyy HH:MM;SS"), _
                        "@input_allotment", RECSET(4)("pool_code"))
                    cmd.CommandTimeout = 120
                    Set RECSET(5) = cmd.Execute
                    If Not RECSET(5).EOF Then RECSET(5).Filter = "Trip_id = " & Me.tagData ' Only want current trips records
                    ' The routine above creates a record for each passenger, the names have already been displayed above, we only want
                    ' to display the pickup and drop info, like flight details etc
                    If Not RECSET(5).EOF Then
                        RECSET(5).MoveFirst
                        sPickupInfo = ""
                        sDropoffInfo = ""
                        Do Until RECSET(5).EOF
                            ' There might be Nulls in the fields below and you can not trim a Null field
                            If IsNull(RECSET(5)("Pickup_Info")) Then
                                sCurrentPickupInfo = ""
                            Else
                                sCurrentPickupInfo = Trim$(RECSET(5)("Pickup_Info"))
                            End If
                            
                            If IsNull(RECSET(5)("Dropoff_Info")) Then
                                sCurrentDropoffInfo = ""
                            Else
                                sCurrentDropoffInfo = Trim$(RECSET(5)("Dropoff_Info"))
                            End If
                            ' Only print the information if it has not already been printed
                            If sPickupInfo <> sCurrentPickupInfo Or sDropoffInfo <> sCurrentDropoffInfo Then
                                message = message & vbCr & vbLf & vbCr & vbLf & "Pickup Information : " & IIf(IsNull(RECSET(5)("Pickup_Info")), " ", RECSET(5)("Pickup_Info"))
                                message = message & vbCr & vbLf & "Dropoff Information: " & IIf(IsNull(RECSET(5)("Dropoff_Info")), " ", RECSET(5)("Dropoff_Info"))
                                sPickupInfo = sCurrentPickupInfo
                                sDropoffInfo = sCurrentDropoffInfo
                            End If
                            RECSET(5).MoveNext
                        Loop
                    End If
                    RECSET(4).MoveNext
                Loop
            End If

            If (RECSET(0)("cstat") = "RF" Or RECSET(0)("cstat") = "D") Then
               txtSQL$ = "UPDATE dbo.fit_trip_detail_supplier SET cstat = 'SF' WHERE trip_id = " & Me.tagData & " AND detail_date = '" & RECSET(0)("detail_date") & "' AND package_id = " & RECSET(0)("package_id") & " AND contract_id = " & RECSET(0)("contract_id") & " AND supplier_type = " & RECSET(0)("supplier_type") & " AND supplier_id = " & origSup & " AND guest_config_id = " & RECSET(0)("guest_config_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND cstat IN ('RF','D') AND pool_quantity = " & RECSET(0)("pool_quantity")
                txtSQL$ = txtSQL$ & " AND '" & FixQuote(Trim$(RECSET(0)("comments"))) & "' = case " & _
                                        " when pool_quantity = 3 then " & _
                                                " case " & _
                                                " when dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) > 0 and dbo.rat(')', rtrim(comments) + ' ' + rtrim(comments3), 1) > 1 then " & _
                                                    " ltrim(rtrim(left(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''), dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) - 1))) " & _
                                                " Else " & _
                                                    " ltrim(rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))) " & _
                                                " End " & _
                                        " else " & _
                                              " ltrim(rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))) " & _
                                        " end"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            ElseIf RECSET(0)("cstat") = "R" Then
                txtSQL$ = "UPDATE dbo.fit_trip_detail_supplier SET cstat = 'C' WHERE trip_id = " & Me.tagData & " AND detail_date = '" & RECSET(0)("detail_date") & "' AND package_id = " & RECSET(0)("package_id") & " AND contract_id = " & RECSET(0)("contract_id") & " AND supplier_type = " & RECSET(0)("supplier_type") & " AND supplier_id = " & origSup & " AND guest_config_id = " & RECSET(0)("guest_config_id") & " AND room_type_id = " & RECSET(0)("room_type_id") & " AND code1 = " & RECSET(0)("code1") & " AND cstat ='R'"
                txtSQL$ = txtSQL$ & " AND '" & FixQuote(Trim$(RECSET(0)("comments"))) & "' = case " & _
                                        " when pool_quantity = 3 then " & _
                                                " case " & _
                                                " when dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) > 0 and dbo.rat(')', rtrim(comments) + ' ' + rtrim(comments3), 1) > 1 then " & _
                                                    " ltrim(rtrim(left(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''), dbo.rat('(', rtrim(comments) + ' ' + rtrim(comments3), 1) - 1))) " & _
                                                " Else " & _
                                                    " ltrim(rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))) " & _
                                                " End " & _
                                        " else " & _
                                              " ltrim(rtrim(replace(rtrim(comments) + ' ' + rtrim(comments3), '(Captains Choice)',''))) " & _
                                        " end"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
                End If
            End If

            If tmpsupcode = 10 Then
                cruise_flag = True
            End If
            RECSET(0).MoveNext
        Loop

        txtSQL$ = "SELECT e_mail, fax, country_id FROM dbo.supplier_message_view (nolock) WHERE supplier_id = " & saveSup
        If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
            If Not vb6IsNull(RECSET(3)("e_mail")) And Trim$(Len(RECSET(3)("e_mail"))) > 1 Then
                saveType = "Email"
            ElseIf Not vb6IsNull(RECSET(3)("fax")) And Trim$(Len(RECSET(3)("fax"))) > 1 Then
                saveType = "Fax"
            End If
            
            'don't inculde hotel and pax details for Captain's Choice
            If inclPaxReq Then
                If cruise_flag = True Then
                    txtSQL$ = "select prv.trip_id, prv.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, prv.description as pax_description, 1 as pax_description_type" & _
                            " from dbo.udf_pax_request_view1(" & Me.tagData & ") as prv " & _
                            " left join dbo.pax_list (nolock) as pl on prv.trip_id = pl.trip_id " & _
                                                                " and prv.pax_id = pl.pax_id " & _
                            " where prv.type = 2 " & _
                            " UNION " & _
                            " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.hotel_comments as pax_description, 2 as pax_description_type" & _
                            " from dbo.pax_list (nolock) as pl " & _
                            " where pl.trip_id = " & Me.tagData & _
                            " and len(pl.hotel_comments) > 0 " & _
                            " UNION " & _
                            " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.cruise_comments as pax_description, 3 as pax_description_type" & _
                            " from pax_list (nolock) as pl " & _
                            " where pl.trip_id = " & Me.tagData & _
                            " and len(pl.cruise_comments) > 0 " & _
                            " order by trip_id, pax_id, pax_description_type"
                Else
                    txtSQL$ = "select prv.trip_id, prv.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, prv.description as pax_description, 1 as pax_description_type" & _
                            " from dbo.udf_pax_request_view1(" & Me.tagData & ") as prv " & _
                            " left join dbo.pax_list (nolock) as pl on prv.trip_id = pl.trip_id " & _
                                                                " and prv.pax_id = pl.pax_id " & _
                            " where prv.type = 2 " & _
                            " UNION " & _
                            " select pl.trip_id, pl.pax_id, pl.first_name + ' ' + pl.last_name as pax_name, pl.hotel_comments as pax_description, 2 as pax_description_type" & _
                            " from dbo.pax_list (nolock) as pl " & _
                            " where pl.trip_id = " & Me.tagData & _
                            " and len(pl.hotel_comments) > 0 " & _
                            " order by trip_id, pax_id, pax_description_type"
                End If
                If Not (ATTEMPT(0, QUERY, txtSQL$, True) < 0) Then
                    message = message & vbCr & vbLf
                    Do While Not RECSET(0).EOF
                        If CInt(RECSET(0)("pax_description_type")) = 2 Then 'Hotel Comments
                            If tmpOffice <> 18 Then 'Not Captains Choice
                                message = message & vbCr & vbLf & RECSET(0)("pax_description") & " - " & RECSET(0)("pax_name")
                            End If
                        Else
                            message = message & vbCr & vbLf & RECSET(0)("pax_description") & " - " & RECSET(0)("pax_name")
                        End If
                        RECSET(0).MoveNext
                    Loop
                End If
                
                ' APP-1625 - On Request Message to include Health & Mobility comments
                If msgtype <> "Cancellation" Then
                    txtSQL$ = "select Health_Mobility, first_name + ' ' + last_name as pax_name from pax_list where Health_Mobility <> '' and trip_id = " & Me.tagData
                    If Not (ATTEMPT(1, QUERY, txtSQL$, True) < 0) Then
                        'message = message & vbCr & vbLf
                        Do While Not RECSET(1).EOF
                            message = message & vbCr & vbLf & "Medical and Mobility Comments: " & RECSET(1)("Health_Mobility") & " - " & RECSET(1)("pax_name")
                            RECSET(1).MoveNext
                        Loop
                    End If
                End If
            End If
            
            If msgtype <> "Cancellation" And showPaxWeights = True Then
                message = message & vbCr & vbLf & vbCr & vbLf & msgPaxWeight
            End If
            
            'get user name
            'get user company
            txtSQL$ = "SELECT first_name + ' ' + last_name as user_name, company_name, office_name, a.department_id, department, a.fax, email, phone, a.address_1, a.address_2, a.address_3, rtrim(a.city) as city, a.zip, a.state_name, a.country_name, users.office_id FROM dbo.users (nolock), dbo.company (nolock), dbo.department_view (nolock) as a WHERE usr_id = '" & FixQuote(gUSRID) & "' AND users.company_code = company.company_code AND users.department_id = a.department_id"
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            
                'Don't dispay payment info if there are only cancellation items on this message
                ' dc-mod #1463
                If msgtype <> "Cancellation" Then
                    message = message & vbCr & vbLf
                    If smokeFlag = True Then
                        message = message & vbCr & vbLf
                        message = message & "Please allocate non smoking rooms unless otherwise stated."
                    End If
                    smokeFlag = False   'reset flag
                    message = message & vbCr & vbLf
                    message = message & "Please provide your booking/confirmation number for our records."
                End If
                
                message = message & vbCr & vbLf & vbCr & vbLf & "Thanks & Regards"
                message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("user_name")
                
                'Connections(display office name)
                If RECSET(1)("office_id") = 14 Then
                    message = message & vbCr & vbLf & RECSET(1)("office_name") & vbCr & vbLf & RECSET(1)("department")
                ElseIf RECSET(1)("office_id") = 8 And (RECSET(1)("department_id") = 57 Or RECSET(1)("department_id") = 59) Then  'Top Deck Travel
                    message = message & vbCr & vbLf & "Top Deck Travel" & vbCr & vbLf & RECSET(1)("department")
                ElseIf RECSET(1)("office_id") = 3 And (RECSET(1)("department_id") = 58) Then   'Billy Can/Sahara
                    message = message & vbCr & vbLf & "Intrepid Connections" & vbCr & vbLf & RECSET(1)("department")
                ElseIf RECSET(1)("office_id") = 18 Then   'Captain's Choice
                     message = message & vbCr & vbLf & "The Captain's Choice Tour" & vbCr & vbLf & RECSET(1)("department")
                ElseIf RECSET(1)("office_id") = 19 Then   'GW Travel
                     message = message & vbCr & vbLf & "GW Travel Limited" & vbCr & vbLf & RECSET(1)("department")
                Else
                    message = message & vbCr & vbLf & RECSET(1)("company_name") & vbCr & vbLf & RECSET(1)("department")
                End If
                message = message & vbCr & vbLf & "Phone: " & RECSET(1)("phone")
                message = message & vbCr & vbLf & "Fax: " & RECSET(1)("fax")
                If RECSET(1)("office_id") = 13 Then
                    message = message & vbCr & vbLf & "Email:  " & RECSET(1)("email")
                End If
                message = message & vbCr & vbLf & vbCr & vbLf & RECSET(1)("address_1")
                If Len(RECSET(1)("address_2")) > 0 Then
                    message = message & vbCr & vbLf & RECSET(1)("address_2")
                End If
                If Len(RECSET(1)("address_3")) > 0 Then
                    message = message & vbCr & vbLf & RECSET(1)("address_3")
                End If
                message = message & vbCr & vbLf & RECSET(1)("city") & "   " & RECSET(1)("state_name") & "   " & RECSET(1)("zip")
                message = message & vbCr & vbLf & Trim(RECSET(1)("country_name"))
            End If
            
            ' dc-mod #1463
            If msgtype <> "Cancellation" Then
                If Not (tmpOffice = 8 And (tmpDept = 57 Or tmpDept = 59)) And tmpOffice <> 18 And tmpOffice <> 19 Then
                    message = message & vbCr & vbLf & vbCr & vbLf
                    
                    If tmpOffice = 14 Then
                        'Topdeck Office
                        message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Topdeck Tours Pty Ltd, PO Box 10306, Adelaide Street, BRISBANE QLD 4000 AUSTRALIA or email to accounts@topdeck.travel or fax to +61 7 3041 8199."
                    Else
                        message = message & "VENDOR: For payment, please retain this advice and forward with your Tax Invoice to: Australian Pacific Touring Pty Ltd, PO Box 850, MOORABBIN VIC 3189 AUSTRALIA or email to accpay@aptouring.com.au or fax to +61 3 8526 1780."
                    End If
                    
                    message = message & "  Please note: any amendments to this advice (additional bookings or cancellations) should also be provided with your invoice."
                End If
            End If
            ' end
                        
            txtSQL$ = "SELECT name, e_mail FROM dbo.supplier_message_view (nolock) WHERE supplier_id = " & saveSup
            If ATTEMPT(3, QUERY, txtSQL$, False) > 0 Then
                If Not vb6IsNull(RECSET(3)("name")) Then
                    txtName$ = RECSET(3)("name")
                Else
                    txtName$ = ""
                End If
                If Not vb6IsNull(RECSET(3)("e_mail")) Then
                    txtAddress$ = "SMTP:" & RECSET(3)("e_mail")
                Else
                    txtAddress$ = ""
                End If
            End If

            txtSQL$ = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, creation_date, message_type, usr_id, message_subject, message_content, message_code, message_status, recipient_name, recipient_address, message_source) Values (" & Me.tagData & ", " & CDbl(GetId("MESSAGE")) & ", " & saveSup & ", convert(datetime,GETDATE(),1), '" & saveType & "', '" & FixQuote(gUSRID) & "', '" & FixQuote(txtSubject) & "', '" & FixQuote(message) & "', 1, 'Pending', '" & FixQuote(txtName$) & "', '" & FixQuote(txtAddress$) & "', 'B')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
    End If

    gDB.CommitTrans
    Call trvMessage_NodeClick(trvMessage.SelectedItem)
    
End Sub

Private Sub PickupAndDropoff(ByRef Pickup As String, ByRef Dropoff As String)

    Dim sFlightDetails  As String
    
    sFlightDetails = Trim$(RECSET(4)("airline_code")) & RECSET(4)("flight_no") & " " & RECSET(4)("orig") & " " & RECSET(4)("dest") & " " & RECSET(4)("departure_time") & " " & RECSET(4)("arrival_time")
    
    If UCase$(RECSET(4)("pickup")) = "AIRPORT" Then
        Pickup = sFlightDetails
        Dropoff = IIf(IsNull(RECSET(4)("Dropoff_Info")), " ", RECSET(4)("Dropoff_Info"))
    Else
        Dropoff = sFlightDetails
        Pickup = IIf(IsNull(RECSET(4)("Pickup_Info")), " ", RECSET(4)("Pickup_Info"))
    End If
        
End Sub
