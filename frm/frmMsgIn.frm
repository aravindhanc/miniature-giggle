VERSION 5.00
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMsgIn 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receive Incoming Message"
   ClientHeight    =   8610
   ClientLeft      =   1320
   ClientTop       =   1680
   ClientWidth     =   11025
   Icon            =   "frmMsgIn.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8610
   ScaleWidth      =   11025
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtaddr 
      Height          =   285
      Left            =   1440
      TabIndex        =   20
      Top             =   5280
      Width           =   7095
   End
   Begin MSComctlLib.ListView lstMsg 
      Height          =   3735
      Left            =   120
      TabIndex        =   17
      Top             =   360
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   6588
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
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
            Picture         =   "frmMsgIn.frx":000C
            Key             =   "attach"
         EndProperty
      EndProperty
   End
   Begin VB.CheckBox chkAct 
      Caption         =   "Active Message"
      Height          =   255
      Left            =   6960
      TabIndex        =   5
      Top             =   4200
      Width           =   1455
   End
   Begin VB.ComboBox cmbRef 
      Height          =   315
      Left            =   3480
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   4185
      Width           =   3255
   End
   Begin VB.TextBox txtRN 
      Height          =   255
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   2
      Text            =   "0"
      Top             =   4200
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   645
      Left            =   0
      ScaleHeight     =   645
      ScaleWidth      =   11025
      TabIndex        =   16
      Top             =   7965
      Width           =   11025
      Begin VB.CommandButton btnsel 
         Caption         =   "Confirm Service"
         Height          =   375
         Index           =   3
         Left            =   7680
         TabIndex        =   18
         Top             =   120
         Width           =   1335
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   2
         Left            =   6240
         TabIndex        =   15
         Top             =   120
         Width           =   1335
      End
      Begin VB.CommandButton btnsel 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   375
         Index           =   5
         Left            =   9120
         TabIndex        =   14
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnopt 
      Caption         =   "Attachment:"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   7560
      Width           =   1215
   End
   Begin VB.TextBox txtRef 
      Height          =   255
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   7
      Top             =   4560
      Width           =   6015
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "From:"
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   6
      Top             =   4560
      Width           =   975
   End
   Begin VB.TextBox txtItem 
      Height          =   1725
      Index           =   1
      Left            =   1440
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Top             =   5640
      Width           =   9255
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   9
      Top             =   4920
      Width           =   7095
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   4920
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   5880
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      AddressEditFieldCount=   1
      AddressModifiable=   0   'False
      AddressResolveUI=   0   'False
      FetchSorted     =   0   'False
      FetchUnreadOnly =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Address:"
      Height          =   255
      Left            =   720
      TabIndex        =   19
      Top             =   5280
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ref Type:"
      Height          =   255
      Index           =   4
      Left            =   2520
      TabIndex        =   3
      Top             =   4200
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ref #:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   1
      Top             =   4200
      Width           =   1095
   End
   Begin VB.Label lblAttach 
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   1680
      TabIndex        =   13
      Top             =   7560
      Width           =   9015
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Message:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   10
      Top             =   5640
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Subject:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   8
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Select a Message from your Email Inbox"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3735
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
         Caption         =   "C&onfirm Service(s)..."
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   5
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&View Attachment"
      End
   End
End
Attribute VB_Name = "frmMsgIn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Private bToggle As Boolean     'Boolean Flag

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

Private Sub btnopt_Click()
    optmnu_Click
End Sub
Private Sub btnsel_Click(Index As Integer)
    flemnu_Click (Index)
End Sub
Private Sub cmbRef_Click()

    If Loading Then Exit Sub
    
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

    btnsel(2).enabled = True
    flemnu(2).enabled = True
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, id$
Dim i, j As Integer
Dim msgtype As String
Dim attachName As String
Dim tmpAttach As String
Dim delFlag As Integer
Dim chkFlag As Integer
Dim arrRemove() As Integer

    Select Case Index
    Case 0:     'Find
        gCHANGE = False
        frmFindRefSel.Show vbModal
        If gCHANGE Then
            txtRef.Text = frmFindRefSel.grdRef.TextMatrix(frmFindRefSel.grdRef.row, 1)
            If frmFindRefSel.optRef(0).Value = True Then
                btnsel(0).Tag = 2
            Else
                btnsel(0).Tag = 1
            End If
            txtRef.Tag = frmFindRefSel.grdRef.RowData(frmFindRefSel.grdRef.row)
            Unload frmFindRefSel
            Set frmFindRefSel = Nothing
        End If
        
    Case 2:     'Save
        If MAPISession1.SessionID <= 0 Then Exit Sub
        chkFlag = 0
        ReDim arrRemove(0)
        If MsgBox("Would you like this message(s) deleted from your Inbox?", vbYesNo, GetAppTitle) = vbYes Then
            delFlag = 1
        Else
            delFlag = 0
        End If
        
        'pgh - Step through each message and process it if it's checked.
        'If no messages are checked and a message is selected then check the
        'selected message and set the pointer to that item to process it.
        For j = 1 To lstMsg.ListItems.count
            If lstMsg.ListItems(j).checked = True Then
                chkFlag = 1
                If lstMsg.ListItems(j).Selected = False Or j = 1 Then
                    lstMsg.ListItems(j).Selected = True
                    lstMsg_ItemClick lstMsg.ListItems(j)
                End If
                
                If Not IsNumeric(txtRN.Text) Or Val(txtRN.Text) <= 0 Then
                    Call MsgBox("The Ref# must be a number greater than 0.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                If MAPIMessages1.MsgCount > 0 Then
                    For i = 0 To MAPIMessages1.MsgCount - 1
                        MAPIMessages1.MsgIndex = i
                        If MAPIMessages1.MsgID = Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1)) Then
                            Exit For
                        End If
                    Next i
                    
                    txtItem(0).Text = FixQuote(txtItem(0).Text)
                    txtItem(1).Text = FixQuote(txtItem(1).Text)
                    
                    If MAPIMessages1.attachmentCount > 0 Then
                        For i = 0 To MAPIMessages1.attachmentCount - 1
                            MAPIMessages1.AttachmentIndex = i
                            If UCase(Right(MAPIMessages1.AttachmentName, 4)) <> ".STG" Then
                                If Len(MAPIMessages1.AttachmentName) > 0 Then
                                    tmpAttach = MAPIMessages1.AttachmentName
                                    Do Until InStr(1, tmpAttach, ".") <= 0
                                        tmpAttach = Right$(tmpAttach, Len(tmpAttach) - InStr(tmpAttach, "."))
                                    Loop
                                    attachName = tmpAttach
                                    attachName = GetId("MSG_ATTACH") & "." & attachName
                                    FileCopy MAPIMessages1.AttachmentPathName, gATTACHDIR & attachName
                                    Exit For
                                End If
                            End If
                        Next
                    Else
                        attachName = ""
                    End If
                    
                    If chkAct.Value = 0 Then
                        msgtype = ""
                    Else
                        msgtype = "O"
                    End If
                    
                    txtSQL$ = "INSERT INTO message (trip_id, message_id, supplier_id, date_sent, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source) VALUES "
                    txtSQL$ = txtSQL$ & "(" & Val(txtRN.Text) & ", " & CDbl(GetId("MESSAGE")) & ", " & txtRef.Tag & ", '" & Format(MAPIMessages1.MsgDateReceived, gDateFmtLng) & "', '" & msgtype & "', 'Received', '" & FixQuote(gUSRID) & "', '" & FixQuote(txtItem(0).Text) & "', '" & FixQuote(txtItem(1).Text) & "', getdate(), " & btnsel(0).Tag & ", '" & attachName & "', '" & FixQuote(txtRef.Text) & "', '', '" & lbl(0).Tag & "')"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        Exit Sub
                    End If
                    
                    If delFlag = 1 Then
                        MAPIMessages1.Delete 0
                        ReDim Preserve arrRemove(UBound(arrRemove) + 1)
                        arrRemove(UBound(arrRemove)) = j
                    End If
                    gCHANGE = True
                End If
            End If
            If j = lstMsg.ListItems.count And chkFlag <> 1 And Len(txtaddr.Text) > 0 Then
                lstMsg.SelectedItem.checked = True
                j = lstMsg.SelectedItem.Index - 1
            End If
        Next j
        
        'pgh - Remove deleted items from the ListBox.
        For i = 1 To UBound(arrRemove)
            j = Math.Abs((i - 1) - UBound(arrRemove))
            lstMsg.ListItems.Remove lstMsg.ListItems(arrRemove(j)).Index
        Next i
        If gCHANGE Then
            Call MsgBox("Your data has been successfully saved.", vbOKOnly, GetAppTitle)
        Else
            Call MsgBox("Nothing selected.", vbOKOnly, GetAppTitle)
        End If
        
    Case 3:     'Confirm Services
        If cmbRef.ListIndex > 0 Then    'not a reservation
            MsgBox "Confirm Services is for Reservation Messages Only.", vbInformation, GetAppTitle
            Exit Sub
        End If
        gCHANGE = False
        LoadVBForm frmMsgIn1
        If Val(txtRN.Text) > 0 Then             'reservation #
            frmMsgIn1.txtRN.Text = txtRN.Text
        End If
        'If Val(btnsel(0).Tag) > 0 Then
            'frmMsgIn1.txtRef.Tag = btnsel(0).Tag
            'frmMsgIn1.txtRef.Text = txtRef.Text
        'End If
        If Len(Trim$(txtRef.Text)) > 0 Then  'From
            frmMsgIn1.txtRef.Text = Trim$(txtRef.Text)
        End If
        If Len(Trim$(txtItem(0).Text)) > 0 Then  'Subjct
            frmMsgIn1.txtItem(0).Text = Trim$(txtItem(0).Text)
        End If
        If Len(Trim$(txtItem(1).Text)) > 0 Then  'Content
            frmMsgIn1.txtItem(1).Text = Trim$(txtItem(1).Text)
        End If
        If Len(Trim$(lblAttach.Caption)) > 0 Then    'Attach
            frmMsgIn1.lblAttach.Caption = Trim$(lblAttach.Caption)
        End If
        frmMsgIn1.Show vbModal
        If gCHANGE Then
            If MsgBox("Would you like this message deleted from your Inbox ?", vbYesNo, GetAppTitle) = vbYes Then
                MAPIMessages1.Delete 0
                For i = 1 To lstMsg.ListItems.count
                    If lstMsg.ListItems(i).Selected = True Then
                        lstMsg.ListItems.Remove lstMsg.ListItems(i).Index
                        Exit For
                    End If
                Next i
                Exit Sub
            End If
        End If
    Case 5:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
    
    If Loading Then
        txtSQL$ = "SELECT customer_id, name FROM trip_header_view1 WHERE trip_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then    'get value, then reset new value
            txtRef.Text = RECSET(0).fields(1).Value
            btnsel(0).Tag = 2
            txtRef.Tag = RECSET(0).fields(0).Value
        End If
        'If lstMsg.ListItems.Count > 0 Then
            'bToggle = True
        '    Call lstMsg_ItemClick(lstMsg.ListItems(1))
        'End If
        txtRN.Text = Me.Tag
        Select Case lbl(0).Tag
        Case "B":
            cmbRef.ListIndex = 0
            
        Case "P":
            cmbRef.ListIndex = 1
            
        Case "T":
            cmbRef.ListIndex = 2
            
        Case "S":
            cmbRef.ListIndex = 3
            
        End Select
        
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim i As Long
Dim rcds As Integer

    On Error GoTo FL_ERR
    
    Loading = True
    lstMsg.view = lvwReport
    lstMsg.ListItems.clear
    lstMsg.ColumnHeaders.clear
    lstMsg.ColumnHeaders.Add , , , 250
    lstMsg.ColumnHeaders.Add , , "From", 3500
    lstMsg.ColumnHeaders.Add , , "Subject", 5500
    lstMsg.ColumnHeaders.Add , , "Received", 1000
                
    MAPISession1.NewSession = True
    MAPISession1.UserName = ""
    MAPISession1.Password = ""
    MAPISession1.DownLoadMail = True
    MAPISession1.SignOn

    MAPIMessages1.SessionID = MAPISession1.SessionID
    MAPIMessages1.Fetch

    rcds = MAPIMessages1.MsgCount
    For i = 0 To rcds - 1
        MAPIMessages1.MsgIndex = i
        'KC Mod 1092 17/07/2003
        'Don't check attachment as this flags message as read
        'If Len(Trim$(MAPIMessages1.AttachmentName)) > 0 Then
        '    lstMsg.ListItems.Add , "m" & MAPIMessages1.MsgID, , , "attach"
        'Else
            lstMsg.ListItems.Add , "m" & MAPIMessages1.MsgID
        'End If
        lstMsg.ListItems(lstMsg.ListItems.count).subItems(1) = MAPIMessages1.MsgOrigDisplayName & " - " & MAPIMessages1.MsgOrigAddress
        lstMsg.ListItems(lstMsg.ListItems.count).subItems(2) = MAPIMessages1.MsgSubject
        lstMsg.ListItems(lstMsg.ListItems.count).subItems(3) = Format(MAPIMessages1.MsgDateReceived, gDateFmt)
        If MAPIMessages1.MsgRead = True Then
            lstMsg.ListItems(lstMsg.ListItems.count).Bold = False
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(1).Bold = False
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(2).Bold = False
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(3).Bold = False
        Else
            lstMsg.ListItems(lstMsg.ListItems.count).Bold = True
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(1).Bold = True
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(2).Bold = True
            lstMsg.ListItems(lstMsg.ListItems.count).ListSubItems(3).Bold = True

        End If
    Next i
    
    txtRef.Tag = 0
    cmbRef.clear
    cmbRef.AddItem "Reservation", 0
    cmbRef.AddItem "Package", 1
    cmbRef.AddItem "Tour Series", 2
    cmbRef.AddItem "Supplier", 3
    cmbRef.ListIndex = 0
    
    lstMsg.view = lvwReport
    LV_Order = 1    'Set default to ascending
    LV_DateCol = 3  'date is 3rd column

FL_END:
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description
    Unload Me
    GoTo FL_END
End Sub

Private Sub lstMsg_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub lstMsg_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
Dim strName As String
Dim dDate As Date
Dim lngItem As Long
Dim i As Integer
Dim tmptag As String

    'Handle User click on column header
    If ColumnHeader.Index <> 4 Then 'User clicked on Name header
        lstMsg.Sorted = True        'Use default sorting to sort the
        lstMsg.SortKey = 0          'items in the list
        'If ColumnHeader.Index < lstMsg.ColumnHeaders.Count Then
            lstMsg.SortKey = ColumnHeader.SubItemIndex
        'End If
        If lstMsg.SortOrder = lvwAscending Then
            lstMsg.SortOrder = lvwDescending
        Else
            lstMsg.SortOrder = lvwAscending
        End If
    Else
        tmptag = lstMsg.SelectedItem.Key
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

Private Sub lstMsg_ItemCheck(ByVal item As MSComctlLib.ListItem)
Dim i As Integer

    If item.checked = True Then
        btnsel(0).enabled = False
        txtItem(0).enabled = False
        txtItem(1).enabled = False
        txtRef.enabled = False
        txtaddr.enabled = False
        btnOpt.enabled = False
    Else
        For i = 1 To lstMsg.ListItems.count
            If lstMsg.ListItems(i).checked = True Then
                Exit Sub
            End If
        Next i
        
        btnsel(0).enabled = True
        txtItem(0).enabled = True
        txtItem(1).enabled = True
        txtRef.enabled = True
        txtaddr.enabled = True
        btnOpt.enabled = True
        
    End If
End Sub

Private Sub lstMsg_ItemClick(ByVal item As MSComctlLib.ListItem)
Dim txtSQL$
Dim i   As Integer
    If MAPISession1.SessionID > 0 Then
        MAPIMessages1.SessionID = MAPISession1.SessionID
        If MAPIMessages1.MsgCount > 0 Then
            For i = 0 To MAPIMessages1.MsgCount - 1
                MAPIMessages1.MsgIndex = i
                If MAPIMessages1.MsgID = Format(Right$(lstMsg.SelectedItem.Key, Len(lstMsg.SelectedItem.Key) - 1)) Then
                    lstMsg.ListItems(lstMsg.SelectedItem.Key).Bold = False
                    lstMsg.ListItems(lstMsg.SelectedItem.Key).ListSubItems(1).Bold = False
                    lstMsg.ListItems(lstMsg.SelectedItem.Key).ListSubItems(2).Bold = False
                    lstMsg.ListItems(lstMsg.SelectedItem.Key).ListSubItems(3).Bold = False
                    Exit For
                End If
            Next i
            txtItem(0).Text = MAPIMessages1.MsgSubject
            txtItem(1).Text = MAPIMessages1.MsgNoteText
            If MAPIMessages1.attachmentCount > 0 Then
                For i = 0 To MAPIMessages1.attachmentCount - 1
                    MAPIMessages1.AttachmentIndex = i
                    If Len(MAPIMessages1.AttachmentName) > 0 Then
                        If UCase(Right(MAPIMessages1.AttachmentName, 4)) <> ".STG" Then
                            txtItem(0).Tag = MAPIMessages1.AttachmentPathName
                            'need to get the directory here!
                            lblAttach.Caption = MAPIMessages1.AttachmentPathName
                            Exit For
                        End If
                    End If
                Next i
            Else
                lblAttach.Caption = ""
            End If
        Else
            txtItem(0).Text = ""
            txtItem(1).Text = ""
            lblAttach.Caption = ""
        End If
    End If
    txtaddr.Text = MAPIMessages1.MsgOrigAddress
    txtRef.Text = ""
    txtRef.Tag = 0
    btnsel(0).Tag = 0
    txtSQL = "SELECT supplier_id, name from supplier where '" & FixQuote(Trim$(Split(item.subItems(1), "-")(1))) & "' IN (reservation_email, general_email, sales_email, accounts_email)"
    If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
        txtRef.Text = RECSET(3)("name")
        txtRef.Tag = RECSET(3)("supplier_id")
        btnsel(0).Tag = 1
    Else
        txtSQL = "select customer_id, name from customer where e_mail = '" & FixQuote(Split(item.subItems(1), "-")(1)) & "'"
        If ATTEMPT(3, QUERY, txtSQL, False) > 0 Then
            txtRef.Text = RECSET(3)("name")
            txtRef.Tag = RECSET(3)("customer_id")
            btnsel(0).Tag = 2
        Else
             btnsel(0).Tag = 0
             txtRef.Text = MAPIMessages1.MsgOrigDisplayName
             
        End If
    End If
End Sub

Private Sub optmnu_Click()
Dim r As Long
    If Len(lblAttach.Caption) < 1 Then Exit Sub
    r = StartDoc(lblAttach.Caption)
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Loading Then Exit Sub
    flemnu(2).enabled = True
    btnsel(2).enabled = True
End Sub
Private Sub txtRef_Change()
    If Loading Then Exit Sub
    flemnu(2).enabled = True
    btnsel(2).enabled = True
End Sub
Private Sub txtRN_Change()
    If Loading Then Exit Sub
    flemnu(2).enabled = True
    btnsel(2).enabled = True
End Sub

