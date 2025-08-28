VERSION 5.00
Object = "{20C62CAE-15DA-101B-B9A8-444553540000}#1.1#0"; "MSMAPI32.OCX"
Begin VB.Form frmCustExtranet 
   Caption         =   "Customer Extranet Details"
   ClientHeight    =   5520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   5520
   ScaleWidth      =   7800
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "Generate Registration Email"
      Height          =   375
      Index           =   3
      Left            =   4680
      TabIndex        =   4
      Top             =   1200
      Width           =   2535
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Add URL to Customer"
      Height          =   375
      Index           =   1
      Left            =   4680
      TabIndex        =   2
      Top             =   720
      Width           =   2535
   End
   Begin VB.CheckBox chkChain 
      Caption         =   "Change All"
      Height          =   285
      Index           =   1
      Left            =   5760
      TabIndex        =   11
      Top             =   2400
      Width           =   1335
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   2
      Left            =   6240
      TabIndex        =   16
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   5040
      TabIndex        =   15
      Top             =   5040
      Width           =   975
   End
   Begin VB.CheckBox chkChain 
      Caption         =   "View All"
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   10
      Top             =   2400
      Width           =   1455
   End
   Begin VB.ComboBox cmbURL 
      Height          =   315
      Left            =   960
      TabIndex        =   1
      Text            =   "cmbURL"
      Top             =   720
      Width           =   3615
   End
   Begin VB.CheckBox chkeMkt 
      Caption         =   "eMarketing"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   4440
      Width           =   1335
   End
   Begin VB.CheckBox chkLocked 
      Caption         =   "Locked"
      Height          =   255
      Left            =   3960
      TabIndex        =   14
      Top             =   4440
      Width           =   1695
   End
   Begin VB.TextBox txtAttempt 
      Height          =   285
      Left            =   5760
      TabIndex        =   13
      Top             =   4080
      Width           =   615
   End
   Begin VB.CheckBox chkOdysseyMod 
      Caption         =   "Odyssey Change Access"
      Height          =   255
      Left            =   360
      TabIndex        =   7
      Top             =   3120
      Width           =   2295
   End
   Begin VB.CheckBox chkOdyssey 
      Caption         =   "Odyssey Booking Access"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   2760
      Width           =   2175
   End
   Begin VB.CheckBox chkActive 
      Caption         =   "Customer Extranet Access"
      Height          =   375
      Left            =   960
      TabIndex        =   3
      Top             =   1200
      Width           =   3015
   End
   Begin VB.CheckBox chkImage 
      Caption         =   "Image Library Access"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   2400
      Width           =   1935
   End
   Begin VB.TextBox txtName 
      Height          =   285
      Left            =   960
      TabIndex        =   0
      Top             =   240
      Width           =   6255
   End
   Begin VB.Frame Frame1 
      Caption         =   "Individual URL Details"
      Height          =   3135
      Left            =   240
      TabIndex        =   19
      Top             =   1680
      Width           =   7215
      Begin VB.TextBox txtItem 
         Height          =   285
         Left            =   1560
         TabIndex        =   9
         Top             =   2760
         Width           =   1935
      End
      Begin VB.CheckBox chkCustMarket 
         Caption         =   "View All"
         Height          =   285
         Left            =   3720
         TabIndex        =   12
         Top             =   1560
         Width           =   1095
      End
      Begin VB.Label Label5 
         Caption         =   "Customer's Market:"
         Height          =   255
         Left            =   3720
         TabIndex        =   24
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label Label4 
         Caption         =   "No.of Login Attempts:"
         Height          =   255
         Left            =   3720
         TabIndex        =   23
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label Label3 
         Caption         =   "Login Tracking:"
         Height          =   255
         Left            =   3720
         TabIndex        =   22
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Agency Chain:"
         Height          =   255
         Left            =   3720
         TabIndex        =   21
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Access Levels:"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   2175
      End
   End
   Begin MSMAPI.MAPISession MAPISession1 
      Left            =   840
      Top             =   4920
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DownloadMail    =   -1  'True
      LogonUI         =   -1  'True
      NewSession      =   0   'False
   End
   Begin MSMAPI.MAPIMessages MAPIMessages1 
      Left            =   1800
      Top             =   4920
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      AddressEditFieldCount=   1
      AddressModifiable=   -1  'True
      AddressResolveUI=   -1  'True
      FetchSorted     =   0   'False
      FetchUnreadOnly =   0   'False
   End
   Begin VB.Line Line4 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   7680
      Y1              =   4920
      Y2              =   4920
   End
   Begin VB.Line Line3 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7680
      Y1              =   4920
      Y2              =   4920
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7560
      Y1              =   615
      Y2              =   615
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   7560
      Y1              =   600
      Y2              =   600
   End
   Begin VB.Label lbl 
      Caption         =   "URL"
      Height          =   315
      Index           =   1
      Left            =   120
      TabIndex        =   18
      Top             =   720
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "Name:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "frmCustExtranet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading
Dim prvRead     As Boolean
Dim prvModify   As Boolean
Dim prvDelete   As Boolean
Dim AddURL      As Boolean
Dim origeMkt    As Boolean

Private Sub chkActive_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub chkChain_Click(Index As Integer)
    cmd(0).enabled = True
    If chkChain(0).Value = vbChecked Then
        chkChain(1).enabled = prvModify
    Else
        chkChain(1).Value = vbUnchecked
        chkChain(1).enabled = False
    End If
End Sub

Private Sub chkCustMarket_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub chkeMkt_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub chkImage_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub chkLocked_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub chkOdyssey_Click()
    cmd(0).enabled = prvModify
        If chkOdyssey.Value = vbChecked Then
        chkOdysseyMod.enabled = prvModify
    Else
        chkOdysseyMod.Value = vbUnchecked
        chkOdysseyMod.enabled = False
    End If
    
End Sub

Private Sub chkOdysseyMod_Click()
    cmd(0).enabled = prvModify
End Sub

Private Sub cmbURL_Change()
    cmd(0).enabled = prvModify
End Sub

Private Sub cmbURL_Click()
Dim txtSQL$

    If Loading = False Then
        txtSQL$ = "SELECT view_agency_chain, modify_agency_chain, image_lib, active, odyssey_access, odyssey_modify, odyssey_attempts, odyssey_lock, emarket, emarket_date, view_market  "
        txtSQL$ = txtSQL$ & "FROM cust_extranet "
        txtSQL$ = txtSQL$ & "WHERE customer_id = " & txtName.Tag & " AND url_id = " & cmbURL.ItemData(cmbURL.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            chkImage.enabled = prvModify
            chkActive.enabled = prvModify
            chkOdyssey.enabled = prvModify
            chkOdysseyMod.enabled = prvModify
            chkLocked.enabled = prvModify
            chkeMkt.enabled = prvModify
            chkChain(0).enabled = prvModify
            chkChain(1).enabled = prvModify
            chkCustMarket.enabled = prvModify
            If RECSET(0)("image_lib") = 1 Then
                chkImage.Value = vbChecked
            Else
                chkImage.Value = vbUnchecked
            End If
            If RECSET(0)("active") = 1 Then
                chkActive.Value = vbChecked
            Else
                chkActive.Value = vbUnchecked
            End If
            If RECSET(0)("odyssey_access") = 1 Then
                chkOdyssey.Value = vbChecked
            Else
                chkOdyssey.Value = vbUnchecked
            End If
            If RECSET(0)("odyssey_modify") = 1 Then
                chkOdysseyMod.Value = vbChecked
            Else
                chkOdysseyMod.Value = vbUnchecked
            End If
            If RECSET(0)("odyssey_lock") = 1 Then
                chkLocked.Value = vbChecked
            Else
                chkLocked.Value = vbUnchecked
            End If
            If RECSET(0)("emarket") = 1 Then
                chkeMkt.Value = vbChecked
            Else
                chkeMkt.Value = vbUnchecked
            End If
            origeMkt = RECSET(0)("emarket")
            txtItem.Text = Format(RECSET(0)("emarket_date"), gDateFmt)
            txtItem.enabled = False
            If RECSET(0)("view_agency_chain") = 1 Then
                chkChain(0).Value = vbChecked
            Else
                chkChain(0).Value = vbUnchecked
            End If
            If RECSET(0)("modify_agency_chain") = 1 Then
                chkChain(1).Value = vbChecked
            Else
                chkChain(1).Value = vbUnchecked
            End If
            If RECSET(0)("view_market") = 1 Then
                chkCustMarket.Value = vbChecked
            Else
                chkCustMarket.Value = vbUnchecked
            End If
            txtAttempt = RECSET(0)("odyssey_attempts")
            cmd(1).enabled = False
        Else
            chkImage.Value = vbUnchecked
            chkImage.enabled = False
            chkActive.Value = vbUnchecked
            chkActive.enabled = False
            chkOdyssey.Value = vbUnchecked
            chkOdyssey.enabled = False
            chkOdysseyMod.Value = vbUnchecked
            chkOdysseyMod.enabled = False
            chkLocked.Value = vbUnchecked
            chkLocked.enabled = False
            chkeMkt.Value = vbUnchecked
            chkeMkt.enabled = False
            txtItem.enabled = False
            chkChain(0).Value = vbUnchecked
            chkChain(0).enabled = False
            chkChain(1).Value = vbUnchecked
            chkChain(1).enabled = False
            chkCustMarket.Value = vbUnchecked
            chkCustMarket.enabled = False
            txtAttempt = ""
            If prvModify Then cmd(1).enabled = True
        End If
    End If
    
End Sub
Private Sub cmd_Click(Index As Integer)
Dim txtSQL$
Dim tmpImage As Integer
Dim tmpActive As Integer
Dim tmpOdyssey As Integer
Dim tmpOdysseyMod As Integer
Dim tmpLocked As Integer
Dim tmpeMkt As Integer
Dim tmpChain As Integer
Dim tmpChainMod As Integer
Dim tmpCustMarket As Integer
Dim rc As Long
Dim msgText As String
Dim cust_name As String
Dim cust_email As String
Dim cust_login As String
Dim cust_passwd As String
Dim url_link As String
Dim url_desc As String

    Select Case Index
    Case 0: 'Save
        If cmbURL.ListIndex < 0 Then
            Call MsgBox("URL must be selected.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If chkImage.Value = vbChecked Then
            tmpImage = 1
        Else
            tmpImage = 0
        End If
        If chkActive.Value = vbChecked Then
            tmpActive = 1
        Else
             tmpActive = 0
        End If
        If chkOdyssey.Value = vbChecked Then
            tmpOdyssey = 1
        Else
            tmpOdyssey = 0
        End If
        If chkOdysseyMod.Value = vbChecked Then
            tmpOdysseyMod = 1
        Else
            tmpOdysseyMod = 0
        End If
        If chkLocked.Value = vbChecked Then
            tmpLocked = 1
        Else
            tmpLocked = 0
            txtAttempt.Text = "0"
        End If
        If Trim(txtAttempt.Text) = "" Or Not IsNumeric(txtAttempt.Text) Then
            txtAttempt.Text = "0"
        End If
        If chkeMkt.Value = vbChecked Then
            tmpeMkt = 1
        Else
            tmpeMkt = 0
        End If
        If chkeMkt.Value <> origeMkt Then
            txtItem.Text = Format(Now(), gDateFmt)
        End If
        If chkChain(0).Value = vbChecked Then
            tmpChain = 1
        Else
            tmpChain = 0
        End If
        If chkChain(1).Value = vbChecked Then
            tmpChainMod = 1
        Else
            tmpChainMod = 0
        End If
        If chkCustMarket.Value = vbChecked Then
            tmpCustMarket = 1
        Else
            tmpCustMarket = 0
        End If
        If AddURL Then
            gDB.BeginTrans
            txtSQL$ = "INSERT INTO cust_extranet "
            txtSQL$ = txtSQL$ & "(customer_id, URL_id, image_lib, active, odyssey_access, odyssey_modify, odyssey_attempts, odyssey_lock, emarket, emarket_date, view_agency_chain, modify_agency_chain, view_market)"
            txtSQL$ = txtSQL$ & " VALUES (" & txtName.Tag & ", " & cmbURL.ItemData(cmbURL.ListIndex) & ", " & tmpImage & ", " & tmpActive & ", " & tmpOdyssey & ", " & tmpOdysseyMod & ", " & txtAttempt.Text & ", " & tmpLocked & ", " & tmpeMkt & ",'" & txtItem.Text & "'," & tmpChain & "," & tmpChainMod & "," & tmpCustMarket & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
            AddURL = False
        Else
            gDB.BeginTrans
            txtSQL$ = "UPDATE cust_extranet "
            txtSQL$ = txtSQL$ & "SET image_lib = " & tmpImage & ", active = " & tmpActive & ", odyssey_access = " & tmpOdyssey & ", "
            txtSQL$ = txtSQL$ & "odyssey_modify = " & tmpOdysseyMod & ", odyssey_attempts = " & txtAttempt & ", odyssey_lock = " & tmpLocked & ", "
            txtSQL$ = txtSQL$ & "view_agency_chain = " & tmpChain & ", modify_agency_chain = " & tmpChainMod & ", emarket = " & tmpeMkt & ", emarket_date = '" & txtItem.Text & "', view_market = " & tmpCustMarket & " "
            txtSQL$ = txtSQL$ & "WHERE customer_id = " & txtName.Tag & " AND url_id = " & cmbURL.ItemData(cmbURL.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            gDB.CommitTrans
        End If
        cmd(0).enabled = False
        cmd(1).enabled = False
        Call MsgBox("Your data has been successfully saved.", vbExclamation, GetAppTitle)

    Case 1: 'Add
        AddURL = True
        chkImage.enabled = prvModify
        chkActive.enabled = prvModify
        chkOdyssey.enabled = prvModify
        chkOdysseyMod.enabled = prvModify
        chkLocked.enabled = prvModify
        chkeMkt.enabled = prvModify
        chkChain(0).enabled = prvModify
        chkChain(1).enabled = prvModify
        chkCustMarket.enabled = prvModify
        txtAttempt = "0"
    Case 2: 'Cancel
        Unload Me
    Case 3: 'Generate Email
        'Validate that login details have been setup for this customer
        txtSQL$ = "SELECT web_login, convert(varchar(20), DecryptByPassPhrase('" & gEncryptionPhrase1 & "', web_passwd)) as web_passwd, e_mail, name FROM customer WHERE customer.customer_id = " & txtName.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Trim(RECSET(0)("web_login")) <> "" And Trim(RECSET(0)("web_passwd")) <> "" Then
                cust_name = Trim(RECSET(0)("name"))
                cust_email = Trim(RECSET(0)("e_mail"))
                cust_login = Trim(RECSET(0)("web_login"))
                cust_passwd = Trim(RECSET(0)("web_passwd"))
                txtSQL$ = "SELECT description FROM dbo.lookup (nolock) WHERE type = 'URL' AND id = " & cmbURL.ItemData(cmbURL.ListIndex)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    url_desc = RECSET(0)("description")
                Else
                    url_desc = ""
                End If
                txtSQL$ = "SELECT description FROM dbo.lookup (nolock) WHERE type = 'URL LINK' AND id = " & cmbURL.ItemData(cmbURL.ListIndex)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    url_link = RECSET(0)("description")
                Else
                    url_link = ""
                End If
            Else
                Call MsgBox("Customer web login and web password details have not been setup.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("Customer login details have not been setup correctly.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    
        On Error GoTo msgerr
        MAPISession1.DownLoadMail = False
        MAPISession1.SignOn
        MAPIMessages1.SessionID = MAPISession1.SessionID
        MAPIMessages1.Compose
        MAPIMessages1.RecipIndex = 0
        MAPIMessages1.RecipDisplayName = cust_name
        MAPIMessages1.RecipAddress = "SMTP:" & cust_email
        MAPIMessages1.MsgSubject = "Your " & url_desc & " account has been activated"
        msgText = "Hello," & vbCrLf & vbCrLf
        msgText = msgText & "Your registration on the " & url_desc & " website has been approved." & vbCrLf & vbCrLf
        msgText = msgText & "Please visit and log in to " & url_link & " " & vbCrLf & vbCrLf
        msgText = msgText & "Your login details are:" & vbCrLf & vbCrLf
        msgText = msgText & "User Name: " & cust_login & vbCrLf
        msgText = msgText & "Password: " & cust_passwd & vbCrLf & vbCrLf
        msgText = msgText & "Please note: There can only be one user name and password per agency." & vbCrLf & vbCrLf
        msgText = msgText & "If you wish to change any of your existing details, log in to the above link" & vbCrLf
        msgText = msgText & "and go to the ""Update Your Details"" tab." & vbCrLf & vbCrLf
        msgText = msgText & "Thank you for your registration." & vbCrLf & vbCrLf
        msgText = msgText & "Kind regards," & vbCrLf & vbCrLf
        msgText = msgText & "Web Administrator" & vbCrLf
        msgText = msgText & "APT Group"
        MAPIMessages1.MsgNoteText = msgText
        MAPIMessages1.Send True
        MAPISession1.SignOff
    End Select

    Exit Sub

msgerr:
    If Err Then
        MsgBox ("The message was not sent." & MAPIMessages1.RecipAddress)
         If MAPISession1.SessionID > 0 Then
            MAPISession1.SignOff
         End If
        Exit Sub
    End If

End Sub

Private Sub Form_Activate()
Dim txtSQL$
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
       
    cmd(0).enabled = prvModify
    cmd(1).enabled = prvModify
    chkImage.enabled = prvModify
    chkActive.enabled = prvModify
    chkOdyssey.enabled = prvModify
    chkOdysseyMod.enabled = prvModify
    chkLocked.enabled = prvModify
    chkeMkt.enabled = prvModify
    txtItem.enabled = prvModify
    chkChain(0).enabled = prvModify
    chkChain(1).enabled = prvModify
    chkCustMarket.enabled = prvModify
   
    txtSQL$ = "SELECT name, url_id FROM customer "
    txtSQL$ = txtSQL$ & "LEFT JOIN cust_extranet ON customer.customer_id = cust_extranet.customer_id WHERE customer.customer_id = " & txtName.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtName = RECSET(0)("name")
        If Not IsNull(RECSET(0)("url_id")) Then
            Call ChooseItem(cmbURL, RECSET(0)("url_id"))
        End If
    End If
    Call cmbURL_Click
    Frame1.ZOrder (1)

End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    txtSQL$ = "SELECT DISTINCT id, description FROM lookup WHERE type = 'URL' AND id > 0 ORDER BY description"
    Call LoadBox(cmbURL, txtSQL$, 0)
    txtAttempt.enabled = False
    txtName.enabled = False
    Loading = False
    
End Sub
