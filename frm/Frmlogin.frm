VERSION 5.00
Begin VB.Form frmLogin 
   ClientHeight    =   4545
   ClientLeft      =   1305
   ClientTop       =   1785
   ClientWidth     =   6855
   ForeColor       =   &H80000008&
   Icon            =   "Frmlogin.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   6855
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2175
      Left            =   3240
      TabIndex        =   7
      Top             =   2280
      Width           =   3495
      Begin VB.TextBox txtUsr 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   1
         Top             =   240
         Width           =   2265
      End
      Begin VB.TextBox txtPass 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1080
         MaxLength       =   15
         PasswordChar    =   "*"
         TabIndex        =   2
         Top             =   600
         Width           =   2265
      End
      Begin VB.CommandButton btnDone 
         Caption         =   "&Connect"
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   1560
         Width           =   1215
      End
      Begin VB.CommandButton btnCan 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   2160
         TabIndex        =   5
         Top             =   1560
         Width           =   1215
      End
      Begin VB.CheckBox chkTrusted 
         Caption         =   "Trusted connection?"
         Height          =   255
         Left            =   1080
         TabIndex        =   3
         Top             =   1080
         Width           =   2055
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Password"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Username"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Please select a database"
      Height          =   2175
      Left            =   120
      TabIndex        =   6
      Top             =   2280
      Width           =   3015
      Begin VB.ListBox lstDB 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1815
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Image Image1 
      Appearance      =   0  'Flat
      Height          =   2175
      Left            =   120
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6615
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu flemnu 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
      End
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod APP-2433   2015-05-27  Job Scheduler - allow access for non ICT users for Temp Copy functions (gSecureCode)

Option Explicit

Private Sub btnCan_Click()
    flemnu_Click
End Sub
Private Sub btnDone_click()
    Dim f                   As Boolean
    Dim i                   As Integer
    Dim txtSQL              As String
    Dim passwd              As String
    Dim mResp               As Integer
    Dim x                   As String
    Dim osp                 As VB6MousePointer
    Dim fcp                 As frmChangePassword

    osp = GetMousePointer
    
    x = "This program is in Beta Test." & vbCrLf & vbCrLf & _
        "Please be aware that the program is not officially released" & vbCrLf & _
        "for end users and may produce unexpected results." & vbCrLf & vbCrLf & _
        "Should this occur, please cease using the application " & vbCrLf & _
        "and advise the Odyssey Development team of the error." & vbCrLf & vbCrLf & _
        "Click OK to continue, or Cancel to exit this application."
    If gShowDialog And 1 = 2 Then
        mResp = MsgBox(x, _
            vbOKCancel + vbDefaultButton2 + vbCritical, GetAppTitle)
        If mResp = vbCancel Then End
    End If
    
TRY_TO_LOGON:

    If Me.chkTrusted = 0 Then
        gTrustedConnection = 2
        If CalcLen(Me.txtUsr) < 1 Or CalcLen(Me.txtPass) < 1 Then
            MsgBox "User name and/or Password not entered.", vbInformation, GetAppTitle
            Me.txtUsr.SetFocus
            GoTo TD_END
        End If
    Else
        gTrustedConnection = 1
    End If
    secLogonName = Me.txtUsr
    gUSRID = secLogonName
    secLogonPWD = txtPass.Text
    
    Call OpenDB(gDBConnString(gDBIdx), gTrustedConnection, _
                txtUsr.Text, txtPass.Text)
    
    If Not gCONNECTED Then
        MsgBox "Unable to connect to Database. Check login and try again.", vbExclamation, GetAppTitle
        GoTo TD_END
    End If

    If gDBName = "OdysseyDW" Then
        txtSQL = "exec dbo.usp_check_warehouse_availability 1"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            If RECSET(0)("cnt") > 0 Then
                MsgBox "Data Warehouse is unavailable at this time. Please try again later.", vbExclamation, GetAppTitle
                GoTo TD_END
            End If
        Else
            MsgBox "Data Warehouse is unavailable at this time. Please try again later.", vbExclamation, GetAppTitle
            GoTo TD_END
        End If
    End If
    
    'User must change their password if the last time they changed their password was greater than 31 days
    ' OR their current password is password
    txtSQL = "SELECT usr_uid, pass_chg_date, " & _
                "office_id, department_id, company_code, " & _
                "disabled, pwdNeverExpires, usr_hours_used " & _
                "FROM users " & _
                "WHERE usr_id = '" & Trim$(FixQuote(txtUsr.Text)) & "'"
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        'set global user uniquifier
        gUser_department_ID = RECSET(0)("department_id")
        gUser_office_ID = RECSET(0)("office_id")
        gUser_company_code = RECSET(0)("company_code")
        secLogonUsrUID = RECSET(0)("usr_uid")
        If RECSET(0)("disabled") = True Then
            MsgBox "Your account has been disabled.", vbInformation, GetAppTitle
            btnCan_Click
        Else
            If Trim$((UCase$(gDBTitle(gDBIdx))) = "STAGING") And (RECSET(0)("usr_hours_used") = 0) Then
                MsgBox "You are not Authorized to use the Staging database." & vbCr & "Contact Help Odyssey if you need to use it.", vbInformation, GetAppTitle
                Exit Sub
            Else
                If (gTrustedConnection = 2 And _
                    RECSET(0)("pwdNeverExpires") = False And _
                    DateDiff("d", CDate(RECSET(0)("pass_chg_date")), Now) > 31) Or (InStr(1, UCase(Trim(txtPass.Text)), "PASSWORD") <> 0) Or (UCase$(Trim$(txtPass.Text)) = UCase(gDefaultPassword)) Then
                    Set fcp = New frmChangePassword
                    With fcp
                        gChangePWD_OK = False
                        .txtDB = gDB.DefaultDatabase
                        .txtSvr = gDBConnString(gDBIdx)
                        .txtOldPWD = Me.txtPass
                        .txtUsr = Me.txtUsr
                        .Show vbModal, Me
                        If Not gChangePWD_OK Then btnCan_Click
                        Me.txtPass = gNewPassword
                        GoTo TRY_TO_LOGON
                    End With
                End If
            End If
        End If
        If Not StartUpApp(secLogonName) Then
            MsgBox "Error starting application", vbCritical, GetAppTitle
            btnCan_Click
        End If
        
        LoadAccountingDefaults 'Load the default accounts stuff if applicable
        
        ' APP-2433
        Dim bJobScheduler As Boolean
        bJobScheduler = False
        txtSQL = "SELECT group_user_id FROM [dbo].[secGroupUsers] WHERE usr_uid = " & secLogonUsrUID & " and group_id = 131"
        If ATTEMPT(1, QUERY, txtSQL, True) > 0 Then
            bJobScheduler = True
        End If
        ' END
        
        'Set the connection to the job scheduler and spacetrack DB's
        f = False
        i = 0
        Do Until f Or i > gDBCount - 1
            If gDBType(i) = 2 Then
                f = True
            Else
                i = i + 1
            End If
        Loop
        If f Then
            ' APP-2433
            'Only log into JobScheduler database if user is (office = APT Hampton, Department = Information Services, Security Code = ISYS)
            If gOffID = 1 And gDeptID = 17 And gSecureCode = "ISYS" Or bJobScheduler Then
                SetADOConn gJSDB, gDBConnString(i), "", "", True
            End If
            ' END
        End If
        f = False
        i = 0
        Do Until f Or i > gDBCount - 1
            If gDBType(i) = 3 Then
                f = True
            Else
                i = i + 1
            End If
        Loop
        If f Then
            SetADOConn gSTDB, gDBConnString(i), "", "", True
        End If
        
        gHLPDIR = FixDirPath(NullToS(gDBDirHelp(gDBIdx)))
        gDOCDIR = FixDirPath(NullToS(gDBDirDoc(gDBIdx)))
        gEDOCDIR = FixDirPath(NullToS(gDBDirEDoc(gDBIdx)))
        gRPTDIR = FixDirPath(NullToS(gDBDirReport(gDBIdx)))
        gWORKDIR = FixDirPath(NullToS(gDBDirWork(gDBIdx)))
        gWEBDIR = FixDirPath(NullToS(gDBDirWeb(gDBIdx)))
        gATTACHDIR = FixDirPath(NullToS(gDBDirAttach(gDBIdx)))
        gMRKTDIR = gDBDirMrkt(gDBIdx)
        'Captains Choice
        If gOffID = 18 And Right(gATTACHDIR, 11) = "attachment\" Then
            gATTACHDIR = Left(gATTACHDIR, Len(gATTACHDIR) - 1) & "_CC\"
        'RACV Cruises
        ElseIf gOffID = 21 And Right(gATTACHDIR, 11) = "attachment\" Then
            gATTACHDIR = Left(gATTACHDIR, Len(gATTACHDIR) - 1) & "_RACV\"
        End If
    
        ' APP-2433
        'Get job scheduler default settings
        If gDefID > 0 Then
            'Only load JobScheduler default settings if user is (office = APT Hampton, Department = Information Services, Security Code = ISYS)
            If gOffID = 1 And gDeptID = 17 And gSecureCode = "ISYS" Or bJobScheduler Then
                LoadDefaultSettings gDefID
            End If
        End If
        ' END
        
        CheckUserDepartment secLogonUsrUID, False
        
        ' APP-2433
        txtSQL = "exec dbo.usp_user_login_date '" & FixQuote(Trim(txtUsr.Text)) & "', 0"
        If ATTEMPT(2, TRANSACTION, txtSQL, True) > 0 Then
            MsgBox "Error with usp_user_login_date", vbInformation, GetAppTitle
        End If
        ' END
        
        LoadVBForm mdiOdyssey
        LoadGlobalImages mdiOdyssey.gImageList
        Unload Me
        mdiOdyssey.Show
        
    Else
        MsgBox "Error authenticating logon.", _
                vbInformation, GetAppTitle
    End If

TD_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
End Sub
Private Function FixDirPath(strDir As String) As String
    If Right$(strDir, 1) <> "\" Then
        FixDirPath = strDir & "\"
    Else
        FixDirPath = strDir
    End If
End Function
Private Sub flemnu_Click()
    If IsLoaded("mdiOdyssey") Then
        Unload mdiOdyssey
    End If
    Unload Me
    End
End Sub
Private Sub Form_Activate()
    On Error Resume Next
    Me.chkTrusted = 0
    Me.chkTrusted.Visible = False
    Me.txtPass.SetFocus
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then   'enterkey
        KeyAscii = 0        'turn off bell
        btnDone.SetFocus
        btnDone_click
    End If
End Sub
Private Sub Form_Load()

    Dim dirName                 As String
    Dim FName                   As String
    Dim x                       As String
    Dim i                       As Long
    Dim mResp                   As Integer
    
    gCommandLine = ""
    gCommandLine = Command()
    gTrustedConnection = 0
    
    If CalcLen(gCommandLine) < 1 Then
        gIniFilePath = CurDir() & "\ODYSSEY.INI"
        i = Len(Dir(gIniFilePath))
        If i < 1 Then
            x = GetAppTitle & _
            "has been executed without any startup parameters or a" & _
            vbCrLf & "missing ODYSSEY.INI file in the default program startup folder:" & _
              CurDir()
            MsgBox x, vbExclamation, GetAppTitle
            End
        End If
    Else
        gIniFilePath = gCommandLine
    End If
    If Not LoadIniFile(gIniFilePath) Then End
    
    With Me.lstDB
        .clear
        For i = 0 To gDBCount - 1
            If gDBType(i) = 1 Then
                .AddItem gDBTitle(i)
            End If
        Next i
        If .ListCount > 0 Then .ListIndex = gDBDefault
    End With
    
    Me.Caption = GetTitleAndVersionString
    'load company logo on login screen
    FName = gGraphicsFolder & gCoLOGO
    dirName = Dir(FName, 0)
    If dirName <> "" Then
        Set Image1.Picture = LoadPicture(FName)
    End If
    
    'dc-mod auto-connect
    'txtPass.Text = "GnH94kc411"
    'lstDB.ListIndex = 2
    ' end
    
End Sub

Private Sub hlpmnu_Click()
    frmAbout.Show vbModal
End Sub
Private Sub ProcessSelectedDB(dbSelStr As String)
    On Error Resume Next
    gDBIdx = GetSelectedDBIndex(dbSelStr)
    If gDBTrusted(gDBIdx) Then
        Me.chkTrusted.Visible = True
        Me.chkTrusted = 1
        Me.txtUsr.enabled = False
        Me.txtUsr = GetNTLogonName()
        Me.btnDone.SetFocus
    Else
        Me.txtUsr.enabled = True
        Me.chkTrusted.Visible = False
        Me.chkTrusted = 0
        Me.txtPass.SetFocus
    End If
    
    gAirServer = NullToS(gDBAirServer(gDBIdx))

End Sub

Private Sub lstDB_Click()
    ProcessSelectedDB Me.lstDB
End Sub
Private Sub txtUsr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then    'CR ascii 13
        KeyAscii = 0        'turn off bell
        Call btnDone_click
    End If
End Sub
