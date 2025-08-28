Attribute VB_Name = "modSTArchiveSubMain"
Option Explicit

Sub Main()

    Dim numArgs                 As Long
    Const maxArgs = 30
    Dim cmdArg(1 To maxArgs)    As Variant
    Dim cIdx                    As Long
    Dim argSwitch               As String
    Dim argValS                 As String

    GV_PaxSearchWidth(0) = 2565
    GV_PaxSearchWidth(1) = 960
    GV_PaxSearchWidth(2) = 1140
    GV_PaxSearchWidth(3) = 990
    GV_PaxSearchWidth(4) = 840
    GV_PaxSearchWidth(5) = 990
    
    GetCommandLine maxArgs, numArgs, cmdArg
    GDBName = ""
    
    For cIdx = 1 To numArgs Step 2
        argSwitch = UCase(CStr(cmdArg(cIdx)))
        Select Case argSwitch
            Case "-DSN"
                argValS = CStr(cmdArg(cIdx + 1))
                If Len(argValS) > 0 Then
                    OpenCPDatabase argValS
                End If
        End Select
    Next cIdx
    
    If GDBName = "" Then
        OpenCPDatabase "Spacetrack"
    End If
    
    gUser = GetNTLogonName
    If Not UserNameOK Then
        MsgBox "You are not set up to access Spacetrack Archived data.", vbCritical, App.Title
        GoTo SM_END
    End If
    
    LoadBookOffice
    
    With mdiSTArchive
        If Not gPrivSysMgr Then
            .menFileUser.Enabled = False
        End If
        If Not gPrivRes Then
            .menRes.Enabled = False
        End If
        If Not gPrivAcct Then
            .menAcct.Enabled = False
        End If
        .Show
    End With
SM_END:
    Exit Sub
End Sub
Private Function UserNameOK() As Boolean
    Dim rs          As ADODB.Recordset
    Dim x           As String
    
    On Error Resume Next
    gPrivRes = False
    gPrivAcct = False
    x = "select * from [User Authorisations] where UserID='" & gUser & "'"
    Set rs = New ADODB.Recordset
    rs.Open x, db, adOpenForwardOnly, adLockReadOnly
    With rs
        If Not .EOF Then
            If ![UserEnabled] Then
                If ![PrvSysMgr] = 1 Then
                    gPrivRes = True
                    gPrivAcct = True
                    gPrivSysMgr = True
                Else
                    gPrivSysMgr = False
                End If
                If ![PrvActg] = 1 Then
                    gPrivAcct = True
                End If
                If ![PrvRes] = 1 Then
                    gPrivRes = True
                End If
            End If
        End If
        .Close
    End With
    Set rs = Nothing
    If gPrivRes Or gPrivAcct Then
        UserNameOK = True
    Else
        UserNameOK = False
    End If
    
End Function

