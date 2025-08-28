Attribute VB_Name = "modAutoReportInit"
Option Explicit

Public Sub AutoReport_Init()
    
    Dim x                       As String
    Dim t                       As String
    Dim i                       As Long
    Dim i2                      As Integer
    Dim xLen                    As Long
    Dim b                       As Boolean
    
    Dim jobSeq                  As Long
    
    Dim numArgs                 As Long
    Const maxArgs               As Long = 128
    Dim cmdArg(0 To maxArgs)    As String
    Dim argIdx                  As Long
    Dim argSwitch               As String
    Dim argValS                 As String

    On Error GoTo SM_ERR
    
    gCommandLine = ""
    gIniFile = ""
    gDataSource = ""
    gUserID = ""
    gPwd = ""
    gDefID = 0
    gRunning_As_A_SERVICE = False
    gInteractive = True
    gLogonUser = GetNTLogonName()
    gCommandLine = Command()

    If CalcLen(gCommandLine) < 1 Then
        gIniFile = "c:\Program Files\JobScheduler\ARSCHEDULER.INI"
        i = Len(Dir(gIniFile))
        If i < 1 Then
            x = GetAppTitle & _
            " has been executed without any startup parameters or a" & _
            vbCrLf & "missing ARSCHEDULER.INI file in the default program startup folder:" & _
              CurDir$()
            MsgBox x, vbCritical, GetAppTitle
            GoTo SM_END
        End If
        
        LoadSchedulerIniFile gIniFile, maxArgs, numArgs, cmdArg()
        
    Else
        numArgs = UnStringCommandLine( _
                gCommandLine, maxArgs, cmdArg)
        If numArgs = 2 And UCase$(cmdArg(0)) = "-INI" Then 'INI file name specified
            gIniFile = cmdArg(1)
            LoadSchedulerIniFile gIniFile, maxArgs, numArgs, cmdArg
        End If
    End If
                
    For argIdx = 0 To numArgs - 1 Step 2
        x = NullToS(cmdArg(argIdx + 1))
        xLen = Len(x)
        If xLen > 0 Then
            Select Case cmdArg(argIdx)
                Case "-D", "-DSN", "-DS"
                    gDataSource = x
                Case "-U", "-USERID", "-USER"
                    gUserID = x
                Case "-P", "-PWD", "-PASSWORD"
                    gPwd = x
                Case "-DEF"
                    gDefID = intNullToZero(x)
            End Select
        End If
    Next argIdx
            
    SetADOConn gJSDB, gDataSource, gUserID, gPwd, b
    If Not b Then
        MsgBox "Cannot open Data Source", vbCritical, GetAppTitle
        GoTo SM_END
    End If
    
    If gDefID > 0 Then
        LoadDefaultSettings gDefID
    End If
    
    EMailSignON

SM_END:
    On Error Resume Next
    Exit Sub
SM_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SM_END
    
End Sub




