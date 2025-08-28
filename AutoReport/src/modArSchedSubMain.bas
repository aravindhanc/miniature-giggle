Attribute VB_Name = "modArSchedSubMain"
Option Explicit

Sub Main()

    Dim x                       As String
    Dim t                       As String
    Dim i                       As Long
    Dim b                       As Boolean
    Dim i2                      As Integer
    Dim xLen                    As Long
    
    Dim jobSeq                  As Long
    
    Dim numArgs                 As Long
    Const maxArgs               As Long = 128
    Dim cmdArg(1 To maxArgs)    As Variant
    Dim argIDX                  As Long
    Dim argSwitch               As String
    Dim argValS                 As String

    On Error GoTo SM_ERR
    
    gTimerRunning = False
    gCommandLine = ""
    gIniFile = ""
    gDataSource = ""
    gUserID = ""
    gPwd = ""
    gDefID = 0
    gJobID = 0
    gJobSeq = 0
    gRunning_As_A_SERVICE = False
    gInteractive = True
    gADOconnOpen = False
    monitorMode = False
    gMAPI_Signed_ON = False
    gLogonUser = GetNTLogonName()
    gCommandLine = Command()
    consoleAllocated = False
            
    If CalcLen(gCommandLine) < 1 Then
        gIniFile = "c:\Data\Odyssey\ARSCHEDULER_SVC.INI"
        i = Len(Dir(gIniFile))
        If i < 1 Then
            x = App.Title & _
            " has been executed without any startup parameters or a" & _
            vbCrLf & "missing ARSCHEDULER.INI file in the default program startup folder:" & _
              CurDir()
            AddToConsoleLog x
            GoTo SM_END
        End If
        
        LoadIniFile gIniFile, maxArgs, numArgs, cmdArg
        
    Else
        numArgs = UnStringCommandLine( _
                gCommandLine, maxArgs, cmdArg)
        If numArgs = 2 And UCase(cmdArg(1)) = "-INI" Then 'INI file name specified
            gIniFile = cmdArg(2)
            LoadIniFile gIniFile, maxArgs, numArgs, cmdArg
        End If
    End If
                    
    For argIDX = 1 To numArgs Step 2
        x = NullToS(cmdArg(argIDX + 1))
        xLen = Len(x)
        If xLen > 0 Then
            Select Case cmdArg(argIDX)
                Case "-D", "-DSN", "-DS"
                    gDataSource = x
                Case "-U", "-USERID", "-USER"
                    gUserID = x
                Case "-P", "-PWD", "-PASSWORD"
                    gPwd = x
                Case "-CYCLE", "-CI"
                    gCycleTime = CLng(x)
                Case "-JOBSEQ", "-J", "-SEQ", "-JOB"
                    jobSeq = CLng(x)
                    gJobSeq = jobSeq
                    gInteractive = False
                Case "-DEF"
                    gDefID = CLng(NullToZero(x))
                Case "-MM"
                    If x = "YES" Then
                        monitorMode = True
                    End If
                Case "-SVC"
                    If x = "YES" Then gRunning_As_A_SERVICE = True
            End Select
        End If
    Next argIDX
            
    If gRunning_As_A_SERVICE Then
        App.LogEvent "Initialising service ARSCHEDULER...", _
                vbLogEventTypeInformation
    End If
    
    SetADOConn gADOconn, gDataSource, gUserID, gPwd, gADOconnOpen
    If Not gADOconnOpen Then
        EHandlerADO Err.Number, Err.Description, "Cannot open datasource"
        GoTo SM_END
    End If
    
    If gDefID > 0 Then LoadDefaultSettings gDefID
    If Not gInteractive Then gRunning_As_A_SERVICE = True
    
    EMailSignON 'Create a MAPI session
    
    If Not gMAPI_Signed_ON Then
        If gRunning_As_A_SERVICE Then
            App.LogEvent "MAPI Logon failed.", _
                vbLogEventTypeInformation
            AddToConsoleLog "MAPI Logon failed."
        End If
        'GoTo SM_TERMINATE
    End If
    
    If Not gInteractive Then
        gRunning_As_A_SERVICE = True
        RunJob jobSeq, False 'Run program in execute mode
        GoTo SM_TERMINATE
    End If
                              
    'Process will now run as a console application
    AllocConsole
    consoleAllocated = True
    SetConsoleTitle App.FileDescription
    'Get the console's handle
    hConsoleIn = GetStdHandle(STD_INPUT_HANDLE)
    hConsoleOut = GetStdHandle(STD_OUTPUT_HANDLE)
    hConsoleErr = GetStdHandle(STD_ERROR_HANDLE)
    SetConsoleTextAttribute hConsoleOut, _
            FOREGROUND_RED Or FOREGROUND_GREEN _
            Or FOREGROUND_BLUE Or FOREGROUND_INTENSITY _
            Or BACKGROUND_BLUE
    x = App.EXEName & " V" & App.Major & "." & App.Minor & "." & App.Revision & " - " & App.FileDescription
    ConsolePrint x & vbCrLf
           
    NewSonProcessArray  'Create the table of jobs queues and
                        'job streams
    
    If 1 = 2 Then
        If Not StartTimer(gCycleTime * 1000) Then
            AddToConsoleLog "Error starting program timer"
            GoTo SM_TERMINATE
        End If
    Else
        With frmMAPI.Timer1
            .Interval = gCycleTime * 1000
            .Enabled = True
        End With
    End If
    
    If gInteractive Then GoTo SM_OVER
    
    'ConsolePrint "Press Enter-> "
    'x = ConsoleRead
    
SM_END:
    On Error Resume Next
    b = StopTimer()
    If IsLoaded("frmMAPI") Then Unload frmMAPI
    GoTo SM_EXIT
SM_TERMINATE:
    On Error Resume Next
    If gMAPI_Signed_ON Then EMailSignOFF
    If IsLoaded("frmMAPI") Then Unload frmMAPI
    FreeConsole
    End
SM_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo SM_END
SM_EXIT:
    FreeConsole
    End
SM_OVER:
End Sub
