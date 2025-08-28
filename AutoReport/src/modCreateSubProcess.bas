Attribute VB_Name = "modCreateSubProcess"
Option Explicit

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
 End Type

Private Type STARTUPINFO
   cb As Long
   lpReserved As String
   lpDesktop As String
   lpTitle As String
   dwX As Long
   dwY As Long
   dwXSize As Long
   dwYSize As Long
   dwXCountChars As Long
   dwYCountChars As Long
   dwFillAttribute As Long
   dwFlags As Long
   wShowWindow As Integer
   cbReserved2 As Integer
   lpReserved2 As Long
   hStdInput As Long
   hStdOutput As Long
   hStdError As Long
End Type

Private Declare Function CreateProcess Lib "kernel32" _
   Alias "CreateProcessA" _
   (ByVal lpApplicationName As Long, _
   ByVal lpCommandLine As String, _
   lpProcessAttributes As Any, _
   lpThreadAttributes As Any, _
   ByVal bInheritHandles As Long, _
   ByVal dwCreationFlags As Long, _
   lpEnvironment As Any, _
   ByVal lpCurrentDriectory As String, _
   lpStartupInfo As STARTUPINFO, _
   lpProcessInformation As PROCESS_INFORMATION) As Long

Private Declare Function OpenProcess Lib "kernel32.dll" _
   (ByVal dwAccess As Long, _
   ByVal fInherit As Integer, _
   ByVal hObject As Long) As Long

Private Declare Function TerminateProcess Lib "kernel32" _
   (ByVal hProcess As Long, _
   ByVal uExitCode As Long) As Long

Private Declare Function CloseHandle Lib "kernel32" _
   (ByVal hObject As Long) As Long

Private Declare Function GetExitCodeProcess _
                    Lib "kernel32.dll" _
   (ByVal hProcess As Long, _
   dwExitCode As Long) As Long

Private Declare Function GetLastError Lib "kernel32" () As Long
    
Const SYNCHRONIZE = 1048576
Const NORMAL_PRIORITY_CLASS = &H20&

Public Sub NewSonProcessArray()
    
    Dim i           As Long
    Dim j           As Long
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As Integer
    
    On Error GoTo NSP_ERR
    
    osp = Screen.MousePointer
    GCP_numQ = 0
    
    For i = 0 To GCPC_maxQ - 1
        gCP_numSons(i) = 0
        gCP_maxSons(i) = 0
        gCP_queueID(i) = 0
        gCP_queueName(i) = ""
        For j = 0 To GCPC_maxS - 1
            gCP_strProgN(i, j) = ""
            gCP_lhProcess(i, j) = 0
            gCP_ldwProcessID(i, j) = 0
            gCP_lhThread(i, j) = 0
            gCP_ldwThreadID(i, j) = 0
        Next j
    Next i
    
    rsSQL = "select * from auto_report_queues order by arq_id"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            If GCP_numQ < GCPC_maxQ Then
                gCP_queueID(GCP_numQ) = ![arq_id]
                gCP_queueName(GCP_numQ) = ![arq_desc]
                gCP_maxSons(GCP_numQ) = ![arq_max_streams]
                GCP_numQ = GCP_numQ + 1
            End If
            .MoveNext
        Loop
    End With

NSP_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
NSP_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo NSP_END
End Sub
Public Function CreateSon( _
                    strPrgName As String, _
                    strCmdLine As String, _
                    jobSeq As Long, _
                    jobID As Long, _
                    jobName As String, _
                    queueID As Long) As Boolean
                    
    Dim sts         As Long
    Dim i           As Long
    Dim qIdx        As Long
    
    CreateSon = False
    
    i = 0
    qIdx = -1
    Do Until qIdx > -1 Or i > GCP_numQ - 1
        If gCP_queueID(i) = queueID Then
            qIdx = i
        Else
            i = i + 1
        End If
    Loop
    
    If qIdx > -1 Then
        If gCP_numSons(qIdx) < gCP_maxSons(qIdx) Then
        
            CreateSubProcess strPrgName, strCmdLine, sts, _
                        gCP_lhProcess(qIdx, gCP_numSons(qIdx)), _
                        gCP_lhThread(qIdx, gCP_numSons(qIdx)), _
                        gCP_ldwProcessID(qIdx, gCP_numSons(qIdx)), _
                        gCP_ldwThreadID(qIdx, gCP_numSons(qIdx))
            
            If sts = 0 Then
                gCP_strProgN(qIdx, gCP_numSons(qIdx)) = strPrgName
                gCP_lJobSeq(qIdx, gCP_numSons(qIdx)) = jobSeq
                gCP_lJobID(qIdx, gCP_numSons(qIdx)) = jobID
                gCP_strJobName(qIdx, gCP_numSons(qIdx)) = jobName
                gCP_dStarted(qIdx, gCP_numSons(qIdx)) = Now()
                gCP_numSons(qIdx) = gCP_numSons(qIdx) + 1
                CreateSon = True
                AddToConsoleLog "Executing job#" & jobID & " (" & jobName & ")"
            End If
        Else
            AddToConsoleLog "Warning insufficient streams available for queue " & gCP_queueName(qIdx)
        End If
    Else
        AddToConsoleLog "Error: Unable to find queue entry for queueID=" & queueID
    End If
    
End Function
Public Sub KillSon(qIdx As Long, sIdx As Long)
    
    Dim i       As Long
    Dim sts     As Long
       
    If gCP_lhProcess(qIdx, sIdx) > 0 Then
        sts = CloseSubProcess( _
                gCP_lhProcess(qIdx, sIdx), _
                gCP_lhThread(qIdx, sIdx), _
                gCP_ldwProcessID(qIdx, sIdx), _
                gCP_ldwThreadID(qIdx, sIdx))
        If sts = 0 Then
            For i = sIdx To gCP_maxSons(qIdx) - 2
                gCP_lhProcess(qIdx, i) = gCP_lhProcess(qIdx, i + 1)
                gCP_lhThread(qIdx, i) = gCP_lhThread(qIdx, i + 1)
                gCP_ldwProcessID(qIdx, i) = gCP_ldwProcessID(qIdx, i + 1)
                gCP_ldwThreadID(qIdx, i) = gCP_ldwThreadID(qIdx, i + 1)
                gCP_strProgN(qIdx, i) = gCP_strProgN(qIdx, i + 1)
            Next i
            gCP_numSons(qIdx) = gCP_numSons(qIdx) - 1
            For i = gCP_numSons(qIdx) To gCP_maxSons(qIdx) - 1
                gCP_lhProcess(qIdx, i) = 0
                gCP_lhThread(qIdx, i) = 0
                gCP_ldwProcessID(qIdx, i) = 0
                gCP_ldwThreadID(qIdx, i) = 0
                gCP_strProgN(qIdx, i) = ""
            Next i
        End If
    End If
    
End Sub
Public Sub CreateSubProcess( _
                    strPrgName As String, _
                    strCmdArgs As String, _
                    lRetValue As Long, _
                    lRethProcess As Long, _
                    lRethThread As Long, _
                    lRetdwProcessId As Long, _
                    lRetdwThreadId As Long)

    Dim pInfo       As PROCESS_INFORMATION
    Dim sInfo       As STARTUPINFO
    Dim sNull       As String
    Dim lSuccess    As Long
    Dim i           As Long
    Dim fullCmd     As String
    
    On Error GoTo CSP_ERR
    
    lRetValue = 0
    lRethProcess = 0
    lRethThread = 0
    lRetdwProcessId = 0
    lRetdwThreadId = 0
    
    fullCmd = strPrgName & " " & strCmdArgs
    
    sInfo.cb = Len(sInfo)
    lSuccess = CreateProcess( _
                    ByVal 0&, _
                    fullCmd, _
                    ByVal 0&, _
                    ByVal 0&, _
                    1&, _
                    NORMAL_PRIORITY_CLASS, _
                    ByVal 0&, _
                    sNull, _
                    sInfo, _
                    pInfo)
    
    If lSuccess = 0 Then
        i = GetLastError()
        lRetValue = i
        GoTo CSP_RAISE_ERROR
    End If
    
    lRethProcess = pInfo.hProcess
    lRethThread = pInfo.hThread
    lRetdwProcessId = pInfo.dwProcessId
    lRetdwThreadId = pInfo.dwThreadId
    
    GoTo CSP_END
    
CSP_RAISE_ERROR:
    Err.Raise lRetValue
    GoTo CSP_END
    
CSP_END:
    On Error Resume Next
    Exit Sub
CSP_ERR:
    EHandlerADO Err.Number, Err.Description
    If lRetValue = 0 Then lRetValue = Err.Number
    GoTo CSP_END
End Sub
Public Function CloseSubProcess( _
                    lhProcess As Long, _
                    lhThread As Long, _
                    ldwProcessID As Long, _
                    ldwThreadID As Long) As Long

    Dim lRetValue   As Long
    Dim pInfo       As PROCESS_INFORMATION
    
    On Error GoTo CSP_ERR
    
    lRetValue = 0
    pInfo.hProcess = lhProcess
    pInfo.hThread = lhThread
    pInfo.dwProcessId = ldwProcessID
    pInfo.dwThreadId = ldwThreadID
    
    lRetValue = TerminateProcess(pInfo.hProcess, 0&)
    If lRetValue <> 0 And lRetValue <> 1 Then GoTo CSP_RAISE_ERROR
    lRetValue = CloseHandle(pInfo.hThread)
    If lRetValue <> 0 And lRetValue <> 1 Then GoTo CSP_RAISE_ERROR
    lRetValue = CloseHandle(pInfo.hProcess)
    If lRetValue <> 0 And lRetValue <> 1 Then GoTo CSP_RAISE_ERROR
    
    If lRetValue = 1 Then lRetValue = 0
    GoTo CSP_END
    
CSP_RAISE_ERROR:
    
CSP_END:
    CloseSubProcess = lRetValue
    Exit Function
CSP_ERR:
    EHandlerADO Err.Number, Err.Description
    If lRetValue = 0 Then lRetValue = Err.Number
    GoTo CSP_END
End Function
Public Function IsProcessRunning(l_hProcess As Long) As Boolean

    Dim sts As Long
    Dim b   As Boolean
    
    sts = GetProcessStatus(l_hProcess)
    If sts = 0 Then
        b = False
    Else
        b = True
    End If

    IsProcessRunning = b
    
End Function
Public Function GetProcessStatus(l_hProcess As Long) As Long

    Dim lRetValue   As Long
    Dim pInfo       As PROCESS_INFORMATION
    Dim ec          As Long
       
    lRetValue = 0
    GetProcessStatus = 0
    lRetValue = GetExitCodeProcess(l_hProcess, ec)
    
    GetProcessStatus = ec
    
End Function
