Attribute VB_Name = "modARTimer"
Option Explicit

Declare Function SetTimer Lib "user32" _
            (ByVal hwnd As Long, _
            ByVal nIDEvent As Long, _
            ByVal uElapse As Long, _
            ByVal lpTimerFunc As Long) As Long

Declare Function KillTimer Lib "user32" _
            (ByVal hwnd As Long, _
            ByVal nIDEvent As Long) As Long

Public Function StartTimer(timerInterval As Long) As Boolean

    If gTimerRunning Then StopTimer
    gTimerRunning = False
    
    gTimerID = SetTimer(0, 0, timerInterval, AddressOf TimerProcess)
    If gTimerID = 0 Then
        StartTimer = False
    Else
        StartTimer = True
        gTimerRunning = True
    End If
    
End Function
Public Function StopTimer() As Boolean
    gTimerID = KillTimer(0, gTimerID)
    If gTimerID = 0 Then
        StopTimer = False
    Else
        StopTimer = True
    End If
    gTimerRunning = False
End Function
Public Sub TimerFired()
    
    Dim jsID    As Long
    Dim qIdx    As Long
    Dim sIdx    As Long
    
    jsID = 0
    
'Check if any active jobs have completed and reset streams
    For qIdx = 0 To GCP_numQ - 1
        For sIdx = 0 To gCP_numSons(qIdx) - 1
            If Not IsProcessRunning(gCP_lhProcess(qIdx, sIdx)) Then
                AddToConsoleLog "Job#" & gCP_lJobID(qIdx, sIdx) & " (" & gCP_strJobName(qIdx, sIdx) & ") Completed."
                KillSon qIdx, sIdx
            End If
        Next sIdx
    Next qIdx
    
    Submit_Jobs
    Schedule_Job
    CleanupJobQueues
    
    jsID = FindExecuteJob()
    If jsID > 0 Then RunJobSeq jsID
    
End Sub
Public Sub TimerProcess(ByVal hwnd As Long, _
                     ByVal uMsg As Long, _
                     ByVal idEvent As Long, _
                     ByVal dwTime As Long)
    Dim jsID    As Long
    
    jsID = 0
    
    Submit_Jobs
    Schedule_Job
    CleanupJobQueues
    
    jsID = FindExecuteJob()
    If jsID > 0 Then RunJobSeq jsID
    
End Sub
Public Sub RunJobSeq(jobSeqID As Long)
    
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    
    Dim mResp       As Integer
    Dim o           As Boolean
    Dim b           As Boolean
    Dim cmdS        As String
    Dim cmdP        As String
    Dim jobID       As Long
    Dim jobName     As String
    Dim queueID     As Long
    
    Dim osp         As Integer
    
    On Error GoTo RJS_ERR
    
    osp = Screen.MousePointer
    rsOpen = False
    o = False
    
    If gInteractive And monitorMode Then
        mResp = MsgBox("Run job " & jobSeqID & " on-line?", vbYesNoCancel + vbDefaultButton1 + vbQuestion, App.Title)
        If mResp = vbCancel Then GoTo RJS_END
        If mResp = vbYes Then
            o = True
        Else
            o = False
        End If
    End If
    
    If o Then
        RunJob jobSeqID, o
        GoTo RJS_END
    End If
    
    rsSQL = "select ars.arsched_id,ars.arjob_id,arj.arjob_desc,arq_id " & _
        "from auto_report_scheduler as ars inner join " & _
        "auto_report_jobs as arj on ars.arjob_id=arj.arjob_id " & _
        "where ars.arsched_id=" & jobSeqID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo RJS_END
        jobID = ![arjob_id]
        jobName = ![arjob_desc]
        queueID = NullToZero(![arq_id])
        .Close
        rsOpen = False
    End With
    
    If queueID = 0 Then queueID = 1
    
    cmdS = "-J " & jobSeqID & " -D " & gDataSource
    If Len(gUserID) > 0 Then
        cmdS = cmdS & " -U " & gUserID
    End If
    If Len(gPwd) > 0 Then
        cmdS = cmdS & " -P " & gPwd
    End If
    
    cmdP = App.Path
    If Right$(cmdP, 1) <> "\" Then cmdP = cmdP & "\"
    cmdP = cmdP & App.EXEName
    If gDefID > 0 Then
        cmdP = cmdP & " -DEF " & gDefID
    End If
    
    b = CreateSon(cmdP, cmdS, jobSeqID, jobID, jobName, queueID)
    
RJS_END:
    On Error Resume Next
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Exit Sub
RJS_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo RJS_END
End Sub



