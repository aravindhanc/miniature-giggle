Attribute VB_Name = "modARmidiSched"
Option Explicit

Public Sub CleanupJobQueues()
    
    Dim x       As String
    Dim i       As Long
    Dim cmd     As ADODB.Command
    Dim rs      As ADODB.Recordset
    
    On Error GoTo TR_ERR

    x = "usp_AR_PurgeCompletedJobs"
    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Set cmd = SetSQLStoredProc(x, gADOconn)
    Set rs = cmd.Execute
    
TR_END:
    On Error Resume Next
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
TR_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo TR_END
End Sub
Public Sub Submit_Jobs()
      
    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim oRS             As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim oRSOpen         As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim n               As Date
    Dim jobSeq          As Long
    Dim osp             As Integer
    
    osp = Screen.MousePointer
    rsOpen = False
    oRSOpen = False
    
    Screen.MousePointer = vbHourglass
    On Error GoTo SJ_ERR
    
    Set cmd = New ADODB.Command
    Set rs = New ADODB.Recordset
    Set oRS = New ADODB.Recordset
    
    rsSQL = "usp_AR_ListJobsWaiting"
    x = Format(Now(), "yyyy-mm-dd hh:mm:ss")
    Set cmd = SetSQLStoredProc(rsSQL, gADOconn, "@asAtDateTime", x)
    Set rs = cmd.Execute
    rsOpen = True
    
    With rs
        If .EOF Then GoTo SJ_OVER
        rsSQL = "select * from auto_report_scheduler where arsched_id=-1"
        oRS.Open rsSQL, gADOconn, adOpenDynamic, adLockOptimistic
        oRSOpen = True
        Do Until .EOF
            oRS.AddNew
            n = Now()
            oRS![arjob_id] = ![arjob_id]
            oRS![arsched_submitted] = n
            oRS![arrunstat_id] = 40
            oRS![arsched_flag] = 1
            If IsNull(![arjob_priority]) Then
                oRS![arsched_priority] = 127
            Else
                oRS![arsched_priority] = ![arjob_priority]
            End If
            x = Format(![arjob_run_time], "yyyy-mm-dd")
            If (x = "") _
            Or (![arjob_run_time] < n) Then
                oRS![arsched_run_time] = _
                CDate(Format(n, "yyyy-mm-dd") & " " & _
                    Format(![arjob_run_time], "hh:mm:ss AMPM"))
            Else
                oRS![arsched_run_time] = ![arjob_run_time]
            End If
            oRS.Update
            jobSeq = oRS![arsched_id]
            rsSQL = "update auto_report_jobs " & _
                "set arjob_last_run_seq=" & jobSeq & _
                    ",arjob_last_submitted='" & Format(n, "yyyy-mm-dd hh:mm:ss") & _
                    "' where arjob_id=" & ![arjob_id]
            gADOconn.Execute rsSQL
            rsSQL = "update auto_report_names " & _
                "set arpt_last_run_seq=" & jobSeq & _
                    " where arpt_id=" & ![arpt_id]
            gADOconn.Execute rsSQL
            WriteToJobHistory ![arjob_id], _
                "Job submitted to input queue. Sequence=" & jobSeq, 0, 10
            .MoveNext
        Loop
    End With
    
SJ_OVER:

SJ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    If oRSOpen Then
        oRSOpen = False
        oRS.Close
    End If
    Set rs = Nothing
    Set oRS = Nothing
    Set cmd = Nothing
    Exit Sub
SJ_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo SJ_END
    
End Sub
Public Function FindExecuteJob() As Long
    
    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim okToStart       As Boolean
    Dim t1              As Long
    Dim t2              As Long
    Dim x               As String
    Dim n               As Date
    Dim jobSeq          As Long
    Dim i               As Long
    Dim mTxt            As String
    Dim osp             As Integer
    
    osp = Screen.MousePointer
    rsOpen = False
    FindExecuteJob = 0
    
    rsSQL = "select * from auto_report_scheduler " & _
        "where arsched_flag=4 order by arsched_priority"
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    
    With rs
        If .EOF Then GoTo EJ_END
        okToStart = False
        Do Until .EOF Or okToStart
            If ![arsched_submitted] < Date Then
                okToStart = True
            Else
                t1 = Time2Secs(Now())
                t2 = Time2Secs(![arsched_run_time])
                If t2 > t1 Then
                    okToStart = False
                Else
                    okToStart = True
                End If
            End If
            If okToStart Then
                FindExecuteJob = ![arsched_id]
            End If
            .MoveNext
        Loop
        .Close
        rsOpen = False
    End With
    
EJ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Function
EJ_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo EJ_END
    
End Function
Public Sub RunJob(jobSeq As Long, runOnLineOverride As Boolean)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim r               As Long
    Dim i               As Long
    Dim jobID           As Long
    Dim nRecs           As Long
    Dim mTxt            As String
    Dim osp             As Integer
    Dim sTim            As Date
    Dim eTim            As Date
    
    osp = Screen.MousePointer
    rsOpen = False
    nRecs = 0
    On Error GoTo RJ_ERR
    
    rsSQL = "select ars.arsched_id,ars.arjob_id,arj.arjob_desc " & _
        "from auto_report_scheduler as ars inner join " & _
        "auto_report_jobs as arj on ars.arjob_id=arj.arjob_id " & _
        "where ars.arsched_id=" & jobSeq
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    With rs
        If .EOF Then
            WriteToJobHistory jobSeq, "Error locating job for execution", 0, 150
            rsSQL = "UPDATE auto_report_scheduler " & _
                "SET arrunstat_id = 150, arsched_flag = 5 " & _
                "WHERE arsched_id = " & jobSeq
            gADOconn.Execute rsSQL
            GoTo RJ_END
        End If
        jobID = ![arjob_id]
        .Close
        rsOpen = False
    End With
    
    sTim = Now()
    rsSQL = "UPDATE auto_report_scheduler " & _
                "SET arsched_started = '" & _
                Format(sTim, "yyyy-mm-dd hh:mm:ss") & "' " & _
                ", arsched_flag = 3, arrunstat_id = 20 " & _
                "WHERE arsched_id = " & jobSeq
    gADOconn.Execute rsSQL
        
    WriteToJobHistory jobID, "Job started. Sequence=" & jobSeq, 0, 20
    RunCrystalReport jobID, jobSeq, mTxt, vbYes, nRecs, runOnLineOverride
         
    If nRecs > 0 Then
        r = 10
    Else
        r = 140 'for no data
    End If
    eTim = Now()
    rsSQL = "UPDATE auto_report_scheduler " & _
                "SET arsched_completed = '" & _
                Format(eTim, "yyyy-mm-dd hh:mm:ss") & "' " & _
                ", arsched_flag = 9 " & _
                ", arrunstat_id = " & r & " " & _
                "WHERE arsched_id = " & jobSeq
    gADOconn.Execute rsSQL
        
    i = DateDiff("d", sTim, eTim)
    WriteToJobHistory jobID, "Job completed. Sequence=" & jobSeq, i, r
            
RJ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
RJ_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo RJ_END
                
End Sub
Public Sub Schedule_Job()
    
    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim oRS             As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim oRSOpen         As Boolean
    Dim rsSQL           As String
    
    Dim okToStart       As Boolean
    Dim t1              As Long
    Dim t2              As Long
    Dim x               As String
    Dim n               As Date
    Dim jobSeq          As Long
    Dim i               As Long
    Dim mTxt            As String
    Dim osp             As Integer
    
    osp = Screen.MousePointer
    rsOpen = False
    oRSOpen = False
    
    rsSQL = "select * from auto_report_scheduler " & _
        "where arsched_flag=1 order by arsched_priority"
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gADOconn, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then GoTo SJ_END
        okToStart = False
        Do Until .EOF Or okToStart
            t1 = Time2Secs(Now())
            t2 = Time2Secs(![arsched_run_time])
            If Now() > ![arsched_run_time] Then
                okToStart = True
            Else
                okToStart = False
            End If
            If okToStart Then
                ![arsched_flag] = 4 'Submitted
                ![arsched_started] = Now()
                .Update
                WriteToJobHistory ![arjob_id], _
                "Job submitted to execute queue. Sequence=" & _
                        ![arsched_id], 0, 10
            End If
            .MoveNext
        Loop
        .Close
        rsOpen = False
        
    End With
       

SJ_END:
    On Error Resume Next
    Screen.MousePointer = osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    If oRSOpen Then
        oRSOpen = False
        oRS.Close
    End If
    Set rs = Nothing
    Set oRS = Nothing
    Set cmd = Nothing
    Exit Sub
SJ_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo SJ_END
    
End Sub

