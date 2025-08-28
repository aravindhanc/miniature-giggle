Attribute VB_Name = "modJSCommon"
Option Explicit

Public Sub AlterStartTime(jbID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim oRDate          As Date
    Dim oRStat          As Long
    Dim l               As Long
    Dim osp             As VB6MousePointer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select arsched_id,arjob_id," & _
        "arsched_run_time,arsched_priority,arrunstat_id " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error locating JobID=" & jbID, vbCritical, GetAppTitle
            GoTo SJS_END
        End If
        oRDate = ![arsched_run_time]
        gChgStartTime = oRDate
        
        frmARSchedRunTime.Show vbModal
        
        If gChgStartTime <> oRDate Then
            ![arsched_run_time] = gChgStartTime
            .Update
            t = "Job: " & ![arsched_id] & _
                " StartTime changed from " & _
                Format(oRDate, "hh:mm:ss AMPM") & " to " & _
                Format(gChgStartTime, "hh:mm:ss AMPM")
            WriteToJobHistory ![arjob_id], t, 0, ![arrunstat_id]
        End If
    End With
    
SJS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Public Sub AlterPriority(jbID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim oRPriority      As Long
    Dim oRStat          As Long
    Dim l               As Long
    Dim osp             As VB6MousePointer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select arsched_id,arjob_id," & _
        "arsched_run_time,arsched_priority,arrunstat_id " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error locating JobID=" & jbID, vbCritical, GetAppTitle
            GoTo SJS_END
        End If
        If vb6IsNull(![arsched_priority]) Then
            oRPriority = -1
            ![arsched_priority] = 127
            gChgJobPriority = 127
        Else
            oRPriority = ![arsched_priority]
            gChgJobPriority = oRPriority
        End If
        
        frmARSchedPriority.Show vbModal
        
        If gChgJobPriority <> oRPriority Then
            ![arsched_priority] = gChgJobPriority
            .Update
            t = "Job: " & ![arsched_id] & _
                " Priority changed from " & _
                oRPriority & " to " & gChgJobPriority
            WriteToJobHistory ![arjob_id], t, 0, ![arrunstat_id]
        End If
    End With
    
SJS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Public Sub SetJobStatus(jbID As Long, oldStat As String, newStat As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim l               As Long
    Dim osp             As VB6MousePointer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select arsched_id,arsched_flag, " & _
        "dbo.fn_AR_DecodeSchedFlag(arsched_flag) as OldStat " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error locating JobID=" & jbID, vbCritical, GetAppTitle
            GoTo SJS_END
        End If
        If ![oldStat] <> oldStat Then
            MsgBox "Error changing status." & vbCrLf & vbCrLf & _
                "Status has altered since last screen refresh.", vbInformation, GetAppTitle
            GoTo SJS_END
        End If
        ![arsched_flag] = newStat
        .Update
    End With
    
SJS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Public Sub CancelJob(jbID As Long)

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    
    Dim x               As String
    Dim t               As String
    Dim s               As Long
    Dim osp             As VB6MousePointer
    
    On Error GoTo SJS_ERR
    
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    rsSQL = "select arjob_id,arsched_id,arrunstat_id,arsched_flag, " & _
        "dbo.fn_AR_DecodeSchedFlag(arsched_flag) as OldStat " & _
        "from auto_report_scheduler where arsched_id=" & jbID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenDynamic, adLockOptimistic
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Error locating JobID=" & jbID, vbCritical, GetAppTitle
            GoTo SJS_END
        End If
        If ![oldStat] <> "Running" Then
            s = 110
        Else
            s = 120
        End If
        ![arrunstat_id] = s
        ![arsched_flag] = 5
        .Update
        t = "Job: " & ![arsched_id] & " Job was cancelled."
        WriteToJobHistory ![arjob_id], t, 0, s
    End With
    
SJS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SJS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SJS_END
End Sub
Public Sub WriteToJobHistory( _
                jbID As Long, runMsg As String, _
                runSecs As Long, rStat As Long)

    Dim rsSQL           As String
    Dim osp             As VB6MousePointer
    Dim n               As String
    
    On Error GoTo WJH_ERR
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    n = Format(Now(), "yyyy-mm-dd hh:mm:ss")
    
    rsSQL = "insert into auto_report_run_hist " & _
        "(arjob_id, arhst_run_date, arhst_run_msg, " & _
        "arhst_run_time_sec, arrunstat_id)" & _
        "values (" & jbID & ",'" & _
        n & "','" & _
        runMsg & "'," & runSecs & "," & rStat & ")"
    
    gJSDB.Execute rsSQL
    
WJH_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
WJH_ERR:
    Ehandler Err.Number, Err.Description
    GoTo WJH_END
End Sub
Public Sub UpdateQStatCaption(ParamArray pFnumArray() As Variant)

    Dim f       As String
    Dim fIdx    As Integer
    Dim fST     As Integer
    Dim fEN     As Integer
    Dim fNum    As Integer
    Dim i       As Integer
    Dim b       As Boolean
    Dim eTxt    As String
    
    fST = LBound(pFnumArray)
    fEN = UBound(pFnumArray)

    
    For fIdx = fST To fEN
        fNum = CInt(pFnumArray(fIdx))
        eTxt = ""
        If mdiOdyssey.timerCycle(0).enabled Then
            eTxt = "Auto refresh every " & _
                mdiOdyssey.timerCycle(0).Interval / 1000 & " sec"
        Else
            eTxt = "Auto refresh paused"
        End If
        f = ""
        i = 0
        b = False
        Select Case fNum
            Case 1
                f = "frmARSchedInputQ"
                If mdiOdyssey.timerCycle(1).enabled Then
                    eTxt = eTxt & vbCrLf & "Submit pass every " & _
                        mdiOdyssey.timerCycle(1).Interval / 1000 & " sec"
                Else
                    eTxt = eTxt & vbCrLf & "Submit scanning paused"
                End If
            Case Else
                i = Forms.count + 1
        End Select
        
        Do Until b Or (i > Forms.count - 1)
            If Forms(i).Name = f Then
                b = True
                Forms(i).lblQStatus.Caption = eTxt  'Set caption
                i = Forms.count + 1
            Else
                i = i + 1
            End If
        Loop
       
    Next fIdx

End Sub


'============================================
'Dummy routines to stop compile errors
'from standard routines in ARScheduler
'============================================

Public Sub SetMenu(Index As Long)
    Dim i   As Integer
    i = 1
End Sub
Public Sub AddToConsoleLog(mTxt As String)
    Dim i   As Integer
    i = 1
End Sub
Public Sub TimerFired()
    Dim i   As Integer
    i = 1
End Sub
