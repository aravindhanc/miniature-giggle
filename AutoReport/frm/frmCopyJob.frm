VERSION 5.00
Begin VB.Form frmCopyJob 
   Caption         =   "Copy Job Definition"
   ClientHeight    =   2520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8535
   Icon            =   "frmCopyJob.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   8535
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCopy 
      Caption         =   "Temp Job Copy"
      Height          =   495
      Index           =   1
      Left            =   5160
      TabIndex        =   6
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton cmdCopy 
      Caption         =   "Create New Job"
      Height          =   495
      Index           =   0
      Left            =   2280
      TabIndex        =   5
      Top             =   1800
      Width           =   1455
   End
   Begin VB.TextBox txtNewDesc 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   1080
      Width           =   6855
   End
   Begin VB.TextBox txtOldDesc 
      Height          =   285
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   480
      Width           =   6855
   End
   Begin VB.TextBox txtOldJob 
      Height          =   285
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "New Description"
      Height          =   495
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Existing Job"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmCopyJob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod #1582      2013-06-04  Change the copy job function not to copy notes.
' dc-mod #1582      2013-06-12  Modify addition function to not copy notes.
' dc-mod APP-2433   2015-05-27  Job Scheduler - allow access for non ICT users for Temp Copy functions (gSecureCode)

Option Explicit

' APP-2433
Dim bJobScheduler   As Boolean
' END

Private Sub CopyARJob(oldJob As Long, newJob As Long)

    Dim oRS             As ADODB.Recordset
    Dim nRS             As ADODB.Recordset
    Dim oRSOpen         As Boolean
    Dim nRSOpen         As Boolean
    Dim oRSSQL          As String
    Dim nRSSQL          As String

    Dim f               As ADODB.Field
    Dim xJobO           As String
    Dim xJobN           As String
    Dim newJobID        As Long
    Dim mTxt            As String
    Dim mResp           As Integer
    
    Dim osp             As VB6MousePointer
    Dim loggingON       As Boolean
    
    osp = GetMousePointer
    oRSOpen = False
    nRSOpen = False
    loggingON = False
    SetMousePointer vb6Hourglass
    On Error GoTo CJ_ERR
    
    gJSDB.Execute "BEGIN TRANSACTION"
    loggingON = True
    
    'Update the Temporary Job# -999
    If newJob < -1 Then ' = -999 Then
        On Error GoTo CJ_END
        ' dc-mod #1582, APP-2433
        'gJSDB.Execute "delete from auto_report_jobs where arjob_id = -999"
        'gJSDB.Execute "delete from auto_report_job_pars where arjob_id = -999"
        'gJSDB.Execute "delete from auto_report_job_sort where arjob_id = -999"
        'gJSDB.Execute "delete from auto_report_job_subrpt where arjob_id = -999"
        'gJSDB.Execute "delete from auto_report_job_dest where arjob_id = -999"
        'gJSDB.Execute "delete from auto_report_run_hist where arjob_id = -999"
        newJobID = newJob
        gJSDB.Execute "SET IDENTITY_INSERT dbo.auto_report_jobs ON"
        gJSDB.Execute "insert into auto_report_jobs (arjob_id , arjob_desc, arjob_disabled, arjt_id, arpt_id, arjob_dest_type, ardeliv_id, arjob_dest_format, arjob_dest_fax " & _
                                                ", arjob_dest_email, arjob_dest_subject, arjob_dest_disk, arjob_dest_printer, arjob_print_copies, arjob_portname, arjob_drivername, arp_id, arjob_database, arjobcat_id " & _
                                                ", arjob_formula, arjob_priority, arjob_notBefore, arjob_notAfter, arjob_run_time, arjob_run_type, arjob_run_notBeforeTime, arjob_run_notAfterTime, arjob_run_interval, arjob_run_every " & _
                                                ", arjob_run_days, arjob_run_when, arjob_run_on_day, arjob_run_on_type, arjob_run_on_daynum, arjob_run_on_month, arjob_run_at_date, arq_id, arjob_last_submitted, arjob_last_run_date " & _
                                                ", arjob_last_run_seq, arjob_last_run_msg, arrunstat_id, arjob_emailto_1, arjob_emailto_2, arjob_emailtype_1, arjob_emailtype_2, arjob_notes)" & _
                    " select " & newJobID & ", arjob_desc, 1, arjt_id, arpt_id, arjob_dest_type, ardeliv_id, arjob_dest_format, arjob_dest_fax " & _
                    ", arjob_dest_email, arjob_dest_subject, arjob_dest_disk, arjob_dest_printer, arjob_print_copies, arjob_portname, arjob_drivername, arp_id, arjob_database, arjobcat_id " & _
                    ", arjob_formula, arjob_priority, arjob_notBefore, arjob_notAfter, arjob_run_time, arjob_run_type, arjob_run_notBeforeTime, arjob_run_notAfterTime, arjob_run_interval, arjob_run_every " & _
                    ", arjob_run_days, arjob_run_when, arjob_run_on_day, arjob_run_on_type, arjob_run_on_daynum, arjob_run_on_month, arjob_run_at_date, arq_id, arjob_last_submitted, arjob_last_run_date " & _
                    ", arjob_last_run_seq, arjob_last_run_msg, arrunstat_id, arjob_emailto_1, arjob_emailto_2, arjob_emailtype_1, arjob_emailtype_2, '' " & _
                    " from dbo.auto_report_jobs " & _
                    " where arjob_id = " & oldJob
        gJSDB.Execute "SET IDENTITY_INSERT dbo.auto_report_jobs OFF"
        gJSDB.Execute "insert into dbo.auto_report_job_pars (arjob_id , arjobp_par, arjobp_value)" & _
                        " select " & newJobID & ", arjobp_par, arjobp_value " & _
                        " from dbo.auto_report_job_pars " & _
                        " where arjob_id = " & oldJob
        gJSDB.Execute "insert into auto_report_job_sort (arjob_id, arjobs_field, arjobs_sortdirection)" & _
                        " select " & newJobID & ", arjobs_field, arjobs_sortdirection " & _
                        " from dbo.auto_report_job_sort " & _
                        " where arjob_id = " & oldJob
        gJSDB.Execute "insert into auto_report_job_subrpt (arjob_id, arjob_sub_report, arjob_sel_formula)" & _
                        " select " & newJobID & ", arjob_sub_report, arjob_sel_formula " & _
                        " from dbo.auto_report_job_subrpt " & _
                        " where arjob_id = " & oldJob
        gJSDB.Execute "insert into auto_report_job_dest (arjob_id, id, arjob_dest_type, arjob_dest_email, arjob_dest_fax, arjob_dest_printer_name, arjob_dest_printer_copies, arjob_dest_disk_path)" & _
                        " select " & newJobID & ", id, arjob_dest_type, arjob_dest_email, arjob_dest_fax, arjob_dest_printer_name, arjob_dest_printer_copies, arjob_dest_disk_path " & _
                        " from dbo.auto_report_job_dest " & _
                        " where arjob_id = " & oldJob
        ' END
    Else
        
        'Create a new job
        
        xJobO = "where arjob_id=" & oldJob
        xJobN = "where arjob_id=-1"
    
    'Header record
        oRSSQL = "select * from auto_report_jobs " & xJobO
        nRSSQL = "select * from auto_report_jobs " & xJobN
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
        Set oRS = New ADODB.Recordset
        Set nRS = New ADODB.Recordset
        oRS.Open oRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        oRSOpen = True
        nRS.Open nRSSQL, gJSDB, adOpenDynamic, adLockOptimistic
        nRSOpen = True
        With oRS
            If .EOF Then
                MsgBox "Error finding job " & oldJob, vbCritical, GetAppTitle
                GoTo CJ_END
            End If
            nRS.AddNew
            For Each f In .fields
                ' dc-mod #1582
                If f.Name <> "arjob_id" And f.Name <> "arjob_notes" Then
                    If f.Name = "arjob_desc" Or f.Name = "arjob_dest_subject" Then
                        nRS.fields(f.Name) = Me.txtNewDesc
                    Else
                        nRS.fields(f.Name) = f.Value
                    End If
                End If
                ' end
            Next
            nRS.Update
            newJobID = nRS![arjob_id]
        End With
        
        'Search and replace the value in the field arjob_dest_disk with the new job#
        gJSDB.Execute "update auto_report_jobs " & _
                            " set arjob_dest_disk = replace(arjob_dest_disk, '" & CStr(oldJob) & "', '" & CStr(newJobID) & "') " & _
                            " WHERE arjob_id = " & newJobID & _
                            " AND arjob_dest_disk <> ''"
        
    'Job Pars records
        oRSSQL = "select * from auto_report_job_pars " & xJobO
        nRSSQL = "select * from auto_report_job_pars " & xJobN
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
        Set oRS = New ADODB.Recordset
        Set nRS = New ADODB.Recordset
        oRS.Open oRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        oRSOpen = True
        nRS.Open nRSSQL, gJSDB, adOpenDynamic, adLockOptimistic
        nRSOpen = True
        With oRS
            Do Until .EOF
                nRS.AddNew
                For Each f In .fields
                    If f.Name = "arjob_id" Then
                        nRS.fields(f.Name).Value = newJobID
                    Else
                        nRS.fields(f.Name).Value = f.Value
                    End If
                Next
                nRS.Update
                .MoveNext
            Loop
        End With
        
    'Sort records
        oRSSQL = "select * from auto_report_job_sort " & xJobO
        nRSSQL = "select * from auto_report_job_sort " & xJobN
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
        Set oRS = New ADODB.Recordset
        Set nRS = New ADODB.Recordset
        oRS.Open oRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        oRSOpen = True
        nRS.Open nRSSQL, gJSDB, adOpenDynamic, adLockOptimistic
        nRSOpen = True
        With oRS
            Do Until .EOF
                nRS.AddNew
                For Each f In .fields
                    If f.Name = "arjob_id" Then
                        nRS.fields(f.Name) = newJobID
                    Else
                        nRS.fields(f.Name) = f.Value
                    End If
                Next
                nRS.Update
                .MoveNext
            Loop
        End With
        
    'Sub report records
        oRSSQL = "select * from auto_report_job_subrpt " & xJobO
        nRSSQL = "select * from auto_report_job_subrpt " & xJobN
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
        Set oRS = New ADODB.Recordset
        Set nRS = New ADODB.Recordset
        oRS.Open oRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        oRSOpen = True
        nRS.Open nRSSQL, gJSDB, adOpenDynamic, adLockOptimistic
        nRSOpen = True
        With oRS
            Do Until .EOF
                nRS.AddNew
                For Each f In .fields
                    If f.Name = "arjob_id" Then
                        nRS.fields(f.Name) = newJobID
                    Else
                        nRS.fields(f.Name) = f.Value
                    End If
                Next
                nRS.Update
                .MoveNext
            Loop
        End With
        
    'Output destination records
        oRSSQL = "select * from auto_report_job_dest " & xJobO
        nRSSQL = "select * from auto_report_job_dest " & xJobN
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
        Set oRS = New ADODB.Recordset
        Set nRS = New ADODB.Recordset
        oRS.Open oRSSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        oRSOpen = True
        nRS.Open nRSSQL, gJSDB, adOpenDynamic, adLockOptimistic
        nRSOpen = True
        With oRS
            Do Until .EOF
                nRS.AddNew
                For Each f In .fields
                    If f.Name = "arjob_id" Then
                        nRS.fields(f.Name) = newJobID
                    Else
                        nRS.fields(f.Name) = f.Value
                    End If
                Next
                nRS.Update
                .MoveNext
            Loop
        End With
        GoTo CJ_OK
        
CJ_OK:
        If oRSOpen Then
            oRSOpen = False
            oRS.Close
        End If
        Set oRS = Nothing
        If nRSOpen Then
            nRSOpen = False
            nRS.Close
        End If
    
    End If
    
    gJSDB.Execute "COMMIT TRANSACTION"
    loggingON = False
    
    mTxt = "Copy completed. New JobID=" & newJobID
        
    MsgBox mTxt, vbInformation, GetAppTitle
    
CJ_END:
    On Error Resume Next
    Set oRS = Nothing
    Set nRS = Nothing
    If loggingON Then
        loggingON = False
        gJSDB.Execute "ROLLBACK TRANSACTION"
    End If
    SetMousePointer osp
    Unload Me
    Exit Sub
CJ_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CJ_END
End Sub

Private Sub cmdCopy_Click(Index As Integer)

    ' APP-2433
    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim osp             As VB6MousePointer
    Dim tempCopyId      As Long
    
    On Error GoTo GRB_ERR
    rsOpen = False
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    ' END

    If CalcLen(Me.txtNewDesc) < 1 Then
        MsgBox "A description is required.", vbInformation, GetAppTitle
    Else
        'If Me.txtNewDesc = Me.txtOldDesc Then
        '    MsgBox "Descriptions cannot be the same.", vbInformation, GetAppTitle
        'Else
        If Index = 0 Then
            'Create a New Job
            CopyARJob CLng(Me.txtOldJob), 0
        Else
            ' APP-2433
            'Update the temporary Job (#-999)
            rsSQL = "SELECT ISNULL(MAX([arjob_id]) + 1, -999) [tempCopyId] FROM [auto_report_jobs] WHERE [arjob_id] < 0"
            Set rs = New ADODB.Recordset
            rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
            rsOpen = True
            With rs
                If Not .EOF Then
                    tempCopyId = ![tempCopyId]
                End If
            End With
            CopyARJob CLng(Me.txtOldJob), tempCopyId
            ' END
        End If
        'End If
    End If

' APP-2433
GRB_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
GRB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GRB_END
' END
    
End Sub

Private Sub Form_Load()
    ' APP-2433
    bJobScheduler = (gSecureCode <> "ISYS")
    cmdCopy(0).enabled = (bJobScheduler <> True)
    ' END
End Sub
