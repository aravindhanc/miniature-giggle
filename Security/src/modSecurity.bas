Attribute VB_Name = "modSecurity"
' dc-mod #1605 2013-06-27 Create Invoice PDF attachments User Interface
' dc-mod #1689 2013-10-31 Update pax details in Salesforce for historical bookings
' dc-mod #0000 2014-03-14 Create Message Templates maintenance
' dc-mod APP-2152 2015-08-03 Manage Affiliate Partner Bookings
' kt-mod APP-5177 2017-06-28 Club Benefits - Odyssey Admin Maintenance Screen
' kt-mod APP-5001 2017-09-27 Braintree: Manage Journal Setup for Credit Card & Non Credit Cards
' kt-mod APP-5166 2018-02-10 Create Odyssey Admin forms to all users to configure Invoice data
' kt-mod DP-9 2018-03-20 Create dynamic pricing maintenance screen
' dc-mod APP-6402 2018-07-17 Qantas Points Maintenance Tables

Option Explicit

Private Const SW_SHOW = 5       ' Displays Window in its current size
                                ' and position
Private Const SW_SHOWNORMAL = 1 ' Restores Window if Minimised or
                                ' Maximised

Private Declare Function ShellExecute _
        Lib "shell32.dll" Alias "ShellExecuteA" _
        (ByVal hwnd As Long, ByVal lpOperation As String, _
        ByVal lpFile As String, ByVal lpParameters As String, _
        ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Declare Function ShellExecuteForExplore Lib "shell32.dll" Alias "ShellExecuteA" _
  (ByVal hwnd As Long, ByVal lpOperation As String, _
  ByVal lpFile As String, lpParameters As Any, _
  lpDirectory As Any, ByVal nShowCmd As Long) As Long
  
Private Declare Function FindExecutable _
        Lib "shell32.dll" Alias "FindExecutableA" _
        (ByVal lpFile As String, ByVal lpDirectory As String, _
        ByVal lpResult As String) As Long

Dim piAppTest As Integer
Dim psAppName As String

Public Enum EShellShowConstants
    essSW_HIDE = 0
    essSW_MAXIMIZE = 3
    essSW_MINIMIZE = 6
    essSW_SHOWMAXIMIZED = 3
    essSW_SHOWMINIMIZED = 2
    essSW_SHOWNORMAL = 1
    essSW_SHOWNOACTIVATE = 4
    essSW_SHOWNA = 8
    essSW_SHOWMINNOACTIVE = 7
    essSW_SHOWDEFAULT = 10
    essSW_RESTORE = 9
    essSW_SHOW = 5
End Enum

Private Const ERROR_FILE_NOT_FOUND = 2&
Private Const ERROR_PATH_NOT_FOUND = 3&
Private Const ERROR_BAD_FORMAT = 11&
Private Const SE_ERR_ACCESSDENIED = 5        ' access denied
Private Const SE_ERR_ASSOCINCOMPLETE = 27
Private Const SE_ERR_DDEBUSY = 30
Private Const SE_ERR_DDEFAIL = 29
Private Const SE_ERR_DDETIMEOUT = 28
Private Const SE_ERR_DLLNOTFOUND = 32
Private Const SE_ERR_FNF = 2                ' file not found
Private Const SE_ERR_NOASSOC = 31
Private Const SE_ERR_PNF = 3                ' path not found
Private Const SE_ERR_OOM = 8                ' out of memory
Private Const SE_ERR_SHARE = 26

Public Function ShellEx( _
        ByVal sFIle As String, _
        Optional ByVal eShowCmd As EShellShowConstants = essSW_SHOWDEFAULT, _
        Optional ByVal sParameters As String = "", _
        Optional ByVal sDefaultDir As String = "", _
        Optional sOperation As String = "open", _
        Optional Owner As Long = 0 _
    ) As Boolean
Dim lR As Long
Dim lErr As Long, sErr As Long
    If (InStr(UCase$(sFIle), ".EXE") <> 0) Then
        eShowCmd = 0
    End If
    On Error Resume Next
    If (sParameters = "") And (sDefaultDir = "") Then
        lR = ShellExecuteForExplore(Owner, sOperation, sFIle, 0, 0, essSW_SHOWNORMAL)
    Else
        lR = ShellExecute(Owner, sOperation, sFIle, sParameters, sDefaultDir, eShowCmd)
    End If
    If (lR < 0) Or (lR > 32) Then
        ShellEx = True
    Else
        ' raise an appropriate error:
        lErr = vbObjectError + 1048 + lR
        Select Case lR
        Case 0
            lErr = 7: sErr = "Out of memory"
        Case ERROR_FILE_NOT_FOUND
            lErr = 53: sErr = "File not found"
        Case ERROR_PATH_NOT_FOUND
            lErr = 76: sErr = "Path not found"
        Case ERROR_BAD_FORMAT
            sErr = "The executable file is invalid or corrupt"
        Case SE_ERR_ACCESSDENIED
            lErr = 75: sErr = "Path/file access error"
        Case SE_ERR_ASSOCINCOMPLETE
            sErr = "This file type does not have a valid file association."
        Case SE_ERR_DDEBUSY
            lErr = 285: sErr = "The file could not be opened because the target application is busy. Please try again in a moment."
        Case SE_ERR_DDEFAIL
            lErr = 285: sErr = "The file could not be opened because the DDE transaction failed. Please try again in a moment."
        Case SE_ERR_DDETIMEOUT
            lErr = 286: sErr = "The file could not be opened due to time out. Please try again in a moment."
        Case SE_ERR_DLLNOTFOUND
            lErr = 48: sErr = "The specified dynamic-link library was not found."
        Case SE_ERR_FNF
            lErr = 53: sErr = "File not found"
        Case SE_ERR_NOASSOC
            sErr = "No application is associated with this file type."
        Case SE_ERR_OOM
            lErr = 7: sErr = "Out of memory"
        Case SE_ERR_PNF
            lErr = 76: sErr = "Path not found"
        Case SE_ERR_SHARE
            lErr = 75: sErr = "A sharing violation occurred."
        Case Else
            sErr = "An error occurred occurred whilst trying to open or print the selected file."
        End Select
                
        Err.Raise lErr, , App.EXEName & ".GShell", sErr
        ShellEx = False
    End If

End Function
Public Sub CheckUserDepartment(usrUID As Long, _
                                showRegardless As Boolean)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim osp         As VB6MousePointer
    
    On Error GoTo CUD_ERR
    
    osp = GetMousePointer
    rsOpen = False
    gUser_officeDept_Desc = ""
    SetMousePointer vb6Hourglass
    
    x = "select count(*) as numof from user_departments" & _
        " where usr_uid=" & usrUID
    
    If Not showRegardless Then  'Only show if more than 1 item
        Set rs = New ADODB.Recordset
        rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
        rsOpen = True
        With rs
            If .EOF Then GoTo CUD_SETDEF
            If ![numof] < 2 Then GoTo CUD_SETDEF
        End With
    End If
    
    SetMousePointer vb6Default
    LoadVBForm frmSetOfficeDept
    frmSetOfficeDept.Show vbModal
    
CUD_SETDEF:
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    x = "select office_name + '/' + department as officeDept, " & _
        "department.office_id " & _
        "From department " & _
        "inner join office on department.office_id=office.office_id " & _
        "Where department_id = " & gUser_department_ID
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            gUser_officeDept_Desc = ![officeDept]
            gUser_office_ID = ![office_id]
        End If
    End With
    
CUD_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
CUD_ERR:
    Ehandler Err.Number, Err.Description, "Error setting office/department."
    GoTo CUD_END
End Sub
Public Function CheckLogon(strUserName As String) As Boolean
    If Len(strUserName) > 0 Then
        CheckLogon = True
    Else
        CheckLogon = StartUpApp(strUserName, True)
    End If
End Function
Public Function StartUpApp( _
                    strUserName As String, _
                    Optional optSkipStartup As Boolean) As Boolean

    Dim x       As String
    Dim b       As Boolean
    
    On Error GoTo OF_E
    
    StartUpApp = True
    b = SetUserID(strUserName)
    If Not b Then
        StartUpApp = False
        GoTo OF_X
    End If
    
    LoadUserPrivs strUserName
    
    If Not IsMissing(optSkipStartup) Then
        If optSkipStartup Then GoTo OF_X
    End If
    
OF_X:
    On Error Resume Next
    Exit Function
OF_E:
    If Err <> 2103 And Err <> 3078 Then
        Ehandler Err.Number, Err.Description
        StartUpApp = False
    Else
        Ehandler Err.Number, Err.Description
    End If
    GoTo OF_X
End Function
Public Function SetUserID(strUserID As String) As Boolean

    Dim UN          As String
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim x           As String
    Dim w           As String
    Dim mResp       As Integer
    Dim newUserID   As String
    Dim newUserIDx  As String
    Dim cib         As New clsInputBox
    Dim m           As VbMsgBoxResult
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    On Error GoTo OF_E
    
SUID_RESTART:
    SetUserID = True
    SetMousePointer vb6Hourglass
'   this is where we set any global variables

    rsOpen = False
    x = "select * from users where usr_id='" & FixQuote(strUserID) & "'"
    UN = strUserID
    Set rs = New ADODB.Recordset
    rs.Open x, gDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    If rs.EOF Then GoTo OF_BAD
    
    With rs
        secUsrFirstName = Trim$(NullToS(![first_name]))
        secUsrLastName = Trim$(NullToS(![last_name]))
        secUsrFullName = Trim$(NullToS(![usr_name]))
        secLogonUsrUID = ![usr_uid]
        If ![secure_code] = "ISYS" Then
            secUsrAdmin = True
        Else
            secUsrAdmin = False
        End If
    End With

OF_X:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Function

OF_BAD:
    SetMousePointer smp
    SetUserID = False
    MsgBox "You are not authorised to use this system.", vbCritical, GetAppTitle
    On Error GoTo OF_X
    mResp = MsgBox("Try a different log-on ID?", _
        vbYesNo + vbQuestion + vbDefaultButton2, GetAppTitle)
    If mResp = vbNo Then GoTo OF_X
    With cib
        .BoxCaption = "New Odyssey User ID"
        .BoxPromptText = "Please Enter New User ID:"
        .BoxDataType = ibxLongInteger
        .ShowDataTypeDescription = False
        .InputBoxValue "", newUserIDx, m
        If m = vbCancel Then GoTo OF_X
    End With
    newUserID = CLng(newUserIDx)
    If newUserID = 0 Then GoTo OF_X
    strUserID = newUserID
    GoTo SUID_RESTART
    
OF_E:
    SetMousePointer smp
    Ehandler Err.Number, Err.Description, "Logon authentication error: " & Err.Number
    SetUserID = False
    GoTo OF_X
    
End Function
Public Sub LoadUserPrivs(strUserName As String)

    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim cmd             As ADODB.Command
    Dim rsOpen          As Boolean
    Dim smp             As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    On Error GoTo LUP_ERR
    numUPGroups = 0
    rsSQL = "usp_secGetUserPrivs"
    
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, gDB, "@usrUID", secLogonUsrUID)
    Set rs = New ADODB.Recordset
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        Do Until .EOF
            upGroupID(numUPGroups) = ![group_id]
            upReadAccess(numUPGroups) = ![read_access]
            upModifyAccess(numUPGroups) = ![modify_access]
            upDeleteAccess(numUPGroups) = ![delete_access]
            If ![secure_code] = "ISYS" Then
                upAdminPriv(numUPGroups) = True
            Else
                upAdminPriv(numUPGroups) = False
            End If
            If numUPGroups < maxUPGroups - 2 Then numUPGroups = numUPGroups + 1
            .MoveNext
        Loop
    End With
    
LUP_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
LUP_ERR:
    SetMousePointer smp
    Ehandler Err.Number, Err.Description
    GoTo LUP_END
End Sub
Public Sub RunMenuOption(objID As Long)

    Dim mySQL               As String
    Dim mySet               As ADODB.Recordset
    Dim mySetOpen           As Boolean
    Dim cmd                 As ADODB.Command
    
    Dim tmpOpt              As String
    Dim optLen              As Long
    Dim cmdTyp              As Long
    Dim cmdDesc             As String
    Dim cmdLin              As String
    Dim depCmdLin           As String
    Dim depID               As Long
    Dim trigger_id          As Long
    Dim trigger_sql         As String
    Dim multiCopy           As Boolean
    
    Dim priv_read           As Boolean
    Dim priv_modify         As Boolean
    Dim priv_delete         As Boolean
    
    Dim tmpS                As String
    Dim b                   As Boolean
    Dim osp                 As VB6MousePointer
    
    Const stdSQL = "select * from secObjects where obj_id="
   
    mySetOpen = False
    osp = GetMousePointer
    On Error GoTo RunMenuOption_Err
       
    SetMousePointer vb6Hourglass
    Set cmd = SetSQLStoredProc("usp_secGetObjectDetails", _
                    gDB, "@objID", objID)
    Set mySet = cmd.Execute
    mySetOpen = True
    With mySet
        If Not .EOF Then
            If ![obj_type] < 3 Then GoTo RunMenuOption_End
            cmdTyp = ![obj_type]
            cmdLin = ![obj_name]
            cmdDesc = ![obj_default_desc]
            depCmdLin = NullToS(![do_obj_name])
            depID = intNullToZero(![obj_depends_id])
            trigger_id = intNullToZero(![trigger_id])
            trigger_sql = NullToS(![trigger_sql])
            multiCopy = ![obj_multi]
        End If
    End With
    
    mySet.Close
    Set mySet = Nothing
    mySetOpen = False
    
    b = False
    If CalcLen(cmdLin) > 0 Then
        If OKToAccessObject(objID, priv_read, priv_modify, priv_delete) Then
            Select Case cmdTyp
                Case 3
                    b = VerifyFormName(cmdLin, _
                            priv_read, priv_modify, priv_delete, _
                            multiCopy, True)
                Case 4
                    b = VerifyReportName(cmdLin, cmdDesc, _
                            depID, depCmdLin, _
                            trigger_id, trigger_sql, True)
                Case 5
                    b = VerifyApplicationName(cmdLin, True)
            End Select
        End If
    End If
    If Not b Then
        MsgBox "Option not available:" & vbCrLf & cmdLin, vbInformation, GetAppTitle
    End If
    GoTo RunMenuOption_End
    
RunMenuOption_End:
    On Error Resume Next
    SetMousePointer osp
    If mySetOpen Then
        mySetOpen = False
        mySet.Close
    End If
    Set mySet = Nothing
    Set cmd = Nothing
    Exit Sub
RunMenuOption_Err:
    Ehandler Err.Number, Err.Description, "Cannot RunMenuOption. " & _
            vbCrLf & "Object ID=" & objID
    GoTo RunMenuOption_End
End Sub
Public Function OKToAccessObject( _
                            ObjUID As Long, _
                            priv_read As Boolean, _
                            priv_modify As Boolean, _
                            priv_delete As Boolean) As Boolean

    Dim rs              As ADODB.Recordset
    Dim cmd             As ADODB.Command
    Dim rsOpen          As Boolean
    Dim smp             As VB6MousePointer
    
    smp = GetMousePointer
    
    rsOpen = False
    priv_modify = False
    priv_read = False
    priv_delete = False
    OKToAccessObject = False
    
    On Error GoTo OO_ERR
    
    SetMousePointer vb6Hourglass
    
    Set cmd = SetSQLStoredProcNR("usp_secOkToAccessObject", gDB, _
            "@objID", ObjUID, "@usrID", secLogonUsrUID)
    Set rs = cmd.Execute
    rsOpen = True
    With rs
        If .EOF Then GoTo OO_END
        If vb6IsNull(![priv_read]) Then GoTo OO_END
        priv_read = ![priv_read]
        priv_modify = ![priv_modify]
        priv_delete = ![priv_delete]
    End With
    
    If Not priv_modify And Not priv_read Then GoTo OO_END
    OKToAccessObject = True
    GoTo OO_END
    
OO_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Exit Function
OO_ERR:
    Ehandler Err.Number, Err.Description
    GoTo OO_END
End Function
Public Function VerifyFormName( _
                            frmNameKey As String, _
                            priv_read As Boolean, _
                            priv_modify As Boolean, _
                            priv_delete As Boolean, _
                            multiCopy As Boolean, _
                            Optional openTheForm As Boolean) As Boolean

    Dim runIt               As Boolean
    Dim frmText             As String
    Dim frmNam              As String
    Dim f                   As Form
    Dim iDx                 As Integer
    Dim m                   As Boolean
    Dim fx                  As Integer
    Dim privFlags           As String * 3
    
    On Error Resume Next
    
    runIt = False
    If Not IsMissing(openTheForm) Then
        runIt = openTheForm
    End If
    frmNam = frmNameKey
    privFlags = "YYY"
    If Not priv_read Then Mid$(privFlags, 1, 1) = "N"
    If Not priv_modify Then Mid$(privFlags, 2, 1) = "N"
    If Not priv_delete Then Mid$(privFlags, 3, 1) = "N"
    
    VerifyFormName = False
    frmText = ""
    iDx = 1
    m = SetLoadFormObject(frmNam, f)
    
    If m And runIt Then    'Extra stuff for a few forms
        fx = LoadedFormIndex(frmNam)
        If fx > -1 And Not multiCopy Then
            If frmNam = "frmCity" Then
                LoadVBForm f
                f.Tag = privFlags
                f.Show vbModal
            Else
                Forms(fx).Tag = privFlags
                Forms(fx).Show
            End If
        Else
            Select Case frmNam
                Case "frmAcctList"
                    LoadVBForm f
                    f.Tag = "STP"
                    f.Show
                Case "frmAcctList2"
                    LoadVBForm f
                    f.Caption = "Reports & Statements"
                    f.Tag = "RPT"
                    f.Show vbModal
                Case "frmCity"
                    LoadVBForm f
                    f.Tag = privFlags
                    f.Show vbModal
                Case Else
                    LoadVBForm f
                    f.Tag = privFlags
                    f.Show
            End Select
        End If
    End If
    
    VerifyFormName = m
    
End Function
Public Function VerifyReportName(rptNameKey As String, _
                                rptTitle As String, _
                                depID As Long, depCmd As String, _
                                trigger_id As Long, trigger_sql As String, _
                                Optional openTheReport As Boolean) As Boolean

    Dim runIt       As Boolean
    Dim rptText     As String
    Dim rptNam      As String
    Dim iDx         As Integer
    Dim i           As Long
    Dim m           As Boolean
    Dim b           As Boolean
    Dim f           As Form
    
    On Error Resume Next
    
    runIt = False
    If Not IsMissing(openTheReport) Then
        runIt = openTheReport
    End If
    rptNam = rptNameKey
    m = False
    VerifyReportName = False
    
    If depID > 0 Then
        b = SetLoadFormObject(depCmd, f)
        If b Then
            If trigger_id > 0 Then  'Special stuff for new reports
                With f
                    .load
                    .txtRptTrigger = trigger_id
                    .txtRptName = rptNam
                    .txtRptSQL = trigger_sql
                    .Caption = rptTitle
                    m = True
                    .Show
                End With
                GoTo VRN_END
            End If
            rptText = ""
            iDx = 1
            m = True
            
            Select Case rptNam
        '   P & L Reports
                Case "PNL_res.rpt"
                    m = LoadRptForm(f, 0, rptNam, rptTitle)
                Case "PNL_mar.rpt"
                    m = LoadRptForm(f, 1, rptNam, rptTitle)
                Case "PNL_des.rpt"
                    m = LoadRptForm(f, 2, rptNam, rptTitle)
                Case "Tour_PNL.rpt"
                    m = LoadRptForm(f, 3, rptNam, rptTitle)
                Case "sales_jour_res.rpt"
                    m = LoadRptForm(f, 4, rptNam, rptTitle)
                Case "sales_jour_mkt.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                    
        'Sales and marketing reports
                Case "SaleJour_Act1.rpt"
                    m = LoadRptForm(f, 0, rptNam, rptTitle)
                Case "SaleJour_Act2.rpt"
                    m = LoadRptForm(f, 1, rptNam, rptTitle)
                Case "SaleJour_Act3.rpt"
                    m = LoadRptForm(f, 2, rptNam, rptTitle)
                Case "SaleJour_Act4.rpt"
                    m = LoadRptForm(f, 3, rptNam, rptTitle)
                Case "SaleJour_Est1.rpt"
                    m = LoadRptForm(f, 4, rptNam, rptTitle)
                Case "SaleJour_Est2.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                Case "SaleJour_Est3.rpt"
                    m = LoadRptForm(f, 6, rptNam, rptTitle)
                Case "SaleJour_Est4.rpt"
                    m = LoadRptForm(f, 7, rptNam, rptTitle)
                Case "SaleJour_Est4_V2.rpt"
                    m = LoadRptForm(f, 7, rptNam, rptTitle)
                Case "gst_vat_market.rpt"
                    i = InStr(1, UCase$(rptTitle), "DETAIL")
                    If i < 1 Then
                        m = LoadRptForm(f, 10, rptNam, rptTitle)
                    Else
                        m = LoadRptForm(f, 9, rptNam, rptTitle)
                    End If
                    
        'Day tours
                Case "dtManifest.rpt"
                    m = LoadRptForm(f, 0, rptNam, rptTitle)
                Case "dtManifestSahara1.rpt"
                    m = LoadRptForm(f, 1, "dtManifestSaharaVIP.rpt", rptTitle)
                Case "dtManifestVIP1.rpt"
                    m = LoadRptForm(f, 2, "dtManifestSaharaVIP.rpt", rptTitle)
                Case "dtManifestVIPJPN.rpt"
                    m = LoadRptForm(f, 3, "dtManifestSaharaVIP.rpt", rptTitle)
                Case "dtManifestOther.rpt"
                    m = LoadRptForm(f, 4, rptNam, rptTitle)
                Case "natParkFee.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                Case "dtPickup.rpt"
                    m = LoadRptForm(f, 6, rptNam, rptTitle)
                Case "dtDropoff.rpt"
                    m = LoadRptForm(f, 7, rptNam, rptTitle)
                Case "VIPCharter1.rpt"
                    m = LoadRptForm(f, 8, rptNam, rptTitle)
                Case "VIPCharterDet.rpt"
                    m = LoadRptForm(f, 9, rptNam, rptTitle)
                Case "VIPCharter2.rpt"
                    m = LoadRptForm(f, 10, rptNam, rptTitle)
                Case "japansearr.rpt"
                    m = LoadRptForm(f, 11, rptNam, rptTitle)
                Case "dtManifestNT.rpt"
                    m = LoadRptForm(f, 12, rptNam, rptTitle)
                Case "dtManifestKI.rpt"
                    m = LoadRptForm(f, 13, rptNam, rptTitle)
               
        'Res reports
                Case "trip_dep_date.rpt"
                    m = LoadRptForm(f, 0, rptNam, rptTitle)
                Case "trip_creation_date.rpt"
                    m = LoadRptForm(f, 1, rptNam, rptTitle)
                Case "trip_option_date.rpt"
                    m = LoadRptForm(f, 2, rptNam, rptTitle)
                Case "trip_pay_date.rpt"
                    m = LoadRptForm(f, 3, rptNam, rptTitle)
                Case "trip_canx_date.rpt"
                    m = LoadRptForm(f, 4, rptNam, rptTitle)
                Case "trip_creator.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                Case "trip_creator1.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                Case "trip_creator2.rpt"
                    m = LoadRptForm(f, 5, rptNam, rptTitle)
                Case "trip_operator.rpt"
                    m = LoadRptForm(f, 6, rptNam, rptTitle)
                Case "trip_operator1.rpt"
                    m = LoadRptForm(f, 6, rptNam, rptTitle)
                Case "trip_operator2.rpt"
                    m = LoadRptForm(f, 6, rptNam, rptTitle)
                Case "trip_dest.rpt"
                    m = LoadRptForm(f, 7, rptNam, rptTitle)
                Case "trip_dest_creation.rpt"
                    m = LoadRptForm(f, 7, rptNam, rptTitle)
                Case "leave_country.rpt"
                    m = LoadRptForm(f, 8, rptNam, rptTitle)
                Case "inv_wait.rpt"
                    m = LoadRptForm(f, 9, rptNam, rptTitle)
                Case "trip_doc_date.rpt"
                    m = LoadRptForm(f, 10, rptNam, rptTitle)
                Case "trip_oper.rpt"
                    m = LoadRptForm(f, 11, rptNam, rptTitle)
                Case "notes.rpt"
                    m = LoadRptForm(f, 12, rptNam, rptTitle)
                Case "notes2.rpt"
                    m = LoadRptForm(f, 13, rptNam, rptTitle)
                Case "notes3.rpt"
                    m = LoadRptForm(f, 14, rptNam, rptTitle)
                Case "toursummary.rpt"
                    m = LoadRptForm(f, 15, rptNam, rptTitle)
                Case "trip_customer.rpt"
                    m = LoadRptForm(f, 16, rptNam, rptTitle)
                Case "trip_online_cust.rpt"
                    m = LoadRptForm(f, 17, rptNam, rptTitle)
                Case "trip_held_price.rpt"
                    m = LoadRptForm(f, 18, rptNam, rptTitle)
                Case "trip_canx_option_date.rpt"
                    m = LoadRptForm(f, 19, rptNam, rptTitle)
                Case "trip_option_conf_date.rpt"
                    m = LoadRptForm(f, 20, rptNam, rptTitle)
                Case "trip_option_expiry.rpt"
                    m = LoadRptForm(f, 21, rptNam, rptTitle)
                Case "trip_option_date_creator.rpt"
                    m = LoadRptForm(f, 22, rptNam, rptTitle)
                Case "trip_pay_date_creator.rpt"
                    m = LoadRptForm(f, 23, rptNam, rptTitle)
                Case "trip_option2_date.rpt"
                    m = LoadRptForm(f, 24, rptNam, rptTitle)
                Case "agent_incentive.rpt"
                    m = LoadRptForm(f, 25, rptNam, rptTitle)
                Case "PackageTBA.rpt"
                    With f
                        .load
                        .Show
                    End With
                Case Else
                    m = False
            
            End Select
        End If
    End If
    
VRN_END:
    VerifyReportName = m
    Exit Function
End Function
Private Function LoadRptForm( _
                        f As Form, _
                        rIdx As Long, _
                        rptName As String, _
                        rptCaption As String) As Boolean

    Dim b           As Boolean
    
    On Error GoTo LRF_ERR
    
    b = True
    On Error Resume Next
    
    With f
        .load
        .Caption = rptCaption
        .txtRptIdx = rIdx
        .txtRptName = rptName
        .Show
    End With

LRF_END:
    LoadRptForm = b
    Exit Function
LRF_ERR:
    Ehandler Err.Number, Err.Description
    b = False
    GoTo LRF_END
End Function
Public Function VerifyApplicationName(appNameKey As String, _
                                Optional openTheApp As Boolean) As Boolean

    Dim runIt       As Boolean
    Dim appText     As String
    Dim appNam      As String
    Dim iDx         As Integer
    Dim m           As Boolean
    
    On Error Resume Next
    
    runIt = False
    If Not IsMissing(openTheApp) Then
        runIt = openTheApp
    End If
    appNam = appNameKey
    
    VerifyApplicationName = False
    appText = ""
    iDx = 1
    m = True
    piAppTest = 0
    psAppName = ""
    
    Select Case UCase$(appNam)
        Case "EXPLORER"
            Call Shell(appNam)
        Case "IEXPLORE"
            LaunchAssociatedApp ".htm"
        Case "EXCEL"
            LaunchAssociatedApp ".xls"
        Case "WORD"
            LaunchAssociatedApp ".doc"
        Case "CALCULATOR"
            LaunchExecutable "calc.exe"
        Case "NOTEPAD"
            LaunchExecutable "notepad.exe"
        Case "SQLVWR"
            LaunchExecutable "c:\data\vb6\sqlvwr\sqlvrw.exe"
        Case "DBMISMATCH"
            LaunchExecutable "c:\data\odyssey\dbmismatch\dbmismatch.exe"
        Case "SUBCREW"
            psAppName = "y:\plan\dbprog\crew.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBCREW2003"
            psAppName = "y:\plan\dbprog\crew2003.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBCREW2007"
            psAppName = "y:\plan\dbprog\crew2007.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBCREWOPS"
            psAppName = "y:\plan\dbprog\crewops.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBCREWOPS2003"
            psAppName = "y:\plan\dbprog\crewops2003.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBCREWOPS2007"
            psAppName = "y:\plan\dbprog\crewops2007.cmd"
            Call MdAppDirecAccess(psAppName)
            Call MdAppDirecAccess("p:\products\rms\dbprog\rms.cmd")
            Call MdAppDirecAccess("y:\plan\dbprog\plan.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPASTPAX"
            psAppName = "t:\survey\dbprog\survey.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPASTPAX2003"
            psAppName = "t:\survey\dbprog\survey2003.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPASTPAX2007"
            psAppName = "t:\survey\dbprog\survey2007.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPASTREP"
            psAppName = "t:\survey\pprep\RpSurvey.xls"
            Call MdAppDirecAccess("t:\survey\dbprog\survey.cmd")
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPLAN"
            psAppName = "y:\plan\dbprog\plan.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPLAN2003"
            psAppName = "y:\plan\dbprog\plan2003.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPLAN2007"
            psAppName = "y:\plan\dbprog\plan2007.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPRICE"
            psAppName = "y:\price\dbprog\price.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPRICE2003"
            psAppName = "y:\price\dbprog\price2003.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBPRICE2007"
            psAppName = "y:\price\dbprog\price2007.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBRMS"
            psAppName = "y:\products\rms\dbprog\rms.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBRMS2003"
            psAppName = "y:\products\rms\dbprog\rms2003.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case "SUBRMS2007"
            psAppName = "y:\products\rms\dbprog\rms2007.cmd"
            Call MdAppDirecAccess(psAppName)
                If piAppTest = 0 Then
                    LaunchExecutable psAppName
                End If
        Case Else
            m = False
    End Select
    
    
    If piAppTest = 1 Then
        MsgBox "Your system is not configured correctly. Please contact the system administrator"
    End If
    
    VerifyApplicationName = m
    
End Function
Private Sub LaunchAssociatedApp(appSuffix As String)
    
    Dim fn                  As String
    Dim x                   As String
    Dim assocExec           As String * 255
    Dim r                   As Long
    Dim f                   As Long
    
    On Error GoTo LAA_ERR
    
    'create a temp file
    assocExec = Space(255)
    fn = "C:\tempxyzzy"
    If Left$(appSuffix, 1) <> "." Then fn = fn & "."
    fn = fn & appSuffix
    f = FreeFile
    Open fn For Output As #f
    Write #f, "<HTML> <\HTML>"
    Close #f
    
    r = FindExecutable(fn, x, assocExec)  'Find the application
                                            'associated with it
    assocExec = Trim$(assocExec)
    Kill fn   'delete temp file
    
    If r <= 32 Or IsEmpty(assocExec) Then
        Ehandler r, "Could not find associated executable."
    Else
        r = ShellExecute(mdiOdyssey.hwnd, "open", _
                assocExec, "", x, SW_SHOWNORMAL)
        If r <= 32 Then
            Ehandler r, "Could not start executable."
        End If
    End If
    
LAA_END:
    Exit Sub
LAA_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAA_END
End Sub
Private Sub LaunchExecutable(exePath As String)
    
    Dim fn                  As String
    Dim x                   As String
    Dim assocExec           As String * 255
    Dim r                   As Long
    Dim f                   As Long
    
    On Error GoTo LAA_ERR
 
    r = ShellExecute(mdiOdyssey.hwnd, "open", _
            exePath, "", x, SW_SHOWNORMAL)
    If r <= 32 Then
        Ehandler r, "Could not start executable."
    End If
    
LAA_END:
    Exit Sub
LAA_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAA_END
End Sub
Public Function SetLoadFormObject(frmNam As String, f As Form) As Boolean

    Dim b       As Boolean
    
    b = True
    
    Select Case frmNam
    
'Menus and security

        Case "frmSecObjects"
            Set f = New frmSecObjects
        Case "frmSecObjGroups"
            Set f = New frmSecObjGroups
        Case "frmSecObjGroups2"
            Set f = New frmSecObjGroups2
        Case "frmSecMenBuild"
            Set f = New frmSecMenBuild
        Case "frmSecGroupNames"
            Set f = New frmSecGroupNames
        Case "frmSecProgOptions"
            Set f = New frmSecProgOptions
        Case "frmSecRowTypes"
            Set f = New frmSecRowTypes
        Case "frmSecRowGroups"
            Set f = New frmSecRowGroups
        Case "frmSecTriggers"
            Set f = New frmSecTriggers
        Case "frmSecUpdate"
            Set f = New frmSecUpdate
        Case "frmBulkUserAssign"
            Set f = New frmBulkUserAssign
        Case "frmSecObjectRestrict"
            Set f = New frmSecObjectRestrict
        Case "frmMenuTest"
            Set f = New frmMenuTest
        Case "frmSummaryUpdate"
            Set f = New frmSummaryUpdate
            
'Adhoc query writer
        Case "frmSQLQueryWriter"
            Set f = New frmSQLQueryWriter
            
'Reservations back end

        Case "frmAdvertise"
            Set f = New frmAdvertise
        Case "frmAirport"
            Set f = New frmAirport
        Case "frmArea"
            Set f = New frmArea
        Case "frmBankRpts"
            Set f = New frmBankRpts
        Case "frmBooking"
            Set f = New frmBooking
        Case "frmChaseRule"
            Set f = New frmChaseRule
        Case "frmCity"
            Set f = New frmCity
        Case "frmCountry"
            Set f = New frmCountry
        Case "frmCTLPanel"
            Set f = New frmCtlPanel
        Case "frmDayCommission"
            Set f = New frmDayCommission
        Case "frmDayManifests"
            Set f = New frmDayManifests
        'Case "frmDBMain"
        '    Set f = New frmDBMain
        'Case "frmDBMainRes"
        '    Set f = New frmDBMainRes
        Case "frmDept"
            Set f = New frmDept
        Case "frmDoc"
            Set f = New frmDoc
        Case "frmGenTransfer"
            Set f = New frmGenTransfer
        Case "frmGuest"
            Set f = New frmGuest
        Case "frmInv"
            Set f = New frmInv
        Case "frmItin"
            Set f = New frmItin
        Case "frmLookup"
            Set f = New frmLookup
        Case "frmMktAnalysis"
            Set f = New frmMktAnalysis
        Case "frmMenuOptions"
            Set f = New frmMenuOptions
        Case "frmMessage"
            Set f = New frmMessage
        Case "frmOffice"
            Set f = New frmOffice
        Case "frmOps"
            Set f = New frmOps
        Case "frmOptRule"
            Set f = New frmOptRule
        Case "frmPromotion"
            Set f = New frmPromotion
        Case "frmPromotionRpts"
            Set f = New frmPromotionRpts
        Case "frmPackage"
            Set f = New frmPackage
        Case "frmQue"
            Set f = New frmQue
        Case "frmRptBal"
            Set f = New frmRptBal
        Case "frmRptOps1"
            Set f = New frmRptOps1
        Case "frmRptWaitlist"
            Set f = New frmRptWaitlist
        Case "frmRule"
            Set f = New frmRule
        Case "frmSaleRepRpts"
            Set f = New frmSaleRepRpts
        Case "frmSecGroupNames"
            Set f = New frmSecGroupNames
        Case "frmSecMenBuild"
            Set f = New frmSecMenBuild
        Case "frmSecObjects"
            Set f = New frmSecObjects
        Case "frmSecObjGroups"
            Set f = New frmSecObjGroups
        Case "frmSecProgOptions"
            Set f = New frmSecProgOptions
        Case "frmSecRowGroupNames"
            Set f = New frmSecRowGroupNames
        Case "frmState"
            Set f = New frmState
        Case "frmSupDetail"
            Set f = New frmSupDetail
        Case "frmTerrArea"
            Set f = New frmTerrArea
        Case "frmTerritory"
            Set f = New frmTerritory
        Case "frmTour"
            Set f = New frmTour
        Case "frmTourStatus"
            Set f = New frmTourStatus
        Case "frmTransfer"
            Set f = New frmTransfer
        Case "frmURLBrand"
            Set f = New frmURLBrand
        Case "frmUsr"
            Set f = New frmUsr
        Case "frmWaitlist"
            Set f = New FrmWaitlist
        Case "frmCustExtranet"
            Set f = New frmCustExtranet
        Case "frmCustomer"
            Set f = New frmCustomer
        Case "frmSupplier"
            Set f = New frmSupplier
        Case "frmContract"
            Set f = New frmContract
        Case "frmPackage"
            Set f = New frmPackage
        'Case "frmDictList"
        '    Set f = New frmDictList
        Case "frmRpt"
            Set f = New frmRpt
        Case "frmAir"
            Set f = New frmAir
        Case "frmRefundRpt"
            Set f = New frmRefundRpt
        Case "frmTourRoomingList"
            Set f = New frmTourRoomingList
        ' APP-5177 Start
        Case "frmClubBenefitsMaintenance"
            Set f = New frmClubBenefitsMaintenance
        ' APP-5177 End
        
        ' APP-5166 Start
        ' Invoice forms
        Case "frmInvoiceConfiguration"
            Set f = New frmInvoiceConfiguration
        
        ' APP-5166 End
        
        ' DP-9 Start
        Case "frmDPDynamicPricingMaintenance"
            Set f = New frmDPDynamicPricingMaintenance
        ' DP-9 End
        
        Case "frmQantasLoyaltyMaintenance"
            Set f = New frmQantasLoyaltyMaintenance
        
'Accounting stuff

        Case "frmAcctList"
            Set f = New frmAcctList
        Case "frmARTrans"
            Set f = New frmARTrans
        Case "frmAPTrans"
            Set f = New frmAPTrans
        Case "frmGenJour"
            Set f = New frmGenJour
        Case "frmDisb"
            Set f = New frmDisb
        Case "frmEOP"
            Set f = New frmEOP
        Case "frmAcctList2"
            Set f = New frmAcctList
        Case "frmCurrency"
            Set f = New frmCurrency
        Case "frmGL"
            Set f = New frmGL
        Case "frmCompany"
            Set f = New frmCompany
        Case "frmGST"
            Set f = New frmGST
        Case "frmJrnl"
            Set f = New frmJrnl
        Case "frmUserPref"
            Set f = New frmUserPref
        Case "frmWebPayment"
            Set f = New frmWebPayment
        Case "frmDeptPayment"
            Set f = New frmDeptPayment
        Case "frmStatements"
            Set f = New frmStatements
        Case "frmJourRpt"
            Set f = New frmJourRpt
        Case "frmEOPControl"
            Set f = New frmEOPControl
        Case "frmCreditCards"
            Set f = New frmCreditCards
'   Report forms

        Case "frmSalesMarket"
            Set f = New frmSalesMarket
        Case "frmProfitLossRpt"
            Set f = New frmProfitLossRpt
        Case "frmGenericReport"
            Set f = New frmGenericReport
        Case "frmRptPTBA"
            Set f = New frmRptPTBA
        Case "frmRPTTourPaxList"
            Set f = New frmRPTTourPaxList
        Case "frmVIPRoster"
            Set f = New frmVIPRoster
        Case "frmRedDates"
            Set f = New frmRedDates
        Case "frmPriceBreakdown"
            Set f = New frmPriceBreakdown
        Case "frmCruiseReport"
            Set f = New frmCruiseReport
        Case "frmDiscoverClub"
            Set f = New frmDiscoverClub
        Case "frmCCReports1"
            Set f = New frmCCReports1
        Case "frmCCRoomingList"
            Set f = New frmCCRoomingList
        Case "frmCCTransferList"
            Set f = New frmCCTransferList
        Case "frmGWTravelReports1"
            Set f = New frmGWTravelReports1
        Case "frmGWTravelRoomingList"
            Set f = New frmGWTravelRoomingList
        Case "frmGWTravelTransferList"
            Set f = New frmGWTravelTransferList
        Case "frmRescoInterface"
            Set f = New frmRescoInterface
            
'   Job Scheduler

        Case "frmARDefaults"
            Set f = New frmARDefaults
        Case "frmARDeliveryEnt"
            Set f = New frmARDeliveryEnt
        Case "frmARReport"
            Set f = New frmARReport
        Case "frmARSchedExecuteQ"
            Set f = New frmARSchedExecuteQ
        Case "frmARSchedInputQ"
            Set f = New frmARSchedInputQ
        Case "frmAutoRpt"
            Set f = New frmAutoRpt
        Case "frmAutoRptAllQueues"
            Set f = New frmAutoRptAllQueues
        Case "frmAutoRptCategories"
            Set f = New frmAutoRptCategories
        Case "frmAutoRptJobCat"
            Set f = New frmAutoRptJobCat
        Case "frmAutoRptJobTypes"
            Set f = New frmAutoRptJobTypes
        Case "frmAutoRptSubCat"
            Set f = New frmAutoRptSubCat
        Case "frmARApps"
            Set f = New frmARApps
        Case "frmAutoReportJobQueues"
            Set f = New frmAutoRptJobQueues
        Case "frmARDestEnq"
            Set f = New frmARDestEnq
        Case "frmARPrinterDef"
            Set f = New frmARPrinterDef
            b = CheckComputerName
'   Information Services
        Case "frmAddEvent"
            Set f = New frmAddEvent
'   Spacetrack archive
        Case "frmAgents"
            Set f = New frmAgents
        Case "frmAgentSearch"
            Set f = New frmAgentSearch
        Case "frmAPEnq"
            Set f = New frmAPEnq
        Case "frmAREnq"
            Set f = New frmAREnq
        Case "frmBkng"
            Set f = New frmBkng
        Case "frmCostPrce"
            Set f = New frmCostPrce
        Case "frmCUSM"
            Set f = New frmCUSM
        Case "frmGLEnq"
            Set f = New frmGLEnq
        Case "frmInvcEnq"
            Set f = New frmInvcEnq
        Case "frmSearchPax"
            Set f = New frmSearchPax
        Case "frmtblPRTR"
            Set f = New frmtblPRTR
        Case "frmtblRGRD"
            Set f = New frmtblRGRD
        Case "frmVendors"
            Set f = New frmVendors
        Case "frmTours"
            Set f = New frmTours
        Case "frmTrialBal"
            Set f = New frmTrialBal
            
'   Other misc stuff
        ' dc-mod #1605, #1689, APP-2152
        Case "frmEDoc"
            Set f = New frmEDoc
        Case "frmHistBookings"
            Set f = New frmHistBookings
        Case "frmMSGTemplate"
            Set f = New frmMSGTemplate
        Case "frmAffiliate"
            Set f = New frmAffiliate
        ' end
        Case "frmVehicles"
            Set f = New frmVehicles
        Case "frmDriversGuides"
            Set f = New frmDriversGuides
        Case "frmMeetingPlaces"
            Set f = New frmMeetingPlaces
        'Case "frmOdysseyIni"
        '    Set f = New frmOdysseyIni
        Case "frmTZConvert"
            Set f = New frmTZConvert
        Case "frmMiscReports"
            Set f = New frmMiscReports
        Case "frmRescoCategory"
            Set f = New frmRescoCategory
        Case "frmAddCrewBookings"
            Set f = New frmAddCrewBookings
        Case "frmRunSQL"
            Set f = New frmRunSQL
        Case Else
            b = False
    End Select
    
    SetLoadFormObject = b

End Function
Public Sub LoadGlobalImages(imgList As ImageList)

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    
    imgList.ListImages.clear
    
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
'don't change the order - add new ones to the end
'XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
    
    LII imgList, pIdx, "find", "find.bmp"
    LII imgList, pIdx, "new", "new.bmp"
    LII imgList, pIdx, "disabled", "disabled.bmp"
    LII imgList, pIdx, "enabled", "enabled.bmp"
    LII imgList, pIdx, "smopen", "smopen.bmp"
    LII imgList, pIdx, "smprint", "smprint.bmp"
    LII imgList, pIdx, "smsave", "smsave.bmp"
    LII imgList, pIdx, "lgopen", "lgopen.bmp"
    LII imgList, pIdx, "lgprint", "lgprint.bmp"
    LII imgList, pIdx, "lgsave", "lgsave.bmp"
    LII imgList, pIdx, "report", "report.bmp"
    LII imgList, pIdx, "form", "form.bmp"
    LII imgList, pIdx, "module", "wizard.bmp"
    LII imgList, pIdx, "application", "apps.bmp"
    LII imgList, pIdx, "menu", "menu.bmp"
    LII imgList, pIdx, "allobjects", "shape.bmp"
    defMenuImage = pIdx
    LII imgList, pIdx, "closed", "clsdfold.bmp"
    LII imgList, pIdx, "open", "expand.bmp"
    LII imgList, pIdx, "icorefresh", "refresh.ico"
    LII imgList, pIdx, "icoclsfold", "clsdfold.ico"
    LII imgList, pIdx, "icoopenfold", "openfold.ico"
    LII imgList, pIdx, "save", "save.bmp"
    LII imgList, pIdx, "icodelete", "icodelete.ico"
    LII imgList, pIdx, "icoerase", "erase02.ico"
    LII imgList, pIdx, "icochild", "icobloke.ico"
    LII imgList, pIdx, "redo", "redo.bmp"
    LII imgList, pIdx, "undo", "undo.bmp"
    LII imgList, pIdx, "add1sib", "arw01up.ico"
    LII imgList, pIdx, "addlsib", "arw01dn.ico"
    LII imgList, pIdx, "menudefs", "ctrpanel.ico"
    LII imgList, pIdx, "menus", "crdfle07.ico"
    LII imgList, pIdx, "menutopics", "client.ico"
    LII imgList, pIdx, "dollar1", "icodollars.ico"
    LII imgList, pIdx, "dollar2", "icopricing.ico"
    LII imgList, pIdx, "plane", "icoplane.ico"
    LII imgList, pIdx, "stop", "icostop.ico"
    LII imgList, pIdx, "index", "index.ico"
    LII imgList, pIdx, "field", "field.ico"
    LII imgList, pIdx, "query", "query.ico"
    LII imgList, pIdx, "sql", "passthru.ico"
    LII imgList, pIdx, "move", "move.ico"
    LII imgList, pIdx, "refresh", "refresh.ico"
    LII imgList, pIdx, "attached", "attached.ico"
    LII imgList, pIdx, "commit", "commit.ico"
    LII imgList, pIdx, "trans", "trans.ico"
    LII imgList, pIdx, "update", "update.ico"
    LII imgList, pIdx, "expl1", "isk3.ico"
    LII imgList, pIdx, "expl2", "icon_htm.ico"
    LII imgList, pIdx, "action", "icoaction.ico"
    LII imgList, pIdx, "column", "icon_col.ico"
    LII imgList, pIdx, "iasmgr", "iasmgr.ico"
    LII imgList, pIdx, "icobloke2", "process.ico"
    LII imgList, pIdx, "timer1", "timer01.ico"
    LII imgList, pIdx, "timer02", "winat.ico"
    LII imgList, pIdx, "globe", "earth2.ico"
    LII imgList, pIdx, "envelope", "icoenvelope.ico"
    LII imgList, pIdx, "bus1", "icobus1.ico"
    LII imgList, pIdx, "bus2", "icobus2.ico"
    LII imgList, pIdx, "questgreen", "questgreen.ico"
    LII imgList, pIdx, "setup", "icosetup.ico"
    LII imgList, pIdx, "desk", "icodesk.ico"
    LII imgList, pIdx, "email", "icoemail.ico"
    LII imgList, pIdx, "arrowlft", "icoarrowlft.ico"
    LII imgList, pIdx, "arrowrgt", "icoarrowrgt.ico"
    LII imgList, pIdx, "excel", "excel.ico"
    LII imgList, pIdx, "word", "word1.ico"
    LII imgList, pIdx, "notepad", "notepad.ico"
    LII imgList, pIdx, "calc", "calc11.ico"
    LII imgList, pIdx, "oorder", "433.ico"
    LII imgList, pIdx, "norder", "432.ico"
    LII imgList, pIdx, "wchair", "wchair.ico"
    LII imgList, pIdx, "ski", "ski.ico"
    LII imgList, pIdx, "superman", "superman.ico"
    LII imgList, pIdx, "toilet", "toilet.ico"
    LII imgList, pIdx, "train", "train.ico"
    LII imgList, pIdx, "tree", "tree.ico"
    LII imgList, pIdx, "sine", "sine.ico"
    LII imgList, pIdx, "letter1", "letter1.ico"
    LII imgList, pIdx, "lock4", "lock4.ico"
    LII imgList, pIdx, "math2", "math2.ico"
    LII imgList, pIdx, "exclamation", "hist.ico"
    LII imgList, pIdx, "qmanager", "qmanager.ico"
    LII imgList, pIdx, "sql2", "sql.ico"
    LII imgList, pIdx, "shake", "shake.ico"
    
LIL_END:
    Exit Sub
LIL_ERR:
    Ehandler Err.Number, Err.Description, "Error loading image."
    GoTo LIL_END
End Sub
Private Sub LII(imgList As ImageList, pIdx As Integer, pKey As String, pTxt As String)
    Dim x       As String
    Dim i       As Long
    
    On Error Resume Next

    x = gGraphicsFolder & pTxt
    i = Len(Dir(x))
    imgList.ListImages.Add _
        pIdx, pKey, LoadPicture(x)
    If Err <> 0 Then
        Ehandler Err.Number, Err.Description, "Error loading image."
    Else
        pIdx = pIdx + 1
    End If
    
End Sub
Private Function CheckComputerName() As Boolean
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim i           As Integer
    Dim x           As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    SetMousePointer vb6Hourglass
    CheckComputerName = True
    
    x = "select * from auto_report_computer " & _
        "where arcomputer_id=1"
    Set rs = New ADODB.Recordset
    rs.Open x, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then
            x = "Job scheduler computer has not been defined."
            GoTo NFG
        Else
            If UCase$(![arcomputer_name]) <> UCase$(ThisComputerName) Then
                x = "This program can only be run on the computer " & _
                    "that is running the Job Scheduler."
                GoTo NFG
            End If
        End If
    End With
        
    GoTo CCN_END
    
NFG:
    MsgBox x, vbCritical, GetAppTitle
    CheckComputerName = False
    Exit Function
CCN_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Function
CCN_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CCN_END
End Function
Public Sub UnpackPrivTag(prvTag As String, _
                            readMode As Boolean, _
                            changeMode As Boolean, _
                            deleteMode As Boolean)

    readMode = False
    changeMode = False
    deleteMode = False
    If Len(prvTag) = 3 Then
        If mId$(prvTag, 1, 1) = "Y" Then readMode = True
        If mId$(prvTag, 2, 1) = "Y" Then changeMode = True
        If mId$(prvTag, 3, 1) = "Y" Then deleteMode = True
    End If
    
End Sub
Public Sub UnpackNodeTag(nodeKey As String, _
                    kIdx As Long, ktyp As Long, kid As Long)
    
    Dim i       As Long
    Dim x       As String
    Dim k(3)    As Long
    
    On Error GoTo UK_END
    
    kIdx = -1
    ktyp = -1
    kid = -1
    x = nodeKey
    i = InStr(1, x, ":")
    k(1) = CLng(Left$(x, i - 1))
    
    x = Right$(x, Len(x) - i)
    i = InStr(1, x, ":")
    k(2) = CLng(Left$(x, i - 1))
    
    x = Right$(x, Len(x) - i)
    k(3) = CLng(x)
    
    kIdx = k(1)
    ktyp = k(2)
    kid = k(3)
    
UK_END:
    Exit Sub
End Sub

Private Sub MdAppDirecAccess(psFile As String)

    If piAppTest = 0 Then
        piAppTest = 1
        On Error Resume Next
        If Trim(Dir(psFile)) <> "" Then
            On Error GoTo 0
            piAppTest = 0
        End If
    End If
    
End Sub

