Attribute VB_Name = "modSecurity"
Option Explicit

Private Declare Function GetSignOnName _
                Lib "advapi32.dll" Alias "GetUserNameA" _
                (ByVal lpbuffer As String, nSize As Long) As Long
                

Public Function InitGlobDB() As Boolean
    
    Dim smp         As Integer
    Dim x           As String
    
    smp = Screen.MousePointer
    InitGlobDB = False
    On Error GoTo IGD_ERR
    
    Screen.MousePointer = vbHourglass
    
    gConn = "PROVIDER=MSDASQL;" & "DSN=" & gDBName & ";UID=;PWD=;"
    Set db = New ADODB.Connection
    db.Open gConn
    
    If Err = 0 Then InitGlobDB = True
    GoTo IGD_END
    
IGD_END:
    Screen.MousePointer = smp
    Exit Function
IGD_ERR:
    EHandlerADO Err.Number, Err.Description, "Error opening database."
    GoTo IGD_END
End Function
Public Function GetNTLogonName() As String

    Dim sBuffer     As String
    Dim lSize       As Long

    sBuffer = Space$(255)
    lSize = Len(sBuffer)
    
    Call GetSignOnName(sBuffer, lSize)
    If lSize > 0 Then
        If Asc(mId$(sBuffer, lSize)) = 0 Then lSize = lSize - 1
        GetNTLogonName = Left$(sBuffer, lSize)
    Else
        GetNTLogonName = vbNullString
    End If
    
End Function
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
        MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
        StartUpApp = False
    Else
        MsgBox Err.Description, vbInformation, "Error: " & Err.Number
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
    Dim newUserID   As Variant
    Dim smp         As Integer
    
    smp = Screen.MousePointer
    On Error GoTo OF_E
    
SUID_RESTART:
    SetUserID = True
    Screen.MousePointer = vbHourglass
'   this is where we set any global variables

    rsOpen = False
    x = "select * from users where usr_id='" & strUserID & "'"
    UN = strUserID
    Set rs = New ADODB.Recordset
    rs.Open x, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    
    If rs.EOF Then GoTo OF_BAD
    
    With rs
        secUsrFirstName = Trim$(NullToS(![first_name]))
        secUsrLastName = Trim$(NullToS(![last_name]))
        secUsrFullName = Trim$(NullToS(![usr_name]))
        If ![secure_code] = "ISYS" Then
            secUsrAdmin = True
        Else
            secUsrAdmin = False
        End If
    End With

OF_X:
    On Error Resume Next
    Screen.MousePointer = smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Function

OF_BAD:
    Screen.MousePointer = smp
    SetUserID = False
    MsgBox "You are not authorised to use this system.", vbCritical, App.Title
    On Error GoTo OF_X
    mResp = MsgBox("Try a different log-on ID?", _
        vbYesNo + vbQuestion + vbDefaultButton2, App.Title)
    If mResp = vbNo Then GoTo OF_X
    newUserID = InputBox("", "New Odyssey User ID", UN)
    If Len(newUserID) < 1 Then GoTo OF_X
    strUserID = newUserID
    GoTo SUID_RESTART
    
OF_E:
    Screen.MousePointer = smp
    MsgBox Err.Description, vbExclamation, "Logon authentication error: " & Err.Number
    SetUserID = False
    GoTo OF_X
    
End Function
Public Sub LoadUserPrivs(strUserName As String)

    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim cmd             As ADODB.Command
    Dim rsOpen          As Boolean
    Dim smp         As Integer
    
    smp = Screen.MousePointer
    rsOpen = False
    On Error GoTo LUP_ERR
    numUPGroups = 0
    rsSQL = "usp_secGetUserPrivs"
    
    Screen.MousePointer = vbHourglass
    
    Set cmd = SetSQLStoredProc(rsSQL, db, "@usrID", strUserName)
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
    Screen.MousePointer = smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
LUP_ERR:
    Screen.MousePointer = smp
    MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
    GoTo LUP_END
End Sub
Public Sub OpenDBObject(ObjUID As Long)
    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim rsOpen          As Boolean
    
    Dim oNM             As String
    Dim oTY             As String
    Dim m               As Boolean
    Dim r               As Boolean
    Dim i               As Long
    Dim smp         As Integer
    
    smp = Screen.MousePointer
    
    rsOpen = False
    On Error GoTo OO_ERR
    
    Screen.MousePointer = vbHourglass
    
    rsSQL = "select secObjects.* from secObjects " & _
        "where obj_id=" & ObjUID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Cannot locate object UID=" & ObjUID, vbCritical, App.Title
            GoTo OO_END
        End If
        oTY = ![obj_type]
        oNM = ![obj_name]
    End With
    rs.Close
    rsOpen = False
        
    rsSQL = "SELECT secObjectsGroups.* FROM secObjectsGroups " & _
        "WHERE secObjectsGroups.obj_id=" & ObjUID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    m = False
    r = False
    With rs
        If .EOF Then
            m = True
            r = True
            GoTo OO_LOAD
        End If
        Do Until .EOF Or m
            For i = 0 To numUPGroups - 1
                If upGroupID(i) = ![group_id] Then
                    If upReadAccess(i) Then r = True
                    If upModifyAccess(i) Then m = True
                End If
            Next i
            .MoveNext
        Loop
    End With
    
OO_LOAD:
    Screen.MousePointer = smp
    If Not m And Not r Then GoTo OO_NOACCESS
    
    Select Case oTY
        Case 3  'Form
    End Select
    
    GoTo OO_END
    
OO_NOACCESS:
    Screen.MousePointer = smp
    MsgBox "You do not have access to this object.", vbExclamation, App.Title
    GoTo OO_END
    
OO_END:
    On Error Resume Next
    Screen.MousePointer = smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
    
OO_ERR:
    MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
    GoTo OO_END
End Sub
Public Function ObjAccessMode(ObjType As Long, ObjName As String) As String

    Dim rs              As ADODB.Recordset
    Dim rsOpen          As Boolean
    Dim rsSQL           As String
    Dim x               As String
    Dim u               As Long
    Dim smp             As Integer
    
    smp = Screen.MousePointer
    
    rsOpen = False
    ObjAccessMode = "M"
    u = 0
    On Error GoTo OAM_END
    
    rsSQL = "SELECT secObjects.obj_id " & _
            "FROM secObjects " & _
            "WHERE secObjects.obj_type=" & ObjType & " AND " & _
            "secObjects.obj_name='" & ObjName & "'"
    
    Screen.MousePointer = vbHourglass
    
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            u = ![obj_id]
        End If
        .Close
        rsOpen = False
    End With
    
    If u > 0 Then
        If OKToAccessObject(u, x) Then
            ObjAccessMode = x
        End If
    End If
    
OAM_END:
    On Error Resume Next
    Screen.MousePointer = smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Function
    
End Function
Public Function OKToAccessObject(ObjUID, _
                Optional optAccessMode As Variant) As Boolean

    Dim rs              As ADODB.Recordset
    Dim rsSQL           As String
    Dim rsOpen          As Boolean
    
    Dim oNM             As String
    Dim oTY             As String
    Dim m               As Boolean
    Dim r               As Boolean
    Dim i               As Long
    Dim smp             As Integer
    
    smp = Screen.MousePointer
    
    rsOpen = False
    OKToAccessObject = False
    If Not IsMissing(optAccessMode) Then optAccessMode = ""
    
    On Error GoTo OO_ERR
    
    Screen.MousePointer = vbHourglass
    
    rsSQL = "SELECT secObjects.* FROM secObjects " & _
        "WHERE secObjects.obj_id=" & ObjUID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then
            MsgBox "Cannot locate object UID=" & ObjUID, vbCritical, App.Title
            GoTo OO_END
        End If
        oTY = ![obj_type]
        oNM = ![obj_name]
    End With
    rs.Close
    rsOpen = False
    
    rsSQL = "SELECT secObjectsGroups.* FROM secObjectsGroups " & _
        "WHERE secObjectsGroups.obj_id=" & ObjUID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, db, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    m = False
    r = False
    With rs
        If .EOF Then
            m = True
            OKToAccessObject = True
            GoTo OO_LOAD
        End If
        Do Until .EOF Or m
            For i = 0 To numUPGroups - 1
                If upGroupID(i) = ![group_id] Then
                    If upReadAccess(i) Then r = True
                    If upModifyAccess(i) Then m = True
                End If
            Next i
            .MoveNext
        Loop
    End With
    
OO_LOAD:
    If Not m And Not r Then GoTo OO_END
    If Not IsMissing(optAccessMode) Then
        If m Then
            optAccessMode = "M"
        Else
            optAccessMode = "R"
        End If
    End If
    OKToAccessObject = True
    GoTo OO_END
    
OO_END:
    On Error Resume Next
    Screen.MousePointer = smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Function
OO_ERR:
    MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
    GoTo OO_END
End Function
Public Function CalcLen(anyString As Variant) As Long
    On Error Resume Next
    CalcLen = 0
    If Not IsNull(anyString) Then
        CalcLen = Len(RTrim$(anyString))
    End If
End Function
Public Function NullToZero(anyValue As Variant) As Variant
    On Error Resume Next
    
    If IsNull(anyValue) Then
        NullToZero = 0
    Else
        NullToZero = Val(anyValue)
    End If
End Function
Public Function NullToS(anyValue As Variant) As String
    On Error Resume Next
    If IsNull(anyValue) Then
        NullToS = ""
    Else
        NullToS = CStr(anyValue)
    End If
End Function
Public Sub EHandlerADO(erNum As Long, erTxt As String, _
            Optional optMsgTxt As String)
    
    Dim aObj            As ADODB.Error
    
    Dim aTxt            As String
    Dim eTxt            As String
    Dim mTxt            As String
    Dim a               As Long
    Dim aec             As Long
    Dim e               As Long
    Dim i               As Long
    Dim x               As String
    Dim omp             As Integer
    
    omp = Screen.MousePointer
    Screen.MousePointer = vbNormal
    e = 0
    a = 0
    aec = 0
    eTxt = ""
    aTxt = ""
    mTxt = ""
    
    On Error Resume Next    'We don't want to error in here
    
    If Not IsMissing(optMsgTxt) Then
        mTxt = Trim$(NullToS(optMsgTxt))
    End If
    
    a = db.Errors.Count
    e = erNum
    If e <> 0 Then
        eTxt = "(" & e & ") " & Trim$(erTxt)
    End If

    If a > 0 Then
        aTxt = "ADO Errors:"
        For Each aObj In db.Errors
            i = aObj.Number
            x = Trim$(aObj.Description)
            If i <> 0 And i <> e Then
                aTxt = aTxt & vbCrLf
                aTxt = aTxt & "(" & i & ") " & x
                aec = aec + 1
            End If
        Next
    End If
    
    x = ""
    If Len(mTxt) > 0 Then
        x = mTxt & vbCrLf & vbCrLf
    End If
    If e <> 0 Then x = x & eTxt
    If aec > 0 Then
        If e > 0 Then x = x & vbCrLf & vbCrLf
        x = x & aTxt
    End If
    
    MsgBox x, vbExclamation + vbOKOnly, App.Title
    Screen.MousePointer = omp
    
End Sub
Public Function SetSQLStoredProc( _
                procName As String, _
                cn As ADODB.Connection, _
                ParamArray parArgs() As Variant) As ADODB.Command
    
    Dim qp          As ADODB.Parameter
    Dim i           As Integer
    Dim x           As String
    Dim aST         As Integer
    Dim aEN         As Integer
    Dim osp         As Integer
    
    On Error GoTo ESP_ERR
    
    osp = Screen.MousePointer
    Set SetSQLStoredProc = Nothing
    aST = LBound(parArgs)
    aEN = UBound(parArgs)
    x = procName
    Set SetSQLStoredProc = New ADODB.Command
    With SetSQLStoredProc
        Set .ActiveConnection = cn
        .CommandType = adCmdStoredProc
        .CommandText = x
        .Parameters.Refresh
    End With
    For i = aST To aEN Step 2
        If i < aEN Then
            x = UCase(parArgs(i))
            For Each qp In SetSQLStoredProc.Parameters
                If UCase(qp.Name) = x Then
                    qp.Value = parArgs(i + 1)
                    Exit For
                End If
            Next
        End If
    Next i
    
ESP_END:
    On Error Resume Next
    Screen.MousePointer = osp
    Exit Function
ESP_ERR:
    EHandlerADO Err.Number, Err.Description
    GoTo ESP_END
    
End Function
Public Function VerifyFormName(frmNameKey As String, _
                                Optional openTheForm As Boolean) As Boolean

    Dim runIt       As Boolean
    Dim frmText     As String
    Dim frmNam      As String
    Dim iDx         As Integer
    Dim m           As Boolean
    
    On Error Resume Next
    
    runIt = False
    If Not IsMissing(openTheForm) Then
        runIt = openTheForm
    End If
    frmNam = frmNameKey
    
    VerifyFormName = ""
    frmText = ""
    iDx = 1
    m = True
    Select Case frmNam
        Case "frmSecObjects"
            If runIt Then frmSecObjects.Show
        Case "frmSecObjGroups"
            If runIt Then frmSecObjGroups.Show
        Case "frmSecMenBuild"
            If runIt Then frmSecMenBuild.Show
        Case "frmSecGroupNames"
            If runIt Then frmSecGroupNames.Show
        Case "frmSecProgOptions"
            If runIt Then frmSecProgOptions.Show
        Case Else
            m = False
    End Select
    
    VerifyFormName = m
    
End Function

