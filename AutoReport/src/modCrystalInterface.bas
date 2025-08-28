Attribute VB_Name = "modCrystalInterface"
Option Explicit

Global gMAPISess                As Object
Global gMAPIMess                As msMAPI.MAPIMessages
Global gConf                    As CDO.Configuration
Global gFields                  As ADODB.fields
Global gMAPI_Signed_ON          As Boolean

Global gRunning_As_A_SERVICE    As Boolean

Global gDefID                   As Long
Global gDataSource              As String   'ODBC connection
Global gUserID                  As String   'User name
Global gPwd                     As String   'Log password
Global gCycleTime               As Long     'Cycle time in second
Global gCrystalDB               As String
Global gCrystalUser             As String
Global gCrystalPwd              As String
Global gReportPath              As String
Global gJSReportPath            As String
Global gRescoApplicationPath    As String
Global gIniFile                 As String   'path to .ini file
Global gInteractive             As Boolean  'Run interactive screen displays
Global gLogonUser               As String   'Logged on as userid
Global gSMTPport                As String
Global gSMTPserver              As String
Global gSMTPfrom                As String
Global gEncryptionPhrase1       As String

Global GV_EMailSessionID        As Long

Global gTimerID            As Long
Global gTimerRunning       As Boolean

Enum storedProcedureType
    procedureStored = 1
    procedureNotStored = 2
End Enum
Dim storedProcedureType      As Long

Private Declare Function Get_TickCount _
                Lib "kernel32.dll" _
                Alias "GetTickCount" () As Long
'
'
'=========================================================


Public Function GetTickCount() As Long
    GetTickCount = Get_TickCount()
End Function
Public Function Time2Secs(inTim As Date) As Long
    Dim h       As Long
    Dim m       As Long
    Dim s       As Long
    Dim t       As Long
    On Error GoTo TTS_END
    t = 0
    h = DatePart("h", inTim)
    m = DatePart("n", inTim)
    s = DatePart("s", inTim)
    t = s + (m + h * 60) * 60
TTS_END:
    Time2Secs = t
    Exit Function
End Function
Public Function SecsToHMSstring(inSec As Long) As String

    Dim h       As Long
    Dim m       As Long
    Dim s       As Long
    Dim t       As Long
    Dim x       As String
    
    x = ""
    h = Fix(inSec / 3600)
    t = inSec - h * 3600
    m = Fix(t / 60)
    s = t - m * 60
    If h > 0 Then
        x = h & " hr "
        If m = 0 Then x = x & "0 min "
    End If
    If m > 0 Then
        x = x & m & " min "
    End If
    x = x & s & " sec"
    
    
S2S_END:
    SecsToHMSstring = x
    Exit Function
End Function
Public Sub EMailSignON()
    
    Dim mTxt            As String
    Dim mResp           As Integer
    Dim prfName         As String
    
    On Error GoTo EM_ERR
    
    gMAPI_Signed_ON = False
    Set gMAPISess = CreateObject("MAPI.Session")

    With gMAPISess
        prfName = "smtp_cheltenham" & vbLf & GetNTLogonName()
        .Logon ProfileInfo:=prfName, showDialog:=False, _
                    NewSession:=True, NoMail:=True
    End With
    
    With frmMAPI.MAPISession1
        .NewSession = True
        .DownLoadMail = False
        .UserName = "MS Exchange Settings"
        .SignOn
    End With
    
    gMAPI_Signed_ON = True
    
EM_END:
    Exit Sub
EM_ERR:
    Ehandler Err.Number, Err.Description, "MAPI Error signing on."
    GoTo EM_END
    
End Sub
Public Sub EMailSignOFF()
    
    On Error GoTo EM_ERR
    GV_EMailSessionID = 0
    If gMAPI_Signed_ON Then gMAPISess.SignOff
EM_END:
    SetMousePointer vb6Normal
    Exit Sub
EM_ERR:
    SetMousePointer vb6Normal
    GoTo EM_END
End Sub
Public Sub EmailFile( _
                    strSMTPPort As String, _
                    strSMTPServer As String, _
                    strFrom As String, _
                    strSendTo As String, _
                    strBccTo As String, _
                    strSubject As String, _
                    strMessage As String, _
                    strAttachment() As String, _
                    eNm As Long, _
                    eTXT As String)


    Dim x                       As String
    Dim i                       As Long
    
    Dim iMsg                    As New CDO.message
    Dim iConf                   As New CDO.Configuration
    Dim iRecip                  As String
    Dim FLDS                    As ADODB.fields
    
    On Error GoTo EMF_ERR
    
    eNm = 0
    eTXT = ""
    If Len(strFrom) < 1 Then GoTo EMF_END
    If Len(strSendTo) < 1 Then GoTo EMF_END
    If Len(strSubject) < 1 Then GoTo EMF_END
    
    Set FLDS = iConf.fields
    With FLDS
        .item(cdoSendUsingMethod) = cdoSendUsingPort
        .item(cdoSMTPServer) = strSMTPServer
        .item(cdoSMTPServerPort) = strSMTPPort
        .item(cdoSMTPAuthenticate) = cdoAnonymous
        .Update
    End With
        
    With iMsg
        Set .Configuration = iConf
        .To = strSendTo
        .From = strFrom
        .subject = strSubject
        If Len(Trim(strBccTo)) > 0 Then
            .BCC = Trim(strBccTo)
        End If
        'Loop through and add attachments to email
        For i = LBound(strAttachment) To UBound(strAttachment)
            If Len(Trim(strAttachment(i))) > 0 Then
                .AddAttachment Trim(strAttachment(i))
            End If
        Next i
        'If Len(strAttachment) > 0 Then .AddAttachment strAttachment
        
        If Len(strMessage) > 0 Then
            .TextBody = strMessage
        Else
            .TextBody = "Please see attached."
        End If
        .Send
    End With
    
    eNm = 0
    
EMF_END:
    On Error Resume Next
    Set iMsg = Nothing
    Set iConf = Nothing
    Set FLDS = Nothing
    Exit Sub
EMF_ERR:
    eNm = Err.Number
    eTXT = Err.Description
    Ehandler Err.Number, Err.Description
    GoTo EMF_END
End Sub
Public Sub SendFax( _
                        strTo As String, _
                        strFileName As String, _
                        strFolderName As String, _
                        strSubject As String, _
                        strMsgText As String, _
                        eNm As Long, _
                        eTXT As String)

    Dim fxTo                As String
    Dim mTxt                As String
    Dim objRecip            As Object
    Dim attach              As Object
    On Error GoTo SF_ERR
    eNm = 0
    eTXT = ""

    If Not gMAPI_Signed_ON Then EMailSignON
    
    If Fax_Method = fax_with_FaxWare Then GoTo SendFax_FaxWare

SendFax_FaxMaker:
    fxTo = "fax.maker@aptouring.com.au"
    mTxt = "::high" & _
        vbCrLf & "::p=low" & _
        vbCrLf & "::c=none" & _
        vbCrLf & "::" & strTo & vbCrLf
    If Len(strMsgText) > 0 Then mTxt = mTxt & vbCrLf & strMsgText
    GoTo SendFax_SendIT
    
SendFax_FaxWare:
    If Len(strMsgText) > 0 Then
        mTxt = strMsgText
    Else
        mTxt = "Please see attached."
    End If

    fxTo = strTo
    If Left$(fxTo, 5) <> "[FAX:" Then
        fxTo = "[FAX:" & fxTo
    End If
    If Right$(fxTo, 1) <> "]" Then
        fxTo = fxTo & "]"
    End If
    GoTo SendFax_SendIT
    
SendFax_SendIT:
    With frmMAPI.MAPIMessages1
        .SessionID = frmMAPI.MAPISession1.SessionID
        .Compose
        .MsgSubject = strSubject
        .MsgNoteText = mTxt
        If Fax_Method = fax_with_FaxMaker Then
            .AttachmentPosition = Len(mTxt) - 1
        End If
        .AttachmentPathName = strFolderName & "\" & strFileName
        .AttachmentName = strFileName
        .AttachmentType = 0
        .AttachmentIndex = 0
        .RecipAddress = fxTo
        .RecipDisplayName = fxTo
        .RecipType = 1
        .ResolveName
        .Send False
    End With
    
'    Set gMAPIMess = CreateObject("MAPI.Message")
'    Set gMAPIMess = New CDO.Message
'    With gMAPIMess
'        Set .Configuration = gConf
'        .To = fxTo
'        .From = gSMTPfrom
'
'        .Subject = strSubject
'        .AddAttachment strFolderName & "\" & strFileName
'        .Send
'    End With
    
'    With gMAPIMess
'        .Sender = gSMTPfrom
'        .Subject = strSubject
'        .TextBody = mTxt

'        .AddAttachment strFolderName & "\" & strFileName
'        Set attach = .Attachments.Add
'        attach.AttachmentName = strFileName
'        attach.AttachmentPathName = strFolderName & "\" & strFileName
'        .To = fxTo
'        Set objRecip = .Recipients.Add
'        objRecip.Name = fxTo
'        objRecip.Type = 1 ' 1 is the value of the "mapiTo" constant.
'        objRecip.Resolve
'        .Update
'        .Send
'    End With
    
SF_END:
    On Error Resume Next
    Exit Sub
SF_ERR:
    eNm = Err.Number
    eTXT = Err.Description
    Ehandler Err.Number, Err.Description
    GoTo SF_END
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
    Dim osp         As VB6MousePointer
    
    On Error GoTo ESP_ERR
    
    osp = GetMousePointer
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
            x = UCase$(parArgs(i))
            For Each qp In SetSQLStoredProc.Parameters
                If UCase$(qp.Name) = x Then
                    qp.Value = parArgs(i + 1)
                    Exit For
                End If
            Next
        End If
    Next i

ESP_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Function
ESP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo ESP_END
    
End Function
Public Function SetSQLStoredProcNR( _
                procName As String, _
                cn As ADODB.Connection, _
                ParamArray parArgs() As Variant) As ADODB.Command
    
    Dim qp          As ADODB.Parameter
    Dim i           As Integer
    Dim x           As String
    Dim aST         As Integer
    Dim aEN         As Integer
    Dim osp         As VB6MousePointer
    
    On Error GoTo ESP_ERR
    
    osp = GetMousePointer
    Set SetSQLStoredProcNR = Nothing
    aST = LBound(parArgs)
    aEN = UBound(parArgs)
    x = procName
    Set SetSQLStoredProcNR = New ADODB.Command
    With SetSQLStoredProcNR
        Set .ActiveConnection = cn
        .CommandType = adCmdStoredProc
        .CommandText = x
    End With
    For i = aST To aEN Step 2
        If i < aEN Then
            x = UCase$(parArgs(i))
            For Each qp In SetSQLStoredProcNR.Parameters
                If UCase$(qp.Name) = x Then
                    qp.Value = parArgs(i + 1)
                    Exit For
                End If
            Next
        End If
    Next i

ESP_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Function
ESP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo ESP_END
    
End Function
Public Sub ExtractQryPars( _
                sQrySProcName As String, _
                qrytype As storedProcedureType, _
                lMaxPars As Long, lNumPars As Long, _
                prName() As String, _
                prDType() As Long, _
                prDTypeDesc() As String, _
                prFLen() As Long, _
                Optional optADOConn As ADODB.Connection, _
                Optional optJetDB As String)

    Dim qSQL        As String
    Dim i           As Integer
    Dim db          As ADODB.Connection
    Dim rs          As ADODB.Recordset
    Dim cmd         As ADODB.Command
    Dim cat         As ADOX.Catalog
    Dim rsSQL       As String
    Dim x           As String
    
    lNumPars = 0

    On Error GoTo EQP_ERR
    
    If Len(sQrySProcName) < 1 Then GoTo EQP_END
    If qrytype = procedureNotStored Then GoTo JET_QRYDEF
    
    rsSQL = "Select so.name as SPName, sc.name as ParmName, " & _
        "st.xtype As DataType, st.name as DataTypeDesc, " & _
        "sc.length as FldLength " & _
        "FROM syscolumns sc,master..systypes st,sysobjects so " & _
        "WHERE sc.id in (select id from sysobjects where " & _
        "uid = user_id() and type = 'P' and " & _
        "name ='" & sQrySProcName & "') " & _
        "AND so.type ='P' AND sc.id = so.id AND sc.xtype = st.xtype"
        
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, optADOConn, adOpenKeyset, adLockReadOnly
    With rs
        If Not .EOF Then .MoveFirst
        Do Until .EOF
            prName(lNumPars) = ![ParmName]
            prDType(lNumPars) = ADODtypeToJet(CLng(![Datatype]))
            prDTypeDesc(lNumPars) = ![DataTypeDesc]
            prFLen(lNumPars) = ![FldLength]
            lNumPars = lNumPars + 1
            .MoveNext
        Loop
    End With
    GoTo EQP_END
    
JET_QRYDEF:
    Set db = New ADODB.Connection
    qSQL = sQrySProcName
    x = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
        "Data Source=" & optJetDB & ";" & _
        "Persist Security Info=False"
    db.Open x
    Set cat.ActiveConnection = db
    Set cmd = cat.Procedures(qSQL).Command
    With cmd
        For i = 0 To .Parameters.count - 1
            prName(lNumPars) = .Parameters(i).Name
            prDType(lNumPars) = .Parameters(i).Type
            prDTypeDesc(lNumPars) = DecodeJetDatatype(prDType(lNumPars))
            prFLen(lNumPars) = 0
            lNumPars = lNumPars + 1
        Next i
    End With
    GoTo EQP_END

EQP_END:
    Set rs = Nothing
    Set cmd = Nothing
    Set cat = Nothing
    Set db = Nothing
    Exit Sub
    
EQP_ERR:
    Ehandler Err.Number, Err.Description
    GoTo EQP_END
    
End Sub
Public Function DecodeJetDatatype(dtCode As Long) As String
    Dim x           As String
    x = ""
    Select Case dtCode
        Case 1
            x = "Yes/No"
        Case 2
            x = "Byte"
        Case 3
            x = "Integer"
        Case 4
            x = "Long Integer"
        Case 5
            x = "Currency"
        Case 6
            x = "Single Precision"
        Case 7
            x = "Double Precision"
        Case 8
            x = "Date/Time"
        Case 9
            x = "Binary"
        Case 10
            x = "Text"
    End Select
    DecodeJetDatatype = x
End Function
Public Function DecodeADODatatype(dtCode As Long) As String
    Dim x           As String
    x = ""
    Select Case dtCode
        Case 0: x = "adEmpty"
        Case 16: x = "adTinyInt"
        Case 2: x = "adSmallInt"
        Case 3: x = "adInteger"
        Case 20: x = "adBigInt"
        Case 17: x = "adUnsignedTinyInt"
        Case 18: x = "adUnsignedSmallInt"
        Case 19: x = "adUnsignedInt"
        Case 21: x = "adUnsignedBigInt"
        Case 4: x = "adSingle"
        Case 5: x = "adDouble"
        Case 6: x = "adCurrency"
        Case 14: x = "adDecimal"
        Case 131: x = "adNumeric"
        Case 11: x = "adBoolean"
        Case 10: x = "adError"
        Case 132: x = "adUserDefined"
        Case 12: x = "adVariant"
        Case 9: x = "adIDispatch"
        Case 13: x = "adIUnknown"
        Case 72: x = "adGUID"
        Case 7: x = "adDate"
        Case 133: x = "adDBDate"
        Case 134: x = "adDBTime"
        Case 135: x = "adDBTimeStamp"
        Case 8: x = "adBSTR"
        Case 129: x = "adChar"
        Case 200: x = "adVarChar"
        Case 201: x = "adLongVarChar"
        Case 130: x = "adWChar"
        Case 202: x = "adVarWChar"
        Case 203: x = "adLongVarWChar"
        Case 128: x = "adBinary"
        Case 204: x = "adVarBinary"
        Case 205: x = "adLongVarBinary"
        Case Else:
            x = "Unknown DataTypeEnum of " & _
            dtCode & " found."
    End Select
    DecodeADODatatype = x
End Function
Public Function ADODtypeToJet(adoCode As Long) As Long
    Dim l       As Long
    l = 0
    Select Case adoCode
        Case 173, 165
            l = 9
        Case 104
            l = 1
        Case 175, 239, 99, 231, 35, 167, 231, 34
            l = 10
        Case 61, 58, 189
            l = 8
        Case 106, 62, 59, 108
            l = 7
        Case 56, 36
            l = 4
        Case 60, 122
            l = 5
        Case 52
            l = 3
        Case 48
            l = 2
    End Select
    ADODtypeToJet = l
End Function
Public Sub WriteToEventLog(mTxt As String)
    On Error Resume Next
    App.LogEvent mTxt, vbLogEventTypeError
End Sub
Public Sub UnloadFormName(txtFormName As String)
    Dim i           As Integer
    Dim f           As Boolean
    
    f = False
    i = 0
    Do Until f Or (i > Forms.count - 1)
        If Forms(i).Name = txtFormName Then
            Unload Forms(i)
            f = True
        Else
            i = i + 1
        End If
    Loop
    
End Sub
Public Function ADODateString(vDate As Date) As String
    Dim td      As String
    td = ""
    On Error Resume Next
    td = "CONVERT(DATETIME, '" & _
        Format(vDate, "yyyy-mm-dd") & _
        " 00:00:00',102)"
    ADODateString = td
End Function
Public Sub LoadSchedulerIniFile(strIniFileName As String, _
                        maxArgs As Long, _
                        numArgs As Long, _
                        argArray() As String)

    Dim f               As Long
    Dim fOpen           As Boolean
    Dim x               As String
    Dim o               As String
    Dim a               As String
    Dim i               As Long
    Dim j               As Long
    Dim s               As String
    
    fOpen = False
    numArgs = 0
    On Error GoTo LIF_ERR
    If CalcLen(strIniFileName) < 1 Then GoTo LIF_END
    f = FreeFile()
    Open strIniFileName For Input As #f
    fOpen = True
    
LIF_READ:
    If EOF(CInt(f)) Then GoTo LIF_OVER
    Input #f, x
    i = InStr(x, "=") - 1
    o = ""
    If i < 1 Then GoTo LIF_READ
    o = UCase$(Trim$(Left$(x, i)))
    o = Replace(o, vbTab, "")
    i = InStr(x, "=")
    If i < 1 Then GoTo LIF_READ
    j = Len(x)
    a = Right$(x, j - i)
    s = ""
    Select Case o
        Case "DATASOURCE"
            s = "-D"
        Case "USER"
            s = "-U"
        Case "PASSWORD"
            s = "-P"
        Case "DEFAULT_SETTINGS"
            s = "-DEF"
        Case "INTERACTIVE_CYCLE"
            s = "-CI"
        Case "CRYSTAL_USER"
            s = "-CU"
        Case "CRYSTAL_PASSWORD"
            s = "-CP"
        Case "REPORT_PATH"
            s = "-RP"
        Case "REPORT_DATASOURCE"
            s = "-RD"
        Case "MONITOR_MODE"
            s = "-MM"
        Case "START_AS_SERVICE"
            s = "-SVC"
    End Select
    
    If Len(s) < 1 Then GoTo LIF_READ
    j = 0
    For i = 1 To numArgs Step 2
        If argArray(i) = s Then j = i
    Next i
    If j < 1 Then
        i = numArgs + 1
        If numArgs > maxArgs - 1 Then GoTo LIF_READ
        numArgs = numArgs + 2
    Else
        i = j
    End If
    argArray(i) = s
    argArray(i + 1) = Trim$(a)
    
    GoTo LIF_READ
    
LIF_OVER:
    GoTo LIF_END
    
LIF_END:
    On Error Resume Next
    If fOpen Then
        fOpen = False
        Close #f
    End If
    Exit Sub
    
LIF_ERR:
    Ehandler Err.Number, Err.Description, "Error loading ini file: " & strIniFileName
    GoTo LIF_END
End Sub
Public Sub LoadDefaultSettings(dsID As Long)

    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim rsSQL       As String
    Dim osp         As VB6MousePointer
    
    rsOpen = False
    osp = GetMousePointer
    On Error GoTo LDS_ERR
    
    rsSQL = "select * from auto_report_defaults " & _
                "where ardef_id=" & dsID
    Set rs = New ADODB.Recordset
    rs.Open rsSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If .EOF Then GoTo LDS_END
        
        gCycleTime = intNullToZero(![ardef_submit_cycle])
        gCrystalDB = NullToS(![ardef_report_datasource])
        gCrystalUser = NullToS(![ardef_crystal_userid])
        gCrystalPwd = NullToS(![ardef_crystal_pwd])
        gReportPath = NullToS(![ardef_report_path])
        gSMTPport = NullToS(![ardef_smtp_port])
        gSMTPserver = NullToS(![ardef_smtp_server])
        gSMTPfrom = NullToS(![ardef_smtp_from])
    End With
    
LDS_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LDS_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LDS_END
End Sub
Public Function DecodeRunStatus(rStat As Long) As String
    Dim x       As String
    x = ""
    Select Case rStat
'    Job activity codes
        Case 0
            x = "Never run"
        Case 10
            x = "Inactive"
        Case 20
            x = "Job in progress"
        Case 30
            x = "Running on-line"
        Case 40
            x = "Submitted"
'   Job completion codes
        Case 100
            x = "Completed without errors"
        Case 110
            x = "Run aborted"
        Case 120
            x = "Run cancelled"
        Case 130
            x = "**ERRORS**"
        Case 140
            x = "Completed no errors but no data"
        Case 150
            x = "Internal error"
        Case 190
            x = "Restarted"
'   Other
        Case 200
            x = "Transmission failure."
        Case Else
            x = "Status undefined"
    End Select
    DecodeRunStatus = x
End Function

