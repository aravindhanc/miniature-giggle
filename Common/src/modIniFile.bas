Attribute VB_Name = "modIniFile"
' dc-mod #1605 2013-06-27 Create Invoice PDF attachments User Interface

Option Explicit

Public Function LoadIniFile(strIniFileName As String) As Boolean

    Dim f               As Long
    Dim fOpen           As Boolean
    Dim x               As String
    Dim ux              As String
    Dim sl              As Long
    Dim o               As String
    Dim a               As String
    Dim i               As Long
    Dim j               As Long
    Dim s               As String
    Dim inDBGroup       As Boolean
    Dim ldErr           As Long
    
    fOpen = False
    On Error GoTo LIF_ERR
    If CalcLen(strIniFileName) < 1 Then GoTo LIF_END
    f = FreeFile()
    Open strIniFileName For Input As #f
    fOpen = True
    gDBCount = 0
    inDBGroup = False
    LoadIniFile = True
    
LIF_READ:
    If EOF(CInt(f)) Then GoTo LIF_OVER
    Input #f, x
    x = Trim$(x)
    If CalcLen(x) < 1 Then GoTo LIF_READ
    If Left$(x, 1) = "*" Then GoTo LIF_READ
    If x = "" Then GoTo LIF_READ
    x = Replace(x, vbTab, "")
    ux = UCase$(x)
    sl = Len(x)
    
    If Left$(ux, 14) = "BEGIN DATABASE" Then
        If inDBGroup Then
            ldErr = 1
            GoTo LIF_LOADERROR
        End If
        gDBTitle(gDBCount) = Trim$(Right$(x, sl - 14))
        inDBGroup = True
        GoTo LIF_READ
    End If
    
    If ux = "END DATABASE" Then
        If Not inDBGroup Then
            ldErr = 2
            GoTo LIF_LOADERROR
        End If
        inDBGroup = False
        gDBCount = gDBCount + 1
        GoTo LIF_READ
    End If
    
'all other items have a argument and value (ie) ARGNAME=value
    i = InStr(x, "=") - 1
    If i < 1 Then GoTo LIF_READ
    
    o = ""
    o = Left$(ux, i)
    a = Right$(x, sl - i - 1)
    s = ""
    Select Case o
        Case "AIRPORT"
            gAIRServerPort = a
        Case "DIRGRAPHICS"
            gGraphicsFolder = a
        Case "COYLOGO"
            gCoLOGO = a
        Case "CRYSTAL_USER"
            gCrystalUser = a
        Case "CRYSTAL_PASSWORD"
            gCrystalPwd = a
        Case "SHOW_DIALOG"
            If UCase$(a) = "Y" Or UCase$(a) = "YES" Then
                gShowDialog = True
            Else
                gShowDialog = False
            End If
        Case "JOBSCHEDULERDEFAULTS"
            gDefID = intNullToZero(a)
        Case "JOBSCHEDULERREPORTPATH"
            gJSReportPath = a
        Case "RESCOAPPLICATIONPATH"
            gRescoApplicationPath = a
        Case "ENCRYPTIONPHRASE1"
            gEncryptionPhrase1 = a
            
'   database definitions
        Case "CONNECTIONSTRING"
            If Not inDBGroup Then
                ldErr = 3
                GoTo LIF_LOADERROR
            End If
            gDBConnString(gDBCount) = a
        Case "ODBC"
            If Not inDBGroup Then
                ldErr = 4
                GoTo LIF_LOADERROR
            End If
            gDBODBC(gDBCount) = a
        Case "DEFAULT"
            If Not inDBGroup Then
                ldErr = 5
                GoTo LIF_LOADERROR
            End If
            If UCase$(a) = "Y" Or UCase$(a) = "YES" Then
                gDBDefault = gDBCount
            End If
        Case "TRUSTED"
            If Not inDBGroup Then
                ldErr = 6
                GoTo LIF_LOADERROR
            End If
            If UCase$(a) = "Y" Or UCase$(a) = "YES" Then
                gDBTrusted(gDBCount) = True
            Else
                gDBTrusted(gDBCount) = False
            End If
        Case "TYPE"
            If Not inDBGroup Then
                ldErr = 7
                GoTo LIF_LOADERROR
            End If
            gDBType(gDBCount) = shortNullToZero(a)
        Case "ATTACHMENTS"
            If Not inDBGroup Then
                ldErr = 8
                GoTo LIF_LOADERROR
            End If
            gDBDirAttach(gDBCount) = a
        Case "CRYSTALREPORTS"
            If Not inDBGroup Then
                ldErr = 9
                GoTo LIF_LOADERROR
            End If
            gDBDirReport(gDBCount) = a
        Case "DOCS"
            If Not inDBGroup Then
                ldErr = 10
                GoTo LIF_LOADERROR
            End If
            gDBDirDoc(gDBCount) = a
        ' dc-mod #1605
        Case "EDOCS"
            If Not inDBGroup Then
                ldErr = 10
                GoTo LIF_LOADERROR
            End If
            gDBDirEDoc(gDBCount) = a
        ' end
        Case "WORK"
            If Not inDBGroup Then
                ldErr = 11
                GoTo LIF_LOADERROR
            End If
            gDBDirWork(gDBCount) = a
        Case "WEB"
            If Not inDBGroup Then
                ldErr = 12
                GoTo LIF_LOADERROR
            End If
            gDBDirWeb(gDBCount) = a
        Case "HELP"
            If Not inDBGroup Then
                ldErr = 13
                GoTo LIF_LOADERROR
            End If
            gDBDirHelp(gDBCount) = a
        Case "MRKT"
            If Not inDBGroup Then
                ldErr = 13
                GoTo LIF_LOADERROR
            End If
            gDBDirMrkt(gDBCount) = a
        Case "AIRSERVER"
            If Not inDBGroup Then
                ldErr = 14
                GoTo LIF_LOADERROR
            End If
            gDBAirServer(gDBCount) = a
        Case "SERVERMODE"
            If Not inDBGroup Then
                ldErr = 15
                GoTo LIF_LOADERROR
            End If
            gDBServerMode(gDBCount) = a
    End Select
       
    GoTo LIF_READ
    
LIF_LOADERROR:
    MsgBox "Corrupt program initialisation file." & _
        vbCrLf & vbCrLf & _
        "Error " & ldErr & vbCrLf & _
        IniErrorDesc(ldErr), vbCritical, GetAppTitle
    LoadIniFile = False
    GoTo LIF_END
LIF_OVER:
    GoTo LIF_END
LIF_END:
    On Error Resume Next
    If fOpen Then
        fOpen = False
        Close #f
    End If
    Exit Function
LIF_ERR:
    Ehandler Err.Number, Err.Description, "Error loading initialisation file."
    LoadIniFile = False
    GoTo LIF_END
End Function
Public Function GetSelectedDBIndex(strDB As String) As Integer
    Dim i   As Integer
    Dim f   As Boolean
    i = 0
    f = False
    Do Until f Or i > gDBCount - 1
        If strDB = gDBTitle(i) Then
            f = True
        Else
            i = i + 1
        End If
    Loop
    If f Then
        GetSelectedDBIndex = i
    Else
        GetSelectedDBIndex = -1
    End If
End Function
Private Function IniErrorDesc(ieNum As Long) As String
    Dim x       As String
    x = ""
    Select Case ieNum
        Case 1
            x = "Begin Database sentinal found without preceeding End Database sentinal."
        Case 2
            x = "End Database sentinal found withiut matching Begin Database sentinal."
        Case 3
            x = "Connection string specified outside of a Begin/End Database group."
        Case 4
            x = "ODBC string specified outside of a Begin/End Database group."
        Case 5
            x = "Default database option specified outside of a Begin/End Database group."
        Case 6
            x = "Trusted option specified outside of a Begin/End Database group."
        Case 7
            x = "Database Type identifier specified outside of a Begin/End Database group."
        Case 8
            x = "Attachments folder specified outside of a Begin/End Database group."
        Case 9
            x = "Reports folder specified outside of a Begin/End Database group."
        Case 10
            x = "Documents folder specified outside of a Begin/End Database group."
        Case 11
            x = "Work folder specified outside of a Begin/End Database group."
        Case 12
            x = "Web folder specified outside of a Begin/End Database group."
        Case 13
            x = "Help folder specified outside of a Begin/End Database group."
        Case 14
            x = "Air Server IP Address specified outside of a Begin/End Database group."
        Case 15
            x = "Server Mode option specified outside of a Begin/End Database group."
    End Select
    IniErrorDesc = x
End Function
