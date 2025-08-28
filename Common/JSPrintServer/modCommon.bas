Attribute VB_Name = "modCommon"
Option Explicit

Public Sub SetADOConn( _
                        cn As ADODB.Connection, _
                        dsn As String, _
                        uID As String, _
                        pwd As String)
    
    Dim cs              As String
    
    On Error GoTo SG_ERR
    
    Set cn = Nothing
    Set cn = New ADODB.Connection
    cn.CursorLocation = adUseClient
    If Len(uID) < 1 Then
        cs = "PROVIDER=MSDASQL;" & "DSN=" & dsn & ";UID=;PWD=;"
    Else
        cs = "DSN=" & dsn & ";UID=" & uID & ";PWD=" & pwd & ";"
    End If
    
    cn.Open cs
    
SG_END:
    Exit Sub
SG_ERR:
    EHandler Err.Number, Err.Description
    GoTo SG_END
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
    EHandler Err.Number, Err.Description
    GoTo ESP_END
    
End Function
Public Function UnStringCommandLine(cmdLine As String, _
                            maxArgs As Long, _
                            argArray() As Variant) As Long

    Dim cl              As String   'Command line
    Dim clL             As Long
    Dim i               As Long
    Dim argIDX          As Long
    Dim cIDX            As Long
    Dim c               As String * 1
    Dim qc              As Long
    Dim numArgs         As Long
    Dim dc              As String
    
    UnStringCommandLine = 0
    cl = Replace(cmdLine, "  ", " ")
    clL = Len(cl)
    dc = Chr(34)
    cIDX = 1
    qc = 0
    numArgs = 0
    argArray(1) = ""
    
    Do Until cIDX > clL
        c = Mid$(cl, cIDX, 1)
        If qc > 0 Then
            If c <> dc Then
                argArray(numArgs) = argArray(numArgs) & c
            Else
                qc = 0
            End If
        Else
            qc = 0
            If c = dc Then
                qc = qc + 1
            Else
                If (c = " " Or c = vbTab) Then
                    If numArgs < maxArgs Then
                        numArgs = numArgs + 1
                        argArray(numArgs) = ""
                    Else
                        cIDX = clL + 1   'Exit from loop
                    End If
                Else
                    If numArgs = 0 Then numArgs = 1
                    argArray(numArgs) = argArray(numArgs) & c
                End If
            End If
        End If
        cIDX = cIDX + 1
    Loop
    
    UnStringCommandLine = numArgs
    
End Function
Public Sub EHandler(erNum As Long, erTxt As String, _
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
    
    e = 0
    a = 0
    aec = 0
    eTxt = ""
    aTxt = ""
    mTxt = ""
    
    On Error Resume Next    'We don't want to error in here
    
    If Not IsMissing(optMsgTxt) Then
        mTxt = Trim$(optMsgTxt)
    End If
    
    e = erNum
    If e <> 0 Then
        eTxt = "(" & e & ") " & Trim$(erTxt)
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
    
    If gRunningAsAService Then
        WriteToEventLog x, vbLogEventTypeError
    Else
        App.Print x
    End If
    
End Sub
Public Sub WriteToEventLog(mTxt As String, logType As Integer)
    On Error Resume Next
    App.LogEvent mTxt, logType
End Sub
Public Function CalcLen(anyString As Variant) As Long
    CalcLen = 0
    On Error Resume Next

    If IsNull(anyString) Then
        CalcLen = 0
    Else
        CalcLen = Len(RTrim$(anyString))
    End If
End Function
Public Function NullToS(anyVal As Variant) As String
    If IsNull(anyVal) Then
        NullToS = ""
    Else
        If Len(anyVal) > 0 Then
            NullToS = anyVal
        Else
            NullToS = ""
        End If
    End If
End Function
Public Function NullToZero(anyValue As Variant) As Variant
    If CalcLen(anyValue) < 1 Or IsNull(anyValue) Then
        NullToZero = 0
    Else
        NullToZero = anyValue
    End If
End Function

