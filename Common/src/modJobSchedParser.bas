Attribute VB_Name = "modJobSchedParser"
Option Explicit

Public Sub ParseArgumentFormula( _
                        inF As String, _
                        outF As String, _
                        dtFormat As Long, _
                        rStat As Long)

    Dim i           As Long
    Dim Pos         As Long
    Dim l           As Long
    Dim p           As Long
    Dim nb          As Long
    Dim d           As Date
    Dim x           As String
    Dim r           As String
    Dim t           As String
    Dim f           As Boolean
    
    outF = ""
    f = False
    rStat = 0
    x = Trim$(inF)
    l = Len(x)
    If l < 1 Then GoTo PAF_END
    outF = x
    x = UCase$(outF)
    
'   find arg_user()
    p = InStr(1, x, "ARG_USER()")
    Do Until p = 0
        f = True
        l = Len(outF)
        r = mId$(x, p, 10)
        r = DecodeArgumentFunction(rStat, r)
        If rStat <> 0 Then GoTo PAF_ERR
        x = Left$(outF, p - 1) & "'" & r & "'"
        If l > 10 Then x = x & Right$(outF, l - 10)
        outF = x
        x = UCase$(outF)
        p = InStr(1, x, "ARG_USER()")
    Loop
    
'   decode any date functions
    p = InStr(1, x, "ARG_DATE(")
    Do Until p = 0
        f = True
        l = Len(x)
        r = mId$(x, p, 9)
        nb = 1
        i = p + 9
        Do Until nb = 0 Or i > l
            t = mId$(x, i, 1)
            If t = ")" Then
                nb = nb - 1
                If nb = 0 Then r = r & t
            Else
                If t = "(" Then
                    nb = nb + 1
                End If
            End If
            If nb <> 0 Then r = r & t
            i = i + 1
        Loop
        t = DecodeArgumentFunction(rStat, r)
        If rStat <> 0 And rStat <> 1 Then GoTo PAF_ERR
        If dtFormat = 0 Then
            x = Left$(outF, p - 1) & "DATE("
            d = CDate(t)
            x = x & Format(d, "yyyy") & "," & _
                Format(d, "mm") & "," & _
                Format(d, "dd") & ")"
        Else
            x = Left$(outF, p - 1) & _
                    Format(CDate(t), "yyyy-mm-dd")
        End If
        i = l - (p + Len(r) - 1)
        If i > 0 Then x = x & Right$(outF, i)
        outF = x
        x = UCase$(outF)
        p = InStr(1, x, "ARG_DATE(")
    Loop
    
'   get the rest
'   find arg_file()
    p = InStr(1, x, "ARG_FILE(")
    Do Until p = 0
        f = True
        l = Len(outF)
        r = mId$(x, p, l - p)
        Pos = InStr(1, r, " ")
        r = Left$(r, Pos - 1)
        r = DecodeArgumentFunction(rStat, r)
        If rStat <> 0 Then GoTo PAF_ERR
        x = Left$(outF, p - 1) & " " & r & " "
        x = x & Right$(outF, l - Pos)
        outF = x
        x = UCase$(outF)
        p = InStr(1, x, "ARG_FILE(")
    Loop
    
PAF_END:
    If rStat = 0 And f Then rStat = 1
    Exit Sub
PAF_ERR:
    GoTo PAF_END
End Sub
Public Function DecodeArgumentFunction( _
                            rStat As Long, _
                            strParValue As String, _
                            Optional optParDate As Date) As String
    Dim inPar           As String
    Dim inParL          As Long
    Dim oPar            As String
    Dim d               As Date
    Dim i               As Long
    Dim x               As String
    Dim t               As String
    Dim fnm             As String
    Dim fver            As Long
    Dim fldl            As Long
    Dim iDx             As Long
    Dim p               As Long
    
    Dim fnObj           As fNameObj
    
    Dim funcType        As String
    Dim funcIdx         As Long
    
    Dim cmd             As String
    Dim cmdL            As Long
    Dim cmdType         As Long
    
    Dim nd              As Date     'New date
    Dim newPar          As String   'New date string
    Dim daDate          As Date     'DATEADD temps
    Dim daInt           As String
    Dim daAmt           As Double
    Dim ysm             As Long
    Dim Y               As Long
    Dim m               As Long
    
    Const maxCmd                As Long = 256
    Dim numCmd                  As Long
    Dim cmdIdx                  As Long
    Dim cmdArg(0 To maxCmd)     As String
    
    On Error Resume Next
    If Not IsMissing(optParDate) Then
        If Not vb6IsNull(optParDate) Then d = optParDate
    End If
    newPar = ""
    rStat = 0
    nd = d
    On Error GoTo DDP_END
    
    newPar = Trim$(NullToS(strParValue))
    inPar = UCase$(newPar)
    inParL = Len(inPar)
    If inParL < 10 Then GoTo DDP_END
    iDx = InStr(1, inPar, "(")
    If iDx < 1 Then GoTo DDP_END
    funcType = Left$(inPar, iDx - 1)
    funcIdx = -1
    Select Case funcType
        Case "ARG_DATE"
            funcIdx = 0
        Case "ARG_USER"
            funcIdx = 1
        Case "ARG_FILE"
            funcIdx = 2
    End Select
    If funcIdx < 0 Then GoTo DDP_END
    If funcIdx = 1 Then GoTo DDP_USER
    
    If Right$(inPar, 1) <> ")" Then
        rStat = 101 'missing right )
        GoTo DDP_END
    End If
    'strip off
    inPar = Left$(newPar, inParL - 1)
    inParL = inParL - 1
    inPar = Right$(inPar, inParL - 9)
    
    UnstringARGCommand inPar, maxCmd, numCmd, cmdArg
    
    If numCmd < 1 Then
        rStat = 102 'no arguments
        GoTo DDP_END
    End If
    
    If funcIdx = 2 Then GoTo DDP_FILE

    cmd = UCase$(cmdArg(0))
    cmdL = Len(cmd)
    cmdType = -1
    
    Select Case cmd
        Case "GETDATE", "GETDATE()"
            cmdType = 0
        Case "DATEADD"
            cmdType = 1
        Case "FDM"  '1st day of month
            cmdType = 2
        Case "LDM"  'Last day of month
            cmdType = 3
        Case "YTDS" 'Year to date start
            cmdType = 4
        Case "YTDE" 'Year to date end
            cmdType = 5
    End Select
    If cmdType < 0 Then
        rStat = 103 'illegal command
        GoTo DDP_END
    End If
  
    Select Case cmdType
        Case 0  'GETDATE - No Args: none
            If numCmd > 1 Then
                rStat = 105 'Too many parameters for ARG_GETDATE function
                GoTo DDP_END
            End If
            nd = Now()
        Case 1  'DATEADD - Args: date,interval,number
            If numCmd <> 4 Then
                rStat = 104 'Icorrect parameters for date add
                GoTo DDP_END
            End If
            x = UCase$(cmdArg(1))
            If x = "GETDATE" Or x = "GETDATE()" Then
                daDate = Now
            Else
                If Not IsDate(cmdArg(1)) Then
                    rStat = 106 'Illegal date in argument 2
                    GoTo DDP_END
                Else
                    daDate = CDate(cmdArg(1))
                End If
            End If
            daInt = cmdArg(2)
            daAmt = CDbl(cmdArg(3))
            nd = DateAdd(daInt, daAmt, daDate)
            
        Case 2, 3 'FDM,LDM 1st or Last day of month
            If numCmd <> 3 Then
                rStat = 109 'Incorrect parameters for FDM/LDM
                GoTo DDP_END
            End If
            x = UCase$(cmdArg(1))
            If x = "GETDATE" Or x = "GETDATE()" Then
                daDate = Now
            Else
                If Not IsDate(cmdArg(1)) Then
                    rStat = 106 'Illegal date in argument 2
                    GoTo DDP_END
                Else
                    daDate = CDate(cmdArg(1))
                End If
            End If
            daAmt = CDbl(cmdArg(2))
            daDate = DateAdd("m", daAmt, daDate)
            If cmdType = 2 Then
                daDate = CDate(Format(daDate, "yyyy-mm") & "-01")
            Else
                daDate = DateAdd("m", 1, daDate)
                daDate = CDate(Format(daDate, "yyyy-mm") & "-01")
                daDate = DateAdd("d", -1, daDate)
            End If
            nd = daDate
        Case 4, 5   'Year to date
            If numCmd <> 4 Then
                rStat = 111 'Incorrect parameters for YTDS/YTDE
                GoTo DDP_END
            End If
            If Not IsNumeric(cmdArg(3)) Then
                rStat = 112 'Invalid month
                GoTo DDP_END
            Else
                ysm = CLng(cmdArg(3))
                If ysm < 1 Or ysm > 12 Then
                    rStat = 112
                    GoTo DDP_END
                End If
            End If
            
            x = UCase$(cmdArg(1))
            If x = "GETDATE" Or x = "GETDATE()" Then
                daDate = Now
            Else
                If Not IsDate(cmdArg(1)) Then
                    rStat = 106 'Illegal date in argument 2
                    GoTo DDP_END
                Else
                    daDate = CDate(cmdArg(1))
                End If
            End If
            daAmt = CDbl(cmdArg(2))
            daDate = DateAdd("m", daAmt, daDate)
            m = Month(daDate)
            Y = Year(daDate)
            If cmdType = 4 Then
                If m < ysm Then Y = Y - 1
                daDate = CDate(Format(Y, "0000") & _
                        "-" & Format(ysm, "00") & "-01")
            Else
                If ysm > 12 Then
                    ysm = 1
                    Y = Y + 1
                End If
                If ysm <= m Then Y = Y + 1
                daDate = CDate(Format(Y, "0000") & _
                        "-" & Format(ysm, "00") & "-01")
                daDate = DateAdd("d", -1, daDate)
            End If
            nd = daDate
        
    End Select
    
    newPar = Format(nd, "dd mmm yyyy")
    rStat = 1 'Success
    GoTo DDP_END
    
DDP_USER:
    If numCmd <> 0 Then
        rStat = 107 'Too many arguments for ARG_USER function
        GoTo DDP_END
    End If
    newPar = GetNTLogonName()
    rStat = 1
    GoTo DDP_END
    
DDP_FILE:
    'Args:
    '1=Folder Name 2=Report 3=JobSeq 4=Suffix

    If numCmd <> 4 Then
        rStat = 108 'Incorrect number of arguments for ARG_FILE function
        GoTo DDP_END
    End If
    'Get inline command args possible only on args 1-3
    'replace each with values
    If IsNumeric(cmdArg(2)) Then
        cmdArg(2) = Format(cmdArg(2), "000000")
    End If
    
    rStat = 1
    
    For i = 0 To 2
        x = UCase$(cmdArg(i))
        Select Case x
            Case "GETTIME()"
                If i > 1 Then cmdArg(i) = Format(Format(Now(), "hhmmss"), "000000")
            Case "GETDTIME()"
                If i > 1 Then cmdArg(i) = Format(Now(), "yyyymmdd-hhmmss")
            Case "YYYYMMDD()"
                If i > 1 Then cmdArg(i) = Format(Date, "YYYYMMDD")
            Case "JOBSEQ()"
                If i > 1 Then
                    cmdArg(i) = "ssssss"
                    rStat = 98
                End If
            Case "JOBID()"
                If i > 1 Then
                    cmdArg(i) = "jjjjjj"
                    rStat = 99
                End If
        End Select
    Next i
        
    t = cmdArg(0)
    If Right$(t, 1) <> "\" Then t = t & "\"
    t = t & cmdArg(1)
    t = t & "-" & cmdArg(2)
    t = t & "-"
    fnm = t 'Save this bit
    fver = 0
    fldl = 1
DDP_FINDFILE:
    Do Until fldl = 0 Or fver > 99999
        t = fnm & Format(fver, "00000")
        If Left$(cmdArg(3), 1) <> "." Then t = t & "."
        t = t & cmdArg(3)
        fldl = Len(Dir(t))
        fver = fver + 1
    Loop
    If fver > 99999 Then
        fnm = fnm & "A"
        GoTo DDP_FINDFILE
    End If
    newPar = t
    If rStat = 98 Or rStat = 99 Then
        fnObj = SetFNameObj(newPar)
        If Not VerifyFileName(fnObj.FileName & "." & fnObj.Suffix, True) Then rStat = 110
    End If
    GoTo DDP_END
    
DDP_END:
    DecodeArgumentFunction = newPar
    Exit Function
    
End Function
Public Sub UnstringARGCommand(cmdLine As String, _
                            maxArgs As Long, _
                            numArgs As Long, _
                            argArray() As String)

    Dim cl              As String
    Dim clL             As Long
    Dim i               As Long
    Dim argIdx          As Long
    Dim cidx            As Long
    Dim c               As String * 1
    Dim qc              As Long
    Dim dc              As String
    
    cl = cmdLine
    cl = Trim$(cl)
    clL = Len(cl)
    cidx = 1
    numArgs = -1
    argArray(0) = ""
    
    Do Until cidx > clL
        c = mId$(cl, cidx, 1)
        If c = "," Then
            If numArgs < maxArgs Then
                numArgs = numArgs + 1
                argArray(numArgs) = ""
            Else
                cidx = clL + 1   'Exit from loop
            End If
        Else
            If numArgs = -1 Then numArgs = 0
            argArray(numArgs) = argArray(numArgs) & c
        End If
        cidx = cidx + 1
    Loop
    numArgs = numArgs + 1
    
End Sub
Public Function ARGStatMsg(rStat As Long) As String
    Dim rMsg        As String
    ARGStatMsg = ""
    Select Case rStat
        Case 0
            rMsg = "OK, not an ARG function"
        Case 1
            rMsg = "Success"
        Case 98
            rMsg = "Success" & " - " & _
                "ssssss will translate to the sequence number of the scheduled job."
        Case 99
            rMsg = "Success" & " - " & _
                "jjjjjj will translate to the job number of the scheduled job."
        Case 101
            rMsg = "Missing right parenthesis )"
        Case 102
            rMsg = "No arguments supplied"
        Case 103
            rMsg = "Illegal command"
        Case 104
            rMsg = "Incorrect number of parameters for ARG_DATEADD function"
        Case 105
            rMsg = "Too many parameters for ARG_GETDATE function"
        Case 106
            rMsg = "Illegal date in argument 2"
        Case 107
            rMsg = "Too many arguments for ARG_USER function"
        Case 108
            rMsg = "Incorrect number of arguments for ARG_FILE function"
        Case 109
            rMsg = "Incorrect number of arguments for LDM/FDM function"
        Case 110
            rMsg = "Incorrect file name characters exist in the filename"
        Case 111
            rMsg = "Incorrect number of arguments for YTDS/YTDE function"
        Case 112
            rMsg = "Incorrect month argument for YTDS/YTDE function"
    End Select
    ARGStatMsg = rMsg
End Function

