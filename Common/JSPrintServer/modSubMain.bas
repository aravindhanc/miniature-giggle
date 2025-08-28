Attribute VB_Name = "modSubMain"
Option Explicit
Private Declare Function ShellExecute _
                Lib "shell32.dll" _
                Alias "ShellExecuteA" _
    (ByVal hwnd As Long, ByVal lpOperation As String, _
        ByVal lpFile As String, ByVal lpParameters As String, _
        ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
        
Private Declare Function GetDesktopWindow Lib "user32" () As Integer

Private requestString           As String
Private cSetPrinter             As New clsSetDfltPrinter

Sub Main()

    Dim x                       As String
    Dim xLen                    As Long
    Dim sTim                    As Date
    Dim eTim                    As Date
    
    On Error GoTo SM_ERR
    
    AllocConsole
    SetConsoleTitle App.FileDescription
    
    'Get the console's handle
    hConsoleIn = GetStdHandle(STD_INPUT_HANDLE)
    hConsoleOut = GetStdHandle(STD_OUTPUT_HANDLE)
    hConsoleErr = GetStdHandle(STD_ERROR_HANDLE)
    SetConsoleTextAttribute hConsoleOut, _
            FOREGROUND_RED Or FOREGROUND_GREEN _
            Or FOREGROUND_BLUE Or FOREGROUND_INTENSITY _
            Or BACKGROUND_BLUE
            
    x = App.FileDescription & " (" & App.Title & ") V" & _
        App.Major & "." & App.Minor & "." & App.Revision
    ConsolePrint x & vbCrLf

    CreateAndProcessPipe
    
SM_END:
    On Error Resume Next
    FreeConsole
    Exit Sub
SM_ERR:
    Add2StatLst "Error: " & Err.Number & " - " & Err.Description
    GoTo SM_END
End Sub

'==========================================================

Private Sub CreateAndProcessPipe()

    Dim i               As Long
    Dim dwOpenMode      As Long
    Dim dwPipeMode      As Long
    Dim res             As Long
    Dim nCount          As Long
    Const bfSz          As Long = 20000
    Dim inpBuffer(bfSz) As Byte
    Dim cbnCount        As Long
    Dim stopServer      As Boolean
    
    'Create the NULL security token for the pipe
    pSD = GlobalAlloc(GPTR, SECURITY_DESCRIPTOR_MIN_LENGTH)
    res = InitializeSecurityDescriptor(pSD, SECURITY_DESCRIPTOR_REVISION)
    res = SetSecurityDescriptorDacl(pSD, -1, 0, 0)
    sa.nLength = LenB(sa)
    sa.lpSecurityDescriptor = pSD
    sa.bInheritHandle = True

    'Create the Named Pipe
    dwOpenMode = PIPE_ACCESS_DUPLEX Or FILE_FLAG_WRITE_THROUGH
    dwPipeMode = PIPE_WAIT Or PIPE_TYPE_MESSAGE Or PIPE_READMODE_MESSAGE
    hPipe = CreateNamedPipe(szPipeName, dwOpenMode, dwPipeMode, _
                            10, 10000, 2000, 10000, sa)
    stopServer = False
    Do  'Wait for a connection, block until a client connects
        res = ConnectNamedPipe(hPipe, ByVal 0)
        'Read/Write data over the pipe
        res = ReadFile(hPipe, BIGBUFFER(0), bfSz, nCount, ByVal 0)
        requestString = BuildRequestString(nCount)
        If requestString = "HALT" Then
            stopServer = True
        Else
            ProcessRequest
        End If
            'Write the number of bytes requested
            'res = WriteFile(hPipe, BIGBUFFER(0), nCount, cbnCount, ByVal 0)
            'res = FlushFileBuffers(hPipe) 'Make sure the write is finished

        
        'Disconnect the NamedPipe when received message is 0 length
        res = DisconnectNamedPipe(hPipe)
        
    Loop Until stopServer

    'Close the pipe handle
    CloseHandle hPipe
    GlobalFree (pSD)
    
    End
    
End Sub
Private Sub ProcessRequest()

    Dim i                       As Long
    Dim pn                      As Long
    Dim p                       As Printer
    Dim t                       As String
    Dim prtr                    As String
    Dim fnam                    As String
    Dim nCopies                 As Long
    
    Dim numArgs                 As Long
    Dim argIDX                  As Long
    Dim argSwitch               As String
    Dim argValS                 As String
    Const maxArgs               As Long = 128
    Dim cmdArg(1 To maxArgs)    As Variant
    
    On Error GoTo PR_ERR
    
    numArgs = UnStringCommandLine(requestString, maxArgs, cmdArg)
    fnam = ""
    prtr = ""
    nCopies = 1
    For argIDX = 1 To numArgs Step 2
        t = UCase(cmdArg(argIDX))
        Select Case t
            Case "-FILE"
                fnam = cmdArg(argIDX + 1)
            Case "-PRINTER"
                prtr = cmdArg(argIDX + 1)
            Case "-COPIES"
                nCopies = CLng(cmdArg(argIDX + 1))
        End Select
    Next argIDX
    If Len(fnam) < 1 Or Len(prtr) < 1 Then
        Add2StatLst "Bad command line format"
        GoTo PR_END
    End If
    
    pn = MatchPrinterName(prtr)
    If pn < 0 Then
        Add2StatLst prtr & " has not been defined on this system."
        GoTo PR_END
    End If
    Set p = Printers(pn)
    cSetPrinter.SetPrinterAsDefault (p.DeviceName)
    PrintOutDocument fnam, nCopies

PR_END:
    Exit Sub
PR_ERR:
    Add2StatLst "Error: " & Err.Number & " - " & Err.Description
    GoTo PR_END
End Sub

Private Sub PrintOutDocument(strDocPath As String, _
                            numCopies As Long)

    Dim i                   As Long
    Dim f1                  As String
    Dim f2                  As String
    Dim f3                  As String
    Dim enm                 As Long
    Dim eTxt                As String
    
    Dim Scr_hDC             As Integer
    
    Const SE_ERR_FNF = 2&
    Const SE_ERR_PNF = 3&
    Const SE_ERR_ACCESSDENIED = 5&
    Const SE_ERR_OOM = 8&
    Const SE_ERR_DLLNOTFOUND = 32&
    Const SE_ERR_SHARE = 26&
    Const SE_ERR_ASSOCINCOMPLETE = 27&
    Const SE_ERR_DDETIMEOUT = 28&
    Const SE_ERR_DDEFAIL = 29&
    Const SE_ERR_DDEBUSY = 30&
    Const SE_ERR_NOASSOC = 31&
    Const ERROR_BAD_FORMAT = 11&
    
    On Error GoTo POD_ERR
    
    enm = 0
    eTxt = ""
    Scr_hDC = GetDesktopWindow()
    
    UnpackFilePath strDocPath, f1, f2, f3
    For i = 1 To numCopies
        enm = ShellExecute(Scr_hDC, "Print", f1 & "." & f3, "", f2, 0)
    Next i
    If enm < 33 And enm > 0 Then
        Select Case enm
                Case SE_ERR_FNF
                    eTxt = "File not found"
                Case SE_ERR_PNF
                    eTxt = "Path not found"
                Case SE_ERR_ACCESSDENIED
                    eTxt = "Access denied"
                Case SE_ERR_OOM
                    eTxt = "Out of memory"
                Case SE_ERR_DLLNOTFOUND
                    eTxt = "DLL not found"
                Case SE_ERR_SHARE
                    eTxt = "A sharing violation occurred"
                Case SE_ERR_ASSOCINCOMPLETE
                    eTxt = "Incomplete or invalid file association"
                Case SE_ERR_DDETIMEOUT
                    eTxt = "DDE Time out"
                Case SE_ERR_DDEFAIL
                    eTxt = "DDE transaction failed"
                Case SE_ERR_DDEBUSY
                    eTxt = "DDE busy"
                Case SE_ERR_NOASSOC
                    eTxt = "No association for file extension"
                Case ERROR_BAD_FORMAT
                    eTxt = "Invalid EXE file or error in EXE image"
                Case Else
                    eTxt = "Unknown error"
        End Select
        Add2StatLst eTxt
    Else
        If enm = 42 Then
            Add2StatLst "Printing was successful."
        Else
            Add2StatLst "Print status=" & enm
        End If
    End If
POD_END:
    Exit Sub
POD_ERR:
    enm = Err.Number
    eTxt = Err.Description
    Add2StatLst "Error: " & Err.Number & " - " & Err.Description
    GoTo POD_END
End Sub
Private Function BuildRequestString(bLen As Long) As String

    Dim x           As String
    Dim v           As Variant
    Dim i           As Long
    On Error Resume Next
    x = ""
    For i = 0 To bLen / 2 - 1
        v = Chr(BIGBUFFER(i))
        If Err = 0 Then
            x = x & CStr(v)
        End If
    Next i
    BuildRequestString = x
    Add2StatLst x
    
End Function
Private Function MatchPrinterName(strPtr As String) As Long

    Dim b       As Boolean
    Dim p       As Printer
    Dim i       As Integer
    Dim x       As String
    
    i = 0
    b = False
    x = UCase(strPtr)
    MatchPrinterName = -1
    Do Until b Or i > Printers.Count - 1
        If UCase(Printers(i).DeviceName) = x Then
            b = True
            MatchPrinterName = i
        Else
            i = i + 1
        End If
    Loop

End Function
Private Function UnStringCommandLine(cmdLine As String, _
                            maxArgs As Long, _
                            argArray() As Variant) As Long

    Dim cl              As String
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
Public Sub UnpackFilePath( _
                    strFileNameFull As String, _
                    strFileName As String, _
                    strDir As String, _
                    strSuffix As String)
                    
    Dim x       As String
    Dim t       As String
    Dim p       As Long
    Dim l       As Long
    Dim i       As Long
       
    Dim tDirPath        As String
    Dim tFileName       As String
    Dim tSuffix         As String
    Dim tFileNameFull   As String
        
    tDirPath = ""
    tFileName = ""
    tSuffix = ""
    t = Trim$(NullToS(strFileNameFull))
    tFileNameFull = t

    l = Len(t)
    If l < 1 Then GoTo SF_END
    
'Go backwards and look for a "."
    p = l
    i = 0
    Do Until i > 0 Or p < 1
        If Mid$(t, p, 1) = "." Then
            i = p
        Else
            p = p - 1
        End If
    Loop
    If i <> l And i <> 0 Then tSuffix = Right$(t, l - i)
    l = i - 1
    If l > 0 Then t = Left$(t, l)
    
'Go backwards look for a "\"
    l = Len(t)
    p = l
    i = 0
    Do Until i > 0 Or p < 1
        If Mid$(t, p, 1) = "\" Then
            i = p
        Else
            p = p - 1
        End If
    Loop
    If i <> l Then tFileName = Right$(t, l - i)
    l = i - 1
    If l > 0 Then tDirPath = Left$(t, l)
        
SF_END:
    strDir = tDirPath
    strSuffix = tSuffix
    strFileName = tFileName
    Exit Sub
    
End Sub
Private Sub Add2StatLst(mTxt As String)
    On Error Resume Next
    ConsolePrint Format(Now(), "hh:mm:ss") & " " & mTxt & vbCrLf
End Sub
Private Function CalcLen(anyString As Variant) As Long
    CalcLen = 0
    On Error Resume Next

    If IsNull(anyString) Then
        CalcLen = 0
    Else
        CalcLen = Len(RTrim$(anyString))
    End If
End Function
Private Function NullToS(anyVal As Variant) As String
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
Private Function NullToZero(anyValue As Variant) As Variant
    If CalcLen(anyValue) < 1 Or IsNull(anyValue) Then
        NullToZero = 0
    Else
        NullToZero = anyValue
    End If
End Function

