Attribute VB_Name = "modStArchiveCommon"
Option Explicit

Const pcBKNGDIGITCODE$ = "23456789BCDFGHJKLMNPQRSTVWXZ"
Private Declare Function GetSignOnName _
            Lib "advapi32.dll" _
            Alias "GetUserNameA" _
            (ByVal lpbuffer As String, nSize As Long) As Long

Public Sub LoadBookOffice()

    Dim mySet           As ADODB.Recordset
    Dim mySQL           As String
    Dim mySetOpen       As Boolean
    Dim i               As Integer
    Dim x               As String
    
    On Error GoTo LoadBookOffice_End
    
    i = G_BookOffice.Count
    Do Until i < 1
        G_BookOffice.Remove 1
        i = G_BookOffice.Count
    Loop
    
    mySQL = "SELECT * from BookOffice order by BookOfficeName"
    
    Set mySet = New ADODB.Recordset
    mySet.Open mySQL, db, adOpenForwardOnly, adLockReadOnly
    mySetOpen = True
    
    With mySet
        If Not .EOF Then .MoveFirst
        Do Until .EOF
             x = Trim$(![BookOffice]) & "-" & _
                    Trim$(![BookOfficeName])
             G_BookOffice.Add Item:=x, Key:=CStr(Trim$(![BookOffice]))
            .MoveNext
        Loop
    End With
    
LoadBookOffice_End:
    On Error Resume Next
    If mySetOpen Then
        mySetOpen = False
        mySet.Close
    End If
    Set mySet = Nothing
    Exit Sub

End Sub
Public Function BookOfficeArrIdx(BookOffice As String) As Integer

    Dim i       As Integer
    Dim x       As String
    Dim p       As Long
    
    On Error Resume Next
    
    BookOfficeArrIdx = -1
    i = 1
    Do Until i > G_BookOffice.Count
        p = InStr(1, G_BookOffice(i), "-") - 1
        x = Left$(G_BookOffice(i), p)
        If BookOffice = x Then
            BookOfficeArrIdx = i
            i = G_BookOffice.Count + 1
        Else
            i = i + 1
        End If
    Loop
    
End Function
Public Function StripOfficeKey(oTxtStr As String) As String
    Dim i       As Long
    Dim x       As String
    On Error Resume Next
    StripOfficeKey = ""
    If CalcLen(oTxtStr) > 0 Then
        i = InStr(1, oTxtStr, "-") - 1
        If i > 0 Then StripOfficeKey = Left$(oTxtStr, i)
    End If
End Function
Public Function ADODateString(vDate As Date) As String
    Dim td      As String
    td = ""
    On Error Resume Next
    td = "CONVERT(DATETIME, '" & _
        Format(vDate, "yyyy-mm-dd") & _
        " 00:00:00',102)"
    ADODateString = td
End Function
Public Function GetNTLogonName() As String

    Dim sBuffer     As String
    Dim lSize       As Long

    sBuffer = Space$(255)
    lSize = Len(sBuffer)
    
    Call GetSignOnName(sBuffer, lSize)
    If lSize > 0 Then
        If Asc(Mid$(sBuffer, lSize)) = 0 Then lSize = lSize - 1
        GetNTLogonName = Left$(sBuffer, lSize)
    Else
        GetNTLogonName = vbNullString
    End If
    
End Function


Public Function VerifyBkngDigit(intCode As Integer) As Boolean

    Dim v   As Boolean
    Dim x   As String * 1
    
    v = False
    If intCode = 13 Or intCode = 8 Then  'Enter key or tab pressed
        v = True
    Else
        x = " "
        x = UCase(Chr$(CLng(intCode)))
        v = ValidBkngChar(x)
    End If
    VerifyBkngDigit = v
End Function
Public Function ValidBkngChar(bChar As String) As Boolean
    If InStr(1, pcBKNGDIGITCODE$, bChar) > 0 Then
        ValidBkngChar = True
    Else
        ValidBkngChar = False
    End If
End Function
Public Function DbleApostrophe(strInputString As String) As String

    Dim lpos        As Long
    Dim sBl         As String
    Dim sBr         As String
    
    DbleApostrophe = ""
    
    If Len(strInputString) > 0 Then
    
        sBr = strInputString
        sBl = ""
        lpos = InStr(sBr, Chr(39))
        
        While lpos <> 0
            sBl = sBl & Left$(sBr, lpos) & Chr$(39)
            sBr = Right$(sBr, Len(sBr) - lpos)
            lpos = InStr(sBr, Chr$(39))
        Wend

        DbleApostrophe = sBl & sBr
        
    End If
    
End Function
Public Sub DisplayErrorMessage(Optional optAddtlText As String, _
                                Optional optButtons As VbMsgBoxStyle)

    Dim atLen       As Long
    Dim mTxt        As String
    Dim eno         As Long
    Dim buttons     As Integer
    Dim mResp       As Integer
    Dim smp         As Integer
    
'Make sure we don't error - this bit should be ok.
    eno = Err.Number
    mTxt = Err.Description & "  (" & eno & ")"
    smp = Screen.MousePointer
    Screen.MousePointer = vbNormal
    buttons = vbCritical + vbMsgBoxHelpButton + vbDefaultButton1
    
    On Error Resume Next
    
    If Not IsMissing(optButtons) Then
        buttons = optButtons
    End If
    
    If Not IsMissing(optAddtlText) Then
        atLen = 0
        If Not IsNull(optAddtlText) Then
            atLen = Len(Trim$(optAddtlText))
        End If
        If atLen > 0 Then
            mTxt = mTxt & _
                vbCrLf & vbCrLf & Trim$(optAddtlText)
        End If
    End If
    
    If eno <> 0 Then
        If Len(Err.HelpFile) > 0 Then
            MsgBox mTxt, buttons, App.Title, _
                Err.HelpFile, Err.HelpContext
        Else
            MsgBox mTxt, vbCritical, App.Title
        End If
    End If
        
    Screen.MousePointer = smp
    
End Sub
Public Function UCaseAscii(KeyAscii As Integer) As Integer
    UCaseAscii = KeyAscii
    If KeyAscii > 96 And KeyAscii < 123 Then
        UCaseAscii = KeyAscii - 32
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
    If IsNull(anyValue) Then
        NullToZero = 0
    Else
        NullToZero = anyValue
    End If
End Function
Public Sub GetCommandLine(maxArgs As Long, numArgs As Long, argArray() As Variant)

    Dim c           As String * 1
    Dim cmdLine     As String
    Dim cmdLnLen    As Long
    Dim inArg       As Boolean
    Dim i           As Long
    
    numArgs = 0
    inArg = False
    
    cmdLine = Command()
    cmdLnLen = Len(cmdLine)
    
    For i = 1 To cmdLnLen
        c = Mid(cmdLine, i, 1)
        If (c <> " " And c <> vbTab) Then
            If Not inArg Then
                If numArgs = maxArgs Then Exit For
                numArgs = numArgs + 1
                inArg = True
            End If
            argArray(numArgs) = argArray(numArgs) & c
        Else
            inArg = False
        End If
    Next i
End Sub
Public Sub OpenCPDatabase(dbFName As String)
    
    On Error Resume Next
    
    Set db = Nothing
    GDBName = ""
    On Error GoTo OpenCPDatabase_Err
      
    Set db = New ADODB.Connection
    db.Open "PROVIDER=MSDASQL;" & "DSN=" & dbFName & ";UID=;PWD=;"
    GDBName = dbFName
    GoTo OpenCPDatabase_End

OpenCPDatabase_End:
    On Error Resume Next
    Exit Sub
    
OpenCPDatabase_Err:
    MsgBox Err.Description & " (" & Err.Number & ")", vbCritical, App.Title
    GoTo OpenCPDatabase_End
End Sub
Public Function CreateFilterString(ParamArray varFilt() As Variant) As String
    
    Dim strFilter   As String
    Dim intRet      As Integer
    Dim intNum      As Integer

    intNum = UBound(varFilt)
    If (intNum <> -1) Then
        strFilter = varFilt(0)
        For intRet = 1 To intNum
            strFilter = strFilter & "|" & varFilt(intRet)
        Next
        If intNum Mod 2 = 0 Then
            strFilter = strFilter & "|*.*"
        End If
    Else
        strFilter = ""
    End If

    CreateFilterString = strFilter
    
End Function
Public Function CalcLen(anyString As Variant) As Long
    CalcLen = 0
    On Error Resume Next

    If IsNull(anyString) Then
        CalcLen = 0
    Else
        CalcLen = Len(RTrim$(anyString))
    End If
End Function

