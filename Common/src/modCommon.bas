Attribute VB_Name = "modCommon"
'This SOFTWARE PRODUCT is licensed, not sold, and is protected by international intellectual
'property laws and treaties, and remains the property of Roger Bryant (the OWNER).
'Limitations.
'*   You may not resell the SOFTWARE PRODUCT
'*   You may not rent, lease or lend the SOFTWARE PRODUCT.
'*   You may not copy the SOFTWARE PRODUCT unless this copy is being made for backup purposes.
'*   You may not reverse engineer, decompile or disassemble the SOFTWARE PRODUCT without the
'    written permission of the OWNER.
'
'Failure to meet these terms and conditions will terminate this license agreement.
'Should this event take place, all copies of the SOFTWARE PRODUCT must be destroyed.
'
' dc-mod #1629 2013-08-05 Increase the width of the report dropdown
' dc-mod #1670 2014-05-13 Add Email Attachments in Messages via the Booking

Option Explicit

Private Declare Function GetSignOnName _
        Lib "advapi32.dll" Alias "GetUserNameA" _
        (ByVal lpBuffer As String, nSize As Long) As Long

Private Declare Function GetComputerName _
        Lib "kernel32" Alias "GetComputerNameA" _
        (ByVal lpBuffer As String, nSize As Long) As Long
Private Const MAX_COMPUTERNAME As Long = 15

' dc-mod #1629
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const CB_SETDROPPEDWIDTH As Long = &H160
' dc-mod #1670
Private Const BLOCK_SIZE = 16384
' end

Function ShortDateTime(dtmTime)

Dim strYear As String
Dim strMonth As String
Dim strDay As String
Dim strHour As String
Dim strMinute As String
Dim strSecond As String

    strYear = Year(dtmTime)
    strMonth = Right("0" & Month(dtmTime), 2)
    strDay = Right("0" & day(dtmTime), 2)
    strHour = Right("0" & Hour(dtmTime), 2)
    strMinute = Right("0" & Minute(dtmTime), 2)
    strSecond = Right("0" & Second(dtmTime), 2)
     
    ShortDateTime = strYear & strMonth & strDay & strHour & strMinute & strSecond
End Function
Public Function charCount(OrigString As String, _
  Chars As String, Optional CaseSensitive As Boolean = False) _
  As Long

'**********************************************
'PURPOSE: Returns Number of occurrences of a character or
'or a character sequencence within a string

'PARAMETERS:
    'OrigString: String to Search in
    'Chars: Character(s) to search for
    'CaseSensitive (Optional): Do a case sensitive search
    'Defaults to false

'RETURNS:
    'Number of Occurrences of Chars in OrigString

'EXAMPLES:
'Debug.Print CharCount("FreeVBCode.com", "E") -- returns 3
'Debug.Print CharCount("FreeVBCode.com", "E", True) -- returns 0
'Debug.Print CharCount("FreeVBCode.com", "co") -- returns 2
''**********************************************

Dim lLen As Long
Dim lCharLen As Long
Dim lAns As Long
Dim sInput As String
Dim sChar As String
Dim lCtr As Long
Dim lEndOfLoop As Long
Dim bytCompareType As Byte

sInput = OrigString
If sInput = "" Then Exit Function
lLen = Len(sInput)
lCharLen = Len(Chars)
lEndOfLoop = (lLen - lCharLen) + 1
bytCompareType = IIf(CaseSensitive, vbBinaryCompare, _
   vbTextCompare)

    For lCtr = 1 To lEndOfLoop
        sChar = mId(sInput, lCtr, lCharLen)
        If StrComp(sChar, Chars, bytCompareType) = 0 Then _
            lAns = lAns + 1
    Next

charCount = lAns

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
Public Function ThisComputerName() As String
    Dim Tmp As String
    Tmp = Space$(MAX_COMPUTERNAME + 1)
    If GetComputerName(Tmp, Len(Tmp)) <> 0 Then
        ThisComputerName = TrimNull(Tmp)
    End If
End Function
Public Function IsLoaded(txtFormName As String) As Boolean

    Dim F   As Boolean
    Dim i   As Integer
    F = False
    For i = 0 To Forms.count - 1
        If Forms(i).Name = txtFormName Then
            F = True
            i = Forms.count + 1
        End If
    Next i
    IsLoaded = F
End Function
Public Function LoadedFormIndex(txtFormName As String) As Integer

    Dim fx  As Integer
    Dim i   As Integer
    
    On Error Resume Next
    
    fx = -1
    i = 0
    
    Do Until (fx > -1) Or (i > Forms.count - 1)
        If Forms(i).Name = txtFormName Then
            fx = i
        Else
            i = i + 1
        End If
    Loop
    
    LoadedFormIndex = fx
    
End Function
Public Sub UnloadFormName(txtFormName As String)
    Dim i           As Integer
    Dim F           As Boolean
    
    F = False
    i = 0
    Do Until F Or (i > Forms.count - 1)
        If Forms(i).Name = txtFormName Then
            Unload Forms(i)
            F = True
        Else
            i = i + 1
        End If
    Loop
    
End Sub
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
        If mId$(t, p, 1) = "." Then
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
        If mId$(t, p, 1) = "\" Then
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
Public Function UnStringCommandLine(cmdLine As String, _
                            maxArgs As Long, _
                            argArray() As String) As Long

    Dim cl              As String
    Dim clL             As Long
    Dim i               As Long
    Dim argIdx          As Long
    Dim cidx            As Long
    Dim c               As String * 1
    Dim qc              As Long
    Dim numArgs         As Long
    Dim dc              As String
    
    UnStringCommandLine = 0
    cl = Replace(cmdLine, "  ", " ")
    clL = Len(cl)
    dc = Chr(34)
    cidx = 1
    qc = 0  'Quote count for embedded strings
    numArgs = -1
    argArray(0) = ""
    
    Do Until cidx > clL
        c = mId$(cl, cidx, 1)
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
                        cidx = clL + 1   'Exit from loop
                    End If
                Else
                    If numArgs = -1 Then numArgs = 0
                    argArray(numArgs) = argArray(numArgs) & c
                End If
            End If
        End If
        cidx = cidx + 1
    Loop
    
    numArgs = numArgs + 1
    UnStringCommandLine = numArgs
    
End Function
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
Public Sub SetADOConn( _
                        cn As ADODB.Connection, _
                        dsn As String, _
                        uID As String, _
                        pwd As String, _
                        openFlag As Boolean)
    
    Dim cs              As String
    
    On Error GoTo SG_ERR
    
    openFlag = False
    Set cn = Nothing
    Set cn = New ADODB.Connection
    cn.CursorLocation = adUseClient
    
'See if this is a DSN or complete connection string

    If UCase$(Left$(dsn, 19)) = "DRIVER={SQL SERVER}" Then
        If CalcLen(uID) < 1 Then
            cs = dsn & ";UID=;PWD=;"
        Else
            cs = dsn & ";UID=" & uID & ";PWD=" & pwd & ";"
        End If
    Else
        If CalcLen(uID) < 1 Then
            cs = "PROVIDER=MSDASQL;" & "DSN=" & dsn & ";UID=;PWD=;"
        Else
            cs = "DSN=" & dsn & ";UID=" & uID & ";PWD=" & pwd & ";"
        End If
    End If
    
    cn.Open cs
    openFlag = True
    
SG_END:
    Exit Sub
SG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SG_END
End Sub
Public Function CalcLen(anyString As Variant) As Long
    CalcLen = 0
    On Error Resume Next

    If vb6IsNull(anyString) Then
        CalcLen = 0
    Else
        CalcLen = Len(RTrim$(anyString))
    End If
End Function
Public Function NullToS(anyVal As Variant) As String
    If vb6IsNull(anyVal) Then
        NullToS = ""
    Else
        If Len(anyVal) > 0 Then
            NullToS = anyVal
        Else
            NullToS = ""
        End If
    End If
End Function
Public Function intNullToZero(anyValue As Variant) As Long
    On Error Resume Next
    intNullToZero = 0
    If CalcLen(anyValue) < 0 Or (Not vb6IsNull(anyValue)) Then
        If IsNumeric(anyValue) Then
            intNullToZero = CLng(anyValue)
        End If
    End If
End Function
Public Function shortNullToZero(anyValue As Variant) As Integer
    On Error Resume Next
    shortNullToZero = 0
    If CalcLen(anyValue) < 0 Or (Not vb6IsNull(anyValue)) Then
        If IsNumeric(anyValue) Then
            shortNullToZero = CInt(anyValue)
        End If
    End If
End Function
Public Function dblNullToZero(anyValue As Variant) As Double
    On Error Resume Next
    dblNullToZero = 0
    If CalcLen(anyValue) < 0 Or (Not vb6IsNull(anyValue)) Then
        If IsNumeric(anyValue) Then
            dblNullToZero = CDbl(anyValue)
        End If
    End If
End Function
Public Function TrimNull(item As String) As String
    Dim Pos As Integer
    Pos = InStr(item, Chr$(0))
    If Pos Then
        TrimNull = Left$(item, Pos - 1)
    Else
        TrimNull = item
    End If
End Function
Public Function IntToBool(intvl As Integer) As Boolean
    If intvl = 1 Then
        IntToBool = True
    Else
        IntToBool = False
    End If
End Function
Public Function BoolToInt(boolVl As Boolean) As Integer
    If boolVl Then
        BoolToInt = 1
    Else
        BoolToInt = 0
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

'
'   Bit functions - VB does not support bit functions
'                   these are work arounds
'
Public Function BitMask(ByVal n As Long) As Long
    Dim i       As Long
    Dim mask    As Long
    
    If n < 0 Or n > 31 Then
        BitMask = 0
    Else
        If n = 31 Then
            BitMask = &H80000000
        Else
            mask = 1
            For i = 1 To n
                mask = mask + mask
            Next i
            BitMask = mask
      End If
    End If
End Function
Public Sub BitSet(x As Long, _
                    ByVal n As Long, _
                    ByVal Value As Boolean)
                    
    If Value Then
        x = x Or BitMask(n)
    Else
        x = x And Not BitMask(n)
    End If
End Sub
Public Sub BitFlip(x As Long, ByVal n As Long)
    x = x Xor BitMask(n)
End Sub
Public Function BitTest(x As Long, ByVal n As Long) As Boolean
    BitTest = (x And BitMask(n)) <> 0
End Function
Public Sub ArrayBitSet(a() As Long, ByVal n As Long, _
                      ByVal Value As Boolean)
    Dim Element As Integer
    
    Element = n \ 32 + LBound(a)
    If Element <= UBound(a) And n >= 0 Then
          BitSet a(Element), n Mod 32, Value
    End If
End Sub
Public Sub ArrayBitFlip(a() As Long, ByVal n As Long)
    
    Dim Element As Integer
    
    Element = n \ 32 + LBound(a)
    If Element <= UBound(a) And n >= 0 Then
        BitFlip a(Element), n Mod 32
    End If
End Sub
Public Function ArrayBitTest(a() As Long, ByVal n As Long) As Boolean
    Dim Element As Integer
        
    Element = n \ 32 + LBound(a)
    If Element <= UBound(a) And n >= 0 Then
        ArrayBitTest = BitTest(a(Element), n Mod 32)
    Else
        ArrayBitTest = False
    End If
End Function
Public Function MakeDWord(LoWord As Integer, _
                        HiWord As Integer) As Long
    MakeDWord = (HiWord * &H10000) Or (LoWord And &HFFFF&)
End Function
Public Function GetLoWord(DWord As Long) As Integer
    If DWord And &H8000& Then ' &H8000& = &H00008000
        GetLoWord = DWord Or &HFFFF0000
    Else
        GetLoWord = DWord And &HFFFF&
    End If
End Function
Public Function GetHiWord(DWord As Long) As Integer
    GetHiWord = (DWord And &HFFFF0000) \ &H10000
End Function

Public Function RefID()

    Dim psVarA As String
    psVarA = Format(Now, "hhmmss")
    
    Randomize
    psVarA = psVarA & "_" & Format(9999 * Rnd, "0000")
    
    RefID = psVarA

End Function

'=====================================================================
   'The following function will left pad a string with a specified
   'character. It accepts a base string which is to be left padded with
   'characters, a character to be used as the pad character, and a
   'length which specifies the total length of the padded result.
 '=====================================================================
Function Lpad(MyValue$, MyPadCharacter$, MyPaddedLength%)

Dim x As Integer
Dim PadLength As Integer

    PadLength = MyPaddedLength - Len(MyValue)
    Dim PadString As String
    For x = 1 To PadLength
       PadString = PadString & MyPadCharacter
    Next
    Lpad = PadString + MyValue

End Function

'=====================================================================
   'The following function will right pad a string with a specified
   'character. It accepts a base string which is to be right padded with
   'characters, a character to be used as the pad character, and a
   'length which specifies the total length of the padded result.
 '=====================================================================
Function Rpad(MyValue$, MyPadCharacter$, MyPaddedLength%)

Dim x As Integer
Dim PadLength As Integer

   PadLength = MyPaddedLength - Len(MyValue)
   Dim PadString As String
   For x = 1 To PadLength
      PadString = MyPadCharacter & PadString
   Next
   Rpad = MyValue + PadString

End Function

'=====================================================================
    ' dc-mod #1629
    ' By default, the drop-down list of a combo box is the same width as the combo box itself.
    ' This example shows how you can set up the combo box so that the width of the drop-down
    ' list is as wide as the widest item in the list.
'=====================================================================
Public Sub SetDropDownWidth(mCombo As ComboBox)

    Dim RetVal As Long
    Dim PixelWidth As Long
    Dim MaxWidth As Long
    Dim LoopCounter As Long
    Dim lWidth As Long

    For LoopCounter = 0 To mCombo.ListCount - 1
        lWidth = mCombo.Parent.TextWidth(mCombo.List(LoopCounter))
        If lWidth > MaxWidth Then
            MaxWidth = lWidth
        End If
    Next LoopCounter

    MaxWidth = MaxWidth + (23 * Screen.TwipsPerPixelX)
    If MaxWidth > (mCombo.width * 2) Then
        MaxWidth = (mCombo.width * 2)
    ElseIf MaxWidth < mCombo.width Then
        MaxWidth = mCombo.width
    End If

    PixelWidth = (MaxWidth \ Screen.TwipsPerPixelX)
    RetVal = SendMessage(mCombo.hwnd, CB_SETDROPPEDWIDTH, PixelWidth, 0)
    
End Sub
' end

'=====================================================================
    ' dc-mod #1670
    ' How To Read and Write BLOBs Using GetChunk and AppendChunk
'=====================================================================
Sub BlobToFile(fld As ADODB.Field, ByVal FName As String, _
               Optional FieldSize As Long = -1, _
               Optional Threshold As Long = 1048576)
'
' Assumes file does not exist
' Data cannot exceed approx. 2Gb in size
'
Dim F As Long, bData() As Byte, sData As String
  F = FreeFile
  Open FName For Binary As #F
  Select Case fld.Type
    Case adLongVarBinary
      If FieldSize = -1 Then   ' blob field is of unknown size
        WriteFromUnsizedBinary F, fld
      Else                     ' blob field is of known size
        If FieldSize > Threshold Then   ' very large actual data
          WriteFromBinary F, fld, FieldSize
        Else                            ' smallish actual data
          bData = fld.Value
          Put #F, , bData  ' PUT tacks on overhead if use fld.Value
        End If
      End If
    Case adLongVarChar, adLongVarWChar
      If FieldSize = -1 Then
        WriteFromUnsizedText F, fld
      Else
        If FieldSize > Threshold Then
          WriteFromText F, fld, FieldSize
        Else
          sData = fld.Value
          Put #F, , sData  ' PUT tacks on overhead if use fld.Value
        End If
      End If
  End Select
  Close #F
End Sub

Sub WriteFromBinary(ByVal F As Long, fld As ADODB.Field, _
                    ByVal FieldSize As Long)
Dim Data() As Byte, BytesRead As Long
  Do While FieldSize <> BytesRead
    If FieldSize - BytesRead < BLOCK_SIZE Then
      Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
      BytesRead = FieldSize
    Else
      Data = fld.GetChunk(BLOCK_SIZE)
      BytesRead = BytesRead + BLOCK_SIZE
    End If
    Put #F, , Data
  Loop
End Sub

Sub WriteFromUnsizedBinary(ByVal F As Long, fld As ADODB.Field)
Dim Data() As Byte, Temp As Variant
  Do
    Temp = fld.GetChunk(BLOCK_SIZE)
    If IsNull(Temp) Then Exit Do
    Data = Temp
    Put #F, , Data
  Loop While LenB(Temp) = BLOCK_SIZE
End Sub

Sub WriteFromText(ByVal F As Long, fld As ADODB.Field, _
                  ByVal FieldSize As Long)
Dim Data As String, CharsRead As Long
  Do While FieldSize <> CharsRead
    If FieldSize - CharsRead < BLOCK_SIZE Then
      Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
      CharsRead = FieldSize
    Else
      Data = fld.GetChunk(BLOCK_SIZE)
      CharsRead = CharsRead + BLOCK_SIZE
    End If
    Put #F, , Data
  Loop
End Sub

Sub WriteFromUnsizedText(ByVal F As Long, fld As ADODB.Field)
Dim Data As String, Temp As Variant
  Do
    Temp = fld.GetChunk(BLOCK_SIZE)
    If IsNull(Temp) Then Exit Do
    Data = Temp
    Put #F, , Data
  Loop While Len(Temp) = BLOCK_SIZE
End Sub

Sub FileToBlob(ByVal FName As String, fld As ADODB.Field, _
               Optional Threshold As Long = 1048576)
'
' Assumes file exists
' Assumes calling routine does the UPDATE
' File cannot exceed approx. 2Gb in size
'
Dim F As Long, Data() As Byte, FileSize As Long
  F = FreeFile
  Open FName For Binary As #F
  FileSize = LOF(F)
  Select Case fld.Type
    Case adLongVarBinary
      If FileSize > Threshold Then
        ReadToBinary F, fld, FileSize
      Else
        Data = InputB(FileSize, F)
        fld.Value = Data
      End If
    Case adLongVarChar, adLongVarWChar
      If FileSize > Threshold Then
        ReadToText F, fld, FileSize
      Else
        fld.Value = Input(FileSize, F)
      End If
  End Select
  Close #F
End Sub

Sub ReadToBinary(ByVal F As Long, fld As ADODB.Field, _
                 ByVal FileSize As Long)
Dim Data() As Byte, BytesRead As Long
  Do While FileSize <> BytesRead
    If FileSize - BytesRead < BLOCK_SIZE Then
      Data = InputB(FileSize - BytesRead, F)
      BytesRead = FileSize
    Else
      Data = InputB(BLOCK_SIZE, F)
      BytesRead = BytesRead + BLOCK_SIZE
    End If
    fld.AppendChunk Data
  Loop
End Sub

Sub ReadToText(ByVal F As Long, fld As ADODB.Field, _
               ByVal FileSize As Long)
Dim Data As String, CharsRead As Long
  Do While FileSize <> CharsRead
    If FileSize - CharsRead < BLOCK_SIZE Then
      Data = Input(FileSize - CharsRead, F)
      CharsRead = FileSize
    Else
      Data = Input(BLOCK_SIZE, F)
      CharsRead = CharsRead + BLOCK_SIZE
    End If
    fld.AppendChunk Data
  Loop
End Sub
' end

