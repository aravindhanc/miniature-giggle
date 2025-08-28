VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInputBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public BoxCaption               As String   'form caption
Public BoxPromptText            As String   'prompt text
Public BoxDataType              As ibxValueType
Public BoxButtonValue           As VbMsgBoxResult

Public TextLengthMax            As Integer  'max and min text lengths
Public TextLengthMin            As Integer
Public TextExcludeCharacters    As String   'characters that will not be accepted in text input
Public NumericMax               As Double   'max and min number sizes
Public NumericMin               As Double

Public UseTextLengthRange       As Boolean
Public UseNumericRange          As Boolean
Public ConvertUppercase         As Boolean  'uppercase input only
Public ShowDataTypeDescription  As Boolean
Public ShowCancelDialog         As Boolean
Public ShowRangeDescription     As Boolean
Public Selected                 As Boolean  'Highlights text boxes if true
Public AllowNegative            As Boolean

Public Enum ibxValueType
     ibxYesNo = 0
     ibxByte = 1
     ibxInteger = 2
     ibxLongInteger = 3
     ibxCurrency = 4
     ibxSingle = 5
     ibxDouble = 6
     ibxDate = 7
     ibxBinary = 8
     ibxText = 9
     ibxTime = 10
End Enum

Private Const numInputTypes                 As Integer = 11
Private dType(0 To numInputTypes - 1)       As String
Private dTypeDesc(0 To numInputTypes - 1)   As String

'==============================================================

Public Property Get InputBoxDesc(Index As Integer) As String
    If Index > -1 And Index < numInputTypes Then
        InputBoxDesc = dTypeDesc(Index)
    Else
        InputBoxDesc = ""
    End If
End Property
Public Sub Initialise()
    InitVariables
End Sub
Public Sub InputBoxValue( _
                defaultVal As Variant, _
                RetVal As Variant, _
                retSts As VbMsgBoxResult)

    Dim tmpV                As Variant
    Dim i                   As Long
    Dim l                   As Long
    Dim e                   As Boolean
    Dim t                   As String
    Dim entLen              As Long
    Dim x                   As String * 1
    Dim mResp               As Integer
    Dim defVal              As String
    Dim parType             As Integer
    Dim promptTxt           As String
    Dim formButton          As Integer
    
    Dim f                   As New frmClsInputBox
    
'=================================================================
    
    On Error Resume Next    'May error setting values to nothing
                            'if a numeric is passed
    retSts = vbOK
    parType = CInt(BoxDataType)
    RetVal = ""
    defVal = ""
    If Not IsNull(defaultVal) Then defVal = defaultVal
    promptTxt = BoxPromptText
    If ShowDataTypeDescription Then
        promptTxt = promptTxt & _
                vbCrLf & vbCrLf & _
                "Data Type: " & dType(parType) & _
                "   (" & dTypeDesc(parType) & ")"
    End If
    
    If UseNumericRange And parType > 0 And parType < 8 Then
        promptTxt = promptTxt & vbCrLf & _
            "Number range between " & NumericMin & " and " & NumericMax
    End If
    If UseTextLengthRange And BoxDataType = ibxText Then
        promptTxt = promptTxt & vbCrLf & _
            "Text length between " & TextLengthMin & " and " & TextLengthMax & " characters."
    End If
    
InputBoxValue_InpBox:
    
    With f
        .lblPrompt = promptTxt
        .Caption = BoxCaption
        .txtDefault = defVal
        .txtInpType = parType
        If ConvertUppercase Then
            .txtUpper = 1
        Else
            .txtUpper = 0
        End If
        If Selected Then
            .txtSelected = 1
        Else
            .txtSelected = 0
        End If
        .Show vbModal
        formButton = .txtButton
        BoxButtonValue = .txtButton
        tmpV = .txtVal
        Unload f
    End With
    
    If IsNull(tmpV) Then GoTo InputBoxValue_AskQuit
    If Len(tmpV) < 1 Then GoTo InputBoxValue_AskQuit
    
    defVal = CStr(tmpV)
    
    Select Case BoxDataType
        Case ibxYesNo
            If tmpV <> 0 And tmpV <> 1 Then GoTo InputBoxValue_BadData
            If tmpV = 0 Then
                RetVal = False
            Else
                RetVal = True
            End If
        Case ibxByte
            If tmpV < 0 Or tmpV > 255 Then GoTo InputBoxValue_BadData
            If InStr(1, CStr(tmpV), ".") Then GoTo InputBoxValue_BadData
            If UseNumericRange Then
                If tmpV < NumericMin Or tmpV > NumericMax Then
                    GoTo InputBoxValue_NumberRange
                End If
            End If
            If Not AllowNegative And tmpV < 0 Then
                GoTo InputBoxValue_No_Negative
            End If
            RetVal = tmpV
        Case ibxInteger, ibxLongInteger
            If Not IsNumeric(tmpV) Then GoTo InputBoxValue_BadData
            If InStr(1, CStr(tmpV), ".") Then GoTo InputBoxValue_BadData
            If UseNumericRange Then
                If tmpV < NumericMin Or tmpV > NumericMax Then
                    GoTo InputBoxValue_NumberRange
                End If
            End If
            If Not AllowNegative And tmpV < 0 Then
                GoTo InputBoxValue_No_Negative
            End If
            RetVal = tmpV
        Case ibxCurrency, ibxSingle, ibxDouble
            If Not IsNumeric(tmpV) Then GoTo InputBoxValue_BadData
            If UseNumericRange Then
                If tmpV < NumericMin Or tmpV > NumericMax Then
                    GoTo InputBoxValue_NumberRange
                End If
            End If
            If Not AllowNegative And tmpV < 0 Then
                GoTo InputBoxValue_No_Negative
            End If
            RetVal = tmpV
        Case ibxDate
            If Not IsDate(tmpV) Then GoTo InputBoxValue_BadData
            RetVal = Format(tmpV, "dd mmm yyyy")
        Case ibxBinary
            l = Len(tmpV)
            i = 1
            e = False
            Do Until i > l Or e
                x = " "
                x = mId$(tmpV, i, 1)
                If x <> "0" And x <> "1" Then
                    e = True
                Else
                    i = i + 1
                End If
            Loop
            If e Then GoTo InputBoxValue_BadData
            RetVal = tmpV
        Case ibxText
            If UseTextLengthRange Then
                entLen = Len(tmpV)
                If entLen < TextLengthMin Or entLen > TextLengthMax Then
                    GoTo InputBoxValue_TextLength
                End If
            End If
            e = False
            l = Len(TextExcludeCharacters)
            i = 1
            t = CStr(tmpV)
            Do Until i > l Or e
                If InStr(1, t, mId$(TextExcludeCharacters, i, 1)) > 0 Then
                    e = True
                Else
                    i = i + 1
                End If
            Loop
            If e Then GoTo InputBoxValue_TextExclude
            RetVal = t
        Case ibxTime
            RetVal = Format(tmpV, "hh:mm:ss AMPM")
    End Select
    
    retSts = vbOK
    GoTo InputBoxValue_End
    
InputBoxValue_TextExclude:
    MsgBox "These characters cannot be used: " & _
        vbCrLf & vbCrLf & _
        TextExcludeCharacters, vbInformation, _
        "Text input format error"
    GoTo InputBoxValue_InpBox
    
InputBoxValue_TextLength:
    MsgBox "Text length must be between " & _
        TextLengthMin & " and " & TextLengthMax & _
        vbCrLf & vbCrLf & "Length entered by you=" & entLen, _
        vbInformation, "Length error"
    GoTo InputBoxValue_InpBox

InputBoxValue_NumberRange:
    MsgBox "Number must be between " & _
        NumericMin & " and " & NumericMax, _
        vbInformation, "Number range error"
    GoTo InputBoxValue_InpBox

InputBoxValue_No_Negative:
    MsgBox "Negative values are not allowed.", vbInformation, "Number range error"
    GoTo InputBoxValue_InpBox
    
InputBoxValue_BadData:
    MsgBox "Illegal input - Bad Data format", _
        vbExclamation, BoxCaption
    GoTo InputBoxValue_InpBox

InputBoxValue_AskQuit:
    If ShowCancelDialog Then
        mResp = MsgBox("Please Select: " & vbCrLf & vbCrLf & _
            "    'Yes' to continue with an empty field value, " & _
            vbCrLf & _
            "    'No' to re-enter the field value, or " & _
            vbCrLf & _
            "    'Cancel' to abort processing.", _
            vbDefaultButton2 + vbYesNoCancel + vbInformation, _
            "Quit Processing?")
        If mResp = vbNo Then GoTo InputBoxValue_InpBox
        If mResp = vbYes Then
            RetVal = ""
            retSts = vbOK
            GoTo InputBoxValue_End
        End If
    End If
    
    retSts = vbCancel
    BoxButtonValue = vbCancel
    GoTo InputBoxValue_End
    
InputBoxValue_End:
    Exit Sub
End Sub

Private Sub Class_Initialize()
    dType(0) = "Yes/No"
    dType(1) = "Byte"
    dType(2) = "Integer"
    dType(3) = "Long Integer"
    dType(4) = "Currency"
    dType(5) = "Single Precision"
    dType(6) = "Double Precision"
    dType(7) = "Date/Time"
    dType(8) = "Binary"
    dType(9) = "Text"
    dType(10) = "Time"
    'dType(11) = "Date/Time"
    
    dTypeDesc(0) = "1=Yes, 0=No"
    dTypeDesc(1) = "Number 0 to 255"
    dTypeDesc(2) = "Number (max 32768) - no decimals"
    dTypeDesc(3) = "Number - no decimals"
    dTypeDesc(4) = "Amount"
    dTypeDesc(5) = "Number with decimals"
    dTypeDesc(6) = "Number with decimals"
    dTypeDesc(7) = "dd/mm/yyyy"
    dTypeDesc(8) = "0's and 1's"
    dTypeDesc(9) = "Free format text"
    dTypeDesc(10) = "Time hh:mm:ss"
    
    InitVariables
    
End Sub
Private Sub InitVariables()

    BoxDataType = ibxText
    BoxCaption = ""
    BoxPromptText = ""
    ShowDataTypeDescription = False
    ShowCancelDialog = False
    ShowRangeDescription = False
    UseTextLengthRange = False
    UseNumericRange = False
    ConvertUppercase = False
    TextExcludeCharacters = ""
    Selected = True
    AllowNegative = True
    
End Sub
