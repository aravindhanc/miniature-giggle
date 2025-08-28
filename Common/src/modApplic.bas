Attribute VB_Name = "modAPPLIC"
' dc-mod #1541 2013-08-15 Tour Series reports, default to current season
' APP-392 Packages - Show Grp no. in colour and do not allow duplications on saving (KT 10/7/14)
' APP-3331 - Inventory Status Reports not working when user login has an apostrophe in their name
Option Explicit

Public Xtwips       As Integer
Public Ytwips       As Integer
Public Xpixels      As Integer
Public Ypixels      As Integer

' The following three variables are used to detect if the Package Upgrade Group has changed in the
' following forms. frmPackage, frmAddLay1
Public iCurrentUpgradeOptionGroup   As Integer ' Upgrade Group of the Package
Public iInitialOptionGroup          As Integer ' Initial value of the option group at layout level
Public iNewPackageUpgradeGroup      As Integer ' If the user has changed the PackageUpgradeGroup, this is the new value
Public sCurrentPackageUpgradeGroup  As String ' The current value of the PackageUpgradeGroup for the selected Package
Public bClearPackageUpgradeGroup    As Boolean ' If set will clear all the Package Upgrade Options from packages that contain this sub package
Public iSupplierType                As Integer

Type FRMSIZE
   height           As Long
   width            As Long
End Type

Enum ioAttemptType
    ioQUERY = 1
    ioTRANSACTION = 2
    ioSTOREDPROC = 3
End Enum

Public MyForm       As FRMSIZE
Public DoResize     As Boolean

Public Const passwordRules     As String = _
    "Password rules :" & vbCrLf & "- must be between 10 and 15 " & _
        "characters" & vbCrLf & "- must contain at least 2 " & _
        "characters  eg. abcd..." & vbCrLf & _
        "- must contain at least two digits eg. 1234.." & _
        vbCrLf & "- cannot contain blank spaces " & _
        vbCrLf & "- cannot contain the word password" & _
        vbCrLf & "- must be different to the previous password"
        
Public Function RemoveDuplicatesFromDelimitedString(delimitedString As String, delimitChar As String) As String

Dim Array1 As Variant
Dim Current_String
Dim New_String
Dim i

Array1 = Split(delimitedString, delimitChar)

For i = 0 To UBound(Array1)
    Current_String = Array1(i)
    If InStr(1, New_String, Current_String, vbTextCompare) = 0 Then
        New_String = New_String & Current_String & delimitChar
    End If
Next

RemoveDuplicatesFromDelimitedString = Left(New_String, Len(New_String) - Len(delimitChar))

End Function
Public Function LastWorkDayOfNextMonth(startDate As String) _
   As String

If Not IsDate(startDate) Then Exit Function

Dim DateToView As Date
Dim MonthToView As Integer
Dim YearToView As Integer
Dim Days As Integer
Dim CheckDay As Integer

DateToView = startDate
MonthToView = Month(DateToView) + 1
YearToView = Year(DateToView)
If MonthToView = 13 Then
    MonthToView = 1
    YearToView = YearToView + 1
End If
Select Case MonthToView
Case 1
Days = 31
Case 2
If IsLeapYear("01/02/" & YearToView) Then
Days = 29
Else
Days = 28
End If
Case 3
Days = 31
Case 4
Days = 30
Case 5
Days = 31
Case 6
Days = 30
Case 7
Days = 31
Case 8
Days = 31
Case 9
Days = 30
Case 10
Days = 31
Case 11
Days = 30
Case 12
Days = 31
End Select

For CheckDay = 1 To Days

If Weekday(CheckDay & "/" & MonthToView & "/" & _
  YearToView) <> 7 And Weekday(CheckDay & "/" & MonthToView _
  & "/" & YearToView) <> 8 Then

' This is a not a Saturday or Sunday so choose it (unless
'we find another elsewhere in the loop)
LastWorkDayOfNextMonth = CheckDay & "/" & MonthToView & "/" & _
   YearToView
End If

Next CheckDay
'use of cdate ensures compatibility
'with regional date settings
LastWorkDayOfNextMonth = CStr(CDate(LastWorkDayOfNextMonth))
'MsgBox LastWorkDayOfNextMonth
End Function

Function IsLeapYear(ByVal SomeValue As Variant) As Boolean

On Error GoTo LocalError
Dim intYear As Integer
'The trick here is make sure that we get an integer
'The 3 Golden rules are:
'True if it is divisible by 4
'False if it is divisible by 100
'TRUE if it is divisble by 400
If IsDate(SomeValue) Then
intYear = CInt(Year(SomeValue))
Else
'try and get an integer from the parse
'does not matter if we get an error
'because the error trap will catch it
intYear = CInt(SomeValue)
End If
If TypeName(intYear) = "Integer" Then
IsLeapYear = ((intYear Mod 4 = 0) And _
(intYear Mod 100 <> 0) Or (intYear Mod 400 = 0))
End If
Exit Function
LocalError:
IsLeapYear = False

End Function


Function NumericOnly(KeyAscii As Integer, Optional extrachar As String) As Integer
    On Error GoTo NumericOnlyErr
    Select Case Chr$(KeyAscii)
        Case "0" To "9", Chr$(vbKeyBack)
            NumericOnly = KeyAscii
        Case Else
            NumericOnly = 0
            If Not IsMissing(extrachar) Then
                If InStr(extrachar, Chr$(KeyAscii)) Then
                    NumericOnly = KeyAscii
                End If
            End If
    End Select
    Exit Function
NumericOnlyErr:
    NumericOnly = 0
    Exit Function
End Function

' Kevin Thomas - 24/11/2011
' Replaced the commented out Resize_For_Resolution routine below with a new one that allows many forms
' to be maximized at the same time, it also resizes lines
'Public Sub Resize_For_Resolution( _
'                        ByVal SFX As Single, _
'                        ByVal SFY As Single, _
'                        inForm As Form)
'
'    Dim i       As Integer
'    Dim SFFont  As Single
'
'    SFFont = (SFX + SFY) / 2  ' average scale
'    ' Size the Controls for the new resolution
'    On Error Resume Next  ' for read-only or nonexistent properties
'    With inForm
'      For i = 0 To .count - 1
'
'       If TypeOf .Controls(i) Is ComboBox Then   ' cannot change Height
'         .Controls(i).Left = .Controls(i).Left * SFX
'         .Controls(i).Top = .Controls(i).Top * SFY
'         .Controls(i).width = .Controls(i).width * SFX
'       ElseIf TypeOf .Controls(i) Is Line Then   ' cannot change Height
'         .Controls(i).x2 = .Controls(i).x2 * SFX
'       Else
'         .Controls(i).Move .Controls(i).Left * SFX, .Controls(i).Top * SFY, .Controls(i).width * SFX, .Controls(i).height * SFY
'       End If
'         ' Be sure to resize and reposition before changing the FontSize
'         '.Controls(I).FontSize = .Controls(I).FontSize * SFFont
'      Next i
'    End With
'
'End Sub
Public Sub Resize_For_Resolution( _
                        ByVal SFX As Single, _
                        ByVal SFY As Single, _
                        inForm As Form)
    
    Dim i       As Integer
    Dim SFFont  As Single

    SFFont = (SFX + SFY) / 2  ' average scale
    ' Size the Controls for the new resolution
    On Error Resume Next  ' for read-only or nonexistent properties
    
    With inForm
        For i = 0 To .count - 1
           If (TypeOf .Controls(i) Is ComboBox) Or (TypeOf .Controls(i) Is DriveListBox) Then    ' cannot change Height
             .Controls(i).Left = .Controls(i).Left * SFX
             .Controls(i).Top = .Controls(i).Top * SFY
             .Controls(i).width = .Controls(i).width * SFX
             If TypeOf .Controls(i) Is ComboBox Then ' By default when changing width it highlights the text for Style types 0
                .Controls(i).SelLength = 0
            End If
           ElseIf TypeOf .Controls(i) Is Line Then   ' Change line
            .Controls(i).x2 = .Controls(i).x2 * SFX
            .Controls(i).x1 = .Controls(i).x1 * SFX
            .Controls(i).y1 = .Controls(i).y1 * SFY
            .Controls(i).y2 = .Controls(i).y2 * SFY
           Else
             .Controls(i).Move .Controls(i).Left * SFX, .Controls(i).Top * SFY, .Controls(i).width * SFX, .Controls(i).height * SFY
           End If
           ' Be sure to resize and reposition before changing the FontSize
           ' .Controls(i).FontSize = .Controls(i).FontSize * SFFont
        Next i
    End With
      
End Sub

' Kevin Thomas - 24/11/2011
' Replaced the commented out ResizeMe routine below with a new one that allows many forms
' to be maximized at the same time

'Public Sub ResizeMe(inForm As Form)
'
'    Dim ScaleFactorX As Single
'    Dim ScaleFactorY As Single
'
'    On Error Resume Next
'
'    If inForm.WindowState <> vbMinimized Then
'        ScaleFactorX = inForm.width / MyForm.width   ' How much change?
'        ScaleFactorY = inForm.height / MyForm.height
'        Resize_For_Resolution ScaleFactorX, ScaleFactorY, inForm
'        MyForm.height = inForm.height ' Remember the current size
'        MyForm.width = inForm.width
'    End If
'End Sub

Public Sub ResizeMe(inForm As Form)

    Dim ScaleFactorX As Single
    Dim ScaleFactorY As Single
    
    On Error Resume Next
    
    If inForm.WindowState <> vbMinimized Then
        ScaleFactorX = inForm.width / inForm.lFormWidth   ' How much change?
        ScaleFactorY = inForm.height / inForm.lFormHeight
        Resize_For_Resolution ScaleFactorX, ScaleFactorY, inForm
        inForm.lFormHeight = inForm.height
        inForm.lFormWidth = inForm.width
    End If
End Sub

' Kevin Thomas - 24/11/2011
' Replaced the routine InitForm commented below with a new one, allows many forms
' to be maximized at the same time
'Public Sub InitForm(inForm As Form)
'    On Error Resume Next
'    MyForm.height = inForm.height ' Remember the current size
'    MyForm.width = inForm.width
'End Sub

Public Sub InitForm(inForm As Form)
    On Error Resume Next
    
    inForm.lFormHeight = inForm.height ' Remember the current size
    inForm.lFormWidth = inForm.width
End Sub
Public Function fGetDate( _
                    ByVal title As String, _
                    ByVal default As String) As String

    Dim cib         As New clsInputBox
    Dim m           As VbMsgBoxResult
    Dim x           As String
    Dim d           As String
    
    If IsDate(default) Then
        d = default
    Else
        d = Format(Now, gDateFmt)
    End If
    x = ""
    With cib
        .BoxCaption = title
        .BoxPromptText = title
        .BoxDataType = ibxDate
        .ShowDataTypeDescription = False
        .InputBoxValue d, x, m
    End With
    If m <> vbCancel Then
        fGetDate = Format(x, gDateFmt)
    Else
        fGetDate = ""
    End If

End Function
Public Sub AllowOne(ByVal form_title As String)
    Dim Handle As Long
    Dim Ret&

    'Check if another instance of this
    'window exists, if so maximize
    Handle = FindWindow(0&, form_title)
    If Handle <> 0 Then
        If IsWindowVisible(Handle) Then
            Ret& = ShowWindow(Handle, 9)
            Ret& = SFocus(Handle)
        End If
            
        End
    End If
End Sub
Public Function fBasicStr(s As String) As String
    'turns a null terminated string into basic string
    fBasicStr = Left$(s, InStr(s, Chr$(0)) - 1)
End Function
Public Function GetAppName$()
    Dim appstr  As String
    appstr = GetAppPath 'Get applications run path
    If Right$(appstr, 1) <> "\" Then appstr = appstr + "\"
    GetAppName$ = appstr
End Function
Public Function GetWinVer() As String
    Dim Ver         As Long
    Dim WinVer      As Integer
    Ver = GetVersion()
    WinVer = CInt(Ver And &HFFFF&)
    GetWinVer = Format$(WinVer And &HFF) + "." + Format$(CInt(WinVer / 256))
End Function
Public Sub PlaceForm(frm As Form)
Dim posx%, posy%

    'Find center position on form relative to center of screen
    posx% = Int((Screen.width / 4) - (frm.width / 4))
    posy% = Int((Screen.height / 4) - (frm.height / 4))
    
    'If form is bigger than screen position screen in leftmost or topmost postion
    If posx% < 0 Then posx% = 1
    If posy% < 0 Then posy% = 1

    'Position form on screen
    frm.Left = posx%
    frm.Top = posy%

End Sub
Public Function Rounding(inNumber As Currency, inRound As Integer) As Currency
'inNumber - number to round
'inRound - number to round to the nearest

    Dim a       As Long
    Dim ires    As Long
    
    a = (inNumber + (10 - inRound)) Mod 10
    
    If a < 5 Then
        ires = inNumber - a
    Else
        ires = inNumber + a - (a - 5) * 2
    End If
    Rounding = ires
    
End Function
Public Function roundingUP(inNumber As Currency, inRound As Integer) As Currency
    Dim a       As Long
    Dim ires    As Long
    a = inNumber Mod 10
    ires = inNumber + (inRound - a)
    roundingUP = ires
End Function
Public Function validate_time(time As String) As String
'KC added this function for validation of time format
'Input      time    - Format is hh:mm
'Output     string  - contains error message to print


    If InStr(time, ":") = 0 Then
        validate_time = "Colon missing in time format.  "
    ElseIf InStr(time, ":") > 3 Or InStr(time, ":") < 2 Then
        validate_time = "Invalid position of colon in time format.  "
    ElseIf Not IsNumeric(Left$(time, InStr(time, ":") - 1)) Then
        validate_time = "Hours must be numeric.  "
    ElseIf Not IsNumeric(Len(time) - Len(Left$(time, InStr(time, ":")))) Then
        validate_time = "Minutes must be numeric.  "
    ElseIf Len(Left$(time, InStr(time, ":") - 1)) > 2 Then
        validate_time = "Invalid hour.  "
    ElseIf Len(time) - Len(Left$(time, InStr(time, ":"))) > 2 Then
        validate_time = "Invalid minutes.  "
    Else
        validate_time = ""
    End If

End Function
Public Function ATTEMPT( _
                    inRec As Integer, _
                    typeSQL As Integer, _
                    txtSQL As String, _
                    forwardRec As Boolean, _
                    Optional optSupressWarning As Boolean) As Long
    'Def: Opens a Recordset or executes a SQL Transaction
    'Input Parameters
    'inRec: Index of RECSET that you are opening
    'typeSQL: 1 (QUERY); 2 (TRANSACTION)
    'txtSQL: SQL Statement
    'forwardRec: Flag if RECSET can be opened as forward only

Dim k       As Integer
Dim smp     As VB6MousePointer

'Error handling parameters
Dim ENumber As Long
Dim EDesc As String


    On Error GoTo errATTEMPT
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    ATTEMPT = 0
    
    'Timeout = 20 mins
    gDB.CommandTimeout = 1200
    
    'execute SQL statement
    Select Case typeSQL
        Case 1  'database query, open recordset
            If RECSET(inRec).state = adStateOpen Then RECSET(inRec).Close
            If forwardRec = True Then   'If forward only, use forward only cursor
                RECSET(inRec).Open txtSQL$, gDB, adOpenForwardOnly, adLockReadOnly, adCmdText
            Else
                RECSET(inRec).Open txtSQL$, gDB, adOpenStatic, adLockOptimistic, adCmdText
            End If
            If Not (RECSET(inRec).BOF And RECSET(inRec).EOF) Then
                RECSET(inRec).MoveLast
                ATTEMPT = RECSET(inRec).RecordCount     'Attempt = # records in Recordset
                RECSET(inRec).MoveFirst
            End If
        Case 2  'database transaction, use Execute Method of the ADODB.Connection
            ATTEMPT = 0
            Call gDB.Execute(txtSQL, ATTEMPT, adCmdText)
        Case 3  'database stored procedure
            ATTEMPT = 0
            gDB.CommandTimeout = 600
            Call gDB.Execute(txtSQL, , adCmdText)
    End Select
    
ATTEMPT_END:
    SetMousePointer smp
    Exit Function
    
errATTEMPT:
    ENumber = Err.Number
    EDesc = Err.Description
    Ehandler ENumber, EDesc, "Error executing SQL statement."
    
    If ENumber > 0 Then
        ATTEMPT = ENumber * -1
    ElseIf ENumber < 0 Then
        ATTEMPT = ENumber            'return negative number indicating error number
    End If
    
    GoTo ATTEMPT_END

End Function
Public Function ioATTEMPT( _
                    recsetNumber As Long, _
                    ioType As ioAttemptType, _
                    txtSQL As String, _
                    Optional optOpenType As ADODB.CursorTypeEnum, _
                    Optional optLockMode As ADODB.LockTypeEnum, _
                    Optional optReturnRecCount As Boolean) _
                As Long

    Dim k           As Integer
    Dim i           As Long
    Dim errStr      As String
    Dim opTyp       As ADODB.CursorTypeEnum
    Dim lkMode      As ADODB.LockTypeEnum
    Dim nRecs       As Long
    Dim getRecC     As Boolean
    Dim smp         As VB6MousePointer

    smp = GetMousePointer
    On Error GoTo ioATTEMPT_ERR
    
    i = recsetNumber
    lkMode = adLockReadOnly
    opTyp = adOpenStatic
    getRecC = False
    nRecs = 0
    
    If Not IsMissing(optOpenType) Then
        opTyp = optOpenType
    End If
    If Not IsMissing(optLockMode) Then
        lkMode = optLockMode
    End If
    If Not IsMissing(optReturnRecCount) Then
        If opTyp <> adOpenForwardOnly Then getRecC = optReturnRecCount
    End If

    SetMousePointer vb6Hourglass
    
    Select Case ioType
        Case ioQUERY
            With RECSET(i)
                If .state = adStateOpen Then .Close
                .Open txtSQL, gDB, opTyp, lkMode, adCmdText
                If Not (.BOF And .EOF) Then
                    If getRecC Then
                        .MoveLast
                        nRecs = .RecordCount
                        .MoveFirst
                    End If
                End If
            End With
        Case ioTRANSACTION
            gDB.Execute txtSQL, nRecs, adCmdText
        Case ioSTOREDPROC
            gDB.Execute txtSQL, nRecs, adCmdText
    End Select

    GoTo ioATTEMPT_END
    
ioATTEMPT_END:
    On Error Resume Next
    SetMousePointer smp
    ioATTEMPT = nRecs
    Exit Function
    
ioATTEMPT_ERR:
    If Err Then
        errStr = vbCrLf & vbCrLf
        For k = 0 To gDB.Errors.count - 1
            errStr = errStr & gDB.Errors(k) & vbCrLf
        Next k
        Ehandler Err.Number, errStr, "Error performing ioATTEMPT."
        If Err.Number > 0 Then
            nRecs = Err.Number * -1       'return negative number indicating error number
        ElseIf Err.Number < 0 Then
            nRecs = Err.Number            'return negative number indicating error number
        End If
    End If
    GoTo ioATTEMPT_END
    
End Function
Public Sub ChooseItem(box As ComboBox, ByVal compVal As Integer)
    'Def: Selects a Specific Item in a loaded ComboBox
    'Input
    'box: Name of the ComboBox
    'compVal: Value to compare with ItemData Property of the ComboBox
    Dim i As Integer
    
    For i = 0 To box.ListCount - 1
        If box.ItemData(i) = compVal Then
            box.ListIndex = i
            Exit For
        End If
    Next i

End Sub
Public Sub ChooseText(box As ComboBox, ByVal compVal As String)
    'Def: Selects a Specific Item in a loaded ComboBox
    'Input
    'box: Name of the ComboBox
    'compVal: Value to compare with Text Property of the ComboBox
Dim i As Integer

    For i = 0 To box.ListCount - 1
        If StrComp(Trim$(box.List(i)), compVal, 1) = 0 Then
            box.ListIndex = i
            Exit For
        End If
    Next i

End Sub
Public Sub ChooseText_wDash(box As ComboBox, ByVal compVal As String)
    'Def: Selects a Specific Item in a loaded ComboBox
    'Input
    'box: Name of the ComboBox
    'compVal: Value to compare with Text Left of a Dash
Dim i As Integer

    For i = 0 To box.ListCount - 1
        If InStr(box.List(i), "-") > 0 Then
            If StrComp(Trim$(Left$(box.List(i), InStr(box.List(i), "-") - 1)), compVal, 1) = 0 Then
                box.ListIndex = i
                Exit For
            End If
        End If
    Next i
    
    'Clear the text of control
    If box.ListIndex < 0 Then
        'Text property is read-only for drop-down lists
        If box.Style <> 2 Then
            box.Text = ""
        End If
    End If
    
End Sub
' dc-mod #1541
Public Sub ChooseText_wTourId(box As ComboBox, ByVal compVal As String)
    'Def: Selects a Specific Item in a loaded ComboBox
    'Input
    'box: Name of the ComboBox
    'compVal: Value to compare with Text Property of the ComboBox
Dim txtSQL$
Dim i As Integer
Dim s As Boolean

    For i = 0 To box.ListCount - 1
        txtSQL = "SELECT DISTINCT group_desc FROM dbo.tour (nolock) WHERE tour_id = " & box.ItemData(i) & " AND package_id > 0 and convert(datetime, group_desc) between getdate() and dateadd(month, 6, getdate())"
        If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
            box.ListIndex = i
            s = True
            Exit For
        End If
    Next i
    
    If s = False Then
        box.ListIndex = 0
    End If
End Sub
' end
Public Function ChooseText_Partial(box As ComboBox, ByVal compVal As String) As Boolean
    '**************************************************************************
    'pgh 21.03.2006
    'Purpose:   Selects the first Item in a loaded ComboBox where the
    '           item starts with the value to compare against.
    'Inputs:    box: The ComboBox Object
    '           compVal: Value to compare with start of Text Property
    '           of the ComboBox
    'Returns:   Boolean, True for found a value or False for failed to find value
    '**************************************************************************
Dim i As Integer
    
    For i = 0 To box.ListCount - 1
        If StrComp(Left(box.List(i), Len(compVal)), compVal, 1) = 0 Then
            box.ListIndex = i
            ChooseText_Partial = True
            Exit Function
        End If
    Next i
    ChooseText_Partial = False

End Function

Public Function Max(intValue1 As Integer, intValue2 As Integer)
    '**************************************************************************
    'pgh 26.06.2006
    'Purpose:   Returns the maximum of two Inetegers
    'Inputs:    intValue1, intValue2: Two Integers to compare
    '**************************************************************************
    If intValue1 > intValue2 Then
        Max = intValue1
    Else
        Max = intValue2
    End If
End Function

Public Function Min(intValue1 As Integer, intValue2 As Integer)
    '**************************************************************************
    'pgh 2.10.2006
    'Purpose:   Returns the minimum of two Inetegers
    'Inputs:    intValue1, intValue2: Two Integers to compare
    '**************************************************************************
    If intValue1 < intValue2 Then
        Min = intValue1
    Else
        Min = intValue2
    End If
End Function

Public Sub ResizeGridCols(grd As Variant, intOffset As Integer, intMinWidth As Integer, ParamArray arrFixed() As Variant)
    '**************************************************************************
    'pgh 26.06.2006
    'Purpose:   Resizes the columns in a grid to fill the entire width.
    'Inputs:    grd: The MSFlexGrid or MSHFlexGrid object.
    '           intOffset: The gap to leave at the end of the columns,
    '           if you don't leave a gap then the horizontal scrollbars may appear.
    '           intMinWidth: The minimum width the columns can be.
    '           arrFixed: An array of the col numbers which shouldn't be
    '           resized. i.e. Are fixed width. You can pass these numbers
    '           in directly without having to create an array first.
    '           e.g. ResizeGridCols(grd, 100, 100, 1, 2, 3, 4, 5, 6...)
    '**************************************************************************
    Dim intFixedWidth As Integer
    Dim intFreeWidth As Integer
    Dim intFixedCols As Integer
    Dim i As Integer
    Dim arrResize() As Integer

    'If TypeOf grd Is MSHFlexGrid Or TypeOf grd Is MSFlexGrid Then
    ReDim arrResize(grd.Cols)
    
    For i = LBound(arrFixed) To UBound(arrFixed)
        If grd.Cols > arrFixed(i) Then
            If grd.ColWidth(arrFixed(i)) > 0 Then
                intFixedWidth = intFixedWidth + grd.ColWidth(arrFixed(i))
            End If
            arrResize(arrFixed(i)) = 1
            intFixedCols = intFixedCols + 1
        End If
    Next i
    If grd.Cols - intFixedCols > 0 Then
        intFreeWidth = Int((grd.width - (intFixedWidth + intOffset)) / (grd.Cols - intFixedCols))
    End If
    If intMinWidth > intFreeWidth Then
        intFreeWidth = intMinWidth
    End If
    For i = 0 To grd.Cols - 1
        If arrResize(i) <> 1 Then
            grd.ColWidth(i) = intFreeWidth
        End If
    Next i
    'End If
End Sub
Public Sub CLEARGrid(grd As MSFlexGrid, clp$)
    'Def: Clears the Contents of the Cells in a MSFlexGrid
    'Input
    'grd: Name of the MSFlexGrid
    'clp$: Tab Delimited String used as a header string
Dim i As Integer
    On Error Resume Next
    grd.clear
    
    'Paste Headers into row 0
    grd.row = 0
    grd.rowsel = grd.Rows - 1
    grd.col = grd.FixedCols
    grd.ColSel = grd.Cols - 1
    grd.clip = clp$
    
    'Clear RowData property
    For i = 0 To grd.Rows - 1
        grd.RowData(i) = 0
    Next i
    
    'position on the first non-fixed cell
    grd.ColSel = grd.FixedCols
    grd.rowsel = grd.FixedRows
    
End Sub
Public Sub CLEARHGrid(grd As MSHFlexGrid, clp$)
    'Def: Clears the Contents of the Cells in a MSFlexGrid
    'Input
    'grd: Name of the MSFlexGrid
    'clp$: Tab Delimited String used as a header string
Dim i As Integer

    grd.clear
    
    'Paste Headers into row 0
    grd.row = 0
    grd.rowsel = grd.Rows - 1
    grd.col = grd.FixedCols
    grd.ColSel = grd.Cols - 1
    grd.clip = clp$
    
    'Clear RowData property
    For i = 0 To grd.Rows - 1
        grd.RowData(i) = 0
    Next i
    
    'position on the first non-fixed cell
    grd.ColSel = grd.FixedCols
    grd.rowsel = grd.FixedRows
    
End Sub
Public Sub CloseDB()
Dim i As Integer
    If Not (gDB Is Nothing) Then
        For i = 0 To UBound(RECSET)
            Set RECSET(i) = Nothing
        Next i
        gDB.Close
    End If
End Sub
Public Function FixPhone(ByVal inTxt$) As String
    'Def: Eliminates '-' and ' ' from a phone #
    'Input
    'inTxtx: Phone number
    'Return Value - phone # as string

Dim done As Integer
Dim Pos%
Dim startat As Integer
Dim tmpstr$

    done = False
    startat = 1
    tmpstr$ = inTxt$
    Do Until done
        Pos% = InStr(startat, tmpstr$, "-")
        If Pos% > 0 Then
            tmpstr$ = Left$(tmpstr$, Pos% - 1) & mId(tmpstr$, Pos% + 1)
            startat = Pos% + 1
        Else
            Pos% = InStr(startat, tmpstr$, " ")
            If Pos% > 0 Then
                tmpstr$ = Left$(tmpstr$, Pos% - 1) & mId(tmpstr$, Pos% + 1)
                startat = Pos% + 1
            Else
                done = True
            End If
        End If
    Loop
    
    FixPhone = tmpstr$

End Function
Public Function FixQuote(ByVal inTxt$) As String
    'Def: check string for quotes and change them to double quotes
    'Input
    'inTxt: String to be evaluated
    'Return Value - string without single quotes
Dim done As Integer
Dim Pos%
Dim startat As Integer
Dim tmpstr$

    done = False
    startat = 1
    tmpstr$ = inTxt$
    Do Until done
        Pos% = InStr(startat, tmpstr$, "'")
        If Pos% > 0 Then
            tmpstr$ = Left$(tmpstr$, Pos%) & "'" & mId(tmpstr$, Pos% + 1)
            startat = Pos% + 2
        Else
            done = True
        End If
    Loop

    'output final string
    FixQuote = tmpstr$

End Function
Public Function GetId(grpName As String) As Long
    'Def:   Returns Primary Key for a given table and
    '       increments the Key by 1
    'Input
    'inTxt: Group Name (does not have to be = table name)
    'Return Value - PK
Dim cmd As New ADODB.Command
Dim param1 As New ADODB.Parameter
Dim param2 As New ADODB.Parameter

On Error GoTo DB_ERR

With cmd
    .CommandText = "usp_max_id"
    .CommandType = adCmdStoredProc
    .ActiveConnection = gDB
    
    Set param1 = .CreateParameter("group_name", adVarChar, adParamInput, 50, UCase(grpName))
    .Parameters.Append param1
    
    Set param2 = .CreateParameter("id", adInteger, adParamOutput)
    .Parameters.Append param2
    
    .Execute Options:=adExecuteNoRecords
    
    GetId = param2.Value
    
    Set .ActiveConnection = Nothing
End With

DB_END:
    On Error Resume Next
    Set cmd.ActiveConnection = Nothing
    Set param1 = Nothing
    Set param2 = Nothing
    Set cmd = Nothing
    Exit Function
DB_ERR:
    GetId = 0
    MsgBox "Error in GetID Function", vbExclamation, GetAppTitle
    
    GoTo DB_END
    
End Function
Public Sub LoadBox2(box As Control, recsetPtr As Recordset, ByVal sel As Integer)
    'Def:       Moves through the current recordset passed in
    '           and Loads a ListBox or ComboBox
    'Input
    'box:       Name of the ListBox or ComboBox
    'recsetPtr: Pointer to current recordset
    'sel:       Default Index on the Box, use -1 if no default value should be set

    box.clear

    Do While Not recsetPtr.EOF
        box.AddItem recsetPtr.fields(1).Value
        box.ItemData(box.NewIndex) = recsetPtr.fields(0).Value
        recsetPtr.MoveNext
    Loop

    If box.ListCount > 1 Then
        box.ListIndex = sel
    Else
        box.ListIndex = 0
    End If

End Sub
Public Sub LoadBox_wText2(box As Control, recsetPtr As Recordset, ByVal sel As Integer, ByVal Txt$)
    'Def:       Moves through the current recordset passed in
    '           and Loads a ListBox or ComboBox
    'Input
    'box:       Name of the ListBox or ComboBox
    'recsetPtr: Pointer to current recordset
    'sel:       Default Index on the Box, use -1 if no default value should be set
    'txt$:      String to be added to the beginning of the box.  Ex: [None], [All]
    '           ItemData is always = 0
    
'*** NOTE ***'
' If the number of the recordset in this procedure changes from "4"
' then all ODYSSEY applications must be searched for the code :
'   "Set RECSET(4) = RECSET(4).NextRecordset"
' If this code is found then change the number to reflect the change.
'************'
    
    box.clear
    
    'load none/all option
    box.AddItem Txt$
    box.ItemData(box.NewIndex) = 0
    
    Do While Not recsetPtr.EOF
        box.AddItem recsetPtr.fields(1).Value
        box.ItemData(box.NewIndex) = recsetPtr.fields(0).Value
        recsetPtr.MoveNext
    Loop
    
    If box.ListCount > 1 Then
        box.ListIndex = sel
    Else
        box.ListIndex = 0
    End If

End Sub
Public Sub LoadBox(box As Control, ByVal txtSQL As String, ByVal sel As Integer)
    'Def:       Opens a Recordset and Loads a ListBox or ComboBox
    'Input
    'box:       Name of the ListBox or ComboBox
    'txtSQL:    SQL String - 1st field is the numeric identifier and is LoadVBForm into the ItemData property
    '                        2nd field is the string loaded into the List property
    'sel:       Default Index on the Box, use -1 if no default value should be set

'*** NOTE ***'
' If the number of the recordset in this procedure changes from "4"
' then all ODYSSEY applications must be searched for the code :
'   "Set RECSET(4) = RECSET(4).NextRecordset"
' If this code is found then change the number to reflect the change.
'************'

Dim rval&
    box.clear
    rval& = ioATTEMPT(4, ioQUERY, txtSQL, adOpenForwardOnly, adLockReadOnly)
    
    If rval& >= 0 Then  'if data retrieved, LoadVBForm data
        Do Until RECSET(4).EOF
            box.AddItem RECSET(4).fields(1).Value
            box.ItemData(box.NewIndex) = RECSET(4).fields(0).Value
            RECSET(4).MoveNext
        Loop

        If box.ListCount > 1 Then
            box.ListIndex = sel
        Else
            If box.ListCount > 0 Then box.ListIndex = 0
        End If
    
    End If

End Sub
Public Sub LoadBox_wText(box As Control, ByVal txtSQL As String, ByVal sel As Integer, ByVal Txt$)
    'Def:       Opens a Recordset and Loads a ListBox or ComboBox with Default Text and Value
    'Input
    'box:       Name of the ListBox or ComboBox
    'txtSQL:    SQL String - 1st field is the numeric identifier and is LoadVBForm into the ItemData property
    '                        2nd field is the string loaded into the List property
    'sel:       Default Index on the Box, use -1 if no default value should be set
    'txt$:      String to be added to the beginning of the box.  Ex: [None], [All]
    '           ItemData is always = 0
    
'*** NOTE ***'
' If the number of the recordset in this procedure changes from "4"
' then all ODYSSEY applications must be searched for the code :
'   "Set RECSET(4) = RECSET(4).NextRecordset"
' If this code is found then change the number to reflect the change.
'************'
    
Dim rval&
    box.clear
    
    'load none option
    box.AddItem Txt$
    box.ItemData(box.NewIndex) = 0
    rval& = ioATTEMPT(4, ioQUERY, txtSQL$, adOpenForwardOnly, adLockReadOnly)
    
    If rval& >= 0 Then  'if data retrieved, LoadVBForm data
        Do Until RECSET(4).EOF
            box.AddItem RECSET(4).fields(1).Value
            box.ItemData(box.NewIndex) = RECSET(4).fields(0).Value
            RECSET(4).MoveNext
        Loop
    End If
    
    If box.ListCount > 1 Then
        box.ListIndex = sel
    Else
        box.ListIndex = 0
    End If

End Sub

Public Function LoadGrid(grd As MSFlexGrid, ByVal txtSQL As String, clp$) As Long
    'Def:       Opens a Recordset and Loads a MSFlexGrid
    'Input
    'grd:       Name of the MSFlexGrid
    'txtSQL:    SQL String - 1st field is the numeric identifier and is LoadVBForm into the RowData property
    '                        All remaining fields are treated as columns and will appear on the Grid
    'clp$:      Default Index on the Box, use -1 if no default value should be set
    'Return:    # of Records in Recordset
    
Dim i As Integer
Dim j As Integer
Dim rcds&
    
    On Error GoTo LG_ERR
    Call CLEARGrid(grd, clp$)
    rcds& = ATTEMPT(4, ioQUERY, txtSQL, False)
    If rcds& < 1 Then GoTo errLG
    
    'resize grid rows
    grd.Rows = rcds& + 1
    
    'load grid, the first value is an ID and entered into to RowData Property
    j = grd.FixedRows
    Do Until RECSET(4).EOF      'Each record in the recordset represents a Row in the Grid
        If Not vb6IsNull(RECSET(4).fields(0).Value) Then
            grd.RowData(j) = RECSET(4).fields(0).Value
        Else
            grd.RowData(j) = 0
        End If
        'Column Index = 0 is always skipped
        For i = 1 To RECSET(4).fields.count - 1         'Each field in the recordset represents a Col in the Grid
            If Not vb6IsNull(RECSET(4).fields(i).Value) Then
                If RECSET(4).fields(i).Type = adDBTimeStamp Then
                    grd.TextMatrix(j, i) = Format(RECSET(4).fields(i).Value, gDateFmt)
                ElseIf RECSET(4).fields(i).Type = adCurrency Then
                    grd.TextMatrix(j, i) = Format(RECSET(4).fields(i).Value, "###0.00;-###0.00")
                'ElseIf IsNumeric(RECSET(4).fields(i).Value) Then
                '    grd.TextMatrix(j, i) = RECSET(4).fields(i).Value
                Else
                    grd.TextMatrix(j, i) = RECSET(4).fields(i).Value
                End If
            Else
                grd.TextMatrix(j, i) = ""
            End If
        Next i
        RECSET(4).MoveNext
        j = j + 1
    Loop

errLG:
    If grd.FixedRows > 0 Then   'kc 23/7/01
        'display first row
        grd.TopRow = 1
    
        'make first data cell the active cell
        grd.row = 1
        grd.col = 1
    Else                        'kc 23/7/01 allow for grids with no fixed rows
        'display first row      'kc 23/7/01
        grd.TopRow = 0          'kc 23/7/01
    
        'make first data cell the active cell   'kc 23/7/01
        grd.row = 0             'kc 23/7/01
        grd.col = 0             'kc 23/7/01
    End If
    LoadGrid = rcds&   'return value to caller
    
LG_END:
    Exit Function
LG_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LG_END
End Function
Public Function LoadHGrid(grd As MSHFlexGrid, ByVal txtSQL As String, clp$) As Long
    'Def:       Opens a Recordset and Loads a MSHFlexGrid
    'Input
    'grd:       Name of the MSHFlexGrid
    'txtSQL:    SQL String - 1st field is the numeric identifier and is LoadVBForm into the RowData property
    '                        All remaining fields are treated as columns and will appear on the Grid
    'clp$:      Default Index on the Box, use -1 if no default value should be set
    'Return:    # of Records in Recordset
    
Dim i As Integer
Dim j As Integer
Dim rcds&
    Call CLEARHGrid(grd, clp$)
    rcds& = ioATTEMPT(4, ioQUERY, txtSQL, adOpenStatic, adLockReadOnly, True)
    If rcds& <= 0 Then
        GoTo errLG
    End If
    
    'resize grid rows
    grd.Rows = rcds& + 1
    
    'load grid, the first value is an ID and entered into to RowData Property
    j = grd.FixedRows
    Do Until RECSET(4).EOF      'Each record in the recordset represents a Row in the Grid
        If Not vb6IsNull(RECSET(4).fields(0).Value) Then
            grd.RowData(j) = RECSET(4).fields(0).Value
        Else
            grd.RowData(j) = 0
        End If
        'Column Index = 0 is always skipped
        For i = 1 To RECSET(4).fields.count - 1         'Each field in the recordset represents a Col in the Grid
            If Not vb6IsNull(RECSET(4).fields(i).Value) Then
                If RECSET(4).fields(i).Type = adDBTimeStamp Then
                    grd.TextMatrix(j, i) = Format(RECSET(4).fields(i).Value, gDateFmt)
                ElseIf RECSET(4).fields(i).Type = adCurrency Then
                    grd.TextMatrix(j, i) = Format(RECSET(4).fields(i).Value, "###0.00;-###0.00")
                ElseIf IsNumeric(RECSET(4).fields(i).Value) Then
                    grd.TextMatrix(j, i) = RECSET(4).fields(i).Value
                Else
                    grd.TextMatrix(j, i) = RECSET(4).fields(i).Value
                End If
            Else
                grd.TextMatrix(j, i) = ""
            End If
        Next i
        RECSET(4).MoveNext
        j = j + 1
    Loop
    'grd.Redraw = True

errLG:
    If grd.FixedRows > 0 Then   'kc 23/7/01
        'display first row
        grd.TopRow = 1
    
        'make first data cell the active cell
        grd.row = 1
        grd.col = 1
    Else                        'kc 23/7/01 allow for grids with no fixed rows
        'display first row      'kc 23/7/01
        grd.TopRow = 0          'kc 23/7/01
    
        'make first data cell the active cell   'kc 23/7/01
        grd.row = 0             'kc 23/7/01
        grd.col = 0             'kc 23/7/01
    End If
    LoadHGrid = rcds&   'return value to caller
    Exit Function

End Function
Public Sub OpenDB(db As String, typeCnct As Integer, _
            usr As String, pwd As String)
Dim rval&
Dim txtSQL$
Dim stmt$
Dim i As Integer
Dim smp As VB6MousePointer
Dim rcds&

    smp = GetMousePointer
    
    SetMousePointer vb6Hourglass
    
    gCONNECTED = True
    
    For i = 0 To UBound(RECSET) - 1
        Set RECSET(i) = New ADODB.Recordset
    Next i
        
    If typeCnct <> 1 Then
        stmt$ = db & ";UID=" & gOdysseyGuestLogin & ";PWD=" & gOdysseyGuestPassword & ";App=" & FixQuote(usr) & "'**OdysseyAdmin;persist security info=TRUE"
    
        'Connection statement used for crystal reports
        gCONSTMT = stmt$
        On Error GoTo DbOpnErr
        Set gDB = New ADODB.Connection
        With gDB
            .ConnectionString = stmt$
            .CursorLocation = adUseClient
            .Open
            .CommandTimeout = 180
        End With

        'Determine if user can connext, AND retrieve Odyssey encryption phrase for passwords
        txtSQL$ = "SELECT users.usr_id, isnull(EncryptionTable.EncryptionPhrase, '') as EncryptionPhrase " & _
                    " FROM dbo.users (nolock) " & _
                    " CROSS JOIN (select isnull(EncryptionTable.EncryptionPhrase, '') as EncryptionPhrase FROM dbo.EncryptionTable (nolock) WHERE id = 1) as EncryptionTable " & _
                    " WHERE usr_id = '" & FixQuote(usr) & _
                    "' AND convert(varchar(20), DecryptByPassPhrase(EncryptionTable.EncryptionPhrase, users.odyssey_password)) = '" & Trim$(pwd) & "' AND users.disabled = 0"
        rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
        If rcds& > 0 Then
            gCONNECTED = True
            gPasswordEncryptionPhrase = RECSET(0)("EncryptionPhrase")
        Else
            gCONNECTED = False
            gPasswordEncryptionPhrase = "nothing"
            For i = 0 To UBound(RECSET) - 1
                Set RECSET(i) = Nothing
            Next i
        End If
        gDB.Close
    End If
    
    If gCONNECTED = True Then
    
        If typeCnct = 1 Then    'Connect using trusted connection/WINNT connection
            stmt$ = db & ";UID=;PWD=;Trusted=TRUE;App=" & FixQuote(usr) & "'**OdysseyAdminWarehouse;persist security info=TRUE"
        Else
            stmt$ = db & ";UID=" & gOdysseyStandardLogin & ";PWD=" & gOdysseyStandardPassword & ";App=" & FixQuote(usr) & "'**OdysseyAdmin;persist security info=TRUE"
        End If
        'Connection statement used for crystal reports
        gCONSTMT = stmt$
        SetMousePointer vb6Hourglass
        On Error GoTo DbOpnErr
        Set gDB = New ADODB.Connection
        With gDB
            .ConnectionString = stmt$
            .CursorLocation = adUseClient
            .Open
            .CommandTimeout = 180
        End With
        
        ' APP-3331 - Inventory Status Reports not working when user login has an apostrophe in their name
        ' Ends up having double 's
        'gUSRID = LCase$(FixQuote(usr))
        
        'validate user
        txtSQL$ = "select system_user"
        If ioATTEMPT(0, QUERY, txtSQL$, adOpenForwardOnly, adLockReadOnly) >= 0 Then
            If InStr(RECSET(0).fields(0).Value, "\") > 0 Then   'By default, SQL Server returns the Domain\User when 'SELECT SYSTEM_USER' is called, pull only the text to the right of the /
                gUSRID = LCase$(Right$(RECSET(0).fields(0).Value, Len(RECSET(0).fields(0).Value) - InStr(RECSET(0).fields(0).Value, "\")))
            End If
            
            txtSQL$ = "SELECT USR_name, secure_code, users.company_code, " & _
                "users.office_id, users.department_id, " & _
                "currency_code,users.usr_e_mail, users.usr_uid " & _
                "FROM dbo.users LEFT JOIN dbo.company ON " & _
                "users.company_code = company.company_code " & _
                "WHERE USR_id = '" & FixQuote(usr) & "'"
            If ioATTEMPT(0, ioQUERY, txtSQL$, adOpenForwardOnly, adLockReadOnly) > -1 Then
                gCONNECTED = True
                gUSRName = RECSET(0).fields(0).Value
                gUSRPassword = Trim$(pwd)
                gEmail = Trim$(NullToS(RECSET(0)("usr_e_mail")))
                gCoID = RECSET(0)("company_code")
                gOffID = RECSET(0)("office_id")
                gDeptID = RECSET(0)("department_id")
                gSecureCode = RECSET(0)("secure_code")
                gCurr = Format(RECSET(0)("currency_code"))
                gDBName = gDB.DefaultDatabase
                gUsrUid = RECSET(0)("usr_uid")
            Else
                gDB.Close
                gCONNECTED = False
            End If
        Else
            gDB.Close
            gCONNECTED = False
        End If
    End If
    
    SetMousePointer smp
    Exit Sub
 
DbOpnErr:
    If Err = 3059 Then
        Call MsgBox("Open Database Operation Cancelled.", vbExclamation, GetAppTitle)
    Else
        Ehandler Err.Number, Err.Description, "Error opening database."
    End If
    
    gCONNECTED = False
    SetMousePointer smp
    Exit Sub
 
End Sub
Public Function ValidDate(fld As String) As String

    Dim done As Boolean

    done = False
    If Len(Trim$(fld)) > 0 Then
        If IsDate(fld) Then ' Test for valid date.
            ValidDate = Format(CDate(fld), gDateFmt)   're-format
            done = True
        ElseIf Len(Trim$(fld)) = 6 Then ' Test for mmddyy format
            If IsDate(Left$(fld, 2) & "/" & mId(fld, 3, 2) & "/" & Right$(fld, 2)) Then
                ValidDate = Format(Left$(fld, 2) & "/" & mId(fld, 3, 2) & "/" & Right$(fld, 2), gDateFmt)   're-format
                done = True
            End If
        Else
            Call MsgBox(fld & " is an invalid date.", vbOKOnly, "Note ")
        End If
    End If

End Function
Public Sub LoadAccountingDefaults()

Dim txtSQL          As String
Dim acctDefault()   As String

    txtSQL = "SELECT acct_defaults " & _
        "FROM users WHERE usr_id = '" & _
        FixQuote(Trim(gUSRID)) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        'If user has defaults setup
        If Trim(RECSET(0)("acct_defaults")) > "" Then
            'Create an array of the entries
            acctDefault = Split(Trim(RECSET(0)("acct_defaults")), ",")
            If UBound(acctDefault) = 16 Then
    
                'NB : MUST BE IN THIS ORDER.
                'ADD NEW VALUES TO THE END
                gARJour = NullToS(acctDefault(0))
                gARPayment = NullToS(acctDefault(1))
                gARResNot = NullToS(acctDefault(2))
                gARSupRef = NullToS(acctDefault(3))
                gAROpen = NullToS(acctDefault(4))
                gAPJour = NullToS(acctDefault(5))
                gAPCostBM = NullToS(acctDefault(6))
                gAPCostAM = NullToS(acctDefault(7))
                gAPRefund = NullToS(acctDefault(8))
                gAPResNot = NullToS(acctDefault(9))
                gDSBJour = NullToS(acctDefault(10))
                gDSBCost = NullToS(acctDefault(11))
                gDSBRefund = NullToS(acctDefault(12))
                gDSBOpen = NullToS(acctDefault(13))
                gARCurr = NullToS(acctDefault(14))
                gAPCurr = NullToS(acctDefault(15))
                gDSBCurr = NullToS(acctDefault(16))
            End If
        Else
            gARJour = ""
            gARPayment = ""
            gAROpen = ""
            gARResNot = ""
            gARSupRef = ""
            gAPJour = ""
            gAPCostBM = ""
            gAPCostAM = ""
            gAPRefund = ""
            gAPResNot = ""
            gDSBJour = ""
            gDSBCost = ""
            gDSBRefund = ""
            gDSBOpen = ""
            gARCurr = ""
            gAPCurr = ""
            gDSBCurr = ""
        End If
    End If
End Sub
Public Function ValidatePassword(oldPassword As String, newPassword As String, confirmPassword As String) As Boolean

    Dim pwd             As String
    Dim pwL             As Long
    Dim digitCount      As Long
    Dim charCount       As Long
    Dim i               As Long
    Dim lChar           As String
    Dim cp              As Boolean
    Dim osp             As VB6MousePointer
    Dim txtSQL          As String
    Dim intPosition     As Integer
    
    cp = True
    pwd = Trim$(UCase$(NullToS(newPassword)))
    pwL = Len(pwd)
    osp = GetMousePointer
    gNewPassword = ""
    
    If pwL < 10 Or pwL > 15 Then GoTo CPWD_BAD_FORMAT
    If oldPassword <> "" Then
        If pwd = UCase$(Trim$(oldPassword)) Then GoTo CPWD_SAME_PWD
    End If
    
    digitCount = 0
    charCount = 0
    i = 1
    Do Until i > pwL
        'Get ascii value of character
        lChar = mId(pwd, i, 1)
        'Only allow printable characters within password
        If (Asc(lChar) < 48) _
            Or (Asc(lChar) > 122) _
            Or (Asc(lChar) > 57 And Asc(lChar) < 65) _
            Or (Asc(lChar) > 90 And Asc(lChar) < 97) Then
            MsgBox "Password contains invalid characters. " & _
                "Try Again.", vbExclamation, GetAppTitle
            cp = False
            i = pwL + 1
        End If
        'Count the number of digit charcters
        If Asc(lChar) >= 48 And Asc(lChar) <= 57 Then
            digitCount = digitCount + 1
        End If
        'Count the number of charcters
        If (Asc(lChar) >= 65 And Asc(lChar) <= 90) Or (Asc(lChar) >= 97 And Asc(lChar) <= 122) Then
            charCount = charCount + 1
        End If
        i = i + 1
    Loop
    If Not cp Then GoTo CPWD_END

    'Password must contain at least 2 characters & 2 digits
    If digitCount >= 2 And charCount >= 2 Then
        If oldPassword <> "" Then
            If newPassword <> confirmPassword Then
                MsgBox "You did not enter the same password " & _
                    "on confirmation.", vbExclamation, GetAppTitle
                cp = False
            End If
        End If
    Else
        GoTo CPWD_BAD_FORMAT
    End If
    
    'Password cannot contain the word - password or the default password
    intPosition = InStr(1, UCase(Trim(newPassword)), "PASSWORD")
    If intPosition <> 0 Or UCase(Trim(newPassword)) = UCase(gDefaultPassword) Then
        GoTo CPWD_BAD_FORMAT
    End If
        
    GoTo CPWD_END
    
CPWD_END:
    ValidatePassword = cp
    Exit Function
CPWD_BAD_FORMAT:
    MsgBox "Password does not conform to the " & _
        "appropriate criteria." & vbCrLf & passwordRules, _
        vbExclamation, GetAppTitle
    cp = False
    GoTo CPWD_END
CPWD_BAD_FORMAT2:
    MsgBox "Password cannot contain the word password", vbExclamation, GetAppTitle
    cp = False
    GoTo CPWD_END
CPWD_SAME_PWD:
    MsgBox "Password cannot be the same as the previous password.", _
            vbExclamation, GetAppTitle
    cp = False
    GoTo CPWD_END
End Function


Public Function ExportToExcel(RECSET As ADODB.Recordset)

' This function will export a recordset into an excel spreadsheet.

Dim gExcelApp As Object
Dim rw As Integer
Dim cl As Integer
Dim f As ADODB.Field

    SetMousePointer vb6Hourglass

    On Error Resume Next

    DoEvents
    
    Set gExcelApp = Nothing
    
    Set gExcelApp = CreateObject("Excel.Application")
    
    gExcelApp.Visible = False
    
    gExcelApp.Workbooks.Add

    rw = 1
    With RECSET
        cl = 1
        If Not .EOF Then
            For Each f In .fields
                gExcelApp.Cells(rw, cl).Value = f.Name
                cl = cl + 1
            Next
            rw = rw + 1
        End If
        Do Until .EOF
            cl = 1
            For Each f In .fields
                gExcelApp.Cells(rw, cl).Value = CStr(NullToS(f.Value))
                gExcelApp.Cells(rw, cl).HorizontalAlignment = xlLeft
                cl = cl + 1
            Next
            .MoveNext
            rw = rw + 1
        Loop
    End With
    
    gExcelApp.Visible = True
    
    gExcelApp.WindowState = xlMinimized
    
    Set gExcelApp = Nothing
    
    MsgBox "Loading of Excel spreadsheet completed.", vbInformation, GetAppTitle
    
    On Error GoTo 0
    
End Function

Public Function ValidateEntirePackage(package_id As Long) As Boolean

' This function validates the complete package to see if the Package Upgrade Option is valid.
' If it is not valid for any reason, it will be removed from the header record.

Dim sSQL            As String
Dim iStartDay       As Integer
Dim bHasCruiseRail  As Boolean
Dim lContract       As Long
Dim iGroup          As Integer
Dim iStartDaySub    As Integer

    ValidateEntirePackage = True
        
    iGroup = 0
    iStartDay = 0 ' Initalise the start day
    
    bHasCruiseRail = False
    
    ' Get all the sub packages for this package, we only want option packages
    sSQL = "select * from package_detail_supplier_view2 where package_ID = " & package_id & " and contract_id <> 0 and supplier_id = 0 and item_type in ('S', 'D', 'O')"
    
    If ATTEMPT(2, QUERY, sSQL, False) > 0 Then
        RECSET(2).MoveFirst
        Do Until RECSET(2).EOF = True
            lContract = 0 ' Initalise the contract number
            
            ' Are there any cruises or rail items, if not the package upgrade group is invalid
            sSQL = "select distinct package_id, start_day, supplier_type, contract_id, start_day from package_detail_supplier_view2 where package_ID = " & RECSET(2)("contract_id") & " and supplier_type in (10, 12)"
            If ATTEMPT(3, QUERY, sSQL, False) > 0 Then
                RECSET(3).MoveFirst
                    bHasCruiseRail = True
                    iStartDaySub = 0
                    If iGroup = 0 Then iGroup = RECSET(2)("link_group")
                    If iGroup <> RECSET(2)("link_group") Then
                        ' Another optional item is here but with a different link group
                        ValidateEntirePackage = False
                        Exit Function
                    End If
                    ' Make sure the contract does not changes
                    If lContract = 0 Then lContract = RECSET(3)("contract_id")
                    ' If there are more than one sub package, they must all start on the same day
                    If iStartDay = 0 Then iStartDay = RECSET(2)("start_day")
                    ' Do we start on the same day?
                    If iStartDay <> RECSET(2)("start_day") Then
                        ' Starts on a different day, not valid
                        ValidateEntirePackage = False
                        Exit Function
                    End If
                    Do Until RECSET(3).EOF = True
                        If iStartDaySub = 0 Then iStartDaySub = RECSET(3)("start_day")
                        ' Has the contract changed
                        If lContract <> RECSET(3)("contract_id") Then
                            ' If it is on the same day its fine
                            If iStartDaySub <> RECSET(3)("start_day") Then
                                ValidateEntirePackage = False
                                Exit Function
                            End If
                        End If

                        RECSET(3).MoveNext
                    Loop
                'End If
            Else
                'ValidateEntirePackage = False
            End If
            RECSET(2).MoveNext
        Loop
    Else
        ValidateEntirePackage = False
    End If

    If bHasCruiseRail = False Then ValidateEntirePackage = False
    
End Function

Public Sub ValidateGroupNumbers(package_id As Long, ByRef sError As String)

' APP-392 Packages - Show Grp no. in colour and do not allow duplications on saving (KT 10/7/14)
' To avoid duplication of group ids in an Odyssey main package (not packages where the package type = Sub-Package see figure 3),
' add a check when clicking on Save Layout (see figure 2) to look for any duplication of group numbers
' added to a layout item or sub-package added to the main package.

Dim sSQL                        As String
Dim aDates(1 To 100, 1 To 2)    As Date
Dim aLinkGroups()               As Integer
Dim iLoop                       As Integer
Dim iLoop2                      As Integer
   
    ' Get all the option packages packages for this package
    ' APP-392 KT 5/9/14
    ' Check if there are any date cross overs with each link group, get a list of all the link_groups
    sError = ""
    ' Build an array of link groups
    sSQL = "select distinct link_group, count(link_group) as Number from package_detail_supplier_view2 where package_ID = " & package_id
    sSQL = sSQL & " and sub_package_id = 0 and link_group <> 0 and supplier_id = 0 group by link_group Having count(link_group) > 1"
    If ATTEMPT(2, QUERY, sSQL, False) > 0 Then
        RECSET(2).MoveFirst
        iLoop2 = 1
        Do Until RECSET(2).EOF = True
            ReDim Preserve aLinkGroups(iLoop2)
            aLinkGroups(iLoop2) = RECSET(2)("link_group")
            iLoop2 = iLoop2 + 1
            RECSET(2).MoveNext
        Loop
        For iLoop2 = 1 To UBound(aLinkGroups)
            sSQL = "select start_date, end_date from package_detail_supplier_view2 where package_ID = " & package_id
            sSQL = sSQL & " and sub_package_id = 0 and supplier_id = 0 and Link_group = " & aLinkGroups(iLoop2) & " order by start_date, end_date"
            If ATTEMPT(2, QUERY, sSQL, False) > 0 Then
                If RECSET(2).RecordCount > 1 Then ' More than one set of date ranges for this link group, check if they clash
                    ' Clear the array, I am using the dummy date "2 Jan 1900" to indicate an empty slot because a default date of "31 Dec 2100" is used by the system
                    For iLoop = 1 To 100
                        aDates(iLoop, 1) = "31 Dec 2100"
                        aDates(iLoop, 2) = "31 Dec 2100"
                    Next
                    ' Build up array of the dates so that we can loop thru them one at a time
                    RECSET(2).MoveFirst
                    iLoop = 1
                    Do Until RECSET(2).EOF = True
                        aDates(iLoop, 1) = RECSET(2)("start_date")
                        aDates(iLoop, 2) = RECSET(2)("end_date")
                        iLoop = iLoop + 1
                        RECSET(2).MoveNext
                    Loop
                    ' The array is built, check for clashs
                    For iLoop = 1 To RECSET(2).RecordCount
                        
                        If aDates(iLoop, 1) = CDate("1 Jan 1900") Or aDates(iLoop, 2) = CDate("1 Jan 1900") Then ' 1 Jan 1900 means all dates, since theres at least two records they must clash
                            If sError = "" Then
                                sError = "Warning - Duplicate Group Number(s)"
                            End If
                            sError = sError & " (G" & aLinkGroups(iLoop2) & ")"
                            Exit For
                        End If
                        
                        If aDates(iLoop, 2) >= aDates(iLoop + 1, 1) Then ' The end date is > than the next start date, must clash
                            If sError = "" Then
                                sError = "Warning - Duplicate Group Number(s)"
                            End If
                            sError = sError & " (G" & aLinkGroups(iLoop2) & ")"
                            Exit For
                        End If
                    Next

                End If
            End If
        Next
    End If
   
    
End Sub
