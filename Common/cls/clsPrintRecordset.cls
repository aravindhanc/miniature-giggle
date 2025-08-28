VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPrintRecordset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' The following Types, Declares, and Constants are only necessary
' for the PrintPicture routine
'=======================================================================
Private Type BITMAPINFOHEADER_TYPE
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
    bmiColors As String * 1024
End Type

Private Type BITMAPINFO_TYPE
    BitmapInfoHeader As BITMAPINFOHEADER_TYPE
    bmiColors As String * 1024
End Type

Private Declare Function GetDIBits Lib "gdi32" (ByVal hDC As Integer, _
      ByVal hBitmap As Integer, ByVal nStartScan As Integer, _
      ByVal nNumScans As Integer, ByVal lpBits As Long, _
      BitmapInfo As BITMAPINFO_TYPE, ByVal wUsage As Integer) As Long
Private Declare Function StretchDIBits Lib "gdi32" (ByVal hDC As Integer, _
      ByVal DestX As Integer, ByVal DestY As Integer, _
      ByVal wDestWidth As Integer, ByVal wDestHeight As Integer, _
      ByVal SrcX As Integer, ByVal SrcY As Integer, _
      ByVal wSrcWidth As Integer, ByVal wSrcHeight As Integer, _
      ByVal lpBits As Long, BitsInfo As BITMAPINFO_TYPE, _
      ByVal wUsage As Integer, ByVal dwRop As Long) As Integer
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Integer, _
      ByVal lMem As Long) As Integer
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Integer) As Long
Private Declare Function GlobalUnlock Lib "kernel32" _
      (ByVal hMem As Integer) As Integer
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Integer) _
      As Integer

Private Const SRCCOPY               As Long = &HCC0020
Private Const BI_RGB                As Integer = 0
Private Const DIB_RGB_COLORS        As Integer = 0
Private Const GMEM_MOVEABLE     As Integer = 2

Private maxR            As Long         'Number of records to print
Private dFMT            As String       'Fomatted date string for footer
Private mxW()           As Single       'maximum column widths
Private hdTxt()         As String       'headings
Private hdW()           As Single       'heading width
Private cxPos()         As Single       'x coordinates
Private maxH            As Single       'max height found
Private cRS             As ADODB.Recordset

Private printerFlag     As Boolean  'true=preview
Private objPrint        As PictureBox ' Object used for Print Preview:
Private sm              As Single ' Storage for output objects original scale mode:
' The size ratio between the actual page and the print preview object:
Private Ratio           As Single
' Size of the non-printable area on printer:
Private LRGap           As Single
Private TBGap           As Single
Private PgWidth         As Single
Private PgHeight        As Single
Private objToPrintOn    As PictureBox

Private cDlg            As New clsCommonDialog

Enum pageOrient
    poPortrait = 1
    poLandscape = 2
End Enum
'=========================================================

Property Get Zoom() As Long
    Zoom = Printer.Zoom
End Property
Property Let Zoom(zoomFactor As Long)
    Printer.Zoom = zoomFactor
End Property
Property Get Copies() As Integer
    Copies = Printer.Copies
End Property
Property Let Copies(numCopies As Integer)
    Printer.Copies = numCopies
End Property
Property Get Orientation() As pageOrient
    Orientation = Printer.Orientation
End Property
Property Let Orientation(PageOrientation As pageOrient)
    Printer.Orientation = PageOrientation
End Property
Property Let MaxRecords(maximumRecords As Long)
    maxR = maximumRecords
End Property
Property Let SendToPrinter(printingMode As Boolean)
    printerFlag = printingMode
End Property
Property Let PreviewControl(ctlName As PictureBox)
    Set objToPrintOn = ctlName
End Property
Public Function SelectPrinter() As Boolean
    On Error GoTo SP_ERR
    SelectPrinter = False
    With cDlg
        .CancelError = True
        .DialogTitle = "Select Printer"
        .ShowPrinter
    End With
    SelectPrinter = True
SP_END:
    Exit Function
SP_ERR:
    SelectPrinter = False
    GoTo SP_END
End Function
Public Function PrintRecordset(rs As ADODB.Recordset) As Long

    Dim f           As ADODB.Field
    Dim fc          As Integer
    Dim i           As Integer
    Dim j           As Integer
    Dim x           As String
    Dim l           As Long
    Dim s           As Single
    Dim currY       As Single
    Dim p           As Long
    Dim maxp        As Long
    Dim numR        As Long
    Dim totR        As Long
    Dim smp         As VB6MousePointer
    
    On Error GoTo PR_ERR
    
    smp = GetMousePointer
    p = 0   'page counter
    SetMousePointer vb6Hourglass
    
    PrintStartDoc 8.25, 11.67
    
    If printerFlag Then
        Printer.ScaleMode = 3
    Else
        objPrint.ScaleMode = 3
    End If
    Set cRS = rs.Clone
    maxH = 0#
    totR = 0
    With cRS
        .MoveFirst
        fc = .fields.count
        ReDim mxW(fc)
        ReDim hdTxt(fc)
        ReDim hdW(fc)
        ReDim cxPos(fc)
        For i = 0 To fc - 1
            j = i + 1
            hdTxt(j) = Trim$(.fields(i).Name)
            hdW(j) = PrintTextWidth(hdTxt(j)) + 50
            mxW(j) = hdW(j)
            If PrintTextHeight(hdTxt(j)) > maxH Then maxH = PrintTextHeight(hdTxt(j))
        Next i
        Do Until .EOF
            totR = totR + 1
            For i = 0 To fc - 1
                x = Trim$(CStr(NullToS(.fields(i).Value)))
                s = PrintTextWidth(x) + 50
                If s > mxW(i + 1) Then mxW(i + 1) = s
                s = PrintTextHeight(x)
                If s > maxH Then maxH = s
            Next i
            .MoveNext
        Loop
    End With
    cxPos(1) = 1
    For i = 2 To fc
        j = i - 1
        cxPos(i) = cxPos(j) + mxW(j) + 5
    Next i
    
    If maxR < 0 Then maxR = totR
    If totR > maxR Then totR = maxR
    
    maxp = 1 + Fix((totR * (maxH + 5)) / _
                (PrintScaleHeight - (maxH + 400)))
    
    l = 9999999
    numR = 0
    With cRS
        .MoveFirst
        Do Until .EOF
            numR = numR + 1
            If numR > maxR Then GoTo PR_OVER
            l = l + 1
            s = l * (maxH + 5)
            If s > PrintScaleHeight - (maxH + 400) Then
                If p > 0 Then
                    PrintFooter p, maxp
                    PrintNewPage
                End If
                p = p + 1
                l = 0
                currY = l * (maxH + 5)
                For i = 1 To fc
                    PrintCurrentY currY
                    PrintCurrentX cxPos(i)
                    PrintPrint hdTxt(i)
                Next i
                l = l + 1
                currY = l * (maxH + 5)
                PrintLine 0, currY, PrintScaleWidth, currY
            End If
            currY = l * (maxH + 5)
            For i = 0 To fc - 1
                j = i + 1
                PrintCurrentX cxPos(j)
                PrintCurrentY currY + 50  'leave some space between heading and text
                PrintPrint Trim$(CStr(NullToS(.fields(i).Value)))
            Next i
            .MoveNext
        Loop
    End With
    
PR_OVER:
    PrintFooter p, maxp
    PrintEndDoc
    
PR_END:
    On Error Resume Next
    PrintRecordset = p  'return num pages
    SetMousePointer smp
    Set cRS = Nothing
    Exit Function
PR_ERR:
    Ehandler Err.Number, Err.Description, "Error printing query."
    If printerFlag Then Printer.KillDoc
    p = -1
    GoTo PR_END
End Function
Private Sub PrintFooter(p As Long, maxp As Long)

    Dim currY       As Single
    Dim x           As String
    
    currY = PrintScaleHeight - (maxH + 100)
    PrintLine 0, currY, PrintScaleWidth, currY
    PrintCurrentY currY
    PrintCurrentX 0
    PrintPrint dFMT
    x = "Page: " & p & " of " & maxp
    PrintCurrentX PrintScaleWidth - (PrintTextWidth(x) + 50)
    PrintCurrentY currY
    PrintPrint x
    
End Sub
Private Sub Class_Initialize()
    maxR = -1
    dFMT = "Printed: " & Format(Now(), "dd mmmm yyyy hh:mm:ss")
End Sub


Private Sub PrintStartDoc(PaperWidth As Single, _
                            PaperHeight As Single)
    
    Dim psm             As Integer
    Dim fsm             As Integer
    Dim HeightRatio     As Single
    Dim WidthRatio      As Single

    PgWidth = PaperWidth
    PgHeight = PaperHeight
    
' Find the size of the non-printable area on the printer to
' use to offset coordinates. These formulas assume the
' non-printable area is centered on the page:
    psm = Printer.ScaleMode
    Printer.ScaleMode = 5 'Inches
    LRGap = (PgWidth - Printer.ScaleWidth) / 2
    TBGap = (PgHeight - Printer.ScaleHeight) / 2
    Printer.ScaleMode = psm

      ' Initialize printer or preview object:
    If printerFlag Then
        sm = Printer.ScaleMode
        Printer.ScaleMode = 5 'Inches
        Printer.Print "";
    Else
        ' Set the object used for preview:
        Set objPrint = objToPrintOn
        ' Scale Object to Printer's printable area in Inches:
        objPrint.ScaleMode = 3
        sm = objPrint.ScaleMode
        objPrint.ScaleMode = 5 'Inches
        ' Compare the height and with ratios to determine the
        ' Ratio to use and how to size the picture box:
        HeightRatio = objPrint.ScaleHeight / PgHeight
        WidthRatio = objPrint.ScaleWidth / PgWidth
        If HeightRatio < WidthRatio Then
            Ratio = HeightRatio
            ' Re-size picture box - this does not work on a form:
            fsm = objPrint.Parent.ScaleMode
            objPrint.Parent.ScaleMode = 5 'Inches
            objPrint.width = PgWidth * Ratio
            objPrint.Parent.ScaleMode = fsm
        Else
            Ratio = WidthRatio
            ' Re-size picture box - this does not work on a form:
            fsm = objPrint.Parent.ScaleMode
            objPrint.Parent.ScaleMode = 5 'Inches
            objPrint.height = PgHeight * Ratio
            objPrint.Parent.ScaleMode = fsm
        End If
        ' Set default properties of picture box to match printer
        objPrint.Scale (0, 0)-(PgWidth, PgHeight)
        objPrint.FontName = Printer.FontName
        objPrint.FontSize = Printer.FontSize * Ratio
        objPrint.ForeColor = Printer.ForeColor
        objPrint.Cls
    End If
   End Sub
Private Sub PrintCurrentX(XVal)
    If printerFlag Then
        Printer.CurrentX = XVal - LRGap
    Else
        objPrint.CurrentX = XVal
    End If
End Sub
Private Sub PrintCurrentY(YVal)
    If printerFlag Then
        Printer.CurrentY = YVal - TBGap
    Else
        objPrint.CurrentY = YVal
    End If
End Sub
Private Sub PrintFontName(pFontName)
    If printerFlag Then
        Printer.FontName = pFontName
    Else
        objPrint.FontName = pFontName
    End If
End Sub
Private Sub PrintFontSize(PSize)
    If printerFlag Then
        Printer.FontSize = PSize
    Else
    ' Sized by ratio since Scale method does not effect FontSize:
        objPrint.FontSize = PSize * Ratio
    End If
End Sub
Private Sub PrintPrint(PrintVar)
    If printerFlag Then
        Printer.Print PrintVar
    Else
        objPrint.Print PrintVar
    End If
End Sub
Private Sub PrintLine(bLeft0, bTop0, bLeft1, bTop1)
    If printerFlag Then
        Printer.Line (bLeft0 - LRGap, bTop0 - TBGap)- _
                (bLeft1 - LRGap, bTop1 - TBGap)
    Else
        objPrint.Line (bLeft0, bTop0)-(bLeft1, bTop1)
    End If
End Sub
Private Sub PrintBox(bLeft, bTop, bWidth, bHeight)
    If printerFlag Then
        Printer.Line (bLeft - LRGap, bTop - TBGap)- _
        (bLeft + bWidth - LRGap, bTop + bHeight - TBGap), , B
    Else
        objPrint.Line (bLeft, bTop)-(bLeft + bWidth, bTop + bHeight), , B
    End If
End Sub
Private Sub PrintFilledBox(bLeft, bTop, bWidth, bHeight, color)
    If printerFlag Then
        Printer.Line (bLeft - LRGap, bTop - TBGap)- _
            (bLeft + bWidth - LRGap, bTop + bHeight - TBGap), color, BF
    Else
        objPrint.Line (bLeft, bTop)-(bLeft + bWidth, bTop + bHeight), _
            color, BF
    End If
End Sub
Private Sub PrintCircle(bLeft, bTop, bRadius)
    If printerFlag Then
        Printer.Circle (bLeft - LRGap, bTop - TBGap), bRadius
    Else
        objPrint.Circle (bLeft, bTop), bRadius
    End If
End Sub
Private Function PrintTextWidth(x As String) As Single
    If printerFlag Then
        PrintTextWidth = Printer.TextWidth(x)
    Else
        PrintTextWidth = objPrint.TextWidth(x)
    End If
End Function
Private Function PrintTextHeight(x As String) As Single
    If printerFlag Then
        PrintTextHeight = Printer.TextHeight(x)
    Else
        PrintTextHeight = objPrint.TextHeight(x)
    End If
End Function
Private Function PrintScaleWidth() As Single
    If printerFlag Then
        PrintScaleWidth = Printer.ScaleWidth
    Else
        PrintScaleWidth = objPrint.ScaleWidth
    End If
End Function
Private Function PrintScaleHeight() As Single
    If printerFlag Then
        PrintScaleHeight = Printer.ScaleHeight
    Else
        PrintScaleHeight = objPrint.ScaleHeight
    End If
End Function
Private Sub PrintNewPage()
    If printerFlag Then
        Printer.NewPage
    Else
        objPrint.Cls
    End If
End Sub
Private Sub PrintPicture(picSource As Control, ByVal pLeft, ByVal pTop, _
                        ByVal pWidth, ByVal pHeight)

' Picture Box should have autoredraw = False, ScaleMode = Pixel
' Also can have visible=false, Autosize = true

    Dim BitmapInfo As BITMAPINFO_TYPE
    Dim DesthDC As Long
    Dim hMem As Integer
    Dim lpBits As Long
    Dim r As Long
    
    ' Precaution:
    If pLeft < LRGap Or pTop < TBGap Then Exit Sub
    If pWidth < 0 Or pHeight < 0 Then Exit Sub
    If pWidth + pLeft > PgWidth - LRGap Then Exit Sub
    If pHeight + pTop > PgHeight - TBGap Then Exit Sub
    picSource.ScaleMode = 3 'Pixels
    picSource.AutoRedraw = False
    picSource.Visible = False
    picSource.AutoSize = True
    
    If printerFlag Then
        Printer.ScaleMode = 3 'Pixels
        ' Calculate size in pixels:
        pLeft = ((pLeft - LRGap) * 1440) / Printer.TwipsPerPixelX
        pTop = ((pTop - TBGap) * 1440) / Printer.TwipsPerPixelY
        pWidth = (pWidth * 1440) / Printer.TwipsPerPixelX
        pHeight = (pHeight * 1440) / Printer.TwipsPerPixelY
        Printer.Print "";
        DesthDC = Printer.hDC
    Else
        objPrint.Scale
        objPrint.ScaleMode = 3 'Pixels
        ' Calculate size in pixels:
        pLeft = ((pLeft * 1440) / Screen.TwipsPerPixelX) * Ratio
        pTop = ((pTop * 1440) / Screen.TwipsPerPixelY) * Ratio
        pWidth = ((pWidth * 1440) / Screen.TwipsPerPixelX) * Ratio
        pHeight = ((pHeight * 1440) / Screen.TwipsPerPixelY) * Ratio
        DesthDC = objPrint.hDC
    End If
    
    BitmapInfo.BitmapInfoHeader.biSize = 40
    BitmapInfo.BitmapInfoHeader.biWidth = picSource.ScaleWidth
    BitmapInfo.BitmapInfoHeader.biHeight = picSource.ScaleHeight
    BitmapInfo.BitmapInfoHeader.biPlanes = 1
    BitmapInfo.BitmapInfoHeader.biBitCount = 8
    BitmapInfo.BitmapInfoHeader.biCompression = BI_RGB
    
    ' Enter the following two lines as one, single line:
    hMem = GlobalAlloc(GMEM_MOVEABLE, (CLng(picSource.ScaleWidth + 3) _
                \ 4) * 4 * picSource.ScaleHeight) 'DWORD ALIGNED
                lpBits = GlobalLock(hMem)
    
    ' Enter the following two lines as one, single line:
    r = GetDIBits(picSource.hDC, picSource.Image, 0, _
    picSource.ScaleHeight, lpBits, BitmapInfo, DIB_RGB_COLORS)
    If r <> 0 Then
    ' Enter the following two lines as one, single line:
        r = StretchDIBits(DesthDC, pLeft, pTop, pWidth, pHeight, 0, 0, _
        picSource.ScaleWidth, picSource.ScaleHeight, lpBits, _
        BitmapInfo, DIB_RGB_COLORS, SRCCOPY)
    End If
    
    r = GlobalUnlock(hMem)
    r = GlobalFree(hMem)
    
    If printerFlag Then
        Printer.ScaleMode = 5 'Inches
    Else
        objPrint.ScaleMode = 5 'Inches
        objPrint.Scale (0, 0)-(PgWidth, PgHeight)
    End If
End Sub
Private Sub PrintEndDoc()
    If printerFlag Then
        Printer.EndDoc
        Printer.ScaleMode = sm
    Else
        objPrint.ScaleMode = sm
    End If
End Sub
