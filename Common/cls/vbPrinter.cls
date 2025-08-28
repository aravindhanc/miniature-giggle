VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "vbPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public vbPrinters           As New Collection
Public vbPrinter            As Printer

Public Sub LoadVBPrinters()
    Dim pr  As Printer
    Set vbPrinters = New Collection
    For Each pr In Printers
        vbPrinters.Add pr, pr.DeviceName
    Next
End Sub
Public Property Get Copies() As Integer
    Copies = Printer.Copies
End Property
Public Property Let Copies(numCopies As Integer)
    Printer.Copies = numCopies
End Property
Public Property Get ColorMode() As Integer
    ColorMode = Printer.ColorMode
End Property
Public Property Let ColorMode(newColorMode As Integer)
    Printer.ColorMode = newColorMode
End Property
Public Property Get CurrentX() As Single
    CurrentX = Printer.CurrentX
End Property
Public Property Let CurrentX(newCurrentX As Single)
    Printer.CurrentX = newCurrentX
End Property
Public Property Get CurrentY() As Single
    CurrentY = Printer.CurrentY
End Property
Public Property Let CurrentY(newCurrentY As Single)
    Printer.CurrentY = newCurrentY
End Property
Public Property Get DrawMode() As Integer
    DrawMode = Printer.DrawMode
End Property
Public Property Let DrawMode(newDrawMode As Integer)
    Printer.DrawMode = newDrawMode
End Property
Public Property Get DrawStyle() As Integer
    DrawStyle = Printer.DrawStyle
End Property
Public Property Let DrawStyle(newDrawStyle As Integer)
    Printer.DrawStyle = newDrawStyle
End Property
Public Property Get DrawWidth() As Integer
    DrawWidth = Printer.DrawWidth
End Property
Public Property Let DrawWidth(newDrawWidth As Integer)
    Printer.DrawWidth = newDrawWidth
End Property
Public Property Get Duplex() As Integer
    Duplex = Printer.Duplex
End Property
Public Property Let Duplex(newDuplex As Integer)
    Printer.Duplex = newDuplex
End Property
Public Property Get FillColor() As Long
    FillColor = Printer.FillColor
End Property
Public Property Let FillColor(newFillColor As Long)
    Printer.FillColor = newFillColor
End Property
Public Property Get FillStyle() As Integer
    FillStyle = Printer.FillStyle
End Property
Public Property Let FillStyle(newFillStyle As Integer)
    Printer.FillStyle = newFillStyle
End Property
Public Property Get Font() As StdFont
    Set Font = Printer.Font
End Property
Public Property Let Font(newFont As StdFont)
    Printer.Font = newFont
End Property
Public Property Get FontBold() As Boolean
    FontBold = Printer.FontBold
End Property
Public Property Let FontBold(newFontBold As Boolean)
    Printer.FontBold = newFontBold
End Property
Public Property Get FontItalic() As Boolean
    FontItalic = Printer.FontItalic
End Property
Public Property Let FontItalic(newFontItalic As Boolean)
    Printer.FontItalic = newFontItalic
End Property
Public Property Get FontName() As String
    FontName = Printer.FontName
End Property
Public Property Let FontName(newFontName As String)
    Printer.FontName = newFontName
End Property
Public Property Get FontSize() As Single
    FontSize = Printer.FontSize
End Property
Public Property Let FontSize(newFontSize As Single)
    Printer.FontSize = newFontSize
End Property
Public Property Get FontStrikeThru() As Boolean
    FontStrikeThru = Printer.FontStrikeThru
End Property
Public Property Let FontStrikeThru(newFontStrikeThru As Boolean)
    Printer.FontStrikeThru = newFontStrikeThru
End Property
Public Property Get FontTransparent() As Boolean
    FontTransparent = Printer.FontTransparent
End Property
Public Property Let FontTransparent(newFontTransparent As Boolean)
    Printer.FontTransparent = newFontTransparent
End Property
Public Property Get FontUnderline() As Boolean
    FontUnderline = Printer.FontUnderline
End Property
Public Property Let FontUnderline(newFontUnderline As Boolean)
    Printer.FontUnderline = newFontUnderline
End Property
Public Property Get ForeColor() As Long
    ForeColor = Printer.ForeColor
End Property
Public Property Let ForeColor(newForeColor As Long)
    Printer.ForeColor = newForeColor
End Property
Public Property Get height() As Long
    height = Printer.height
End Property
Public Property Let height(newHeight As Long)
    Printer.height = newHeight
End Property
Public Property Get Orientation() As Integer
    Orientation = Printer.Orientation
End Property
Public Property Let Orientation(newOrientation As Integer)
    Printer.Orientation = newOrientation
End Property
Public Property Get PaperBin() As Integer
    PaperBin = Printer.PaperBin
End Property
Public Property Let PaperBin(newPaperBin As Integer)
    Printer.PaperBin = newPaperBin
End Property
Public Property Get PaperSize() As Integer
    PaperSize = Printer.PaperSize
End Property
Public Property Let PaperSize(newPaperSize As Integer)
    Printer.PaperSize = newPaperSize
End Property
Public Property Get PrintQuality() As Integer
    PrintQuality = Printer.PrintQuality
End Property
Public Property Let PrintQuality(newPrintQuality As Integer)
    Printer.PrintQuality = newPrintQuality
End Property
Public Property Get RightToLeft() As Boolean
    RightToLeft = Printer.RightToLeft
End Property
Public Property Let RightToLeft(newRightToLeft As Boolean)
    Printer.RightToLeft = newRightToLeft
End Property
Public Property Get ScaleHeight() As Single
    ScaleHeight = Printer.ScaleHeight
End Property
Public Property Let ScaleHeight(newScaleHeight As Single)
    Printer.ScaleHeight = newScaleHeight
End Property
Public Property Get ScaleLeft() As Single
    ScaleLeft = Printer.ScaleLeft
End Property
Public Property Let ScaleLeft(newScaleLeft As Single)
    Printer.ScaleLeft = newScaleLeft
End Property
Public Property Get ScaleMode() As Integer
    ScaleMode = Printer.ScaleMode
End Property
Public Property Let ScaleMode(newScaleMode As Integer)
    Printer.ScaleMode = newScaleMode
End Property
Public Property Get ScaleTop() As Single
    ScaleTop = Printer.ScaleTop
End Property
Public Property Let ScaleTop(newScaleTop As Single)
    Printer.ScaleTop = newScaleTop
End Property
Public Property Get ScaleWidth() As Single
    ScaleWidth = Printer.ScaleWidth
End Property
Public Property Let ScaleWidth(newScaleWidth As Single)
    Printer.ScaleWidth = newScaleWidth
End Property
Public Property Get TrackDefault() As Boolean
    TrackDefault = Printer.TrackDefault
End Property
Public Property Let TrackDefault(newTrackDefault As Boolean)
    Printer.TrackDefault = newTrackDefault
End Property
Public Property Get width() As Long
    width = Printer.width
End Property
Public Property Let width(newWidth As Long)
    Printer.width = newWidth
End Property
Public Property Get Zoom() As Long
    Zoom = Printer.Zoom
End Property
Public Property Let Zoom(newZoom As Long)
    Printer.Zoom = newZoom
End Property

'Read only properties

Public Property Get DeviceName() As String
    DeviceName = Printer.DeviceName
End Property
Public Property Get DriverName() As String
    DriverName = Printer.DriverName
End Property
Public Property Get FontCount() As Integer
    FontCount = Printer.FontCount
End Property
Public Property Get Fonts(fontIDx As Integer) As String
    Fonts = Printer.Fonts(fontIDx)
End Property
Public Property Get hDC() As Long
    hDC = Printer.hDC
End Property
Public Property Get Page() As Integer
    Page = Printer.Page
End Property
Public Property Get Port() As String
    Port = Printer.Port
End Property
Public Property Get TwipsPerPixelX() As Single
    TwipsPerPixelX = Printer.TwipsPerPixelX
End Property
Public Property Get TwipsPerPixelY() As Single
    TwipsPerPixelY = Printer.TwipsPerPixelY
End Property

'Other stuff

Public Property Get TextHeight(txtString As String) As Single
    TextHeight = Printer.TextHeight(txtString)
End Property
Public Property Get TextWidth(txtString As String) As Single
    TextWidth = Printer.TextWidth(txtString)
End Property


'Subroutines

Public Sub EndDoc()
    Printer.EndDoc
End Sub
Public Sub KillDoc()
    Printer.KillDoc
End Sub
Public Sub PLine(x1 As Single, x2 As Single, _
                y1 As Single, y2 As Single, _
                color As Long)

    Printer.Line (x1, y1)-(x1, y2), color
    
End Sub
Public Sub Printit(pageString As String)
    Printer.Print pageString;
End Sub

Public Sub LineB(x1 As Single, x2 As Single, _
                y1 As Single, y2 As Single)

    Printer.Line (x1, y1)-(x1, y2), , B
    
End Sub
Public Sub NewPage()
    Printer.NewPage
End Sub
Public Function ScaleY(height As Double, fromScale As ScaleModeConstants, toscale As ScaleModeConstants) As Single
    ScaleY = Printer.ScaleY(CSng(height), fromScale, toscale)
End Function
Public Function ScaleX(height As Double, fromScale As ScaleModeConstants, toscale As ScaleModeConstants) As Single
    ScaleX = Printer.ScaleX(CSng(height), fromScale, toscale)
End Function


