VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmMktAnalysisHFlex 
   Caption         =   "Customer Market Analysis View"
   ClientHeight    =   4350
   ClientLeft      =   1110
   ClientTop       =   630
   ClientWidth     =   6675
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4350
   ScaleWidth      =   6675
   Begin VB.CommandButton cmdPrint 
      Cancel          =   -1  'True
      Caption         =   "&Print"
      Height          =   300
      Left            =   4080
      TabIndex        =   3
      Top             =   3960
      Width           =   1080
   End
   Begin VB.TextBox txtRunOpt 
      BackColor       =   &H0000FFFF&
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   0
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   300
      Left            =   5340
      TabIndex        =   0
      Top             =   3960
      Width           =   1080
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   3840
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   6360
      _ExtentX        =   11218
      _ExtentY        =   6773
      _Version        =   393216
      BackColor       =   16777215
      ForeColor       =   0
      Rows            =   19
      Cols            =   8
      FixedCols       =   0
      BackColorFixed  =   8421376
      ForeColorFixed  =   16777215
      GridColor       =   8421504
      GridColorFixed  =   0
      WordWrap        =   -1  'True
      AllowBigSelection=   0   'False
      FocusRect       =   0
      HighLight       =   0
      GridLinesFixed  =   1
      MergeCells      =   4
      AllowUserResizing=   1
      FormatString    =   "CustomerMarket|BrandType|P1Pax|P2Pax|P3Pax|P1Rev|P2Rev|P3Rev"
      _NumberOfBands  =   1
      _Band(0).Cols   =   8
      _Band(0).GridLineWidthBand=   1
      _Band(0).TextStyleBand=   0
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileShowPars 
         Caption         =   "&Show Parameters"
      End
      Begin VB.Menu menFilePrint 
         Caption         =   "&Print"
      End
      Begin VB.Menu menFileBarExit 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmMktAnalysisHFlex"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN_SIZE = 60      ' in Twips
Private m_bDragOK As Boolean
Private m_iDragCol As Integer
Private xdn As Integer, ydn As Integer

Private Sub cmdPrint_Click()
    PrintTheGrid
End Sub
Private Sub Form_Load()

    Dim sSQL As String
    Dim i As Integer
    Dim r   As Long
    Dim c   As Long
    
    With Me.MSHFlexGrid1
        .Redraw = False
        .ColWidth(0) = 1260
        .ColWidth(1) = 1110
        .ColWidth(2) = 630
        .ColWidth(3) = 630
        .ColWidth(4) = 630
        .ColWidth(5) = 1250
        .ColWidth(6) = 1250
        .ColWidth(7) = 1250
'        For c = 5 To 7
'            For r = 1 To .Rows - 1
'                .TextArray(Fgi(r, c)) = Format(.TextArray(Fgi(r, c)), "#,##0")
'            Next r
'        Next c
        ' set grid's column merging and sorting
        For i = 0 To .Cols - 1
            .MergeCol(i) = True
        Next i
        .sort = flexSortGenericAscending
        ' set grid's style
        .AllowBigSelection = True
        .FillStyle = flexFillRepeat
        ' make header bold
        .Row = 0
        .col = 0
        .rowsel = .FixedRows - 1
        .ColSel = .Cols - 1
        .CellFontBold = True
        ' grey columns
'        For i = .FixedCols To .Cols() - 1
'            Select Case i
'                Case 1, 5, 6, 7
'                    .Col = i
'                    .Row = .FixedRows
'                    .RowSel = .Rows - 1
'                    .CellBackColor = &HC0C0C0   ' light grey
'            End Select
'        Next i
        .AllowBigSelection = False
        .FillStyle = flexFillSingle
        .Redraw = True
    End With

End Sub
Private Function Fgi(r As Long, c As Long) As Long
   Fgi = c + MSHFlexGrid1.Cols * r
End Function
Private Sub menFileExit_Click()
    Unload Me
End Sub
Private Sub menFilePrint_Click()
    PrintTheGrid
End Sub
Private Sub menFileShowPars_Click()
    MsgBox Me.txtRunOpt, vbInformation, GetAppTitle
End Sub
Private Sub MSHFlexGrid1_DragDrop(Source As Control, x As Single, y As Single)
'-------------------------------------------------------------------------------------------
' code in grid's DragDrop, MouseDown, MouseMove, and MouseUp events enables column dragging
'-------------------------------------------------------------------------------------------
    If m_iDragCol = -1 Then Exit Sub    ' we weren't dragging
    If MSHFlexGrid1.MouseRow <> 0 Then Exit Sub
    With MSHFlexGrid1
        .Redraw = False
        .ColPosition(m_iDragCol) = .MouseCol
        .FillStyle = flexFillRepeat
        .col = 0
        .Row = .FixedRows
        .rowsel = .Rows - 1
        .ColSel = .Cols - 1
        .CellBackColor = &HFFFFFF
'        Dim iLoop As Integer
'        For iLoop = .FixedCols To .Cols() - 1
'            Select Case iLoop
'                Case 1, 5, 6, 7
'                    .Col = iLoop
'                    .Row = .FixedRows
'                    .RowSel = .Rows - 1
'                    .CellBackColor = &HC0C0C0   ' light grey
'            End Select
'        Next iLoop
        .FillStyle = flexFillSingle
        DoSort
        .Redraw = True
    End With
End Sub
Private Sub MSHFlexGrid1_MouseDown(Button As Integer, shift As Integer, x As Single, y As Single)
'-------------------------------------------------------------------------------------------
' code in grid's DragDrop, MouseDown, MouseMove, and MouseUp events enables column dragging
'-------------------------------------------------------------------------------------------
    If MSHFlexGrid1.MouseRow <> 0 Then Exit Sub
    xdn = x
    ydn = y
    m_iDragCol = -1     ' clear drag flag
    m_bDragOK = True
End Sub
Private Sub MSHFlexGrid1_MouseMove(Button As Integer, shift As Integer, x As Single, y As Single)
'-------------------------------------------------------------------------------------------
' code in grid's DragDrop, MouseDown, MouseMove, and MouseUp events enables column dragging
'-------------------------------------------------------------------------------------------
    ' test to see if we should start drag
    If Not m_bDragOK Then Exit Sub
    If Button <> 1 Then Exit Sub                        ' wrong button
    If m_iDragCol <> -1 Then Exit Sub                   ' already dragging
    If Abs(xdn - x) + Abs(ydn - y) < 50 Then Exit Sub   ' didn't move enough yet
    If MSHFlexGrid1.MouseRow <> 0 Then Exit Sub         ' must drag header
    ' if got to here then start the drag
    m_iDragCol = MSHFlexGrid1.MouseCol
    MSHFlexGrid1.Drag vbBeginDrag
End Sub
Private Sub MSHFlexGrid1_MouseUp(Button As Integer, shift As Integer, x As Single, y As Single)
'-------------------------------------------------------------------------------------------
' code in grid's DragDrop, MouseDown, MouseMove, and MouseUp events enables column dragging
'-------------------------------------------------------------------------------------------
    m_bDragOK = False
End Sub

Sub DoSort()
    With MSHFlexGrid1
        .Redraw = False
        .col = 0
        .Row = 1
        .rowsel = .Rows - 1
        .sort = flexSortGenericAscending
        .Redraw = True
    End With
End Sub
Private Sub Form_Resize()

    Dim sngButtonTop As Single
    Dim sngScaleWidth As Single
    Dim sngScaleHeight As Single

    On Error GoTo Form_Resize_Error
    With Me
        sngScaleWidth = .ScaleWidth
        sngScaleHeight = .ScaleHeight
        ' move Close button to the lower right corner
        With .cmdClose
                sngButtonTop = sngScaleHeight - (.height + MARGIN_SIZE)
                .Move sngScaleWidth - (.width + MARGIN_SIZE), sngButtonTop
        End With
        With .cmdPrint
                sngButtonTop = sngScaleHeight - (.height + MARGIN_SIZE)
                .Move sngScaleWidth - (.width + MARGIN_SIZE) * 2, sngButtonTop
        End With
        .MSHFlexGrid1.Move MARGIN_SIZE, _
            MARGIN_SIZE, _
            sngScaleWidth - (2 * MARGIN_SIZE), _
            sngButtonTop - (2 * MARGIN_SIZE)
        .MSHFlexGrid1.Redraw = True
    End With
    Exit Sub
Form_Resize_Error:
    ' avoid error on negative values
    Resume Next
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub PrintTheGrid()
    P001.GridToPrint = Me.MSHFlexGrid1
    P001.ReportTitle = "Market Analysis: " & Me.MSHFlexGrid1.TextArray(Fgi(0, 0)) & " by " & Me.MSHFlexGrid1.TextArray(Fgi(0, 1))
    P001.AllowDialogue = True   'let the user change some of the settings at run time
    P001.TitlePages = TitleOption.USER_MAY_SET + TitleOption.TITLE_ALL_PAGES
    P001.SetEffects = Effects.EFFECTS_NORMAL
    'plus any more property settings you want to control from the calling program
    'then just
    P001.PrintGridAPI   'call the PrintGrid routines to display the P001 dialogue
End Sub

