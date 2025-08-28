VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmtblPRTR 
   Caption         =   "Precursor Tours"
   ClientHeight    =   4485
   ClientLeft      =   3825
   ClientTop       =   3510
   ClientWidth     =   8010
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmtblPRTR.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4485
   ScaleWidth      =   8010
   Begin MSDataGridLib.DataGrid DBGrid1 
      Height          =   2775
      Left            =   0
      TabIndex        =   6
      Top             =   1080
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4895
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Frame frameTour 
      Caption         =   "Tour"
      Height          =   975
      Left            =   3240
      TabIndex        =   3
      Top             =   0
      Width           =   4455
      Begin VB.ComboBox TourCode 
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   4215
      End
   End
   Begin VB.Frame frameTourType 
      Caption         =   "Tour Type"
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3255
      Begin VB.OptionButton optBoth 
         Caption         =   "Both"
         Height          =   255
         Left            =   2040
         TabIndex        =   5
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optTour 
         Caption         =   "Tour Record"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton optPrecursor 
         Caption         =   "Precursor Record"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmtblPRTR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datPrecursor As ADODB.Recordset
Attribute datPrecursor.VB_VarHelpID = -1

    Const lcNumCols = 9
    Dim lvColWidth(0 To lcNumCols - 1)  As Integer


Private Sub DBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim i   As Integer
    i = Me.DBGrid1.Columns(ColIndex).width
    If ColIndex < lcNumCols Then
        lvColWidth(ColIndex) = i
    End If
End Sub
Private Sub Form_Load()

    lvColWidth(0) = 870
    lvColWidth(1) = 795
    lvColWidth(2) = 720
    lvColWidth(3) = 720
    lvColWidth(4) = 720
    lvColWidth(5) = 1170
    lvColWidth(6) = 870
    lvColWidth(7) = 795
    lvColWidth(8) = 795
    
    SetMousePointer vb6Hourglass
    LoadTourCombo
    SetColWidths
    SetMousePointer vb6Default
    
End Sub
Private Sub LoadTourCombo()

    Dim mySet       As Recordset
    Dim mySetOpen   As Boolean
    Dim mySQL       As String
    Dim tmpTour     As String * 5
    Dim tmpS        As String
    
    On Error GoTo LoadTourCombo_Err
    
    Me.TourCode.clear
    mySetOpen = False
    mySQL = BuildTCRecSource
    Set mySet = New ADODB.Recordset
    mySet.Open mySQL, gSTDB, adOpenForwardOnly, adLockReadOnly
    mySetOpen = True
    With mySet
        Do Until .EOF
            tmpTour = Space(5)
            tmpTour = ![tour]
            tmpS = tmpTour & " - " & ![TourDesc]
            Me.TourCode.AddItem tmpS
            .MoveNext
        Loop
    End With
    
LoadTourCombo_End:
    On Error Resume Next
    If mySetOpen Then
        mySetOpen = False
        mySet.Close
    End If
    Set mySet = Nothing
    Exit Sub
    
LoadTourCombo_Err:
    Ehandler Err.Number, Err.Description
    GoTo LoadTourCombo_End
End Sub
Private Function BuildTCRecSource() As String

    Dim tmpS            As String
    
    BuildTCRecSource = ""
    tmpS = ""
    
    On Error Resume Next
    
    tmpS = "SELECT tblPRTR.VarTour AS Tour, " & _
            "[Descr] AS TourDesc " & _
            "FROM tblPRTR INNER JOIN " & _
            "Tours ON tblPRTR.VarTour = Tours.TourID " & _
            "Where (" & _
            "((tblPRTR.TourType) = 1) " & _
            "And ((Tours.Prod) <> 'BAD')) " & _
            "GROUP BY tblPRTR.VarTour, " & _
            "[Descr] " & _
            "HAVING (((tblPRTR.VarTour) Is Not Null))"
    BuildTCRecSource = tmpS

End Function
Private Function BuildPRTRRecSource()

    Dim tmpS        As String
    Dim tmpW        As String
    Dim tmpV        As String
    Dim tmpP        As String
    Dim optNum      As Integer
    Dim tmpT        As String
    
    BuildPRTRRecSource = ""
    tmpS = ""
    
    On Error Resume Next
    
    tmpS = "SELECT tblPRTR.TourCode, " & _
            "TourType=case tblPRTR.TourType when 1 then 'PRCSR' else 'TOUR' end, " & _
            "tblPRTR.PreTour, " & _
            "tblPRTR.DOffset, " & _
            "tblPRTR.NumVar, " & _
            "tblPRTR.NumNonComb, " & _
            "tblPRTR.Combined, " & _
            "tblPRTR.VarTour, " & _
            "tblPRTR.VarOffset " & _
            "From tblPRTR"
            
    tmpW = ""
    tmpP = ""
    tmpV = ""
    If Me.TourCode.ListIndex > -1 Then
    
        tmpT = Trim$( _
            Left$(Me.TourCode.List(Me.TourCode.ListIndex), 5))
            
        If Me.optTour Or Me.optBoth Then
            tmpP = "((tblPRTR.PreTour)='" & tmpT & "')"
        End If
        
        If Me.optPrecursor Or Me.optBoth Then
            tmpV = tmpV & "((tblPRTR.VarTour)='" & tmpT & "')"
        End If
        
        If Len(tmpP) > 0 Then
            If Len(tmpV) > 0 Then
                tmpW = "(" & tmpP & " OR " & tmpV & ")"
            Else
                tmpW = tmpP
            End If
        Else
            tmpW = tmpV
        End If
    End If
    
    optNum = 0
    If Me.optPrecursor Then
        optNum = 1
    End If
    If Me.optTour Then
        optNum = 2
    End If
    If optNum > 0 Then
        If CalcLen(tmpW) > 0 Then tmpW = tmpW & " AND "
        tmpW = tmpW & "((tblPRTR.TourType)=" & optNum & ")"
    End If

    If CalcLen(tmpW) > 0 Then
        tmpS = tmpS & " WHERE (" & tmpW & ")"
    End If
    
    BuildPRTRRecSource = tmpS
    
End Function
Private Sub Form_Resize()
    On Error Resume Next
    With Me.DBGrid1
        .height = Me.height - (Me.frameTour.height + 600)
        .width = Me.width - 150
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer vb6Default
End Sub
Private Sub optBoth_Click()
    UpdateGridDisp
End Sub
Private Sub optPrecursor_Click()
    UpdateGridDisp
End Sub
Private Sub optTour_Click()
    UpdateGridDisp
End Sub
Private Sub UpdateGridDisp()

    Dim nSQL        As String

    On Error Resume Next
    nSQL = BuildPRTRRecSource
    Set datPrecursor = New ADODB.Recordset
    datPrecursor.Open nSQL, gSTDB, adOpenStatic, adLockReadOnly
    Set Me.DBGrid1.DataSource = datPrecursor
    Me.DBGrid1.Refresh
    SetColWidths
End Sub
Private Sub SetColWidths()

    Dim i       As Integer
    Dim j       As Integer
    
    i = Me.DBGrid1.Columns.Count
    If i > lcNumCols Then i = lcNumCols
    i = i - 1
    For j = 0 To i
        Me.DBGrid1.Columns(j).width = lvColWidth(j)
        If j = 6 Then Me.DBGrid1.Columns(j).NumberFormat = "Yes/No"
    Next j
    
End Sub
Private Sub TourCode_Click()
    UpdateGridDisp
End Sub
