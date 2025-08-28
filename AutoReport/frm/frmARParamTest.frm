VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmARParamTest 
   Caption         =   "Parameters"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5895
   Icon            =   "frmARParamTest.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   5895
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid grdPars 
      Align           =   1  'Align Top
      Bindings        =   "frmARParamTest.frx":0442
      Height          =   2655
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   4683
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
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
   Begin VB.PictureBox pBoxBottom 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   5895
      TabIndex        =   0
      Top             =   2700
      Width           =   5895
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         Top             =   60
         Width           =   1215
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "Refresh"
         Height          =   315
         Left            =   2760
         TabIndex        =   1
         Top             =   60
         Width           =   1215
      End
      Begin MSAdodcLib.Adodc dcPars 
         Height          =   330
         Left            =   120
         Top             =   60
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
   End
End
Attribute VB_Name = "frmARParamTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdRefresh_Click()
    RefreshGrid
End Sub
Private Sub Form_Load()
    Me.width = 10230
End Sub
Private Sub Form_Resize()
    If Me.height < 3600 Then Me.height = 3600
    If Me.width < 5595 Then Me.width = 5595
    Me.grdPars.height = Me.height _
        - (Me.pBoxBottom.height + 450)
    SetColWidths
End Sub
Private Sub RefreshGrid()
    
    Dim rStat           As Long
    Dim rMsg            As String
    Dim newVal          As String
    
    With Me.dcPars.Recordset
        .MoveFirst
        Do Until .EOF
            newVal = DecodeArgumentFunction(rStat, ![ParamValue], Now())
            rMsg = ARGStatMsg(rStat)
            ![ComputedValue] = newVal
            ![DecodeStatus] = rMsg
            .Update
            .MoveNext
        Loop
        .MoveFirst
    End With
    SetColWidths
End Sub
Private Sub SetColWidths()
    Dim i   As Integer
    Dim w   As Long
    
    With Me.grdPars
        If .Columns.count = 4 Then
            .Columns(0).width = 1450
            .Columns(1).width = 2950
            .Columns(2).width = 1950
            w = 0
            For i = 0 To 2
                w = w + .Columns(i).width
            Next i
            w = .width - (w + 450)
            If w < 3000 Then w = 3000
            .Columns(3).width = w
        End If
    End With
End Sub
