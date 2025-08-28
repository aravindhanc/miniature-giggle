VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmInvcEnq 
   Caption         =   "Debtors Invoice Enquiry"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10260
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmInvcEnq.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   10260
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DBGrid1 
      Align           =   1  'Align Top
      Height          =   2655
      Left            =   0
      TabIndex        =   6
      Top             =   855
      Width           =   10260
      _ExtentX        =   18098
      _ExtentY        =   4683
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
   Begin VB.PictureBox pbox1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      ScaleHeight     =   795
      ScaleWidth      =   10200
      TabIndex        =   0
      Top             =   0
      Width           =   10260
      Begin VB.OptionButton optSrch 
         Caption         =   "SRef"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   12
         Top             =   480
         Width           =   1095
      End
      Begin VB.OptionButton optSrch 
         Caption         =   "Invoice#"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   11
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print"
         Height          =   315
         Left            =   9000
         TabIndex        =   10
         Top             =   120
         Width           =   1095
      End
      Begin VB.TextBox txtInvc 
         Height          =   285
         Left            =   1440
         TabIndex        =   9
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtTot 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   480
         Width           =   1335
      End
      Begin VB.CommandButton cmdShow 
         Caption         =   "Display"
         Height          =   315
         Left            =   7800
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker SDate 
         Height          =   315
         Left            =   4080
         TabIndex        =   3
         Top             =   120
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   59179009
         CurrentDate     =   37909
      End
      Begin MSComCtl2.DTPicker EDate 
         Height          =   315
         Left            =   6360
         TabIndex        =   4
         Top             =   120
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   59179009
         CurrentDate     =   37909
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Total of transactions for this period="
         Height          =   255
         Index           =   2
         Left            =   3480
         TabIndex        =   7
         Top             =   480
         Width           =   2775
      End
      Begin VB.Label Label2 
         Caption         =   "End Date"
         Height          =   255
         Index           =   1
         Left            =   5520
         TabIndex        =   2
         Top             =   120
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Start Date"
         Height          =   255
         Index           =   0
         Left            =   3120
         TabIndex        =   1
         Top             =   120
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmInvcEnq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datAR        As ADODB.Recordset
Attribute datAR.VB_VarHelpID = -1

Private Sub cmdPrint_Click()
    Dim X       As String
    Dim r       As String
    Dim rpt     As rptInvcEnq
    Dim l       As Long
    Dim p       As Long
    Dim v       As String
    Dim i       As Long
    
    If Me.optSrch(0) Then
        X = "Debtors Invoice number like '"
    Else
        X = "Debtors Reference like '"
    End If
    X = X & FixQuote(Me.txtInvc) & "'" & vbCrLf & _
        "Transactions between " & _
        Format(Me.SDate, "ddmmmyyyy") & " and " & _
        Format(Me.EDate, "ddmmmyyyy")
    v = NullToS(Me.txtInvc)
    If Len(v) < 1 Then v = "%"
    If Right$(v, 1) <> "%" Then v = v & "%"
    
    With SpacetrackDE
        If .rsInvcEnq.state = adStateOpen Then .rsInvcEnq.Close
        r = "select trxdate as TrxDate, invcnum as InvcNum,  " & _
            "arcvtype as TrxType, displaydescr as Description, " & _
            "origamt as Amount, curr as Curr, coycode, " & _
            "custnum, custName," & _
            "coycode + ' - ' + custname + ' (' + custnum + ')' AS Customer, " & _
            "sref From vw_ARTRAN where "
        r = r & "(trxdate BETWEEN '" & _
            Format(Me.SDate, "yyyy-mm-dd") & "' AND '" & _
            Format(Me.EDate, "yyyy-mm-dd") & "') AND " & _
            "(invcnum like '" & FixQuote(v) & "')"
        .rsInvcEnq.Source = r
        .Commands("InvcEnq").CommandText = r
    End With
    Set rpt = New rptInvcEnq
    With rpt
        .Sections("PageHeader").Controls("lblPars").Caption = X
        .Orientation = rptOrientLandscape
        .Refresh
        .Show
    End With
End Sub
Private Sub cmdShow_Click()
    ShowTrans
End Sub
Private Sub DBGrid1_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    Dim i   As Long
    i = Me.DBGrid1.Columns(ColIndex).width
End Sub
Private Sub ShowTrans()
    Dim X           As String
    Dim t           As String
    Dim i           As Long
    Dim l           As Long
    Dim totl        As Double
    Dim osp         As VB6MousePointer
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    On Error GoTo GB_ERR
    
    totl = 0#
    l = CalcLen(Me.txtInvc)
    If l = 0 Then
        X = "%"
    Else
        X = Me.txtInvc
        If Right$(X, 1) <> "%" Then X = X & "%"
    End If
    i = l

    t = "select Coycode as Coy,CustNum,CustName,TrxDate, " & _
        "invcnum as InvcNum, " & _
        "arcvtype as TrxType, " & _
        "displaydescr as Description, " & _
        "origamt as Amount, " & _
        "sref as Ref, " & _
        "curr as Curr " & _
        "from vw_ARTRAN where trxdate between '" & Format(Me.SDate, "yyyy-mm-dd") & "' and '" & _
        Format(Me.EDate, "yyyy-mm-dd") & "' and "
    If Me.optSrch(0) Then
        t = t & "Invcnum like '" & FixQuote(X) & "'"
    Else
        t = t & "SRef like '" & FixQuote(X) & "'"
    End If
    
    Set datAR = New ADODB.Recordset
    datAR.Open t, gSTDB, adOpenStatic, adLockReadOnly
    With datAR
        Do Until .EOF
            totl = totl + dblNullToZero(![Amount])
            .MoveNext
        Loop
    End With
    Set Me.DBGrid1.DataSource = datAR
    Me.txtTot = Format(totl, "Currency")
    SetColWidths
GB_END:
    SetMousePointer osp
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub Form_Load()
    Me.optSrch(0) = True
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    Me.DBGrid1.height = Me.height - (Me.pBox1.height + 450)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set datAR = Nothing
End Sub
Private Sub SetColWidths()
    With Me.DBGrid1
        If .Columns.count = 10 Then
            .Columns(0).width = 465
            .Columns(1).width = 1170
            .Columns(2).width = 2310
            .Columns(3).width = 990
            .Columns(4).width = 945
            .Columns(5).width = 840
            .Columns(6).width = 1380
            .Columns(7).width = 1200
            .Columns(7).NumberFormat = "Currency"
            .Columns(8).width = 1200
            .Columns(9).width = 510
        End If
    End With
End Sub
