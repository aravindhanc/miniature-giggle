VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAPEnq 
   Caption         =   "Creditors Enquiry"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8940
   Icon            =   "frmAPEnq.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   8940
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid DBGrid1 
      Align           =   1  'Align Top
      Height          =   2655
      Left            =   0
      TabIndex        =   10
      Top             =   1095
      Width           =   8940
      _ExtentX        =   15769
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
      Height          =   1095
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   8880
      TabIndex        =   0
      Top             =   0
      Width           =   8940
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7560
         TabIndex        =   13
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtTot 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   720
         Width           =   1335
      End
      Begin VB.CommandButton cmdShow 
         Caption         =   "Display"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7560
         TabIndex        =   9
         Top             =   120
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker SDate 
         Height          =   315
         Left            =   4800
         TabIndex        =   7
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   76939265
         CurrentDate     =   37909
      End
      Begin VB.ComboBox cmbCoy 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin VB.ComboBox cmbVend 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Top             =   360
         Width           =   3735
      End
      Begin MSComCtl2.DTPicker EDate 
         Height          =   315
         Left            =   6120
         TabIndex        =   8
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   76939265
         CurrentDate     =   37909
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Total of transactions for this period="
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1920
         TabIndex        =   11
         Top             =   720
         Width           =   2775
      End
      Begin VB.Label Label2 
         Caption         =   "End Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   6120
         TabIndex        =   6
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Start Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   4800
         TabIndex        =   5
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Company"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Vendor"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   3
         Top             =   120
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmAPEnq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datVendors   As ADODB.Recordset
Attribute datVendors.VB_VarHelpID = -1
Dim WithEvents datAP        As ADODB.Recordset
Attribute datAP.VB_VarHelpID = -1
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmdPrint_Click()
    Dim x       As String
    Dim r       As String
    Dim rpt     As rptCREnq
    Dim l       As Long
    Dim p       As Long
    Dim v       As String
    Dim i       As Long
    
    l = CalcLen(Me.cmbVend)
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbVend, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        v = mId$(Me.cmbVend, p + 1, l - (p + 1))
    Else
        v = ""
    End If
    x = Me.cmbCoy & " - " & Me.cmbVend & vbCrLf & _
        "Transactions between " & _
        Format(Me.SDate, "ddmmmyyyy") & " and " & _
        Format(Me.EDate, "ddmmmyyyy")
    With SpacetrackDE
        If .rsCREnq.state = adStateOpen Then .rsCREnq.Close
        r = "SELECT etno AS Entry#, indt AS InvcDate, " & _
            "invo AS Invoice, pono AS PoNum, cncy AS Curr, " & _
            "comt AS Comment, tinv AS Paid, paydate AS PayDate, " & _
            "cheque AS Cheque, pyex AS Exchg, vendorname " & _
            "FROM vw_APIH WHERE "
        r = r & "(coy = '" & Me.cmbCoy & "') AND (indt BETWEEN '" & _
            Format(Me.SDate, "yyyy-mm-dd") & "' AND '" & _
            Format(Me.EDate, "yyyy-mm-dd") & "') AND " & _
            "(vend = '" & v & "')"
        .rsCREnq.Source = r
        .Commands("CrEnq").CommandText = r
    End With
    Set rpt = New rptCREnq
    With rpt
        .Sections("PageHeader").Controls("lblPars").Caption = x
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
Private Sub Form_Load()

    Dim rs      As ADODB.Recordset
    Dim x       As String
    
    On Error GoTo FL_ERR
    
    x = "select CoyCode from GLCoyCodes order by CoyCode"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCoy.clear
    With rs
        Do Until .EOF
            Me.cmbCoy.AddItem ![CoyCode]
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
FL_END:

    Call InitForm(Me)
    
    Exit Sub
FL_ERR:
    Ehandler Err.Number, Err.Description
    GoTo FL_END
End Sub
Private Sub cmbCoy_Click()
    LoadVendors
End Sub
Private Sub LoadVendors()

    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim smp     As VB6MousePointer
    
    On Error GoTo GB_ERR
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    x = "select * from tblVendors where CoyCode='" & Me.cmbCoy & _
        "' order by VendorName"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbVend.clear
    With rs
        Do Until .EOF
            x = ![VendorName] & " (" & ![VendorKey] & ")"
            Me.cmbVend.AddItem x
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
    SetMousePointer smp
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub ShowTrans()
    Dim x           As String
    Dim t           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    Dim totl        As Double
    Dim osp         As VB6MousePointer
    
    On Error GoTo GB_ERR
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    totl = 0#
    l = CalcLen(Me.cmbVend)
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbVend, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        x = mId$(Me.cmbVend, p + 1, l - (p + 1))
    Else
        x = ""
    End If
    t = "select etno as Entry#, " & _
        "indt as InvcDate, " & _
        "invo as Invoice, " & _
        "pono as PoNum, " & _
        "cncy as Curr, " & _
        "comt as Comment," & _
        "tinv as Paid, " & _
        "paydate as PayDate, " & _
        "cheque as Cheque, " & _
        "pyex as Exchg " & _
        "from vw_APIH where coy='" & Me.cmbCoy & "' " & _
        "and indt between '" & Format(Me.SDate, "yyyy-mm-dd") & "' and '" & _
        Format(Me.EDate, "yyyy-mm-dd") & "' and " & _
        "vend='" & x & "'"
    Set datAP = New ADODB.Recordset
    datAP.Open t, gSTDB, adOpenStatic, adLockReadOnly
    With datAP
        Do Until .EOF
            totl = totl + dblNullToZero(![Paid])
            .MoveNext
        Loop
    End With
    Set Me.DBGrid1.DataSource = datAP
    Me.txtTot = Format(totl, "Currency")
    SetColWidths
GB_END:
    SetMousePointer osp
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    
    Call ResizeMe(Me)
    
    'Me.DBGrid1.height = Me.height - (Me.pbox1.height + 450)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set datAP = Nothing
    Set datVendors = Nothing
End Sub
Private Sub SetColWidths()
    With Me.DBGrid1
        If .Columns.count = 10 Then
            .Columns(0).width = 750
            .Columns(1).width = 990
            .Columns(2).width = 1200
            .Columns(3).width = 900
            .Columns(4).width = 525
            .Columns(5).width = 1900
            .Columns(6).width = 1080
            .Columns(6).NumberFormat = "Currency"
            .Columns(7).width = 990
            .Columns(8).width = 690
            .Columns(9).width = 630
        End If
    End With
End Sub
