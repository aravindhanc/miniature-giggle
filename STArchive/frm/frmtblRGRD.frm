VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmtblRGRD 
   Caption         =   "RGRD - Ground Resources (GRDM)"
   ClientHeight    =   5475
   ClientLeft      =   5130
   ClientTop       =   3360
   ClientWidth     =   7215
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmtblRGRD.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5475
   ScaleWidth      =   7215
   Begin MSDataGridLib.DataGrid DBGrid1 
      Height          =   3735
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   6588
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
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7095
      Begin VB.CommandButton cmdShow 
         Caption         =   "Show Grid"
         Height          =   375
         Left            =   5760
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
      Begin VB.ComboBox SelResf 
         Height          =   315
         Left            =   1080
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox KeyLike 
         Height          =   285
         Left            =   3480
         TabIndex        =   1
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label2 
         Caption         =   "RGRDKey Like"
         Height          =   375
         Left            =   2160
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Resf Type"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmtblRGRD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datRGRD  As ADODB.Recordset
Attribute datRGRD.VB_VarHelpID = -1
Dim WithEvents datRESF  As ADODB.Recordset
Attribute datRESF.VB_VarHelpID = -1


Private Sub cmdShow_Click()
    UpdateSQLStmnt
End Sub
Private Sub Form_Load()
    Dim X       As String
    
    On Error GoTo GB_ERR
    
    Set datRESF = New ADODB.Recordset
    X = "select distinct ResfType from tblResf order by ResfType"
    datRESF.Open X, gSTDB, adOpenStatic, adLockReadOnly
    Me.SelResf.clear
    With datRESF
        Do Until .EOF
            Me.SelResf.AddItem ![ResfType]
            .MoveNext
        Loop
    End With
    datRESF.Close
    Set datRESF = Nothing
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer vb6Default
End Sub
Private Sub Form_Resize()
    On Error Resume Next
    With Me.DBGrid1
        .height = Me.height - (Me.Frame2.height + 600)
        .width = Me.width - 300
    End With
End Sub
Private Sub KeyLike_Change()
    UpdateSQLStmnt
End Sub
Private Sub SelRESF_Change()
    UpdateSQLStmnt
End Sub
Private Sub UpdateSQLStmnt()
    
    Dim tmpS        As String
    Dim tmpW        As String
    Dim tmpR        As String
    
    On Error GoTo GB_ERR
    
    tmpS = "Select * from tblRGRD"
    tmpW = ""
    
    If Len(Me.SelResf) = 2 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "(tblRGRD.RGRDResf='" & Me.SelResf & "')"
    End If
    If Len(Me.KeyLike) > 0 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "(tblRGRD.RGRDKey Like '" & FixQuote(Me.KeyLike) & "%')"
    End If
    If Len(tmpW) > 0 Then
        tmpR = tmpS & " WHERE (" & tmpW & ")"
    Else
        tmpR = tmpS
    End If
    
    Set datRGRD = New ADODB.Recordset
    datRGRD.Open tmpR, gSTDB, adOpenStatic, adLockReadOnly
    Set Me.DBGrid1.DataSource = datRGRD
    Me.DBGrid1.Refresh
    SetMousePointer vb6Normal
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
