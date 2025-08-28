VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmTours 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tours"
   ClientHeight    =   4125
   ClientLeft      =   3330
   ClientTop       =   2520
   ClientWidth     =   5745
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmTours.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4125
   ScaleWidth      =   5745
   ShowInTaskbar   =   0   'False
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
      Height          =   1455
      Left            =   120
      TabIndex        =   7
      Top             =   2400
      Width           =   5415
      Begin VB.ComboBox cmbTour 
         Height          =   315
         Left            =   1440
         TabIndex        =   23
         Top             =   960
         Width           =   3855
      End
      Begin VB.TextBox LikeSubProd 
         Height          =   285
         Left            =   4080
         MaxLength       =   30
         TabIndex        =   16
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox LikeProd 
         Height          =   285
         Left            =   2880
         MaxLength       =   30
         TabIndex        =   15
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox LikeType 
         Height          =   285
         Left            =   1680
         MaxLength       =   30
         TabIndex        =   14
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox LikeTourID 
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label9 
         Caption         =   "Show Tour"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label8 
         Caption         =   "1"
         Height          =   255
         Left            =   1440
         TabIndex        =   19
         Top             =   480
         Width           =   135
      End
      Begin VB.Label Label7 
         Caption         =   "2"
         Height          =   255
         Left            =   2640
         TabIndex        =   18
         Top             =   480
         Width           =   135
      End
      Begin VB.Label Label6 
         Caption         =   "3"
         Height          =   255
         Left            =   3840
         TabIndex        =   17
         Top             =   480
         Width           =   135
      End
      Begin VB.Label Label5 
         Caption         =   "Product Class  'Like'"
         Height          =   255
         Left            =   1440
         TabIndex        =   13
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Tour ID 'Like'"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5415
      Begin VB.TextBox MstrOffset 
         DataField       =   "MstrOffset"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   4320
         TabIndex        =   31
         Top             =   1680
         Width           =   975
      End
      Begin VB.TextBox MstrPtr 
         DataField       =   "MstrPtr"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   3600
         TabIndex        =   29
         Top             =   1320
         Width           =   1695
      End
      Begin MSMask.MaskEdBox FirstDate 
         DataField       =   "FirstDate"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1200
         TabIndex        =   25
         Top             =   1320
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
         Format          =   "Short Date"
         PromptChar      =   "_"
      End
      Begin VB.TextBox DispProd3 
         DataField       =   "SubProd"
         Height          =   285
         Left            =   2640
         TabIndex        =   22
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox DispProd2 
         DataField       =   "Prod"
         Height          =   285
         Left            =   1560
         TabIndex        =   21
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox DispProd1 
         DataField       =   "Type"
         Height          =   285
         Left            =   360
         TabIndex        =   20
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox TourID 
         DataField       =   "TourID"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   840
         MaxLength       =   6
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox TourDesc 
         DataField       =   "Descr"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   2
         Top             =   240
         Width           =   3495
      End
      Begin VB.TextBox Duration 
         DataField       =   "Duration"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   4680
         TabIndex        =   1
         Top             =   960
         Width           =   615
      End
      Begin MSMask.MaskEdBox LastDate 
         DataField       =   "LastDate"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1200
         TabIndex        =   27
         Top             =   1680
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
         Format          =   "Short Date"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         Caption         =   "Master Offset"
         Height          =   255
         Index           =   3
         Left            =   2640
         TabIndex        =   32
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label lblLabels 
         Caption         =   "Master Ptr"
         Height          =   255
         Index           =   1
         Left            =   2640
         TabIndex        =   30
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label11 
         Caption         =   "Last Date"
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label10 
         Caption         =   "First Date"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "3"
         Height          =   255
         Left            =   2400
         TabIndex        =   12
         Top             =   960
         Width           =   135
      End
      Begin VB.Label Label3 
         Caption         =   "2"
         Height          =   255
         Left            =   1320
         TabIndex        =   11
         Top             =   960
         Width           =   135
      End
      Begin VB.Label Label2 
         Caption         =   "1"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   135
      End
      Begin VB.Label lblLabels 
         Caption         =   "TourID"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblLabels 
         Caption         =   "Product Classes"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   5
         Top             =   645
         Width           =   2415
      End
      Begin VB.Label lblLabels 
         Caption         =   "Duration:"
         Height          =   255
         Index           =   5
         Left            =   3720
         TabIndex        =   4
         Top             =   960
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmTours"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datPrimaryRS As ADODB.Recordset
Attribute datPrimaryRS.VB_VarHelpID = -1

Private Sub cmbTour_Click()
    ShowTour
End Sub
Private Sub Form_Unload(Cancel As Integer)
  SetMousePointer vb6Default
End Sub
Private Sub LikeProd_Change()
    BuildSQLStmnt
End Sub
Private Sub LikeSubProd_Change()
    BuildSQLStmnt
End Sub
Private Sub LikeTourID_Change()
    BuildSQLStmnt
End Sub
Private Sub BuildSQLStmnt()

    Dim tmpS        As String
    Dim tmpW        As String
    Dim tmpR        As String
    Dim tmpC        As Long
    Dim rs          As ADODB.Recordset
    
    tmpS = ""
    tmpW = ""
    tmpR = ""
    tmpC = 0
    
    On Error GoTo GB_ERR
    
    tmpS = "Select * from Tours"
    If Len(Me.LikeTourID) > 0 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "(Tours.TourID Like '" & FixQuote(Me.LikeTourID) & "%')"
    End If
    If Len(Me.LikeType) > 0 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "([Tours]![Type] Like '" & FixQuote(Me.LikeType) & "%')"
    End If
    If Len(Me.LikeProd) > 0 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "(Tours.Prod Like '" & FixQuote(Me.LikeProd) & "%')"
    End If
    If Len(Me.LikeSubProd) > 0 Then
        If Len(tmpW) > 0 Then
            tmpW = tmpW & " AND "
        End If
        tmpW = tmpW & "(Tours.SubProd Like '" & FixQuote(Me.LikeSubProd) & "%')"
    End If

    tmpR = tmpS
    If Len(tmpW) > 0 Then
        tmpR = tmpR & " Where (" & tmpW & ")"
    Else
        tmpR = tmpR & " Where False"
    End If
    
    On Error Resume Next
    SetMousePointer vb6Hourglass
    Set rs = New ADODB.Recordset
    rs.Open tmpR, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbTour.clear
    With rs
        Do Until .EOF
            Me.cmbTour.AddItem ![TourID] & " - " & ![Descr]
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
    SetMousePointer vb6Normal
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub LikeType_Change()
    BuildSQLStmnt
End Sub
Private Sub ShowTour()

    Dim X           As String
    Dim i           As Long

    On Error Resume Next
    
    X = Me.cmbTour
    i = InStr(1, X, " - ") - 1
    X = "select * from tours where tourid='" & Left$(X, i) & "'"
    Set datPrimaryRS = New ADODB.Recordset
    datPrimaryRS.Open X, gSTDB, adOpenForwardOnly, adLockReadOnly
    
    Set Me.TourID.DataSource = datPrimaryRS
    Set Me.TourDesc.DataSource = datPrimaryRS
    Set Me.DispProd1.DataSource = datPrimaryRS
    Set Me.DispProd2.DataSource = datPrimaryRS
    Set Me.DispProd3.DataSource = datPrimaryRS
    Set Me.Duration.DataSource = datPrimaryRS
    Set Me.FirstDate.DataSource = datPrimaryRS
    Set Me.LastDate.DataSource = datPrimaryRS
    Set Me.MstrOffset.DataSource = datPrimaryRS
    Set Me.MstrPtr.DataSource = datPrimaryRS
    
End Sub
