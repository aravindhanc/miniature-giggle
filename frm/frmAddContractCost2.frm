VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddContractCost2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Date Range"
   ClientHeight    =   4740
   ClientLeft      =   2445
   ClientTop       =   3330
   ClientWidth     =   7545
   Icon            =   "frmAddContractCost2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4740
   ScaleWidth      =   7545
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      Caption         =   "Begin /End Date"
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2055
      Begin VB.CheckBox chkCon 
         Caption         =   "Consecutive"
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   960
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker dtItem 
         Height          =   315
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   57278465
         CurrentDate     =   36949
      End
      Begin MSComCtl2.DTPicker dtItem 
         Height          =   315
         Index           =   1
         Left            =   360
         TabIndex        =   2
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   57278465
         CurrentDate     =   36949
      End
   End
   Begin VB.Frame fraWknd 
      Caption         =   "&Weekend Day(s):"
      Height          =   615
      Left            =   2280
      TabIndex        =   12
      Top             =   840
      Width           =   5175
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Tag             =   "S"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   4440
         TabIndex        =   19
         Tag             =   "J"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   3840
         TabIndex        =   18
         Tag             =   "F"
         Top             =   240
         Width           =   495
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   3120
         TabIndex        =   17
         Tag             =   "Q"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   16
         Tag             =   "W"
         Top             =   240
         Width           =   735
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   15
         Tag             =   "T"
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox chkWkend 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   14
         Tag             =   "M"
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Free Code"
      Height          =   1455
      Left            =   3720
      TabIndex        =   25
      Top             =   1560
      Width           =   3735
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   2
         Left            =   3120
         TabIndex        =   33
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   2640
         TabIndex        =   32
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   2160
         TabIndex        =   31
         Text            =   "0"
         Top             =   960
         Width           =   345
      End
      Begin VB.OptionButton optFree 
         Caption         =   "Free/Pax/Max"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   30
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton optFree 
         Caption         =   "Free Days/Stay Duration"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   27
         Top             =   600
         Width           =   2295
      End
      Begin VB.OptionButton optFree 
         Caption         =   "None"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   26
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   4
         Left            =   3120
         TabIndex        =   29
         Text            =   "0"
         Top             =   600
         Width           =   345
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   3
         Left            =   2640
         TabIndex        =   28
         Text            =   "0"
         Top             =   600
         Width           =   345
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Allotment Code"
      Height          =   1455
      Left            =   120
      TabIndex        =   20
      Top             =   1560
      Width           =   3495
      Begin VB.CheckBox chkShare 
         Caption         =   "Share Allowed?"
         Height          =   255
         Left            =   1680
         TabIndex        =   42
         Top             =   240
         Width           =   1575
      End
      Begin VB.OptionButton optAllot 
         Caption         =   "Freesale"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   21
         Top             =   280
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optAllot 
         Caption         =   "On Request"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   22
         Top             =   560
         Width           =   1215
      End
      Begin VB.OptionButton optAllot 
         Caption         =   "Allot. Code"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   23
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         DataField       =   "SIC"
         DataSource      =   "DataCtl(0)"
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   5
         Left            =   240
         MaxLength       =   20
         TabIndex        =   24
         Text            =   "FREESALE"
         Top             =   1080
         Width           =   3105
      End
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   735
      Index           =   6
      Left            =   3840
      MaxLength       =   110
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   37
      Top             =   3360
      Width           =   3585
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      ForeColor       =   &H00000000&
      Height          =   675
      Index           =   7
      Left            =   120
      MaxLength       =   255
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   35
      Top             =   3360
      Width           =   3585
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   585
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   7545
      TabIndex        =   41
      Top             =   4155
      Width           =   7545
      Begin VB.CommandButton btnsel 
         Caption         =   "Save"
         Height          =   375
         Index           =   0
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   2
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame fraSell 
      Caption         =   "Sell &Day(s):"
      Height          =   615
      Left            =   2280
      TabIndex        =   4
      Top             =   120
      Width           =   5175
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Sun"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Tag             =   "S"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Mon"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   6
         Tag             =   "M"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Tue"
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   7
         Tag             =   "T"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Wed"
         Height          =   255
         Index           =   3
         Left            =   2280
         TabIndex        =   8
         Tag             =   "W"
         Top             =   240
         Value           =   1  'Checked
         Width           =   735
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Thu"
         Height          =   255
         Index           =   4
         Left            =   3120
         TabIndex        =   9
         Tag             =   "Q"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Fri"
         Height          =   255
         Index           =   5
         Left            =   3840
         TabIndex        =   10
         Tag             =   "F"
         Top             =   240
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox chkselldate 
         Alignment       =   1  'Right Justify
         Caption         =   "Sat"
         Height          =   255
         Index           =   6
         Left            =   4440
         TabIndex        =   11
         Tag             =   "J"
         Top             =   240
         Value           =   1  'Checked
         Width           =   615
      End
   End
   Begin VB.CheckBox chkVouch 
      Caption         =   "Print &Voucher"
      Height          =   255
      Left            =   3840
      TabIndex        =   36
      Top             =   3120
      Width           =   1335
   End
   Begin VB.Label lbl 
      Caption         =   "Voucher Comments:"
      Height          =   255
      Index           =   2
      Left            =   5280
      TabIndex        =   40
      Top             =   3120
      Width           =   1815
   End
   Begin VB.Label lbl 
      Caption         =   "Invoice Comments:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   34
      Top             =   3120
      Width           =   1815
   End
End
Attribute VB_Name = "frmAddContractCost2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer


Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer

    Select Case Index
    Case 0:         'Save Component
        If DateDiff("d", Format(dtItem(0).Value, gDateFmt), Format(dtItem(1).Value, gDateFmt)) < 0 Then
            Call MsgBox("Begin Date must start before End date.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        If Len(Trim$(txtItem(5).Text)) <= 0 Then
            Call MsgBox("An Allotment Code Must Be Entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        If optFree(1).Value = True Then
            If Val(txtItem(3).Text) <= 0 Or Val(txtItem(4).Text) <= 0 Then
                Call MsgBox("Free Days and Stay Duration must be greater than 0 for the Free Code.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        ElseIf optFree(2).Value = True Then
            If Val(txtItem(0).Text) <= 0 Or Val(txtItem(1).Text) <= 0 Then
                Call MsgBox("Free & Max numbers must be greater than 0 for the Free Code.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        End If
        
        txtSQL$ = "SELECT start_date, end_date FROM contract WHERE contract_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If DateDiff("d", RECSET(0)("start_date"), Format(dtItem(0).Value, gDateFmt)) < 0 Then
                Call MsgBox("Begin Date preceeds the start date (" & RECSET(0)("start_date") & ") of the contract.", vbExclamation, GetAppTitle)
                dtItem(0).SetFocus
                Exit Sub
            End If
            If DateDiff("d", RECSET(0)("end_date"), Format(dtItem(1).Value, gDateFmt)) > 0 Then
                Call MsgBox("End Date exceeds the end date (" & RECSET(0)("end_date") & ") of the contract.", vbExclamation, GetAppTitle)
                dtItem(1).SetFocus
                Exit Sub
            End If
            gCHANGEITEM = True
        End If
        Me.Hide
        
    Case 1:         'Dash
    
    Case 2:         'Close
        Unload Me
    End Select
    
End Sub
Private Sub chkCon_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub chkselldate_Click(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub chkShare_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub chkVouch_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub chkWkend_Click(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub dtItem_Change(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub Form_Activate()
    Dim i&
    If Len(fraSell.Tag) = 7 Then
        For i& = 0 To 6
            chkselldate(i&).Value = 0
        Next i
        For i& = 0 To 6
            If mId(fraSell.Tag, i& + 1, 1) <> "-" Then
                chkselldate(i&).Value = 1
            End If
        Next i&
    End If
    If Len(fraWknd.Tag) = 7 Then
        For i& = 0 To 6
            chkWkend(i&).Value = 0
        Next i
        For i& = 0 To 6
            If mId(fraWknd.Tag, i& + 1, 1) <> "-" Then
                chkWkend(i&).Value = 1
            End If
        Next i&
    End If
    Loading = False
    
End Sub
Private Sub Form_Load()
Dim i As Integer

    Loading = True
    For i = 0 To 1
        dtItem(i).Format = dtpCustom
        dtItem(i).CustomFormat = gDateFmt
        dtItem(i).Value = Format(Now, gDateFmt)
    Next i
    
    Call optFree_Click(0)
    
End Sub
Private Sub optAllot_Click(Index As Integer)
    If Not Loading Then
        Select Case Index:
        Case 0:
            txtItem(5).Text = "FREESALE"
            txtItem(5).enabled = False
        Case 1:
            txtItem(5).Text = "ONREQUEST"
            txtItem(5).enabled = False
        Case 2:
            txtItem(5).Text = ""
            txtItem(5).enabled = True
        End Select
        btnsel(0).enabled = True
    End If
End Sub
Private Sub optFree_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:
        For i = 0 To 4
            txtItem(i).enabled = False
        Next i
    Case 1:
        For i = 3 To 4
            txtItem(i).enabled = True
        Next i
        For i = 0 To 2
            txtItem(i).enabled = False
        Next i
    Case 2:
        For i = 3 To 4
            txtItem(i).enabled = False
        Next i
        For i = 0 To 2
            txtItem(i).enabled = True
        Next i
    End Select
    
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0, 1, 2, 3, 4
            KeyAscii = cv.IntChar(KeyAscii)
        Case 5
            KeyAscii = cv.UCaseAscii(KeyAscii)
    End Select
End Sub
