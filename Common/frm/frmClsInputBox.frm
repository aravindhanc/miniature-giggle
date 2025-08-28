VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmClsInputBox 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "frmClsInputBox"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4575
   ControlBox      =   0   'False
   Icon            =   "frmClsInputBox.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   4575
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtInp 
      Height          =   285
      Index           =   4
      Left            =   135
      TabIndex        =   18
      Top             =   1830
      Width           =   4335
   End
   Begin VB.TextBox txtSelected 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3735
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtInp 
      Height          =   285
      Index           =   3
      Left            =   120
      TabIndex        =   16
      Top             =   2190
      Width           =   1935
   End
   Begin MSComCtl2.DTPicker dtpDateTime 
      Height          =   330
      Index           =   1
      Left            =   2280
      TabIndex        =   4
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
      _Version        =   393216
      Format          =   65404930
      CurrentDate     =   37725
   End
   Begin VB.TextBox txtUpper 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   3240
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtVal 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   2760
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtButton 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   2280
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtDefault 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   1320
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtInpType 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   1800
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin MSComCtl2.DTPicker dtpDateTime 
      Height          =   315
      Index           =   0
      Left            =   2760
      TabIndex        =   3
      Top             =   1080
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      Format          =   65404929
      CurrentDate     =   38180
   End
   Begin VB.Frame frameYesNo 
      Height          =   615
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   2775
      Begin VB.OptionButton optYesNo 
         Caption         =   "No"
         Height          =   255
         Index           =   1
         Left            =   1560
         TabIndex        =   7
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optYesNo 
         Caption         =   "Yes"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.TextBox txtInp 
      Height          =   285
      Index           =   2
      Left            =   270
      TabIndex        =   2
      Top             =   2055
      Width           =   1935
   End
   Begin VB.TextBox txtInp 
      Height          =   285
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   1680
      Width           =   4335
   End
   Begin VB.TextBox txtInp 
      Height          =   285
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   1560
      Width           =   4335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   2160
      Width           =   975
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   2160
      TabIndex        =   8
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label lblPrompt 
      Caption         =   "Label1"
      Height          =   1095
      Left            =   120
      TabIndex        =   10
      Top             =   75
      Width           =   4095
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmClsInputBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const minFormWid    As Single = 4665

Private Sub cmdCancel_Click()
    Me.txtButton = vbCancel
    Me.Hide
End Sub
Private Sub cmdOk_Click()
    Me.txtButton = vbOK
    SetTxtVal
    Me.Hide
End Sub
Private Sub dtpDateTime_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then cmdOk_Click
End Sub
Private Sub Form_Activate()
    
    Dim i       As Integer
    Dim s       As Single
    Dim x       As String
    Dim ok      As Boolean
    Dim selLen  As Long
    
    On Error Resume Next
    
    selLen = Len(txtDefault.Text)
    Me.txtVal = ""
    
    For i = txtInp.LBound To txtInp.UBound
        txtInp(i).Visible = False
        txtInp(i).enabled = False
    Next i
    For i = dtpDateTime.LBound To dtpDateTime.UBound
        dtpDateTime(i).Visible = False
        dtpDateTime(i).enabled = False
    Next i
    frameYesNo.Visible = False
    frameYesNo.enabled = False
    
    ok = True
    Select Case txtInpType
        Case 0
            If txtDefault = "0" Then
                optYesNo(0).Value = False
                optYesNo(1).Value = True
                i = 1
            Else
                optYesNo(1).Value = False
                optYesNo(0).Value = True
                i = 0
            End If
            frameYesNo.Visible = True
            frameYesNo.enabled = True
            optYesNo(i).SetFocus
        Case 1, 2, 3    'integer
            SetTxtInp 2, selLen
        Case 4, 5, 6    'decimal point
            SetTxtInp 3, selLen
        Case 7  'Date
            SetDtpDateTime 0
        Case 8  'binary
            SetTxtInp 4, selLen
        Case 9  'text
            If txtUpper.Text = 1 Then
                SetTxtInp 1, selLen
            Else
                SetTxtInp 0, selLen
            End If
        Case 10 'Time
            SetDtpDateTime 1
        'Case 11 'DateTime
        '    SetDtpDateTime 2
        Case Else
            ok = False
            MsgBox "clsInputBox Control activation error" & _
                    vbCrLf & vbCrLf & _
                    "Box argument was: " & txtInpType & _
                    vbCrLf & vbCrLf & _
                    "Refer to 'clsInputBox' documentation.", _
                    vbCritical, "clsInputBox"
            cmdCancel_Click
    End Select
    
    If ok Then SizeTheForm
    
    GoTo FA_END
    
FA_END:
    Exit Sub
    
End Sub
Private Sub SetTxtInp(Index As Long, selLen As Long)
    Dim i As Integer
    i = CInt(Index)
    txtInp(i) = txtDefault
    txtInp(i).Visible = True
    txtInp(i).enabled = True
    If txtSelected = 1 Then txtInp(i).SelLength = selLen
    txtInp(i).SetFocus
End Sub
Private Sub SetDtpDateTime(Index As Long)
    Dim i As Integer
    i = CInt(Index)
    On Error Resume Next
    dtpDateTime(i).Value = CDate(txtDefault)
    dtpDateTime(i).Visible = True
    dtpDateTime(i).enabled = True
    dtpDateTime(i).SetFocus
End Sub
Private Sub SetTxtVal()
    On Error Resume Next
    Select Case txtInpType
        Case 0
            If optYesNo(0) = True Then
                txtVal = 1
            Else
                txtVal = 0
            End If
        Case 1, 2, 3
            txtVal = txtInp(2).Text
        Case 4, 5, 6
            txtVal = txtInp(3).Text
        Case 7
            txtVal = dtpDateTime(0).Value
        Case 8
            txtVal = txtInp(4).Text
        Case 9
            If txtUpper.Text = 1 Then
                txtVal = txtInp(1).Text
            Else
                txtVal = txtInp(0).Text
            End If
        Case 10
            txtVal = dtpDateTime(1).Value
        'Case 11
        '    txtVal = dtpDateTime(2).Value
    End Select
End Sub
Private Sub SizeTheForm()
    
    Dim w       As Single   'text width
    Dim h       As Single   'text height
    Dim pTop    As Single   'prompt top
    Dim i       As Integer
    
    Const minW  As Single = 315
    Const minH  As Single = 315
    
    On Error Resume Next
    
    w = TextWidth(Me.lblPrompt.Caption)
    h = TextHeight(Me.lblPrompt.Caption)
    If w < minW Then w = minW
    If h < minH Then h = minH
    Me.lblPrompt.height = h
    Me.lblPrompt.width = w + 150
    Me.txtInp(0).Top = _
        Me.lblPrompt.Top + Me.lblPrompt.height + 150
    
    With txtInp(0)
        For i = txtInp.LBound + 1 To txtInp.UBound
            txtInp(i).Move .Left, .Top
        Next i
        frameYesNo.Move .Left, .Top
        For i = Me.dtpDateTime.LBound To Me.dtpDateTime.UBound
            dtpDateTime(i).Move .Left, .Top
        Next i
    End With
    With Me.frameYesNo
        Me.cmdCancel.Top = .Top + .height + 150
        Me.cmdOK.Top = Me.cmdCancel.Top
    End With
    
    Me.height = Me.cmdCancel.Top + Me.cmdCancel.height + 450
    Me.width = Me.lblPrompt.width + Me.lblPrompt.Left + 150
    If Me.width < Me.txtInp(0).width Then Me.width = Me.txtInp(0).Left + Me.txtInp(0).width + 150
    If Me.width < minFormWid Then Me.width = minFormWid
    Me.FontBold = True
    w = TextWidth(Me.Caption) + 450
    Me.FontBold = False
    If Me.width < w Then Me.width = w
    
End Sub
Private Sub Form_Load()
    Dim i   As Integer
    Me.txtButton = vbCancel
End Sub
Private Sub txtInp_KeyPress(Index As Integer, KeyAscii As Integer)

    If KeyAscii = 13 Then
        cmdOk_Click
    Else
        Select Case Index
            '0 accept anything
            Case 1  'Uppercase only
                KeyAscii = cv.UCaseAscii(KeyAscii)
            Case 2  'Integer
                KeyAscii = cv.IntChar(KeyAscii)
            Case 3  'Numeric
                KeyAscii = cv.DecimalChar(KeyAscii)
            Case 4  'binary
                KeyAscii = cv.BinaryChar(KeyAscii)
        End Select
    End If
End Sub
