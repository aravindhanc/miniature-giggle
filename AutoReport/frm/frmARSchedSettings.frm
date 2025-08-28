VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frmARSchedSettings 
   Caption         =   "Settings"
   ClientHeight    =   3330
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7080
   Icon            =   "frmARSchedSettings.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3330
   ScaleWidth      =   7080
   Begin VB.TextBox txtFire 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Left            =   4680
      TabIndex        =   35
      Top             =   480
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Timer Timer1 
      Left            =   3840
      Top             =   240
   End
   Begin VB.Frame frameTabs 
      Caption         =   "Settings"
      Height          =   3255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6975
      Begin VB.CheckBox chkMonMode 
         Alignment       =   1  'Right Justify
         Caption         =   "Monitor Mode"
         Height          =   255
         Left            =   5280
         TabIndex        =   45
         Top             =   2400
         Width           =   1455
      End
      Begin VB.CommandButton cmdSetStreams 
         Caption         =   "Set"
         Height          =   255
         Left            =   4320
         TabIndex        =   39
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox txtStreams 
         Height          =   285
         Left            =   2520
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox txtRunStatusTF 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   34
         Text            =   "txtRunStatus"
         Top             =   1920
         Width           =   1740
      End
      Begin VB.CommandButton cmdStopStartTF 
         Caption         =   "Start"
         Height          =   255
         Left            =   2520
         TabIndex        =   33
         Top             =   1920
         Width           =   615
      End
      Begin VB.TextBox txtCycTF 
         Height          =   285
         Left            =   1560
         TabIndex        =   31
         Top             =   1920
         Width           =   375
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   0
         Left            =   1560
         TabIndex        =   23
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   1
         Left            =   1560
         TabIndex        =   22
         Top             =   840
         Width           =   375
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   2
         Left            =   1560
         TabIndex        =   21
         Top             =   1200
         Width           =   375
      End
      Begin VB.TextBox txtCyc 
         Height          =   285
         Index           =   3
         Left            =   1560
         TabIndex        =   20
         Top             =   1560
         Width           =   375
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   0
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   19
         Text            =   "txtRunStatus"
         Top             =   480
         Width           =   1740
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   1
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   18
         Text            =   "txtRunStatus"
         Top             =   840
         Width           =   1740
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   2
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   17
         Text            =   "txtRunStatus"
         Top             =   1200
         Width           =   1740
      End
      Begin VB.TextBox txtRunStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         Height          =   285
         Index           =   3
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   16
         Text            =   "txtRunStatus"
         Top             =   1560
         Width           =   1740
      End
      Begin VB.CommandButton cmdCycSet 
         Caption         =   "Set cycle times as above"
         Height          =   375
         Left            =   120
         TabIndex        =   15
         Top             =   2760
         Width           =   2295
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   0
         Left            =   2520
         TabIndex        =   14
         Top             =   480
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   13
         Top             =   840
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   2
         Left            =   2520
         TabIndex        =   12
         Top             =   1200
         Width           =   615
      End
      Begin VB.CommandButton cmdStopStart 
         Caption         =   "Start"
         Height          =   255
         Index           =   3
         Left            =   2520
         TabIndex        =   11
         Top             =   1560
         Width           =   615
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   840
         Width           =   885
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   1200
         Width           =   885
      End
      Begin VB.TextBox txtRunTick 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   5040
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   1560
         Width           =   885
      End
      Begin VB.CommandButton cmdStartAllQueues 
         Caption         =   "Start All Queues"
         Height          =   375
         Left            =   2760
         TabIndex        =   6
         Top             =   2760
         Width           =   1815
      End
      Begin VB.CommandButton cmdStopAllQueues 
         Caption         =   "Stop All Queues"
         Height          =   375
         Left            =   4920
         TabIndex        =   5
         Top             =   2760
         Width           =   1815
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   480
         Width           =   885
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   840
         Width           =   885
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1200
         Width           =   885
      End
      Begin VB.TextBox txtUsePct 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   5880
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1560
         Width           =   885
      End
      Begin VB.Label Label3 
         Caption         =   "sec"
         Height          =   255
         Index           =   4
         Left            =   2040
         TabIndex        =   44
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "min"
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   43
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "sec"
         Height          =   255
         Index           =   2
         Left            =   2040
         TabIndex        =   42
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "sec"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   41
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "sec"
         Height          =   255
         Index           =   0
         Left            =   2040
         TabIndex        =   40
         Top             =   480
         Width           =   375
      End
      Begin MSForms.SpinButton spinStreams 
         Height          =   255
         Left            =   3480
         TabIndex        =   38
         Top             =   2400
         Width           =   615
         Size            =   "1085;450"
         Max             =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Execution Streams (0 to 255)"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   2400
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "This Form"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   32
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Queue Displays"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   30
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Submitter"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   29
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Execute"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   28
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Housekeeping"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Cycle Times"
         Height          =   255
         Index           =   4
         Left            =   1560
         TabIndex        =   26
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Ticks"
         Height          =   255
         Index           =   5
         Left            =   4920
         TabIndex        =   25
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Usage"
         Height          =   255
         Index           =   6
         Left            =   6120
         TabIndex        =   24
         Top             =   240
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmARSchedSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lvCycle         As Long

Private Sub chkMonMode_Click()
    If Me.chkMonMode = 1 Then
        monitorMode = True
    Else
        monitorMode = False
    End If
End Sub
Private Sub cmdCycSet_Click()
    Dim i   As Integer
    Dim e   As Boolean
    On Error Resume Next
    e = False
    For i = Me.txtCyc.lbound To Me.txtCyc.ubound
        exeCycle(i) = CLng(Me.txtCyc(i)) * 1000
        If Err <> 0 Then
            e = True
            EHandlerADO Err.Number, Err.Description
        End If
    Next i
    If Not e Then
        Me.cmdCycSet.Enabled = False
    End If
End Sub
Private Sub cmdSetStreams_Click()
    Dim s       As Long
    Dim i       As Long
    Dim c       As Long
    s = Me.txtStreams
    If gCPC_maxSons < s Then
        gCPC_maxSons = s
    Else
        If gCP_numSons < s Then
            gCPC_maxSons = s
        Else
            MsgBox gCP_numSons & _
                " streams already being processed.", _
                vbInformation, App.Title
        End If
    End If
    gExeStreams = gCPC_maxSons
    
End Sub
Private Sub cmdStopStart_Click(Index As Integer)
    
    Dim m       As mdiARScheduler
    Dim f       As String
    Dim i       As Integer
    Dim b       As Boolean
    
    With Me.cmdStopStart(Index)
        If .Caption = "Stop" Then
            .Caption = "Start"
            Me.txtRunStatus(Index) = "Paused"
            exeRunning(Index) = False
            mdiARScheduler.timerCycle(Index).Enabled = False
        Else
            .Caption = "Stop"
            Me.txtRunStatus(Index) = "Running"
            exeRunning(Index) = True
            mdiARScheduler.timerCycle(Index).Interval = exeCycle(Index)
            mdiARScheduler.timerCycle(Index).Enabled = True
        End If
    End With

    Select Case Index
        Case 0
            UpdateQStatCaption 0, 1, 2
        Case 1
            UpdateQStatCaption 1
        Case 2
            UpdateQStatCaption 2
    End Select
End Sub
Private Sub cmdStartAllQueues_Click()
    Dim Index       As Integer
    For Index = Me.cmdStopStart.lbound To Me.cmdStopStart.ubound
        If Me.cmdStopStart(Index).Caption = "Start" Then
            cmdStopStart_Click Index
        End If
    Next Index
    If Me.cmdStopStartTF.Caption = "Start" Then
        cmdStopStartTF_Click
    End If
End Sub
Private Sub cmdStopAllQueues_Click()
    Dim Index       As Integer
    For Index = Me.cmdStopStart.lbound To Me.cmdStopStart.ubound
        If Me.cmdStopStart(Index).Caption = "Stop" Then
            cmdStopStart_Click Index
        End If
    Next Index
    If Me.cmdStopStartTF.Caption = "Stop" Then
        cmdStopStartTF_Click
    End If
End Sub
Private Sub cmdStopStartTF_Click()
    With Me.cmdStopStartTF
        If .Caption = "Stop" Then
            .Caption = "Start"
            Me.Timer1.Enabled = False
            Me.txtRunStatusTF = "Paused"
        Else
            .Caption = "Stop"
            Me.Timer1.Enabled = True
            Me.txtRunStatusTF = "Running"
        End If
    End With
    
End Sub
Private Sub Form_Load()

    Dim i       As Integer
           
    lvCycle = 10000
    With Me.Timer1
        .Enabled = False
        .Interval = lvCycle
    End With
    Me.frameTabs.Caption = ""
    Me.frameTabs.BorderStyle = 0
    
    For i = 0 To maxQ - 1
        If exeRunning(i) Then
            Me.cmdStopStart(i).Caption = "Stop"
            Me.txtRunStatus(i) = "Running"
        Else
            Me.cmdStopStart(i).Caption = "Start"
            Me.txtRunStatus(i) = "Paused"
        End If
        Me.txtCyc(i) = exeCycle(i) / 1000
    Next i
    Me.txtCycTF = lvCycle / 1000
    If Me.Timer1.Enabled Then
        Me.cmdStopStartTF.Caption = "Stop"
        Me.txtRunStatusTF = "Running"
    Else
        Me.cmdStopStartTF.Caption = "Start"
        Me.txtRunStatusTF = "Paused"
    End If
    Me.txtStreams = gExeStreams
    Me.spinStreams.Value = gExeStreams
    If monitorMode Then
        Me.chkMonMode = 1
    Else
        Me.chkMonMode = 0
    End If
    UpdateRunStats
   
End Sub
Private Sub Form_Resize()
    On Error Resume Next
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If IsLoaded("mdiARScheduler") Then
        mdiARScheduler.menVwOptions.Checked = False
    End If
End Sub
Private Sub UpdateRunStats()
    Dim Index       As Integer
    For Index = 0 To maxQ - 1
        If mdiARScheduler.timerCycle(Index).Enabled Then
            Me.txtRunStatus(Index) = "Iterations=" & _
                exeInModule(Index)
        Else
            Me.txtRunStatus(Index) = "Paused"
        End If
        Me.txtRunStatus(Index).Refresh
        Me.txtRunTick(Index) = exeTick(Index)
        Me.txtRunTick(Index).Refresh
    Next Index
    UpdateUsage
End Sub
Private Sub UpdateUsage()
    
    Dim i       As Integer
    Dim t       As Double
    Dim w       As Double
    Dim d       As Double
    
    t = 0#
    w = 0#
    For i = 0 To maxQ - 1
        t = t + CDbl(exeTick(i))
        w = w + (CDbl(exeTick(i)) * CDbl(exeCycle(i)))
    Next i
    For i = 0 To maxQ - 1
        If w <> 0# Then
            d = (CDbl(exeTick(i)) * CDbl(exeCycle(i))) / w
        Else
            d = 0#
        End If
        Me.txtUsePct(i) = Format(d, "0.00%")
    Next i
End Sub
Private Sub spinStreams_Change()
    Me.txtStreams = Me.spinStreams.Value
End Sub
Private Sub Timer1_Timer()
    UpdateRunStats
End Sub
Private Sub txtCyc_Change(Index As Integer)
    Me.cmdCycSet.Enabled = True
End Sub
Private Sub txtFire_Change()
    UpdateRunStats
End Sub
