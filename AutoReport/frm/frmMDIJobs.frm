VERSION 5.00
Begin VB.MDIForm frmMDIJobs 
   BackColor       =   &H8000000C&
   Caption         =   "Job Scheduler"
   ClientHeight    =   6750
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   10800
   Icon            =   "frmMDIJobs.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   1
      Left            =   360
      Top             =   0
   End
   Begin VB.Timer timerCycle 
      Enabled         =   0   'False
      Index           =   0
      Left            =   0
      Top             =   0
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileJobs 
         Caption         =   "&Job Definitions"
      End
      Begin VB.Menu menFileRptDef 
         Caption         =   "&Report Definitions"
      End
      Begin VB.Menu menFileApps 
         Caption         =   "&Application Definitions"
      End
      Begin VB.Menu menFileD1 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu menData 
      Caption         =   "&Data"
      Begin VB.Menu menDataBatch 
         Caption         =   "&Batch Queues"
      End
      Begin VB.Menu menDataDeliv 
         Caption         =   "&Multiple Delivery Points"
      End
      Begin VB.Menu menDataJobCat 
         Caption         =   "&Job Categories"
      End
      Begin VB.Menu menDataRptCat 
         Caption         =   "&Report Categories"
      End
      Begin VB.Menu menDataRptSubCat 
         Caption         =   "Report &Sub-Categories"
      End
      Begin VB.Menu menDataJobTypes 
         Caption         =   "Job &Types"
      End
      Begin VB.Menu menDataD1 
         Caption         =   "-"
      End
      Begin VB.Menu menDataDefs 
         Caption         =   "&Default Settings"
      End
      Begin VB.Menu menDataB2 
         Caption         =   "-"
      End
      Begin VB.Menu menDataPrint 
         Caption         =   "&Print Job Definitions"
      End
   End
   Begin VB.Menu menQueues 
      Caption         =   "&Queues"
      Begin VB.Menu menQInput 
         Caption         =   "&Input Queue"
      End
      Begin VB.Menu menQExe 
         Caption         =   "E&xecute Queue"
      End
      Begin VB.Menu menQAll 
         Caption         =   "&All Queues"
      End
   End
   Begin VB.Menu menWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu menWinCascade 
         Caption         =   "&Cascade"
      End
      Begin VB.Menu menWinHor 
         Caption         =   "Tile Hori&zontal"
      End
      Begin VB.Menu menWinVer 
         Caption         =   "Tile &Vertical"
      End
      Begin VB.Menu menWinB1 
         Caption         =   "-"
      End
      Begin VB.Menu menWinCloseAll 
         Caption         =   "Close &All Windows"
      End
   End
   Begin VB.Menu menHelp 
      Caption         =   "&Help"
      Begin VB.Menu menHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmMDIJobs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cMfrmMinHeight    As Long = 8040
Const cMfrmMinWidth     As Long = 10485

Private Sub MDIForm_Load()
    AutoReport_Init
    Me.Width = cMfrmMinWidth
    Me.Height = cMfrmMinHeight
End Sub
Private Sub MDIForm_Resize()
    On Error Resume Next
    If Me.Height < cMfrmMinHeight Then Me.Height = cMfrmMinHeight
    If Me.Width < cMfrmMinWidth Then Me.Width = cMfrmMinWidth
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    On Error Resume Next
    Dim i   As Integer
    Do Until Forms.Count < 2
        For i = 0 To Forms.Count - 1
            If Forms(i).Name <> "frmMDIJobs" Then
                Unload Forms(i)
                Exit For
            End If
        Next i
    Loop
End Sub
Private Sub menDataBatch_Click()
    frmAutoRptJobQueues.Show
End Sub
Private Sub menDataDefs_Click()
    frmARDefaults.Show
End Sub
Private Sub menDataDeliv_Click()
    frmARDeliveryEnt.Show
End Sub
Private Sub menDataJobCat_Click()
    frmAutoRptJobCat.Show
End Sub
Private Sub menDataJobTypes_Click()
    frmAutoRptJobTypes.Show
End Sub
Private Sub menDataPrint_Click()
    Dim x       As String
    Dim i       As Long
    RunCrystalReport 119, 0, x, 0, i, True
End Sub
Private Sub menDataRptCat_Click()
    frmAutoRptCategories.Show
End Sub
Private Sub menDataRptSubCat_Click()
    frmAutoRptSubCat.Show
End Sub
Private Sub menFileApps_Click()
    frmARApps.Show
End Sub
Private Sub menFileExit_Click()
    Unload Me
End Sub
Private Sub menFileJobs_Click()
    frmAutoRpt.Show
End Sub
Private Sub menFileRptDef_Click()
    frmARReport.Show
End Sub
Private Sub menHelpAbout_Click()
    frmAbout.Show vbModal, Me
End Sub
Private Sub menQAll_Click()
    frmAutoRptAllQueues.Show
End Sub
Private Sub menQExe_Click()
    frmARSchedExecuteQ.Show
End Sub
Private Sub menQInput_Click()
    frmARSchedInputQ.Show
End Sub
Private Sub menWinCascade_Click()
    Me.Arrange vbCascade
End Sub
Private Sub menWinCloseAll_Click()
    Dim i           As Integer
    Dim numF        As Integer
    Dim mainF       As String
    
    numF = Forms.Count
    mainF = Me.Name
    'leave the MDI and MAPI forms loaded
    Do Until numF < 3
        i = 0
        For i = 0 To numF - 1
            If Forms(i).Name <> mainF And Forms(i).Name <> "frmMAPI" Then
                Unload Forms(i)
                Exit For
            End If
        Next i
        numF = Forms.Count
    Loop
End Sub
Private Sub menWinHor_Click()
    Me.Arrange vbTileHorizontal
End Sub
Private Sub menWinVer_Click()
    Me.Arrange vbTileVertical
End Sub
Private Sub timerCycle_Timer(Index As Integer)

    Dim jsID    As Long
    
    jsID = 0
    triggerCount(Index) = triggerCount(Index) + 1
    If triggerCount(Index) > triggerInterval(Index) - 1 Then
        triggerCount(Index) = 0
        UpdateScreens
    End If
End Sub
Private Sub UpdateScreens()
    
    Dim f1      As frmARSchedInputQ
    Dim t       As String
    Dim i       As Long
    
    t = "frmARSchedInputQ"
    If IsLoaded(t) Then
        i = NullToZero(frmARSchedInputQ.txtFire)
        i = i + 1
        frmARSchedInputQ.txtFire = i
    End If

End Sub

