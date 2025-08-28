VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.MDIForm mdiSecMenuMaint 
   BackColor       =   &H8000000C&
   Caption         =   "Menu Maintenance"
   ClientHeight    =   6180
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   9585
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   960
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList gImageList 
      Left            =   2880
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menDataBuild 
         Caption         =   "Menu &Builder"
      End
      Begin VB.Menu menDataObj 
         Caption         =   "Menu Ob&jects"
      End
      Begin VB.Menu menDataGNames 
         Caption         =   "&Group Names"
      End
      Begin VB.Menu menFileAccess 
         Caption         =   "Assign Groups by &Object"
      End
      Begin VB.Menu menFileAssgn2 
         Caption         =   "Assign Objects by &Group"
      End
      Begin VB.Menu menFileSampl 
         Caption         =   "&Sample Menu"
      End
      Begin VB.Menu menFileB1 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu menTool 
      Caption         =   "&Tools"
      Begin VB.Menu menToolOpt 
         Caption         =   "&Options"
      End
      Begin VB.Menu menToolImages 
         Caption         =   "Reload &Images"
      End
      Begin VB.Menu menToolTest 
         Caption         =   "Test"
      End
   End
   Begin VB.Menu menWin 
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
Attribute VB_Name = "mdiSecMenuMaint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cMinH     As Long = 5400
Const cMinw     As Long = 7395
    
Private Sub MDIForm_Load()
    Me.Height = 6870
    Me.Width = 9705
    LoadGlobalImages
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    menFileExit_Click
End Sub
Private Sub menDataBuild_Click()
    frmSecMenBuild.Show
End Sub
Private Sub menDataGNames_Click()
    frmSecGroupNames.Show
End Sub
Private Sub menDataObj_Click()
    frmSecObjects.Show
End Sub
Private Sub menFileAccess_Click()
    frmSecObjGroups.Show
End Sub
Private Sub menFileAssgn2_Click()
    frmSecObjGroups2.Show
End Sub
Private Sub menFileExit_Click()
    Dim i   As Integer
    Dim j   As Integer
    j = Forms.Count
    Do Until j < 2
        i = 0
        Do Until i > j - 1
            If Forms(i).Name <> Me.Name Then
                Unload Forms(i)
                i = j
            Else
                i = i + 1
            End If
        Loop
        j = Forms.Count
    Loop
    Unload Me
End Sub
Private Sub menFileSampl_Click()
    If gSelected_MenuDef = 0 Then
        frmMenuDefPopUp.Show vbModal, Me
    End If
    frmMenuOptions.Show , Me
End Sub
Private Sub menToolImages_Click()
    LoadGlobalImages
End Sub
Private Sub menToolOpt_Click()
    frmSecProgOptions.Show vbModal, Me
End Sub
Private Sub menToolTest_Click()
    'Form1.Show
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
    'leave only the MDI loaded
    Do Until numF < 2
        i = 0
        For i = 0 To numF - 1
            If Forms(i).Name <> mainF Then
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
Private Sub LoadGlobalImages()

    Dim pIdx        As Integer
    Dim i           As Integer
    Dim j           As Integer
    
    On Error GoTo LIL_ERR
    
    pIdx = 1
    Me.gImageList.ListImages.Clear
'**********************************************
'*****      DO NOT CHANGE THIS ORDER      *****
'*****    ADD ANY NEW ITEMS AT THE END    *****
'**********************************************
    LII pIdx, "find", "find.bmp"
    LII pIdx, "new", "new.bmp"
    LII pIdx, "disabled", "disabled.bmp"
    LII pIdx, "enabled", "enabled.bmp"
    LII pIdx, "smopen", "smopen.bmp"
    LII pIdx, "smprint", "smprint.bmp"
    LII pIdx, "smsave", "smsave.bmp"
    LII pIdx, "lgopen", "lgopen.bmp"
    LII pIdx, "lgprint", "lgprint.bmp"
    LII pIdx, "lgsave", "lgsave.bmp"
    LII pIdx, "report", "report.bmp"
    LII pIdx, "form", "form.bmp"
    LII pIdx, "module", "wizard.bmp"
    LII pIdx, "application", "apps.bmp"
    LII pIdx, "menu", "menu.bmp"
    LII pIdx, "allobjects", "shape.bmp"
    defMenuImage = pIdx
    LII pIdx, "closed", "clsdfold.bmp"
    LII pIdx, "open", "expand.bmp"
    LII pIdx, "icorefresh", "refresh.ico"
    LII pIdx, "icoclsfold", "clsdfold.ico"
    LII pIdx, "icoopenfold", "openfold.ico"
    LII pIdx, "save", "save.bmp"
    LII pIdx, "icodelete", "icodelete.ico"
    LII pIdx, "icoerase", "erase02.ico"
    LII pIdx, "icochild", "icobloke.ico"
    LII pIdx, "redo", "redo.bmp"
    LII pIdx, "undo", "undo.bmp"
    LII pIdx, "add1sib", "arw01up.ico"
    LII pIdx, "addlsib", "arw01dn.ico"
    LII pIdx, "menudefs", "ctrpanel.ico"
    LII pIdx, "menus", "crdfle07.ico"
    LII pIdx, "menutopics", "client.ico"
    LII pIdx, "man1", "process.ico"
    LII pIdx, "man2", "icoBellboy.ico"
    LII pIdx, "rpt1", "arpt.ico"
    LII pIdx, "timer", "timer01.ico"
    LII pIdx, "dbupdate", "icoUpdate.ico"
    LII pIdx, "dbtable", "table.ico"
    LII pIdx, "sql1", "passthru.ico"
    LII pIdx, "sql2", "sql.ico"
    LII pIdx, "bus", "icobus1.ico"
LIL_END:
    Exit Sub
LIL_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    GoTo LIL_END
End Sub
Private Sub LII(pIdx As Integer, pKey As String, pTxt As String)
    Dim x       As String
    Dim i       As Long
    
    On Error Resume Next

    x = gGraphicsFolder & pTxt
    i = Len(Dir(x))
    Me.gImageList.ListImages.Add _
        pIdx, pKey, LoadPicture(x)
    If Err <> 0 Then
        MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    Else
        pIdx = pIdx + 1
    End If
End Sub



