VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " "
   ClientHeight    =   6120
   ClientLeft      =   1290
   ClientTop       =   795
   ClientWidth     =   7095
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6120
   ScaleWidth      =   7095
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.StatusBar stat 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   16
      Top             =   5865
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   8819
            MinWidth        =   8819
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   2
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "1/10/2003"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   2
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "11:51 AM"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   5
      Left            =   4080
      Picture         =   "frmMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      Tag             =   "Reports"
      Top             =   3240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   4
      Left            =   4080
      Picture         =   "frmMain.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Operations"
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   7
      Left            =   4080
      Picture         =   "frmMain.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   7
      Tag             =   "Exit"
      Top             =   4920
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   6
      Left            =   4080
      Picture         =   "frmMain.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   6
      Tag             =   "Dictionary Items"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   0
      Left            =   720
      Picture         =   "frmMain.frx":154A
      Style           =   1  'Graphical
      TabIndex        =   0
      Tag             =   "Customers"
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   3
      Left            =   720
      Picture         =   "frmMain.frx":198C
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "Packages"
      Top             =   4920
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   2
      Left            =   720
      Picture         =   "frmMain.frx":1DCE
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Contracts"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   1
      Left            =   720
      Picture         =   "frmMain.frx":2210
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "Supplier Information"
      Top             =   3240
      Width           =   615
   End
   Begin MSComDlg.CommonDialog CMDprnt 
      Left            =   0
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      InitDir         =   "c:\"
      MaxFileSize     =   2048
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   5
      Left            =   4920
      TabIndex        =   15
      Top             =   3360
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   4
      Left            =   4920
      TabIndex        =   14
      Top             =   2520
      Width           =   1935
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   7200
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   7200
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Shape Shape1 
      BorderWidth     =   2
      Height          =   1920
      Left            =   480
      Top             =   240
      Width           =   6015
   End
   Begin VB.Image Image1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   720
      Stretch         =   -1  'True
      Top             =   360
      Width           =   4935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   6
      Left            =   4920
      TabIndex        =   12
      Top             =   4200
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   2
      Left            =   1560
      TabIndex        =   10
      Top             =   4200
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   1
      Left            =   1560
      TabIndex        =   9
      Top             =   3360
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   0
      Left            =   1560
      TabIndex        =   8
      Top             =   2520
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   7
      Left            =   4920
      TabIndex        =   13
      Top             =   5040
      Width           =   1935
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   3
      Left            =   1560
      TabIndex        =   11
      Top             =   5040
      Width           =   1935
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "E&xit"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Connections"
      Index           =   1
      Begin VB.Menu conmnu 
         Caption         =   "&Disconnect"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "C&ustomers ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Suppliers ..."
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Contracts ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Packages ..."
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Operations"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Reports ..."
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Dictionary ..."
         Index           =   6
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   3
      Begin VB.Menu hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu hlpmnu 
         Caption         =   "&About ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Const ItemCnt = 7

Dim lastSEL As Integer

Private Sub btnsel_Click(Index As Integer)

    If lastSEL >= 0 Then lbl(lastSEL).FontUnderline = False
    lbl(Index).FontUnderline = True
    lastSEL = Index
    
    Select Case Index
        
        Case 0: 'Customer
            If gCONNECTED Then
                optmnu_Click 0
            End If
        
        Case 1: 'Supplier
            If gCONNECTED Then
                optmnu_Click 1  'Supplier menu option
            End If
        
        Case 2: 'Contracts
            If gCONNECTED Then
                optmnu_Click 2  'Contracts menu option
            End If
        
        Case 3: 'Packages
            If gCONNECTED Then
                optmnu_Click 3  'Packages menu option
            End If
        
                Case 4: 'Messages
            If gCONNECTED Then
                optmnu_Click 4  'Messages menu option
            End If
            
        Case 5: 'Reports
            If gCONNECTED Then
                optmnu_Click 5  'Report Menu
            End If
        Case 6: 'Dictionary data
            If gCONNECTED Then
                optmnu_Click 6  'dictionary menu option
            End If
        
        Case 7: 'Exit
            flemnu_Click 0

    End Select

End Sub

Private Sub conmnu_Click(Index As Integer)

    Select Case Index
    Case 0:   'disconnect
        If MsgBox("Are you sure you want to Disconnect from database " & gDBName, vbYesNo, "Confirm") = vbNo Then
            Exit Sub
        End If
        
        Call CloseDB
        Call UnloadAll  'unload open forms
        gCONNECTED = False
        
        Load frmLogin
        Unload Me
        frmLogin.Show
    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0:
        Unload Me
    End Select

End Sub

Private Sub Form_Activate()
    
    'refresh stat line everytime form is activated
    If gCONNECTED Then
        stat.Panels(1).text = gUSRName & " is currently connected to the " & gDBName & " database."
    Else
        stat.Panels(1).text = gUSRName & " is NOT Connected"
    End If
   
End Sub

Private Sub Form_Load()
Dim fname$, defname$
Dim DirName As String
Dim i As Integer
Dim txtSQL$
   
    'name window
    Me.Caption = gAppCap & " (v" & App.Major & "." & App.Minor & "." & App.Revision & ")"

    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
        
    'set selection flag
    lastSEL = -1
    
    'load company logo
    fname$ = GetAppName() & gCoLOGO
    DirName = Dir(fname$, 0)
    
    If DirName <> "" Then
        Image1.Picture = LoadPicture(fname$)
    End If
    
    For i = 0 To ItemCnt
        lbl(i).Caption = btnsel(i).Tag
    Next i

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If gCONNECTED = True Then
        If MsgBox("Are you sure you want to Exit ?", vbYesNo, "Confirm") = vbNo Then
            Cancel = True
            Exit Sub
        End If
    
        Call UnloadAll
        Unload Me
        End
    End If
End Sub

Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub

Private Sub lbl_Click(Index As Integer)

    btnsel(Index).SetFocus
    btnsel_Click Index

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim iLoc$, rval$, x&
Dim fC As New frmContract
Dim fP As New frmPackage

    Select Case Index
    Case 0:   'Customers
        frmLdr.Show vbModal
        
    Case 1:   'Suppliers
        frmSupplier.Show vbModal
        
    Case 2:   'Contracts
        Load fC
        fC.Show
        
    Case 3:   'Packages
        Load fP
        fP.Show

    Case 4:     'Operations
        Load frmDictList
        frmDictList.Tag = "O"
        frmDictList.Caption = "Operations"
        frmDictList.Show vbModal
        
        
    Case 5:     'Reports
        frmRpt.Show vbModal
        
    Case 6:   'Dictionary maintenance
        Load frmDictList
        frmDictList.Caption = "Dictionary Items"
        frmDictList.Tag = "D"
        frmDictList.Show vbModal
                
    End Select

End Sub

Private Sub UnloadAll()
Dim i, exists As Integer
Dim numData&
Dim Tmp&
    
    'unload trip and login and note forms
    Unload frmPackage
    Set frmPackage = Nothing
    
    'unload travel package forms
    exists = True
    Do Until Not exists
        exists = False
        For i = 0 To Forms.Count - 1
            If Forms(i).Caption Like "Package *" Then
                Unload Forms(i)
                exists = True
                Exit For
            End If
        Next i
    Loop
    If IsLoaded("mdiSecMenuMaint") Then
        Unload mdiOdyssey
    End If
    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub
