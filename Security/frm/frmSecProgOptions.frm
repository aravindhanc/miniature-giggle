VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmSecProgOptions 
   Caption         =   "Program Options"
   ClientHeight    =   3570
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5205
   LinkTopic       =   "Form1"
   ScaleHeight     =   3570
   ScaleWidth      =   5205
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frameTabs 
      Caption         =   "menu"
      Height          =   2295
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   720
      Width           =   4575
      Begin VB.CheckBox chkCrystal 
         Caption         =   "Show Crystal parameter form when executing Crystal Reports"
         Height          =   495
         Left            =   120
         TabIndex        =   13
         Top             =   960
         Width           =   3135
      End
      Begin VB.CheckBox chkMenuEachTime 
         Caption         =   "Ask question each time a child or sibling node is being inserted in a menu"
         Height          =   615
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   3375
      End
   End
   Begin VB.Frame frameTabs 
      Caption         =   "global"
      Height          =   2295
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   5175
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "..."
         Height          =   255
         Left            =   4560
         TabIndex        =   12
         ToolTipText     =   "Search for graphics folder location"
         Top             =   1080
         Width           =   375
      End
      Begin VB.TextBox txtDefGraphics 
         Height          =   315
         Left            =   240
         TabIndex        =   11
         Top             =   1080
         Width           =   4095
      End
      Begin VB.ComboBox cmbDefDB 
         Height          =   315
         Left            =   2280
         TabIndex        =   9
         Top             =   360
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Default Graphics Folder"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   10
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "ODBC Connection"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.PictureBox pBox 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   455
      Left            =   0
      ScaleHeight     =   450
      ScaleWidth      =   5205
      TabIndex        =   1
      Top             =   3120
      Width           =   5205
      Begin VB.CommandButton cmdButton 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   2
         Left            =   3720
         TabIndex        =   7
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdButton 
         Caption         =   "Apply"
         Height          =   375
         Index           =   1
         Left            =   1920
         TabIndex        =   6
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdButton 
         Caption         =   "OK"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   0
         Width           =   1335
      End
   End
   Begin MSComctlLib.TabStrip tabStrip 
      Height          =   2895
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   5106
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   1
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmSecProgOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WithEvents c As cBrowseForFolder
Attribute c.VB_VarHelpID = -1

Private Declare Function SQLDataSources Lib "ODBC32.DLL" (ByVal henv&, ByVal fDirection%, ByVal szDSN$, ByVal cbDSNMax%, pcbDSN%, ByVal szDescription$, ByVal cbDescriptionMax%, pcbDescription%) As Integer
Private Declare Function SQLAllocEnv% Lib "ODBC32.DLL" (env&)
Const SQL_SUCCESS As Long = 0
Const SQL_FETCH_NEXT As Long = 1

Private Sub cmdBrowse_Click()
    Dim X   As String
    On Error GoTo CB_ERR
    X = NullToS(Me.txtDefGraphics)
    If Len(X) > 0 Then
        If Right$(X, 1) = "\" Then X = Left$(X, Len(X) - 1)
    End If

   c.hwndOwner = Me.hWnd
   c.InitialDir = Left$(X, 3)
   c.FileSystemOnly = True
   c.StatusText = True
   c.EditBox = True
   c.UseNewUI = True
   X = c.BrowseForFolder
   If Len(X) > 0 Then Me.txtDefGraphics = X

CB_END:
    Exit Sub
CB_ERR:
    Ehandler Err.Number, Err.Description
End Sub
Private Sub cmdButton_Click(Index As Integer)
    Select Case Index
        Case 0
            ApplyChanges
            Unload Me
        Case 1
            ApplyChanges
        Case 2
            Unload Me
    End Select
End Sub
Private Sub tabStrip_Click()
    SetVisFrame Me.tabStrip.SelectedItem.Key
End Sub
Private Sub Form_Load()

    Dim i   As Integer
    
    On Error Resume Next
    Set c = New cBrowseForFolder
    With Me.tabStrip.tabs
        .clear
        .Add 1, "global", "Global Settings"
        .Add 2, "menu", "Menu Builder"
    End With
    
    With Me.tabStrip
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).BorderStyle = vb6BorderStyleNone
            Me.frameTabs(i).Caption = ""
        Next i
    End With
    
    GetDSNsAndDrivers
    LoadOptions
    
    Me.tabStrip.tabs(1).selected = True
    SetVisFrame "global"
    
End Sub
Private Sub Form_Resize()
    Dim i   As Integer
    On Error Resume Next
    
    If Me.width < 5325 Then Me.width = 5325
    If Me.height < 2760 Then Me.height = 2760
    
    With Me.tabStrip
        .Top = Me.ScaleTop
        .width = Me.ScaleWidth
        .Left = Me.ScaleLeft
        .height = Me.ScaleHeight - (Me.pBox.height + 50)
        For i = Me.frameTabs.LBound To Me.frameTabs.UBound
            Me.frameTabs(i).Left = .ClientLeft
            Me.frameTabs(i).height = .ClientHeight
            Me.frameTabs(i).width = .ClientWidth
            Me.frameTabs(i).Top = .ClientTop
        Next i
    End With
    
    Me.cmbDefDB.width = Me.frameTabs(0).width - (Me.cmbDefDB.Left + 300)
    Me.cmdBrowse.Left = Me.frameTabs(0).width - (Me.cmdBrowse.width + 300)
    Me.txtDefGraphics.width = Me.frameTabs(0).width - (Me.txtDefGraphics.Left + Me.cmdBrowse.width + 450)
    
End Sub
Private Sub SetVisFrame(strKey As String)
    
    Dim i   As Integer
    
    On Error Resume Next
    
    For i = Me.frameTabs.LBound To Me.frameTabs.UBound
        Me.frameTabs(i).Visible = False
    Next i
    
    Select Case strKey
        Case "global"
            Me.frameTabs(0).Visible = True
        Case "menu"
            Me.frameTabs(1).Visible = True
    End Select
    
End Sub
Private Sub LoadOptions()
    If gAskAddMenuQuest Then
        Me.chkMenuEachTime = 1
    Else
        Me.chkMenuEachTime = 0
    End If
    If gCrystalDebugMode Then
        Me.chkCrystal = 1
    Else
        Me.chkCrystal = 0
    End If
    Me.cmbDefDB = gDBName
    Me.txtDefGraphics = gGraphicsFolder
End Sub
Private Sub ApplyChanges()
    If Me.chkMenuEachTime = 1 Then
        gAskAddMenuQuest = True
    Else
        gAskAddMenuQuest = False
    End If
    If Me.chkCrystal = 1 Then
        gCrystalDebugMode = True
    Else
        gCrystalDebugMode = False
    End If
    If UCase$(Me.cmbDefDB) <> UCase$(gDBName) Then
        gDBName = Me.cmbDefDB
        'InitGlobDB
    End If
    If UCase$(gGraphicsFolder) <> UCase$(Me.txtDefGraphics) Then
        gGraphicsFolder = Me.txtDefGraphics
        MsgBox "You must select 'Reload Images' from the tools menu" & vbCrLf & _
            "then close any windows this program may have open" & vbCrLf & _
            "before this change will take effect.", _
            vbInformation, GetAppTitle
    End If
End Sub
Private Sub GetDSNsAndDrivers()

    Dim i As Integer
    Dim sDSNItem As String * 1024
    Dim sDRVItem As String * 1024
    Dim sDSN As String
    Dim sDRV As String
    Dim iDSNLen As Integer
    Dim iDRVLen As Integer
    Dim lHenv As Long         'handle to the environment

    On Error Resume Next
    'get the DSNs
    If SQLAllocEnv(lHenv) <> -1 Then
        Do Until i <> SQL_SUCCESS
            sDSNItem = Space$(1024)
            sDRVItem = Space$(1024)
            i = SQLDataSources(lHenv, SQL_FETCH_NEXT, _
                    sDSNItem, 1024, iDSNLen, _
                    sDRVItem, 1024, iDRVLen)
            sDSN = Left$(sDSNItem, iDSNLen)
            sDRV = Left$(sDRVItem, iDRVLen)
                
            If sDSN <> Space(iDSNLen) Then
                Me.cmbDefDB.AddItem sDSN
            End If
        Loop
    End If
    
    If Me.cmbDefDB.ListCount > 0 Then Me.cmbDefDB.ListIndex = 0
    
End Sub
