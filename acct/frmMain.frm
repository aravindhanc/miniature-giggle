VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " "
   ClientHeight    =   6090
   ClientLeft      =   1290
   ClientTop       =   795
   ClientWidth     =   7185
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6090
   ScaleWidth      =   7185
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.StatusBar stat 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   16
      Top             =   5835
      Width           =   7185
      _ExtentX        =   12674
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
            TextSave        =   "10/09/2002"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   2
            TextSave        =   "10:01"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   5
      Left            =   3720
      Picture         =   "frmMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      Tag             =   "End of Period"
      Top             =   3240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   4
      Left            =   3720
      Picture         =   "frmMain.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Disbursements"
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   7
      Left            =   3720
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
      Left            =   3720
      Picture         =   "frmMain.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   6
      Tag             =   "Reports && Statements"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   3
      Left            =   480
      Picture         =   "frmMain.frx":154A
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "General Ledger"
      Top             =   4920
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   2
      Left            =   480
      Picture         =   "frmMain.frx":198C
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Accounts Payable"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   1
      Left            =   480
      Picture         =   "frmMain.frx":1DCE
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "Accounts Receivable"
      Top             =   3240
      Width           =   615
   End
   Begin VB.CommandButton btnsel 
      Height          =   615
      Index           =   0
      Left            =   480
      Picture         =   "frmMain.frx":20D8
      Style           =   1  'Graphical
      TabIndex        =   0
      Tag             =   "Setup"
      Top             =   2400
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
      Index           =   3
      Left            =   1320
      TabIndex        =   15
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
      Index           =   7
      Left            =   4560
      TabIndex        =   14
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
      Index           =   0
      Left            =   1320
      TabIndex        =   13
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
      Index           =   1
      Left            =   1320
      TabIndex        =   12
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
      Index           =   2
      Left            =   1320
      TabIndex        =   11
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
      Height          =   615
      Index           =   6
      Left            =   4560
      TabIndex        =   10
      Top             =   4200
      Width           =   2295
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
      Left            =   4560
      TabIndex        =   9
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
      Index           =   5
      Left            =   4560
      TabIndex        =   8
      Top             =   3360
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
      Height          =   1815
      Left            =   360
      Top             =   255
      Width           =   6375
   End
   Begin VB.Image Image1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   720
      Stretch         =   -1  'True
      Top             =   360
      Width           =   5055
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
         Caption         =   "&Setup ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Accounts Receivable ..."
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Accounts &Payable ..."
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&General Ledger..."
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Disbursements"
         Index           =   4
      End
      Begin VB.Menu optmnu 
         Caption         =   "&End of Period"
         Index           =   5
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Reports && Statements ..."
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
Public lastSEL As Integer

 
Private Sub btnsel_Click(Index As Integer)

    If lastSEL >= 0 Then lbl(lastSEL).FontUnderline = False
    lbl(Index).FontUnderline = True
    lastSEL = Index
    
    Select Case Index
        Case 0  'Setup
            If gCONNECTED Then
                optmnu_Click 0
            End If
        
        Case 1: 'AR
            If gCONNECTED Then
                optmnu_Click 1
            End If
        
        Case 2: 'AP
            If gCONNECTED Then
                optmnu_Click 2
            End If
        
        Case 3: 'GL
            If gCONNECTED Then
                optmnu_Click 3
            End If
        
        Case 4: 'Disbursements
            If gCONNECTED Then
                optmnu_Click 4
            End If
            
        Case 5: 'End of Period
            If gCONNECTED Then
                optmnu_Click 5
            End If
            
        Case 6: 'Statements & Reports
            If gCONNECTED Then
                optmnu_Click 6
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
        stat.Panels(1).Text = gUSRName & " is currently connected to the " & gDBName & " Database"
    Else
        stat.Panels(1).Text = gUSRName & " is NOT connected"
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
    
    'get values from registry
    'Call Load_Reg_Value

    'get default settings for user
    Call Load_Def_Value
        
    'set selection flag
    lastSEL = -1
    
    'load TRIPS logo from login screen
    fname$ = GetAppName() & gCoLOGO
    DirName = Dir(fname$, 0)
    
    If DirName <> "" Then
        Image1.Picture = LoadPicture(fname$)
    Else
        Image1.Picture = frmLogin!Image1.Picture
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
Dim iLoc$, rval$, X&
Const uAccess = "ISYS, ACCT, ACCR, ACCP"

    Select Case Index
    Case 0:   'Setup
        If fCheckSec(uAccess, gSECCode) = 1 Then
            Load frmAcctList
            frmAcctList.Tag = "STP"
            frmAcctList.Show vbModal
        End If
        
    Case 1:   'Accounts Receivable
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmARTrans.Show vbModal
        End If
        
    Case 2:   'Accounts payable
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmAPTrans.Show vbModal
        End If

    Case 3:   'General Ledger
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmGenJour.Show vbModal
        End If
        
    Case 4:     'Disbursements
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmDisb.Show vbModal
        End If
        
    Case 5:     'End of Period
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmEOP.Show vbModal
        End If
        
    Case 6:   'Reports
        If fCheckSec(uAccess, gSECCode) = 1 Then
            frmAcctList.Caption = "Reports & Statements"
            frmAcctList.Tag = "RPT"
            frmAcctList.Show vbModal
        End If
    End Select
    
End Sub

Private Sub UnloadAll()
Dim numData&
Dim Tmp&
    
    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub


Public Sub Load_Def_Value()
Dim txtSQL As String
Dim acctDefault() As String

    txtSQL = "SELECT acct_defaults FROM users WHERE usr_id = '" & FixQuote(Trim(gUSRID)) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        
        'If user has defaults setup
        If Trim(RECSET(0)("acct_defaults")) > "" Then
            
            'Create an array of the entries
            acctDefault = Split(Trim(RECSET(0)("acct_defaults")), ",")
            If UBound(acctDefault) = 13 Then
    
                'NB : MUST BE IN THIS ORDER.
                'ADD NEW VALUES TO THE END
                gARJour = acctDefault(0)
                gARPayment = acctDefault(1)
                gARResNot = acctDefault(2)
                gARSupRef = acctDefault(3)
                gAROpen = acctDefault(4)
                gAPJour = acctDefault(5)
                gAPCostBM = acctDefault(6)
                gAPCostAM = acctDefault(7)
                gAPRefund = acctDefault(8)
                gAPResNot = acctDefault(9)
                gDSBJour = acctDefault(10)
                gDSBCost = acctDefault(11)
                gDSBRefund = acctDefault(12)
                gDSBOpen = acctDefault(13)
            End If
        Else
            gARJour = ""
            gARPayment = ""
            gAROpen = ""
            gARResNot = ""
            gARSupRef = ""
            gAPJour = ""
            gAPCostBM = ""
            gAPCostAM = ""
            gAPRefund = ""
            gAPResNot = ""
            gDSBJour = ""
            gDSBCost = ""
            gDSBRefund = ""
            gDSBOpen = ""
        End If
    End If
End Sub
Public Sub Load_Reg_Value()
Dim hregkey As Long  ' receives handle to the opened registry key
Dim retVal As Long          ' return value
Dim stringbuffer As String  ' the string to put into the registry
Dim slength As Long  ' receives length of returned data
Dim datatype As Long  ' receives data type of read value
    
    'Check if Odyssey folder exists in the HKEY_LOCAL_MACHINE
    'Open the registry key
    retVal = RegOpenKeyEx(HKEY_LOCAL_MACHINE, subkey, 0, KEY_READ, hregkey)
    If retVal = 0 Then
        
        'Retrieve AR Journal value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ar_journal", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gARJour = Left(stringbuffer, slength - 1)
        End If
        
        'Retrieve AR Payment
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ar_payment", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gARPayment = Left(stringbuffer, slength - 1)
        End If
        
        'Retrieve AR Open
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ar_open", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAROpen = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AR Res Not value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ar_res_not", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gARResNot = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AR Res Sup Ref value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ar_res_sup_ref", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gARSupRef = Left(stringbuffer, slength - 1)
        End If
        
        'Retrieve AP Journal value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ap_journal", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAPJour = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AP CostBM value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ap_costBM", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAPCostBM = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AP CostAM value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ap_costAM", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAPCostAM = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AP Refund value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ap_refund", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAPRefund = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve AP Res Not value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "ap_res_not", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gAPResNot = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve Disb Journal value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "dsb_journal", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gDSBJour = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve Disb Cost value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "dsb_cost", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gDSBCost = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve Disb Refund value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "dsb_refund", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gDSBRefund = Left(stringbuffer, slength - 1)
        End If
    
        'Retrieve Disb Open value
        stringbuffer = Space(255)
        slength = 255
        retVal = RegQueryValueEx(hregkey, "dsb_open", 0, datatype, ByVal stringbuffer, slength)
        If datatype = REG_SZ Then
            gDSBOpen = Left(stringbuffer, slength - 1)
        End If
    
    End If

    ' Close the registry key
    retVal = RegCloseKey(hregkey)
  
End Sub
