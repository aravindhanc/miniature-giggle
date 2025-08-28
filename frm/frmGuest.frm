VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmGuest 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Guest Configurations"
   ClientHeight    =   4935
   ClientLeft      =   2085
   ClientTop       =   1860
   ClientWidth     =   6660
   ForeColor       =   &H80000008&
   Icon            =   "frmGuest.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4935
   ScaleWidth      =   6660
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4440
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   3495
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   6165
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   5760
      Y1              =   12
      Y2              =   12
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   5760
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Guest Configurations:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   3135
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Edit"
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Copy"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   2
      Begin VB.Menu optmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmGuest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim clp$
Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
End Sub

Private Sub edtmnu_Click(Index As Integer)
    
    Select Case Index
    Case 0:  'copy
        If TypeOf Screen.ActiveControl Is TextBox Then
            Clipboard.SetText Screen.ActiveControl.SelText
        End If

    End Select

End Sub

Private Sub flemnu_Click(Index As Integer)
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

Select Case Index
Case 0: 'print
    rptTitle = "Guest Configuration"
    rptName = gRPTDIR & "guest_config.rpt"
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
Case 2: 'close
    Unload Me
End Select
End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnsel(2).enabled = prvModify
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify

End Sub

Private Sub Form_GotFocus()
    Call loadGuest
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    'ctrl-c key for copying
    If Shift = 2 Then  'ctrl key
        If KeyCode = 67 Then   'C character
            Call optmnu_Click(0)
        End If
    End If
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdDict.Cols = 6
    grdDict.row = 0
    
    'first column
    grdDict.ColWidth(0) = 200
    
    grdDict.ColWidth(1) = 1600
    grdDict.col = 1
    grdDict.Text = "Description"
    
    grdDict.ColWidth(2) = 1000
    grdDict.col = 2
    grdDict.Text = "# Rooms"
    
    grdDict.ColWidth(3) = 750
    grdDict.col = 3
    grdDict.Text = "# Adults"
    
    grdDict.ColWidth(4) = 750
    grdDict.col = 4
    grdDict.Text = "# Child"
    
    grdDict.ColWidth(4) = 750
    grdDict.col = 5
    grdDict.Text = "View Ext"

    clp$ = "Guest Description" & vbTab & "# Rooms" & vbTab & "# Adults" & vbTab & "# Child" & vbTab & "View Ext"
    
    Call loadGuest
    
End Sub

Private Sub grdDict_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub
Private Sub grdDict_GotFocus()
    edtmnu(0).enabled = True
End Sub
Private Sub loadGuest()
Dim i As Integer
Dim maxID&
Dim rcds&
Dim txtSQL$

    txtSQL$ = "SELECT guest_config_id, guest_desc, no_room, no_adult, no_child, view_external FROM supplier_guest_config ORDER BY guest_config_id"
    Call LoadGrid(grdDict, txtSQL$, clp$)

End Sub

Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$

    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddGuest
        frmAddGuest.Caption = "Add " & frmAddGuest.Caption

        txtSQL$ = "SELECT MAX(guest_config_id) FROM supplier_guest_config"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddGuest!txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddGuest!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddGuest.Show vbModal  'modal
        If gCHANGE Then Call loadGuest

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("It is highly recommended that you Do Not delete this Guest Configuration. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        grdDict.col = 0
        txtSQL$ = "DELETE FROM supplier_guest_config WHERE guest_config_id = " & grdDict.RowData(grdDict.row)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        Call loadGuest
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddGuest
        frmAddGuest.Caption = "Modify " & frmAddGuest.Caption
        
        For i = 1 To 4
            grdDict.col = i
            frmAddGuest.txtItem(i).Text = grdDict.Text
            frmAddGuest.txtItem(0).Text = grdDict.RowData(grdDict.row)
        Next i
        
        frmAddGuest!lbl(0).enabled = False
        frmAddGuest!txtItem(0).enabled = False
        
        If grdDict.TextMatrix(grdDict.row, 5) = 1 Then
            frmAddGuest.chkExternal.Value = vbChecked
        Else
            frmAddGuest.chkExternal.Value = vbUnchecked
        End If
        frmAddGuest.Show vbModal  'modal
        Call loadGuest
    End Select

End Sub

