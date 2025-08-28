VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCountry 
   Caption         =   "Countries"
   ClientHeight    =   4935
   ClientLeft      =   2100
   ClientTop       =   1875
   ClientWidth     =   10710
   ForeColor       =   &H80000008&
   Icon            =   "Country.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4935
   ScaleWidth      =   10710
   Begin VB.CommandButton btnAdm 
      Caption         =   "Close"
      Height          =   375
      Left            =   9240
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   4200
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4320
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4320
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4320
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   3495
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   6165
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   10680
      Y1              =   15
      Y2              =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6720
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&List of Countries:"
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
Attribute VB_Name = "frmCountry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call optmnu_Click(Index)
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
    'On Error GoTo CrystalErr
    rptTitle = "List of Countries"
    rptName = gRPTDIR & "country.rpt"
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
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvDelete
    Me.optmnu(2).enabled = prvModify
    Me.btnSel(0).enabled = prvModify
    Me.btnSel(1).enabled = prvDelete
    Me.btnSel(2).enabled = prvModify
End Sub
Private Sub Form_Load()
    Call LoadCountry
End Sub
Private Sub grdDict_DblClick()
    If prvModify Then Call optmnu_Click(2)
End Sub
Private Sub LoadCountry()
Dim txtSQL$
       
    grdDict.Cols = 5
    grdDict.ColWidth(0) = 10        'Nothing
    grdDict.ColWidth(1) = 850       'Country ID
    grdDict.ColWidth(2) = 3000      'Country Name
    grdDict.ColWidth(3) = 3400      'Time Zone
    grdDict.ColWidth(4) = 3000      'Nationality

    txtSQL$ = "SELECT 0, country_id, country_name, timezone, nationality FROM country ORDER BY country_name"
    Call CLEARGrid(grdDict, "CountryID" & vbTab & "Country")
    Call LoadGrid(grdDict, txtSQL$, "CountryID" & vbTab & "Country" & vbTab & "Time Zone" & vbTab & "Nationality")
    
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim i As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddCountry
        frmAddCountry.Caption = "Add " & frmAddCountry.Caption

        txtSQL$ = "SELECT max(country_id) FROM country"
        If ATTEMPT(0, QUERY, txtSQL$, True) >= 0 Then
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddCountry!txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddCountry!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddCountry.Show vbModal  'modal
        If gCHANGE Then Call LoadCountry

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("It is highly recommended that you DO NOT DELETE this Country. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        grdDict.col = 0
        txtSQL$ = "DELETE FROM country WHERE country_id = " & grdDict.TextMatrix(grdDict.row, 1)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub
        
        'Reload country grid
        Call LoadCountry
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddCountry
        frmAddCountry.Caption = "Modify " & frmAddCountry.Caption
        
        frmAddCountry.txtItem(0).Text = grdDict.TextMatrix(grdDict.row, 1)
        frmAddCountry.txtItem(1).Text = grdDict.TextMatrix(grdDict.row, 2)
        For i = 0 To frmAddCountry.cmbTimeZone.ListCount - 1
            If frmAddCountry.cmbTimeZone.List(i) = grdDict.TextMatrix(grdDict.row, 3) Then
                frmAddCountry.cmbTimeZone.ListIndex = i
            End If
        Next
        frmAddCountry.txtItem(2).Text = grdDict.TextMatrix(grdDict.row, 4)
        frmAddCountry!lbl(0).enabled = False
        frmAddCountry!txtItem(0).enabled = False
        frmAddCountry.Show vbModal  'modal
        
        'Reload country grid
        Call LoadCountry
        
    End Select

End Sub

