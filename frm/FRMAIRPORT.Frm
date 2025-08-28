VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAirport 
   Caption         =   "Airports"
   ClientHeight    =   5565
   ClientLeft      =   1845
   ClientTop       =   1170
   ClientWidth     =   6195
   ForeColor       =   &H80000008&
   Icon            =   "FRMAIRPORT.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5565
   ScaleWidth      =   6195
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   2
      Left            =   3825
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Delete"
      Height          =   375
      Index           =   1
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Close"
      Height          =   375
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   480
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdDict 
      Height          =   3015
      Left            =   240
      TabIndex        =   5
      Top             =   1800
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   5318
      _Version        =   393216
   End
   Begin VB.ComboBox cmbCity 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1080
      Width           =   3735
   End
   Begin VB.ComboBox cmbCnty 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   3735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "City:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   1935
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
      Caption         =   "Airports:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   1560
      Width           =   3135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Country:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1935
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
         Begin VB.Menu prtmnu 
            Caption         =   "By &Airport Code "
            Index           =   0
         End
         Begin VB.Menu prtmnu 
            Caption         =   "By &Country"
            Index           =   1
         End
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
      Index           =   1
      Begin VB.Menu edtmnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Delete"
         Index           =   1
      End
      Begin VB.Menu edtmnu 
         Caption         =   "&Modify ..."
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAirport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim clp$
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnAdm_Click()
    Unload Me
End Sub
Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub
Private Sub cmbCity_Click()
Dim txtSQL$
Dim rcds&
Dim i As Integer
Dim j As Integer
    
   'clear grid
    grdDict.clear
    grdDict.row = 0
    grdDict.rowsel = grdDict.Rows - 1
    grdDict.col = 0
    grdDict.ColSel = grdDict.Cols - 1

    grdDict.clip = clp$
    
    txtSQL$ = "select airport_id, air_code, name, SabreDefault from airport where city_id = " & cmbCity.ItemData(cmbCity.ListIndex) & " order by name"
    'execute, then check if records exist
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    If rcds& > 0 Then
        RECSET(0).MoveFirst
        
        'resize grid rows
        If rcds& > grdDict.Rows - 1 Then  'accnt for titles
            grdDict.Rows = rcds& + 1
        End If
        
        'load grid, the first value is an ID and entered into the grid array
        i = 0
        Do Until RECSET(0).EOF
            'enter value into correct row
            i = i + 1
            grdDict.row = i
            For j = 0 To 3
                grdDict.col = j
                If Not vb6IsNull(RECSET(0).fields(j).Value) Then
                    If j = 3 Then
                        If RECSET(0).fields(j).Value = 1 Then
                            grdDict.Text = "Y"
                        Else
                            grdDict.Text = ""
                        End If
                    Else
                        grdDict.Text = RECSET(0).fields(j).Value
                    End If
                End If
            Next j
            RECSET(0).MoveNext
        Loop
    End If

    'display first row
    grdDict.TopRow = 1

    'make first data cell the active cell
    grdDict.row = 1
    grdDict.col = 1

    Exit Sub
End Sub
Private Sub cmbCnty_Click()
Dim txtSQL$
    txtSQL$ = "select city_id, city_name from city where country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " order by city_name"
    Call LoadBox(cmbCity, txtSQL$, 0)
End Sub
Private Sub edtmnu_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim txtSQL$
    
    Select Case Index
    
    Case 0:   'add row
        gMODIFY = False
        LoadVBForm frmAddAirport
        frmAddAirport.Caption = "Add " & frmAddAirport.Caption

        txtSQL$ = "select max(airport_id) from airport"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            frmAddAirport!txtItem(3).Text = cmbCnty.Text
            frmAddAirport!txtItem(4).Text = cmbCity.Text
            If Not vb6IsNull(RECSET(0).fields(0).Value) Then
                frmAddAirport!txtItem(0).Text = Trim$(Str(RECSET(0).fields(0).Value + 1))
            Else
                frmAddAirport!txtItem(0).Text = "1"
            End If
        End If
        
        gCHANGE = False
        frmAddAirport.Show vbModal  'modal
        If gCHANGE Then Call cmbCity_Click

    Case 1:   'delete row
        grdDict.row = grdDict.rowsel
        grdDict.col = 0
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        If MsgBox("It is highly recommended that you Do Not delete this City. Are you absolutely sure you want to continue with the Deletion ?", vbYesNo, GetAppTitle) = vbNo Then
            Exit Sub
        End If
        
        'delete data
        txtSQL$ = "delete from airport where airport_id = " & grdDict.Text & ""
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then Exit Sub

        For i = 0 To 3
            grdDict.col = i
            grdDict.Text = ""
        Next i
        
    Case 2:   'gMODIFY row
        grdDict.row = grdDict.rowsel
        grdDict.col = 1
        If Len(Trim$(grdDict.Text)) < 1 Then Exit Sub
        
        gMODIFY = True
        LoadVBForm frmAddAirport
        frmAddAirport.Caption = "Modify " & frmAddAirport.Caption
        
        For i = 0 To 2
            grdDict.col = i
            frmAddAirport.txtItem(i).Text = Trim(grdDict.Text)
            frmAddAirport.lbl(i).Tag = Trim(grdDict.Text)
        Next i
        grdDict.col = 3
        If Trim(grdDict.Text) = "Y" Then
            frmAddAirport.ChkSabre.Value = 1
        Else
            frmAddAirport.ChkSabre.Value = 0
        End If
        
        frmAddAirport!txtItem(3).Text = cmbCnty.List(cmbCnty.ListIndex)
        frmAddAirport!txtItem(4).Text = cmbCity.List(cmbCity.ListIndex)
        frmAddAirport!lbl(3).enabled = False
        frmAddAirport!txtItem(3).enabled = False
        frmAddAirport!lbl(4).enabled = False
        frmAddAirport!txtItem(4).enabled = False
        frmAddAirport!lbl(0).enabled = False
        frmAddAirport!txtItem(0).enabled = False
        
        frmAddAirport.Show vbModal  'modal
    
    End Select

    If cmbCity.ListIndex > -1 Then cmbCity_Click
    
End Sub
Private Sub flemnu_Click(Index As Integer)
    Select Case Index
    Case 2:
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
    
    Me.edtmnu(0).enabled = prvModify
    Me.edtmnu(1).enabled = prvDelete
    Me.edtmnu(2).enabled = prvModify
    Me.btnsel(0).enabled = prvModify
    Me.btnsel(1).enabled = prvDelete
    Me.btnsel(2).enabled = prvModify
End Sub
Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    'initialize grid
    grdDict.Cols = 4
    grdDict.row = 0
    
    'first column
    grdDict.ColWidth(0) = 600
    grdDict.col = 0
    grdDict.Text = "Id"
    
    'second column
    grdDict.ColWidth(1) = 900
    grdDict.col = 1
    grdDict.Text = "Code"
    
    grdDict.ColWidth(2) = 3000
    grdDict.col = 2
    grdDict.Text = "Airport Name"

    grdDict.ColWidth(3) = 1100
    grdDict.col = 3
    grdDict.Text = "Sabre Default"
    
    clp$ = "Id" & vbTab & "Code" & vbTab & "Airport Name" & vbTab & "Sabre Default"
    
    txtSQL$ = "select country_id , country_name from country order by country_name"
    Call LoadBox(cmbCnty, txtSQL$, 0)
    
    txtSQL$ = "select city_id, city_name from city where country_id = " & cmbCnty.ItemData(cmbCnty.ListIndex) & " order by city_name"
    Call LoadBox(cmbCity, txtSQL$, 0)

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grdDict_DblClick()
    If prvModify Then Call edtmnu_Click(2)
End Sub
Private Sub prtmnu_Click(Index As Integer)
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
    Case 0: 'print all
        rptTitle = "Airport List"
        rptName = gRPTDIR & "airport_all.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 1: 'print all by country
        rptTitle = "Airport List"
        rptName = gRPTDIR & "airport.rpt"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    End Select
    
End Sub
