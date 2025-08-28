VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "Msflxgrd.ocx"
Begin VB.Form frmAir 
   Caption         =   "Air Contract"
   ClientHeight    =   5325
   ClientLeft      =   180
   ClientTop       =   825
   ClientWidth     =   8175
   Icon            =   "frmAir.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   8175
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton opt 
      Caption         =   "Zones"
      Height          =   255
      Index           =   3
      Left            =   4800
      TabIndex        =   18
      Top             =   1680
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "C&lose"
      Height          =   375
      Index           =   3
      Left            =   6600
      TabIndex        =   17
      Top             =   360
      Width           =   1335
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify ..."
      Height          =   375
      Index           =   1
      Left            =   4740
      TabIndex        =   16
      Top             =   4800
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdAir 
      Height          =   2535
      Left            =   240
      TabIndex        =   14
      Top             =   2040
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   4471
      _Version        =   393216
   End
   Begin VB.OptionButton opt 
      Caption         =   "Rules"
      Height          =   255
      Index           =   4
      Left            =   6000
      TabIndex        =   13
      Top             =   1680
      Width           =   975
   End
   Begin VB.OptionButton opt 
      Caption         =   "Addons"
      Height          =   255
      Index           =   2
      Left            =   3600
      TabIndex        =   12
      Top             =   1680
      Width           =   1095
   End
   Begin VB.OptionButton opt 
      Caption         =   "Fares"
      Height          =   255
      Index           =   1
      Left            =   2400
      TabIndex        =   11
      Top             =   1680
      Width           =   975
   End
   Begin VB.OptionButton opt 
      Caption         =   "Contract Details"
      Height          =   255
      Index           =   0
      Left            =   720
      TabIndex        =   10
      Top             =   1680
      Value           =   -1  'True
      Width           =   1455
   End
   Begin VB.TextBox txtItem 
      Height          =   255
      Index           =   0
      Left            =   1080
      TabIndex        =   1
      Top             =   480
      Width           =   3975
   End
   Begin VB.ComboBox cmbDate 
      Height          =   315
      Left            =   4920
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1200
      Width           =   3015
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add ..."
      Height          =   375
      Index           =   0
      Left            =   2340
      TabIndex        =   15
      Top             =   4800
      Width           =   1095
   End
   Begin VB.ComboBox cmbZone 
      Height          =   315
      Left            =   4920
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   840
      Width           =   3015
   End
   Begin VB.ComboBox cmbCarr 
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   840
      Width           =   2895
   End
   Begin VB.ComboBox cmbDest 
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1200
      Width           =   2895
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Destination:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Zone:"
      Height          =   255
      Index           =   4
      Left            =   4320
      TabIndex        =   6
      Top             =   840
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ca&rriers:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Da&te:"
      Height          =   255
      Index           =   1
      Left            =   4320
      TabIndex        =   8
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Contract:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   855
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   8160
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00000000&
      Index           =   3
      X1              =   0
      X2              =   8160
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Add ..."
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Modify ..."
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   3
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   1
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
Attribute VB_Name = "frmAir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********
'NOTE - RJC 28/9/2001
'********
'This form is no longer used in the project

Dim Loading As Integer
Dim grd_id() As Long

Private Sub btnsel_Click(Index As Integer)
    
    Call flemnu_Click(Index)
    
End Sub

Private Sub cmbCarr_Click()
Dim i As Integer

    For i = 0 To 4
        If opt(i).Value = True Then
            Exit For
        End If
    Next i
    If i <= 2 Then
        Call opt_Click(i)
    End If
    
End Sub

Private Sub cmbDate_Click()
Dim i As Integer

    For i = 0 To 4
        If opt(i).Value = True Then
            Exit For
        End If
    Next i
    If i <= 2 Then
        Call opt_Click(i)
    End If
End Sub

Private Sub cmbDest_Click()
Dim i As Integer

    For i = 0 To 4
        If opt(i).Value = True Then
            Exit For
        End If
    Next i
    If i <= 2 Then
        Call opt_Click(i)
    End If
End Sub

Private Sub cmbZone_Click()
Dim i As Integer

    For i = 0 To 4
        If opt(i).Value = True Then
            Exit For
        End If
    Next i
    If i <= 2 Then
        Call opt_Click(i)
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtsql$
Dim Snap() As Recordset

    Select Case Index
    Case 0:     'add
        If opt(0).Value = True Then
            Load frmAddAir
            frmAddAir.Tag = Me.Tag
            frmAddAir.txt(0).Text = txtItem(0).Text
            frmAddAir.Show vbModal
        ElseIf opt(1).Value = True Then
            Load frmAddAirFare
            frmAddAirFare.Tag = Me.Tag
            frmAddAirFare.Show vbModal
        ElseIf opt(2).Value = True Then
        
        ElseIf opt(3).Value = True Then
            Load frmAddAirZone
            frmAddAirZone.Tag = Me.Tag
            frmAddAirZone.Show vbModal
        ElseIf opt(4).Value = True Then
            Load frmAddAirRule
            frmAddAirRule.Tag = Me.Tag
            frmAddAirRule.Show vbModal
        End If
    
    Case 1:     'modify
        gMODIFY = True
        If opt(0).Value = True Then
            Load frmAddAir
            frmAddAir.Tag = Me.Tag
            frmAddAir.txt(0).Text = txtItem(0).Text
            frmAddAir.Show vbModal
        ElseIf opt(1).Value = True Then
        
        ElseIf opt(2).Value = True Then
        
        ElseIf opt(3).Value = True Then
            Load frmAddAirZone
            frmAddAirZone.Tag = Me.Tag
            frmAddAirZone.lbl(0).Tag = grd_id(grdAir.row)
            frmAddAirZone.Show vbModal
        ElseIf opt(4).Value = True Then
            Load frmAddAirRule
            frmAddAirRule.Tag = Me.Tag
            frmAddAirRule.lbl.Tag = grd_id(grdAir.row)
            frmAddAirRule.Show vbModal
        End If
        
    Case 3:     'close
        Unload Me
        
    End Select
End Sub

Private Sub Form_Activate()
Dim txtsql$
Dim Snap() As Recordset
    
    If Loading Then
        txtsql$ = "SELECT supplier_id, name FROM contract_air_view1 WHERE contract_id = " & Me.Tag
'        Call LoadBox(gDB(), Snap(), cmbCarr, txtsql$, 0)
        txtsql$ = "SELECT airport_id, air_code + ' - ' + airport FROM contract_air_view1 WHERE contract_id = " & Me.Tag
'        Call LoadBox(gDB(), Snap(), cmbDest, txtsql$, 0)
        txtsql$ = "SELECT zone_id, 'Zone ' + zone_id as zone FROM contract_air_view1 WHERE contract_id = " & Me.Tag
'        Call LoadBox(gDB(), Snap(), cmbZone, txtsql$, 0)
        txtsql$ = "SELECT 0, start_date + ' - ' + end_date FROM contract_air_view1 WHERE contract_id = " & Me.Tag
'        Call LoadBox(gDB(), Snap(), cmbDate, txtsql$, 0)
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
Dim txtsql$
Dim Snap() As Recordset

    Screen.MousePointer = vbHourglass
    gNL$ = Chr$(13) & Chr$(10)
    
    Call PositionForm(Me, Screen.ActiveForm, 200, 200)
    
    'move help menu item to the right
    'Call Menu2Right(Me, "&Help")
    
    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0  'main help screen
    
    txtItem(0).Enabled = False
    Loading = True
    
    Screen.MousePointer = vbDefault  'default
    
End Sub

Private Sub opt_Click(Index As Integer)
Dim txtsql$
Dim Snap() As Recordset
Dim Snap1() As Recordset
Dim i, j As Integer
Dim clp$, air$
Dim rcds&

    Select Case Index
    Case 0:     'contract details
        grdAir.Cols = 18
        grdAir.ColWidth(0) = 0
        grdAir.ColWidth(1) = 1000
        grdAir.TextArray(1) = "Class"
        grdAir.ColWidth(2) = 1000
        grdAir.TextArray(2) = "Type"
        grdAir.ColWidth(3) = 1000
        grdAir.TextArray(3) = "Sec"
        grdAir.ColWidth(4) = 1000
        grdAir.TextArray(4) = "Stop"
        grdAir.ColWidth(5) = 1000
        grdAir.TextArray(5) = "Tax"
        grdAir.ColWidth(6) = 1000
        grdAir.TextArray(6) = "Based"
        grdAir.ColWidth(7) = 1000
        grdAir.TextArray(7) = "Min Config"
        grdAir.ColWidth(8) = 1000
        grdAir.TextArray(8) = "Max Config"
        grdAir.ColWidth(9) = 1000
        grdAir.TextArray(9) = "Sat"
        grdAir.ColWidth(10) = 1000
        grdAir.TextArray(10) = "Markup"
        grdAir.ColWidth(11) = 1000
        grdAir.TextArray(11) = "Min Comm"
        grdAir.ColWidth(12) = 1000
        grdAir.TextArray(12) = "Max Comm"
        grdAir.ColWidth(13) = 1000
        grdAir.TextArray(13) = "Wkend"
        grdAir.ColWidth(14) = 1000
        grdAir.TextArray(14) = "Wkend Rate"
        grdAir.ColWidth(15) = 1000
        grdAir.TextArray(15) = "Child Rate"
        grdAir.ColWidth(16) = 1000
        grdAir.TextArray(16) = "Inf Rate"
        grdAir.ColWidth(17) = 1000
        grdAir.TextArray(17) = "One Way"
        grdAir.row = 1
        grdAir.Col = 1
        clp$ = "Class" & vbTab & "Type" & vbTab & "Sec" & vbTab & "Stop" & vbTab & "Tax" & vbTab & "Based" & vbTab & "Min Config" & vbTab & "Max Config" & vbTab & "Sat" & vbTab & "Markup" & vbTab & "Min Comm" & vbTab & "Max Comm" & vbTab & "Wkend" & vbTab & "Wkend Rate" & vbTab & "Child Rate" & vbTab & "Inf Rate" & vbTab & "One Way"
        txtsql$ = "SELECT contract_id, class, type, sec, stop, tax, based, min_config, max_config, sat, mkup, min_comm, max_comm, wkend_def, wkend_rate, child_rate, inf_rate, ow_fare FROM con_air WHERE "
        txtsql$ = txtsql$ & "contract_id = " & Me.Tag & " AND dest_id = '" & Left(cmbDest.Text, 3) & "', supplier_id = " & cmbCarr.ItemData(cmbCarr.ListIndex) & ", AND zone_id = " & cmbZone.ItemData(cmbZone.ListIndex) & " AND start_date >= '" & Left(cmbDate.Text, InStr(0, cmbDate.Text, "-")) & "' AND end_date <= '" & Right(cmbDate.Text, Trim(Len(cmbDate.Text)) - InStr(0, cmbDate.Text, "-")) & "'"
'        Call LoadFlexGrid(gDB(), Snap(), grdAir, txtsql$, grd_id(), clp$)
        
    Case 1:     'fares
        grdAir.Cols = 3
        grdAir.ColWidth(0) = 0
        grdAir.ColWidth(1) = 1000
        grdAir.TextArray(1) = "Class"
        grdAir.ColWidth(2) = 1000
        grdAir.TextArray(2) = "Rate"
        grdAir.row = 1
        grdAir.Col = 1
        clp$ = "Class" & vbTab & "Rate"
        txtsql$ = "SELECT 0, class, rate FROM con_air_fare WHERE "
        txtsql$ = txtsql$ & "contract_id = " & Me.Tag & " AND dest_id = '" & Left(cmbDest.Text, 3) & "', supplier_id = " & cmbCarr.ItemData(cmbCarr.ListIndex) & ", AND zone_id = " & cmbZone.ItemData(cmbZone.ListIndex) & " AND start_date >= '" & Left(cmbDate.Text, InStr(0, cmbDate.Text, "-")) & "' AND end_date <= '" & Right(cmbDate.Text, Trim(Len(cmbDate.Text)) - InStr(0, cmbDate.Text, "-")) & "'"
'        Call LoadFlexGrid(gDB(), Snap(), grdAir, txtsql$, grd_id(), clp$)
    Case 2:     'addons
    
    Case 3:     'zones
        grdAir.Cols = 3
        grdAir.ColWidth(0) = 0
        grdAir.ColWidth(1) = 800
        grdAir.TextArray(1) = "Zone"
        grdAir.ColWidth(2) = 3000
        grdAir.TextArray(2) = "Airports"
        
        'Call CLEARFlexGrid(grdAir, "Zone" & vbTab & "Airports")
    
        'execute, then check if records exist
        txtsql$ = "SELECT DISTINCT zone_id FROM con_air_zone WHERE contract_id = " & Me.Tag
'        rcds& = ATTEMPT(gDB(), Snap(), QUERY, txtsql)
        If rcds& <= 0 Then
            ReDim grd_id(0)
            'GoTo errLG
        End If
        Snap(0).MoveFirst
        
        'resize grid rows
        ReDim grd_id(1 To rcds&)
        grdAir.Rows = rcds& + 1
        
        'load grid, the first value is an ID and entered into the grid array
        grdAir.row = 0
        Do Until Snap(0).EOF
            'show row count in fixed column
            grdAir.row = grdAir.row + 1
            grdAir.Col = 0
            grd_id(grdAir.row) = Snap(0)("zone_id")
            txtsql$ = "SELECT DISTINCT air_code FROM airport, con_air_zone WHERE airport.airport_id = con_air_zone.orig_id AND contract_id = " & Me.Tag & " AND zone_id = " & Snap(0)("zone_id") & " ORDER BY air_code"
'            If ATTEMPT(gDB(), Snap1(), QUERY, txtsql$) > 0 Then
                i = 0
                Do Until Snap1(0).EOF
                    i = i + 1
                    If i = 1 Then
                        air$ = Snap(0)("air_code")
                    Else
                        air$ = air$ & ", " & Snap(0)("air_code")
                    End If
                    Snap1(0).MoveNext
                Loop
'            End If
             
            grdAir.Col = 1
            grdAir.Text = Snap(0)("zone_id")
            grdAir.CellAlignment = flexAlignLeftCenter
            
            grdAir.Col = 2
            If Not IsNull(air$) Then
                grdAir.Text = air$
            Else
                grdAir.Text = ""
            End If
            grdAir.CellAlignment = flexAlignLeftCenter
            Snap(0).MoveNext
        Loop
                                                                               
    Case 4:     'rules
        grdAir.Cols = 3
        grdAir.ColWidth(0) = 0
        grdAir.ColWidth(1) = 1000
        grdAir.TextArray(1) = "Rule #"
        grdAir.ColWidth(2) = 3000
        grdAir.TextArray(2) = "Rule"
        grdAir.row = 1
        grdAir.Col = 1
        clp$ = "Rule #" & vbTab & "Rule"
        txtsql$ = "SELECT rule_id, rule_id as rule, rule_text FROM con_air_rule WHERE contract_id = " & Me.Tag
'        Call LoadFlexGrid(gDB(), Snap(), grdAir, txtsql$, grd_id(), clp$)
    End Select
        
End Sub


