VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRptInv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Allotment Reports"
   ClientHeight    =   3960
   ClientLeft      =   1740
   ClientTop       =   750
   ClientWidth     =   6000
   ForeColor       =   &H80000008&
   Icon            =   "frmRptInv.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3960
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   6015
      TabIndex        =   14
      Top             =   3480
      Width           =   6015
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Run Report"
         Height          =   375
         Index           =   0
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton btnAdm 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   0
         Width           =   1215
      End
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   0
      Left            =   4440
      TabIndex        =   3
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   24444931
      CurrentDate     =   36816
   End
   Begin Crystal.CrystalReport Rpt1 
      Left            =   840
      Top             =   3480
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.CommandButton btnMove 
      Caption         =   "<<"
      Height          =   255
      Index           =   3
      Left            =   2640
      TabIndex        =   11
      Top             =   2760
      Width           =   615
   End
   Begin VB.CommandButton btnMove 
      Caption         =   "<"
      Height          =   255
      Index           =   2
      Left            =   2640
      TabIndex        =   10
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton btnMove 
      Caption         =   ">>"
      Height          =   255
      Index           =   1
      Left            =   2640
      TabIndex        =   9
      Top             =   1800
      Width           =   615
   End
   Begin VB.CommandButton btnMove 
      Caption         =   ">"
      Height          =   255
      Index           =   0
      Left            =   2640
      TabIndex        =   8
      Top             =   1440
      Width           =   615
   End
   Begin VB.ListBox lstAll 
      Height          =   2010
      Left            =   120
      TabIndex        =   7
      Top             =   1200
      Width           =   2295
   End
   Begin VB.ListBox lstAllot 
      Height          =   2010
      Left            =   3480
      TabIndex        =   13
      Top             =   1200
      Width           =   2415
   End
   Begin VB.ComboBox cmbInv 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   2295
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   315
      Index           =   1
      Left            =   4440
      TabIndex        =   5
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   24444931
      CurrentDate     =   36816
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   3
      X1              =   0
      X2              =   6600
      Y1              =   3360
      Y2              =   3360
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   2
      X1              =   0
      X2              =   6360
      Y1              =   3375
      Y2              =   3375
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Selected Allotments:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   3480
      TabIndex        =   12
      Tag             =   "1"
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Available Allotments:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Tag             =   "1"
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "Inventory &Pool:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Tag             =   "1"
      Top             =   360
      Width           =   1215
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   6600
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   6840
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&From:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   3840
      TabIndex        =   2
      Tag             =   "1"
      Top             =   120
      Width           =   495
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&To:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   10
      Left            =   4080
      TabIndex        =   4
      Tag             =   "1"
      Top             =   600
      Width           =   255
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Run Report"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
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
Attribute VB_Name = "frmRptInv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer
Dim grd_id() As Long

Const vAll = "[All]"

Private Sub btnAdm_Click(Index As Integer)
    
    Call flemnu_Click(Index)

End Sub

Private Sub btnMove_Click(Index As Integer)
Dim i As Integer

    Select Case Index
    Case 0:     '1 to right
        If lstAll.ListIndex > -1 Then
            lstAllot.AddItem lstAll.List(lstAll.ListIndex)
        End If
        flemnu(0).Enabled = True
        btnAdm(0).Enabled = True
    
    Case 1:     'All to right
        lstAllot.Clear
        For i = 0 To lstAll.ListCount - 1
            lstAllot.AddItem lstAll.List(i)
        Next i
        flemnu(0).Enabled = True
        btnAdm(0).Enabled = True
        
    Case 2:     '1 to left
        If lstAllot.ListIndex > -1 Then
            lstAllot.RemoveItem (lstAllot.ListIndex)
        End If
        If lstAllot.ListCount <= 0 Then
            flemnu(0).Enabled = False
            btnAdm(0).Enabled = False
        End If
        
    Case 3:     'All to left
        If lstAllot.ListCount > 0 Then
            lstAllot.Clear
        End If
        If lstAllot.ListCount <= 0 Then
            flemnu(0).Enabled = False
            btnAdm(0).Enabled = False
        End If
        
    End Select
    
End Sub

Private Sub cmbInv_Click()
Dim Snap() As Recordset
Dim txtSQL$

    lstAll.Clear
    txtSQL$ = "SELECT DISTINCT 0, allotment_id FROM inventory WHERE allotment_id <> '0'"
    If cmbInv.Text <> vAll Then
        txtSQL$ = txtSQL$ & " AND inventory_id = " & cmbInv.ItemData(cmbInv.ListIndex)
    End If
    txtSQL$ = txtSQL$ & " ORDER BY allotment_id"
    Call LoadBox(gDB(), Snap(), lstAll, txtSQL$, 0)
    
End Sub

Private Sub cmdTime_Click(Index As Integer)
Dim txt$, tmpdate$

    If Index = 0 Then
        If IsDate(DTPick(0).Value) Then
            tmpdate$ = DTPick(0).Value
        Else
            tmpdate$ = Format(Now, gDateFmt)
        End If
        txt = fGetDate("Select a Begin Date ...", tmpdate$)
'        If IsDate(txt) Then
'            txtItem(1).Text = Format(txt, gDateFmt)
'        End If
    Else
        If IsDate(DTPick(1).Value) Then
            tmpdate$ = DTPick(1).Value
        Else
            tmpdate$ = Format(Now, gDateFmt)
        End If
        txt = fGetDate("Select an End Date ...", tmpdate$)
'        If IsDate(txt) Then
'            txtItem(2).Text = Format(txt, gDateFmt)
'        End If
    End If
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim i As Integer
Dim Snap() As Recordset
Dim txtSQL$
Dim frmTxt$, txtAllot$
Dim stdate, eDate As String

    Select Case Index
    Case 0:  'run report
        If lstAllot.ListCount <= 0 Then
            Call MsgBox("You must select an Allotment to Run a Report.", vbExclamation, "Please")
            Exit Sub
        End If
        If Not IsDate(DTPick(0).Value) Or Not IsDate(DTPick(0).Value) Then
            Call MsgBox("Enter valid DATES before Continuing.", vbExclamation, "Please")
            Exit Sub
        End If
        frmTxt$ = ""
        'convert date formats to crystal rpts date format
        stdate = "Date(" & Year(DTPick(0).Value) & ", " & Month(DTPick(0).Value) & ", " & day(DTPick(0).Value) & ")"
        eDate = "Date(" & Year(DTPick(1).Value) & ", " & Month(DTPick(1).Value) & ", " & day(DTPick(1).Value) & ")"
        Rpt1.Connect = gCONSTMT
        Rpt1.Destination = crptToWindow     'print preview
        
        For i = 0 To lstAllot.ListCount - 1
            If i = 0 Then
                txtAllot = "'" & lstAllot.List(i)
            Else
                txtAllot = txtAllot & "', '" & lstAllot.List(i)
            End If
        Next i
        txtAllot = txtAllot & "'"
        
        frmTxt$ = "{inventory_view.allotment_date} in " & stdate & " to " & eDate & " AND {inventory_view.allotment_id} in [" & txtAllot & "]"
        Rpt1.ParameterFields(0) = "bDate;" & DTPick(0).Value & ";TRUE"
        Rpt1.ParameterFields(1) = "eDate;" & DTPick(1).Value & ";TRUE"
        Rpt1.ParameterFields(2) = "pPool;" & cmbInv.Text & ";TRUE"
        Rpt1.ParameterFields(3) = "pAllot;" & txtAllot & ";TRUE"
        Rpt1.ReportFileName = GetAppName() & gRPTDIR & "inv_status.rpt"
        Rpt1.WindowTitle = "Inventory Status Report"
            
        On Error GoTo CrystalErr
        Rpt1.SelectionFormula = frmTxt$
        'Rpt1.GroupCondition(2) = "GROUP2;{iventory_detail.allotment_date};weekly;A"
        Rpt1.PrintReport
        'Rpt1.action = 0
        Screen.MousePointer = vbDefault
        
    Case 2:     'Cancel
        Screen.MousePointer = vbDefault
        Unload Me
        
    End Select
    
    Screen.MousePointer = vbDefault
    
CrystalErr:
    If Rpt1.LastErrorNumber > 0 Then
        Call MsgBox(Rpt1.LastErrorString & vbCrLf & "The selected report cannot be printed.", vbExclamation, "Notice")
    End If
        
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim Snap() As Recordset
Dim txtSQL$

    ReDim Snap(0)

    'center form on screen
    Call PositionForm(Me, Screen.ActiveForm, 800, 800)
    Loading = True

    'assign help file
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
    
    'setup menu/buttons
    flemnu(0).Enabled = False
    btnAdm(0).Enabled = False
        
    txtSQL$ = "SELECT DISTINCT inventory_id, description FROM inventory WHERE allotment_id = '0' ORDER BY description"
    Call LoadBox_wText(gDB(), Snap(), cmbInv, txtSQL$, 0, vAll)
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim numData&
Dim Tmp&

    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)

End Sub

Private Sub hlpmnu_Click(Index As Integer)

    Call ShowHELP(Index)

End Sub

Private Sub lstAll_DblClick()

    Call btnMove_Click(0)
    
End Sub

Private Sub lstAllot_DblClick()

    Call btnMove_Click(2)
    
End Sub
