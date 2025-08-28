VERSION 5.00
Begin VB.Form frmAddCtlPanel 
   Caption         =   "Report Control"
   ClientHeight    =   4605
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   5055
   LinkTopic       =   "Form1"
   ScaleHeight     =   4605
   ScaleWidth      =   5055
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbOrient 
      Height          =   315
      Left            =   1800
      TabIndex        =   6
      Text            =   "cmbOrient"
      Top             =   2880
      Width           =   2775
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   3
      Left            =   1800
      TabIndex        =   5
      Top             =   2520
      Width           =   2775
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   1800
      TabIndex        =   4
      Top             =   2160
      Width           =   2775
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   495
      Index           =   2
      Left            =   3960
      TabIndex        =   9
      Top             =   3960
      Width           =   855
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   495
      Index           =   0
      Left            =   3000
      TabIndex        =   8
      Top             =   3960
      Width           =   855
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1800
      TabIndex        =   7
      Top             =   3360
      Width           =   2775
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1800
      TabIndex        =   3
      Top             =   1800
      Width           =   2775
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   1800
      TabIndex        =   2
      Text            =   "cmbDept"
      Top             =   1080
      Width           =   2415
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1800
      TabIndex        =   1
      Text            =   "cmbOffice"
      Top             =   720
      Width           =   2415
   End
   Begin VB.ComboBox cmbRptName 
      Height          =   315
      Left            =   1800
      TabIndex        =   0
      Text            =   "cmbRptName"
      Top             =   360
      Width           =   2415
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Page Orientation:"
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   17
      Top             =   2880
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Printer Port:"
      Height          =   255
      Index           =   6
      Left            =   240
      TabIndex        =   16
      Top             =   2520
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Printer Name:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   15
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Report File Name:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   14
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Print Driver:"
      Height          =   255
      Index           =   3
      Left            =   480
      TabIndex        =   13
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   12
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   11
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Report Name:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   10
      Top             =   360
      Width           =   1215
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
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
End
Attribute VB_Name = "frmAddCtlPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$

Private Sub cmbOffice_Change()

    txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")

End Sub

Private Sub cmbOffice_Click()

    txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")

End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim orient As String

    Select Case Index:
    Case 0: 'Save
        If cmbRptName.ListIndex < 0 Then
            Call MsgBox("Please select a Report Type", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbOffice.ListIndex < 1 Then
            Call MsgBox("Please select an Office.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If cmbDept.ListIndex < 1 Then
            Call MsgBox("Please select a Department.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        
       
        If gMODIFY Then
            txtSQL$ = "UPDATE auto_rpt SET "
            txtSQL$ = txtSQL$ & "ptrDriver = '" & txt(0).Text & "', "    'Printer
            txtSQL$ = txtSQL$ & "ptrName = '" & txt(2).Text & "', "    'Printer
            txtSQL$ = txtSQL$ & "ptrPort = '" & txt(3).Text & "', "    'Printer
            txtSQL$ = txtSQL$ & "ptrOrient = " & cmbOrient.ItemData(cmbOrient.ListIndex) & ", "    'Printer
            txtSQL$ = txtSQL$ & "rpt_file = '" & txt(1).Text & "' "    'Report File Name
            txtSQL$ = txtSQL$ & "WHERE rpt_name = " & cmbRptName.ItemData(cmbRptName.ListIndex) & " AND "
            txtSQL$ = txtSQL$ & "office = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND "    'Office ID
            txtSQL$ = txtSQL$ & "department = " & cmbDept.ItemData(cmbDept.ListIndex)     'Department ID
        Else
            txtSQL$ = "INSERT INTO auto_rpt (rpt_name, office, department, ptrDriver, ptrName, ptrPort, ptrOrient, rpt_file) "
            txtSQL$ = txtSQL$ & "VALUES (" & cmbRptName.ItemData(cmbRptName.ListIndex) & "," & cmbOffice.ItemData(cmbOffice.ListIndex) & "," & cmbDept.ItemData(cmbDept.ListIndex) & ",'" & txt(0).Text & "','" & txt(2).Text & "','" & txt(3).Text & "'," & cmbOrient.ItemData(cmbOrient.ListIndex) & ",'" & txt(1).Text & "')"
        End If
        
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            Call MsgBox("Data successfully saved.", vbOKOnly, GetAppTitle)
            gCHANGE = True
        Else
            Call MsgBox("Data was not saved.", vbOKOnly + vbCritical, GetAppTitle)
            Exit Sub
        End If
        frmCtlPanel.Tag = cmbRptName.ItemData(cmbRptName.ListIndex)
        Unload Me
        
    Case 2: 'cancel
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim i As Integer
    If gMODIFY Then
        txtSQL$ = "SELECT * from auto_rpt WHERE rpt_name = " & frmCtlPanel.grdRpt.TextMatrix(frmCtlPanel.grdRpt.Row, 11) & " AND office = " & frmCtlPanel.grdRpt.TextMatrix(frmCtlPanel.grdRpt.Row, 9) & " AND department = " & frmCtlPanel.grdRpt.TextMatrix(frmCtlPanel.grdRpt.Row, 10)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbRptName, RECSET(0)("rpt_name"))
            Call ChooseItem(cmbOffice, RECSET(0)("office"))
            If cmbOffice.ListIndex > -1 Then
                txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
                Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
            End If
            Call ChooseItem(cmbDept, RECSET(0)("department"))
            txt(0).Text = RECSET(0)("ptrdriver")
            txt(2).Text = RECSET(0)("ptrname")
            txt(3).Text = RECSET(0)("ptrport")
            Call ChooseItem(cmbOrient, RECSET(0)("ptrOrient"))
            txt(1).Text = RECSET(0)("rpt_file")
        End If
        cmbRptName.Enabled = False
        cmbOffice.Enabled = False
        cmbDept.Enabled = False
    End If
  
End Sub

Private Sub Form_Load()

    cmbRptName.clear
    Call cmbRptName.AddItem("Rooming List", 0)
    cmbRptName.ItemData(cmbRptName.NewIndex) = 0
    Call cmbRptName.AddItem("On Request", 1)
    cmbRptName.ItemData(cmbRptName.NewIndex) = 1
    Call cmbRptName.AddItem("Waitlist", 2)
    cmbRptName.ItemData(cmbRptName.NewIndex) = 2
    cmbRptName.ListIndex = 0
    
    cmbOrient.clear
    Call cmbOrient.AddItem("crDefaultPaperOrientation", 0)
    cmbOrient.ItemData(cmbOrient.NewIndex) = 0
    Call cmbOrient.AddItem("crPortrait", 1)
    cmbOrient.ItemData(cmbOrient.NewIndex) = 1
    Call cmbOrient.AddItem("crLandscape", 2)
    cmbOrient.ItemData(cmbOrient.NewIndex) = 2
    
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    
    txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
  
End Sub
