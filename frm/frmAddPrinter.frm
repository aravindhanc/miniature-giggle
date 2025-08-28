VERSION 5.00
Begin VB.Form frmAddPrinter 
   Caption         =   "Add Report Printer"
   ClientHeight    =   4350
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   6660
   LinkTopic       =   "Form1"
   ScaleHeight     =   4350
   ScaleWidth      =   6660
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbReport 
      Height          =   315
      Left            =   2160
      TabIndex        =   19
      Text            =   "cmbReport"
      Top             =   240
      Width           =   2415
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   4
      Left            =   2160
      TabIndex        =   17
      Top             =   2400
      Width           =   3015
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Close"
      Height          =   375
      Index           =   1
      Left            =   5520
      TabIndex        =   16
      Top             =   3840
      Width           =   855
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   4560
      TabIndex        =   15
      Top             =   3840
      Width           =   855
   End
   Begin VB.ComboBox cmbSource 
      Height          =   315
      Left            =   2160
      TabIndex        =   6
      Text            =   "CmbSource"
      Top             =   3240
      Width           =   2415
   End
   Begin VB.ComboBox cmbOrient 
      Height          =   315
      Left            =   2160
      TabIndex        =   5
      Text            =   "cmbOrient"
      Top             =   2880
      Width           =   2415
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   3
      Left            =   2160
      TabIndex        =   4
      Top             =   2040
      Width           =   2055
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   2160
      TabIndex        =   3
      Top             =   1680
      Width           =   3735
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   2160
      TabIndex        =   2
      Top             =   1320
      Width           =   3735
   End
   Begin VB.ComboBox cmbDept 
      Height          =   315
      Left            =   2160
      TabIndex        =   1
      Text            =   "cmbDept"
      Top             =   960
      Width           =   2415
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   2160
      TabIndex        =   0
      Text            =   "cmbOffice"
      Top             =   600
      Width           =   2415
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Report File Name:"
      Height          =   255
      Index           =   8
      Left            =   720
      TabIndex        =   18
      Top             =   2400
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   6720
      Y1              =   3720
      Y2              =   3720
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   6720
      Y1              =   3705
      Y2              =   3705
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Paper Source"
      Height          =   255
      Index           =   7
      Left            =   720
      TabIndex        =   14
      Top             =   3240
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Paper Orientation"
      Height          =   255
      Index           =   6
      Left            =   720
      TabIndex        =   13
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Printer Port"
      Height          =   255
      Index           =   5
      Left            =   720
      TabIndex        =   12
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Printer Driver"
      Height          =   255
      Index           =   4
      Left            =   720
      TabIndex        =   11
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Printer Name"
      Height          =   255
      Index           =   3
      Left            =   720
      TabIndex        =   10
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Department"
      Height          =   255
      Index           =   2
      Left            =   720
      TabIndex        =   9
      Top             =   960
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office"
      Height          =   255
      Index           =   1
      Left            =   720
      TabIndex        =   8
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Report Name"
      Height          =   255
      Index           =   0
      Left            =   720
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddPrinter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$
Dim rpt_id As Integer
Dim Loading As Boolean

Private Sub cmbOffice_Click()

    If Loading Then Exit Sub
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If
    
End Sub




Private Sub cmbReport_Click()

    rpt_id = cmbReport.ItemData(cmbReport.ListIndex)
    
End Sub

Private Sub cmdMain_Click(Index As Integer)
Dim i As Integer

    Select Case Index:
    Case 0: 'Save
        For i = 1 To 3
            If Len(txt(i).Text) < 1 Then
                Call MsgBox("You must input all Report and Printer Details.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        Next i
        If Not gMODIFY Then
            txtSQL$ = "INSERT INTO auto_rpt (rpt_name, office_id, department_id, printer_id, ptrDriver, ptrName, ptrPort, ptrOrient, ptrSource, rpt_file) VALUES ('" & rpt_id & "', " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", " & cmbDept.ItemData(cmbDept.ListIndex) & ", 0, '" & txt(2).Text & "','" & txt(1).Text & "', '" & txt(3).Text & "'," & cmbOrient.ItemData(cmbOrient.ListIndex) & ", " & cmbSource.ItemData(cmbSource.ListIndex) & ",'" & txt(4).Text & "')"
        Else
            txtSQL$ = "UPDATE auto_rpt set rpt_name = '" & rpt_id & "', office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & ", department_id = " & cmbDept.ItemData(cmbDept.ListIndex) & ", printer_id = 0, ptrDriver = '" & txt(2).Text & "', ptrName = '" & txt(1).Text & "', ptrPort = '" & txt(3).Text & "', ptrOrient = " & cmbOrient.ItemData(cmbOrient.ListIndex) & ", ptrSource = " & cmbSource.ItemData(cmbSource.ListIndex) & ", rpt_file = '" & txt(4).Text & "' WHERE rpt_name = " & cmbReport.ItemData(cmbReport.ListIndex) & " AND office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " AND department_id = " & cmbDept.ItemData(cmbDept.ListIndex)
        End If
        If ATTEMPT(0, TRANSACTION, txtSQL$, True) > 0 Then
            Call MsgBox("Data successfully updated", vbOKOnly, GetAppTitle)
            Exit Sub
        Else
            Call MsgBox("Error updating data.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
    Case 1: 'Close
        Unload Me
    End Select
    
End Sub

Private Sub Form_Activate()
Dim i As Integer

    If gMODIFY Then
        txtSQL$ = "SELECT * from auto_rpt_view WHERE rpt_name = " & frmCtlPanel.grdRpt.RowData(frmCtlPanel.grdRpt.Row) & " AND office_id = " & frmCtlPanel.grdRpt.TextMatrix(frmCtlPanel.grdRpt.Row, 10) & " AND dept_id = " & frmCtlPanel.grdRpt.TextMatrix(frmCtlPanel.grdRpt.Row, 11)
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            Call ChooseItem(cmbReport, RECSET(1)("rpt_name"))
            Call ChooseItem(cmbOffice, RECSET(1)("office_id"))
            If cmbOffice.ListIndex > -1 Then
                txtSQL$ = "SELECT DISTINCT department_id, department FROM department WHERE department.office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & " ORDER BY department"
                Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
            End If
            Call ChooseItem(cmbDept, RECSET(1)("dept_id"))
            txt(2).Text = RECSET(1)("ptrdriver")
            txt(1).Text = RECSET(1)("ptrname")
            txt(3).Text = RECSET(1)("ptrport")
            Call ChooseItem(cmbOrient, RECSET(1)("ptrOrient"))
            Call ChooseItem(cmbSource, RECSET(1)("ptrSource"))
            txt(4).Text = RECSET(1)("rpt_file")
            rpt_id = RECSET(1)("rpt_name")
        End If
        cmbReport.enabled = False
        cmbOffice.enabled = False
        cmbDept.enabled = False
    End If
  
End Sub

Private Sub Form_Load()

    Loading = True
    
    'load printer box
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'REPORT' AND id > 0 ORDER BY description"
    Call LoadBox(cmbReport, txtSQL$, 0)
    
    'load offices box
    txtSQL$ = "SELECT office_id, office_name FROM office ORDER BY office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT office_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        cmbOffice.ListIndex = (RECSET(0)("office_id"))
    Else
        cmbOffice.ListIndex = 0
    End If
    
    'load departments box
    cmbDept.clear
    txtSQL$ = "SELECT department_id, department FROM department where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & "ORDER BY department"
    Call LoadBox_wText(cmbDept, txtSQL$, 0, "[None]")
    txtSQL$ = "SELECT  department_id FROM users where usr_id = '" & FixQuote(gUSRID) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then   'Office must have been retrieved from file
        Call ChooseItem(cmbDept, RECSET(0)("department_id"))
    Else
        Call ChooseItem(cmbDept, 0)
    End If

    'load Paper Orientation box
    cmbOrient.clear
    cmbOrient.AddItem "crDefaultPaperOrientation"
    cmbOrient.ItemData(cmbOrient.NewIndex) = 0
    cmbOrient.AddItem "crPortrait"
    cmbOrient.ItemData(cmbOrient.NewIndex) = 1
    cmbOrient.AddItem "crLandscape"
    cmbOrient.ItemData(cmbOrient.NewIndex) = 2
    cmbOrient.ListIndex = 1

    'load Paper Source box
    cmbSource.clear
    cmbSource.AddItem "crBinUpper"
    cmbSource.ItemData(cmbSource.NewIndex) = 1
    cmbSource.AddItem "crBinLower"
    cmbSource.ItemData(cmbSource.NewIndex) = 2
    cmbSource.AddItem "crBinMiddle"
    cmbSource.ItemData(cmbSource.NewIndex) = 3
    cmbSource.AddItem "crBinManual"
    cmbSource.ItemData(cmbSource.NewIndex) = 4
    cmbSource.AddItem "crBinEnvelope"
    cmbSource.ItemData(cmbSource.NewIndex) = 5
    cmbSource.AddItem "crBinEnvManual"
    cmbSource.ItemData(cmbSource.NewIndex) = 6
    cmbSource.AddItem "crPRBinAuto"
    cmbSource.ItemData(cmbSource.NewIndex) = 7
    cmbSource.AddItem "crPRBinTractor"
    cmbSource.ItemData(cmbSource.NewIndex) = 8
    cmbSource.AddItem "crPRBinSmallFmt"
    cmbSource.ItemData(cmbSource.NewIndex) = 9
    cmbSource.AddItem "crPRBinLargeFmt"
    cmbSource.ItemData(cmbSource.NewIndex) = 10
    cmbSource.AddItem "crPRBinLargeCapacity"
    cmbSource.ItemData(cmbSource.NewIndex) = 11
    cmbSource.AddItem "None"
    cmbSource.ItemData(cmbSource.NewIndex) = 12
    cmbSource.AddItem "None"
    cmbSource.ItemData(cmbSource.NewIndex) = 13
    cmbSource.AddItem "crPRBinCassette"
    cmbSource.ItemData(cmbSource.NewIndex) = 14
    cmbSource.AddItem "crPRBinFormSource"
    cmbSource.ItemData(cmbSource.NewIndex) = 15
    
    
    cmbSource.ListIndex = 0
    
    Loading = False

End Sub
