VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmCrystalTest 
   Caption         =   "Crystal Test"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8955
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   8955
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture2 
      Align           =   2  'Align Bottom
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   8895
      TabIndex        =   19
      Top             =   6645
      Width           =   8955
      Begin VB.TextBox txtParVal 
         Height          =   285
         Left            =   2040
         TabIndex        =   21
         Top             =   120
         Width           =   5055
      End
      Begin VB.CommandButton cmdSetParVal 
         Caption         =   "Set Par Value"
         Height          =   375
         Left            =   7200
         TabIndex        =   20
         Top             =   120
         Width           =   1455
      End
      Begin VB.Label lblParVal 
         Caption         =   "lblParVal"
         Height          =   255
         Left            =   0
         TabIndex        =   22
         Top             =   120
         Width           =   1695
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   4575
      Left            =   0
      ScaleHeight     =   4515
      ScaleWidth      =   8895
      TabIndex        =   1
      Top             =   0
      Width           =   8955
      Begin VB.ComboBox cmbDB 
         Height          =   315
         Left            =   5880
         TabIndex        =   23
         Top             =   120
         Width           =   2415
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   7
         Left            =   2640
         TabIndex        =   18
         Top             =   4080
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   6
         Left            =   2640
         TabIndex        =   16
         Top             =   3840
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   5
         Left            =   2640
         TabIndex        =   14
         Top             =   3600
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   4
         Left            =   2640
         TabIndex        =   12
         Top             =   3360
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   3
         Left            =   2640
         TabIndex        =   10
         Top             =   3120
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   2085
         Index           =   2
         Left            =   2640
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   8
         Top             =   1080
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   1
         Left            =   2640
         TabIndex        =   6
         Top             =   840
         Width           =   5655
      End
      Begin VB.TextBox txtF 
         Height          =   285
         Index           =   0
         Left            =   2640
         TabIndex        =   4
         Top             =   600
         Width           =   5655
      End
      Begin VB.ComboBox cmbRpt 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Top             =   120
         Width           =   3495
      End
      Begin VB.Label Label1 
         Caption         =   "Database"
         Height          =   255
         Index           =   9
         Left            =   4800
         TabIndex        =   25
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Report"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   24
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "SQL Query String"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   17
         Top             =   4080
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Report Title"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   15
         Top             =   3840
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Report Subject"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   13
         Top             =   3600
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Report Comments"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   3360
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Report Author"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   9
         Top             =   3120
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Record Selection Formula"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Printer Name"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Application Name"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   2175
      End
   End
   Begin MSDataGridLib.DataGrid grdPars 
      Align           =   1  'Align Top
      Height          =   2040
      Left            =   0
      TabIndex        =   0
      Top             =   4575
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   3598
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmCrystalTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim cpRS            As ADODB.Recordset


Private Sub Testit()
    Dim crxReport           As CRAXDRT.Report
    Dim crxTables           As CRAXDRT.DatabaseTables
    Dim crxTable            As CRAXDRT.DatabaseTable
    Dim CRXSections         As CRAXDRT.Sections
    Dim CRXSection          As CRAXDRT.Section
    Dim CRXSubreportObj     As CRAXDRT.SubreportObject
    Dim CRXSubreport        As CRAXDRT.Report
    Dim CRXReportObjects    As CRAXDRT.ReportObjects
    Dim ReportObject        As Object
    Dim CRXPFDs             As CRAXDRT.ParameterFieldDefinitions
    Dim CRXPFD              As CRAXDRT.ParameterFieldDefinition
    Dim crxApplication      As CRAXDRT.Application
   
    Dim i       As Long
    
    On Error GoTo TESTIT_ERR
    Set cpRS = New ADODB.Recordset
    With cpRS
        .Fields.Append "Name", adVarChar, 255, adFldMayBeNull
        .Fields.Append "ParameterFieldName", adVarChar, 255, adFldMayBeNull
        .Fields.Append "NumberOfBytes", adInteger, 4, adFldMayBeNull
        .Fields.Append "Value", adVarChar, 255, adFldMayBeNull
'        .Fields.Append "MinimumValue", adVarChar, 255, adFldMayBeNull
'        .Fields.Append "MaximumValue", adVarChar, 255, adFldMayBeNull
'        .Fields.Append "EnableNullValue", adBoolean, 4, adFldMayBeNull
'        .Fields.Append "EnableMultipleValues", adBoolean, 4, adFldMayBeNull
        .Fields.Append "ValueType", adInteger, 4, adFldMayBeNull
        .Fields.Append "ParameterType", adInteger, 4, adFldMayBeNull
        .Fields.Append "Kind", adInteger, 4, adFldMayBeNull
        .Open
    End With
    
    Set crxApplication = New CRAXDRT.Application
    Set crxReport = New CRAXDRT.Report
    Set crxReport = crxApplication.OpenReport(CStr(Me.cmbRpt), 1)

    With crxReport
        Me.txtF(0) = .ApplicationName
        Me.txtF(1) = .PrinterName
        Me.txtF(2) = .RecordSelectionFormula
        Me.txtF(3) = .ReportAuthor
        Me.txtF(4) = .ReportComments
        Me.txtF(5) = .ReportSubject
        Me.txtF(6) = .ReportTitle
'        Me.txtF(7) = .SQLQueryString
        For i = 1 To .ParameterFields.Count
            cpRS.AddNew
            cpRS.Fields("Name") = .ParameterFields(i).Name
            cpRS.Fields("ParameterFieldName") = .ParameterFields(i).ParameterFieldName
            cpRS.Fields("NumberOfBytes") = .ParameterFields(i).NumberOfBytes
            cpRS.Fields("Value") = .ParameterFields(i).Value
            If Len(.ParameterFields(i).Value) < 1 Then
                cpRS.Fields("Value") = .ParameterFields(i).GetNthDefaultValue(1)
            End If
'            cpRS.Fields("MinimumValue") = .ParameterFields(i).MinimumValue
'            cpRS.Fields("MaximumValue") = .ParameterFields(i).MaximumValue
'            cpRS.Fields("EnableNullValue") = .ParameterFields(i).EnableNullValue
'            cpRS.Fields("EnableMultipleValues") = .ParameterFields(i).EnableMultipleValues
            cpRS.Fields("ValueType") = .ParameterFields(i).ValueType
            cpRS.Fields("ParameterType") = .ParameterFields(i).ParameterType
            cpRS.Fields("Kind") = .ParameterFields(i).Kind
            cpRS.Update
        Next i
        cpRS.MoveFirst
    End With
    
    Set Me.grdPars.DataSource = cpRS


TESTIT_END:
    On Error Resume Next
    Set crxReport = Nothing
    Set crxApplication = Nothing
    Exit Sub
    
TESTIT_ERR:
    MsgBox Err.Description, vbInformation, "Error: " & Err.Number
    Resume Next
    GoTo TESTIT_END
    
End Sub
Private Sub cmbRpt_Click()
    Testit
End Sub
Private Sub cmdSetParVal_Click()
    On Error Resume Next
    cpRS![Value] = Me.txtParVal
End Sub
Private Sub Form_Load()
    Dim X     As String
    
    X = "c:\data\odyssey\crystal\"
    With Me.cmbRpt
        .Clear
        .AddItem X & "DTDropoff.rpt"
        .AddItem X & "DTManifest.rpt"
        .AddItem X & "DTManifestOther.rpt"
        .AddItem X & "DTPickup.rpt"
    End With
    
    With Me.cmbDB
        .Clear
        .AddItem "ODYSSEY_TEST"
        .AddItem "ODYSSEY_DEV"
        .AddItem "ODYSSEY"
        .ListIndex = .ListCount - 1
        gDBName = "ODYSSEY"
    End With
    gATTACHDIR = "C:\Data\Odyssey\Temp\"
    Me.lblParVal.Caption = ""
End Sub
Private Sub Form_Resize()
    If Me.Height < 7665 Then Me.Height = 7665
    If Me.Width < 9915 Then Me.Width = 9915
End Sub
Private Sub grdPars_Click()
    On Error Resume Next
    With cpRS
        Me.lblParVal.Caption = ![ParameterFieldName]
        Me.txtParVal = ![Value]
    End With
End Sub
