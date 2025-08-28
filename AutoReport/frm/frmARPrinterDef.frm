VERSION 5.00
Begin VB.Form frmARPrinterDef 
   Caption         =   "Auto Report Printer Definitions"
   ClientHeight    =   3255
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8310
   Icon            =   "frmARPrinterDef.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3255
   ScaleWidth      =   8310
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3135
      Left            =   3720
      TabIndex        =   1
      Top             =   0
      Width           =   4455
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "Insert Definition"
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   6
         Top             =   2640
         Width           =   1695
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "Remove Definition"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   2640
         Width           =   1695
      End
      Begin VB.TextBox txtDeviceName 
         Height          =   285
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1080
         Width           =   4095
      End
      Begin VB.Label lblUsage 
         Caption         =   "usage"
         Height          =   735
         Left            =   240
         TabIndex        =   7
         Top             =   1560
         Width           =   4095
      End
      Begin VB.Label lblStat 
         Caption         =   "Label2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404080&
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   4095
      End
      Begin VB.Label Label1 
         Caption         =   "Device Name"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   1215
      End
   End
   Begin VB.ListBox lstPrinters 
      ForeColor       =   &H00800000&
      Height          =   2985
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3495
   End
End
Attribute VB_Name = "frmARPrinterDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
            
Dim pUsageCount(0 To 2)     As Long

Private Sub cmdUpdate_Click(Index As Integer)
    Select Case Index
        Case 0
            RemovePrinterDef
        Case 1
            InsertPrinterDef
    End Select
End Sub
Private Sub Form_Load()
    ClearFields
    LoadPrinterDefList
End Sub
Private Sub lstPrinters_Click()
    ShowPrinterDef
End Sub
Private Sub LoadPrinterDefList()
    Dim p           As Printer
    Me.lstPrinters.clear
    For Each p In Printers
        Me.lstPrinters.AddItem p.DeviceName
    Next
End Sub
Private Sub ShowPrinterDef()
    Dim x           As String
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim i           As Integer
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    ClearFields
    SetMousePointer vb6Hourglass
    
    GetPrinterUsageCount
    Me.lblUsage.Caption = "Active objects referencing printer=" & _
                pUsageCount(0) & vbCrLf & _
                "Inactive Objects=" & pUsageCount(1)
    
    x = "select * from auto_report_printers " & _
        "where arp_devicename='" & Me.lstPrinters & "'"
    Set rs = New ADODB.Recordset
    rs.Open x, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        If Not .EOF Then
            Me.txtDeviceName = ![arp_devicename]
            Me.lblStat = "Existing Entry"
            If pUsageCount(2) = 0 Then Me.cmdUpdate(0).enabled = True
        Else
            Me.txtDeviceName = Me.lstPrinters
            Me.lblStat = "New Entry"
            Me.cmdUpdate(1).enabled = True
        End If
    End With
SPD_END:
    On Error Resume Next
    SetMousePointer smp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
SPD_ERR:
    Ehandler Err.Number, Err.Description
    GoTo SPD_END
End Sub
Private Sub ClearFields()
    Me.lblStat = ""
    Me.txtDeviceName = ""
    pUsageCount(0) = 0
    pUsageCount(1) = 0
    pUsageCount(2) = 0
    Me.lblStat = ""
    Me.lblUsage = ""
    Me.cmdUpdate(0).enabled = False
    Me.cmdUpdate(1).enabled = False
End Sub
Private Sub GetPrinterUsageCount()

    Dim cmd             As ADODB.Command
    Dim rs              As ADODB.Recordset
    Dim smp             As VB6MousePointer
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo CCN_ERR
    
    pUsageCount(0) = 0
    pUsageCount(1) = 0
    pUsageCount(2) = 0

    Set cmd = SetSQLStoredProc("usp_AR_GetPrinterUsage", gJSDB, _
            "@printerName", Me.lstPrinters)
    Set rs = cmd.Execute
    With rs
        If Not .EOF Then
            pUsageCount(0) = intNullToZero(![numActive])
            pUsageCount(1) = intNullToZero(![numInactive])
        End If
    End With
    pUsageCount(2) = pUsageCount(0) + pUsageCount(1)
CCN_END:
    On Error Resume Next
    SetMousePointer smp
    Set rs = Nothing
    Set cmd = Nothing
    Exit Sub
CCN_ERR:
    Ehandler Err.Number, Err.Description
    GoTo CCN_END
End Sub
Private Sub InsertPrinterDef()
    Dim x       As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo IPD_ERR
    
    x = "insert into auto_report_printers " & _
        "(arp_devicename) values ('" & Me.txtDeviceName & "')"
    gJSDB.Execute x
    lstPrinters_Click
    GoTo IPD_END
    
IPD_END:
    On Error Resume Next
    SetMousePointer smp
    Exit Sub
IPD_ERR:
    Ehandler Err.Number, Err.Description
    GoTo IPD_END
End Sub
Private Sub RemovePrinterDef()
    Dim x       As String
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    On Error GoTo IPD_ERR
    
    x = "delete from auto_report_printers " & _
        "where arp_devicename='" & Me.txtDeviceName & "'"
    gJSDB.Execute x
    lstPrinters_Click
    GoTo IPD_END
    
IPD_END:
    On Error Resume Next
    SetMousePointer smp
    Exit Sub
IPD_ERR:
    Ehandler Err.Number, Err.Description
    GoTo IPD_END
End Sub
