VERSION 5.00
Begin VB.Form frmARSelPrinter 
   Caption         =   "Select Printer"
   ClientHeight    =   6120
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5760
   Icon            =   "frmARSelPrinter.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6120
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   3840
      TabIndex        =   2
      Top             =   5640
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Top             =   5640
      Width           =   1095
   End
   Begin VB.ListBox lstPrt 
      Height          =   5325
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "frmARSelPrinter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdApply_Click()
    If Me.lstPrt.ListIndex > -1 Then
        gTempString = Me.lstPrt
    End If
    Unload Me
End Sub
Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    
    Dim i As Integer
    Dim b As Boolean
    Dim x As String
    
    LoadPrinterList
    
    i = 0
    b = False
    x = UCase$(NullToS(gTempString))
    
    With Me.lstPrt
        Do Until b Or i > .ListCount - 1
            If UCase$(.List(i)) = x Then
                b = True
                .ListIndex = i
            Else
                i = i + 1
            End If
        Loop
    End With
    
End Sub
Private Sub LoadPrinterList()
    Dim x           As String
    Dim rs          As ADODB.Recordset
    Dim rsOpen      As Boolean
    Dim i           As Integer
    Dim smp         As VB6MousePointer
    
    smp = GetMousePointer
    rsOpen = False
    SetMousePointer vb6Hourglass
    Me.lstPrt.clear
    
    x = "select * from auto_report_printers " & _
        "order by arp_devicename"
    Set rs = New ADODB.Recordset
    rs.Open x, gJSDB, adOpenForwardOnly, adLockReadOnly
    rsOpen = True
    With rs
        Do Until .EOF
            Me.lstPrt.AddItem ![arp_devicename]
            .MoveNext
        Loop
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
