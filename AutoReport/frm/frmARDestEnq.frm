VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmARDestEnq 
   Caption         =   "Job Destination Enquiry"
   ClientHeight    =   8235
   ClientLeft      =   360
   ClientTop       =   1380
   ClientWidth     =   12075
   Icon            =   "frmARDestEnq.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8235
   ScaleWidth      =   12075
   Begin MSFlexGridLib.MSFlexGrid grdDestinations 
      Height          =   2775
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   4895
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin MSFlexGridLib.MSFlexGrid grdJobs 
      Height          =   4695
      Left            =   120
      TabIndex        =   2
      Top             =   3480
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   8281
      _Version        =   393216
      AllowUserResizing=   3
   End
   Begin VB.Label Label1 
      Caption         =   "Items"
      ForeColor       =   &H000000FF&
      Height          =   495
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   2880
      Width           =   11775
   End
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmARDestEnq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim dRS         As ADODB.Recordset
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
' KT 4/10/17 APP-4309 - Widen Fields for Job Destination Enquiry and Job Scheduler to Disk

Private Sub Form_Activate()
    If gDBIdx <> 0 And gDBIdx <> 3 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Me.Caption = "Job Destination Enquiry"
    LoadDestinations
    
    Call InitForm(Me)
    
End Sub
Private Sub LoadDestinations()
    Dim x       As String
    Dim i       As Integer
    Dim osp     As VB6MousePointer
    Dim IRow    As Integer
    
    osp = GetMousePointer
    On Error GoTo LOD_ERR
    
    SetMousePointer vb6Hourglass
    
    x = "select arjob_dest_type, arjob_dest_type_desc as Type, rtrim(destination) as Destination from dbo.vw_ARJob_Distinct_Destinations order by arjob_dest_type_desc, destination"
    Set dRS = Nothing
    Set dRS = New ADODB.Recordset
    dRS.Open x, gJSDB, adOpenForwardOnly, adLockReadOnly
    
    With Me.grdDestinations
        .clear
        .Rows = dRS.RecordCount + 1
        .Cols = dRS.fields.count
                                   
        .TextMatrix(0, 0) = "DestType"  'Hidden
        .TextMatrix(0, 1) = "Type"
        .TextMatrix(0, 2) = "Destination"
                                   
        .ColWidth(0) = 0
        .ColWidth(1) = 800
        .ColWidth(2) = 10700
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
            
        IRow = 1
        'fill with MsFlexGrid cells with data using ADO Recordset
        Do While Not dRS.EOF
                        
            .TextMatrix(IRow, 0) = CStr(dRS.fields(0).Value)
            .TextMatrix(IRow, 1) = CStr(dRS.fields(1).Value)
            .TextMatrix(IRow, 2) = CStr(dRS.fields(2).Value)
        
             IRow = IRow + 1
             dRS.MoveNext
        Loop
        
    End With

LOD_END:
    On Error Resume Next
    SetMousePointer osp
    dRS.Close
    Set dRS = Nothing
    Exit Sub
LOD_ERR:
    Ehandler Err.Number, Err.Description, "Error loading destinations."
    GoTo LOD_END
End Sub
Private Sub LoadDestGrid(txtDest As String)
    Dim x       As String
    Dim i       As Integer
    Dim osp     As VB6MousePointer
    Dim IRow    As Integer
    
    osp = GetMousePointer
    On Error GoTo LOD_ERR
    
    SetMousePointer vb6Hourglass
        
    If grdDestinations.TextMatrix(grdDestinations.row, 0) = "0" Then
       x = "select distinct arj.arjob_id as Job#, arj.arjob_desc as Description, Disabled = case when arjob_disabled = 0 then 'No' else 'Yes' end, arj.arjob_notAfter " & _
            "from auto_report_jobs as arj " & _
            "inner join auto_report_job_dest as arjd on arj.arjob_id = arjd.arjob_id " & _
            "where arjd.arjob_dest_printer_name = '" & Trim(txtDest) & "'"
    ElseIf grdDestinations.TextMatrix(grdDestinations.row, 0) = "1" Then
        x = "select distinct arj.arjob_id as Job#, arj.arjob_desc as Description, Disabled = case when arjob_disabled = 0 then 'No' else 'Yes' end, arj.arjob_notAfter " & _
            "from auto_report_jobs as arj " & _
            "inner join auto_report_job_dest as arjd on arj.arjob_id = arjd.arjob_id " & _
            "where arjd.arjob_dest_fax = '" & Trim(txtDest) & "'"
    ElseIf grdDestinations.TextMatrix(grdDestinations.row, 0) = "2" Then
        x = "select distinct arj.arjob_id as Job#, arj.arjob_desc as Description, Disabled = case when arjob_disabled = 0 then 'No' else 'Yes' end, arj.arjob_notAfter " & _
            "from auto_report_jobs as arj " & _
            "inner join auto_report_job_dest as arjd on arj.arjob_id = arjd.arjob_id " & _
            "where arjd.arjob_dest_email = '" & Trim(txtDest) & "'"
    ElseIf grdDestinations.TextMatrix(grdDestinations.row, 0) = "3" Then
        x = "select distinct arj.arjob_id as Job#, arj.arjob_desc as Description, Disabled = case when arjob_disabled = 0 then 'No' else 'Yes' end, arj.arjob_notAfter " & _
            "from auto_report_jobs as arj " & _
            "inner join auto_report_job_dest as arjd on arj.arjob_id = arjd.arjob_id " & _
            "where arjd.arjob_dest_disk_path = '" & Trim(txtDest) & "'"
    End If

    Set dRS = Nothing
    Set dRS = New ADODB.Recordset
    dRS.Open x, gJSDB, adOpenForwardOnly, adLockReadOnly
    
    With Me.grdJobs
        .clear
        .Rows = dRS.RecordCount + 1
        .Cols = dRS.fields.count
                                   
        .TextMatrix(0, 0) = "Job#"
        .TextMatrix(0, 1) = "Description"
        .TextMatrix(0, 2) = "Disabled"
        .TextMatrix(0, 3) = "Not After"
        
        .ColWidth(0) = 650
        .ColWidth(1) = 9100
        .ColWidth(2) = 900
        .ColWidth(3) = 1000
        .ColAlignment(0) = flexAlignLeftCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        
        IRow = 1
        'fill with MsFlexGrid cells with data using ADO Recordset
        Do While Not dRS.EOF
                        
            .TextMatrix(IRow, 0) = CStr(dRS.fields(0).Value)
            .TextMatrix(IRow, 1) = CStr(dRS.fields(1).Value)
            .TextMatrix(IRow, 2) = CStr(dRS.fields(2).Value)
            .TextMatrix(IRow, 3) = CStr(dRS.fields(3).Value)
             IRow = IRow + 1
             dRS.MoveNext
        Loop
        
    End With
        
LOD_END:
    On Error Resume Next
    dRS.Close
    Set dRS = Nothing
    SetMousePointer osp
    Exit Sub
LOD_ERR:
    Ehandler Err.Number, Err.Description, "Error loading destination grid."
    GoTo LOD_END
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
    On Error Resume Next
    
    If Me.WindowState <> 0 Then
        Me.grdDestinations.ColWidth(2) = 15000
    Else
        Me.grdDestinations.ColWidth(2) = 10700
    End If
      
End Sub

Private Sub grdDestinations_Click()
Dim x As String
    x = grdDestinations.TextMatrix(grdDestinations.row, 2)
    Me.Label1(1).Caption = "Items for " & x
    grdDestinations.rowsel = grdDestinations.row
    grdDestinations.col = 0
    grdDestinations.ColSel = grdDestinations.Cols - 1
    LoadDestGrid x
End Sub

Private Sub grdDestinations_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

    grdDestinations.ToolTipText = grdDestinations.TextMatrix(grdDestinations.row, 2)

End Sub

Private Sub menFileExit_Click()
    Unload Me
End Sub
