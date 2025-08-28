VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmARDest 
   Caption         =   "Job Destinations"
   ClientHeight    =   5910
   ClientLeft      =   135
   ClientTop       =   1305
   ClientWidth     =   14580
   LinkTopic       =   "Form1"
   ScaleHeight     =   5910
   ScaleWidth      =   14580
   Begin VB.TextBox txtDiskPath 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   6240
      MaxLength       =   200
      TabIndex        =   10
      Top             =   5160
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txtPrinterCopies 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   5520
      MaxLength       =   2
      TabIndex        =   9
      Text            =   "0"
      Top             =   5160
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtEmail 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   2160
      MaxLength       =   200
      TabIndex        =   1
      Top             =   5160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.ComboBox cmbDestinationType 
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Top             =   5160
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtFax 
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   3720
      MaxLength       =   200
      TabIndex        =   2
      Top             =   5160
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSFlexGridLib.MSFlexGrid grdDestination 
      Height          =   4095
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   7223
      _Version        =   393216
      Cols            =   6
      AllowBigSelection=   0   'False
      FocusRect       =   2
      AllowUserResizing=   1
   End
   Begin VB.Frame Frame2 
      Height          =   4935
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   14340
      Begin VB.CommandButton cmdCopyJob 
         Caption         =   "Import From Job"
         Height          =   375
         Left            =   2040
         TabIndex        =   11
         Top             =   4440
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   6840
         TabIndex        =   5
         Top             =   4440
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   4560
         TabIndex        =   4
         Top             =   4440
         Width           =   1095
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   375
         Left            =   12960
         TabIndex        =   6
         Top             =   4440
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Close"
      Height          =   375
      Left            =   13080
      TabIndex        =   7
      Top             =   5280
      Width           =   1095
   End
End
Attribute VB_Name = "frmARDest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' dc-mod APP-2433   2015-05-27  Job Scheduler - allow access for non ICT users for Temp Copy functions (gSecureCode)
' KT-mod APP-4309   2017-10-04  Widen Fields for Job Destination Enquiry and Job Scheduler to Disk
Option Explicit
Dim currRow As Integer
Dim currCol As Integer
Dim Loaded As Boolean
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

' APP-2433
Dim bJobScheduler   As Boolean
' END

Private Sub cmbDestinationType_Click()
    'Printer
    If cmbDestinationType.ListIndex = 0 Then
        grdDestination.TextMatrix(currRow, 3) = ""
        grdDestination.TextMatrix(currRow, 5) = ""
        If Val(grdDestination.TextMatrix(currRow, 7)) <= 0 Then
            grdDestination.TextMatrix(currRow, 7) = "1"
        End If
        grdDestination.TextMatrix(currRow, 4) = ""
    'Fax
    ElseIf cmbDestinationType.ListIndex = 1 Then
        grdDestination.TextMatrix(currRow, 3) = ""
        If grdDestination.TextMatrix(currRow, 5) = "" Then
            grdDestination.TextMatrix(currRow, 5) = ""
        End If
        grdDestination.TextMatrix(currRow, 6) = ""
        grdDestination.TextMatrix(currRow, 7) = "0"
        grdDestination.TextMatrix(currRow, 4) = ""
    'Email
    ElseIf cmbDestinationType.ListIndex = 2 Then
        If grdDestination.TextMatrix(currRow, 3) = "" Then
            grdDestination.TextMatrix(currRow, 3) = ""
        End If
        grdDestination.TextMatrix(currRow, 5) = ""
        grdDestination.TextMatrix(currRow, 6) = ""
        grdDestination.TextMatrix(currRow, 7) = "0"
        grdDestination.TextMatrix(currRow, 4) = ""
    'Disk
    ElseIf cmbDestinationType.ListIndex = 3 Then
        grdDestination.TextMatrix(currRow, 3) = ""
        grdDestination.TextMatrix(currRow, 5) = ""
        grdDestination.TextMatrix(currRow, 6) = ""
        grdDestination.TextMatrix(currRow, 7) = "0"
        If grdDestination.TextMatrix(currRow, 4) = "" Then
            grdDestination.TextMatrix(currRow, 4) = gReportPath
        End If
    End If

End Sub

Private Sub cmbDestinationType_LostFocus()
Dim i As Integer
Dim sel As Integer
        
    'Place the selected item into the Cell
    grdDestination.TextMatrix(currRow, currCol) = cmbDestinationType.Text
    
    'Set the value of the destination type value
    grdDestination.TextMatrix(currRow, 1) = cmbDestinationType.ListIndex
        
    cmbDestinationType.Visible = False
    cmbDestinationType.ZOrder (1)
End Sub


Private Sub cmdAdd_Click()
    
    'Add a new row
    If grdDestination.Rows = 2 Then
        If grdDestination.TextMatrix(1, 2) = "" Then Exit Sub
    End If
    
    grdDestination.Rows = grdDestination.Rows + 1
    
    grdDestination.TextMatrix(grdDestination.Rows - 1, 1) = "0"
    grdDestination.TextMatrix(grdDestination.Rows - 1, 2) = cmbDestinationType.List(0)
    grdDestination.TextMatrix(grdDestination.Rows - 1, 3) = ""
    grdDestination.TextMatrix(grdDestination.Rows - 1, 4) = ""
    grdDestination.TextMatrix(grdDestination.Rows - 1, 5) = ""
    grdDestination.TextMatrix(grdDestination.Rows - 1, 6) = ""
    grdDestination.TextMatrix(grdDestination.Rows - 1, 7) = "0"
End Sub

Private Sub cmdCopyJob_Click()
Dim sTrans As String
Dim boxResult As Variant
Dim i As Integer
Dim m   As VbMsgBoxResult
Dim cib As New clsInputBox
Dim fx  As Integer
Dim tmpstr As String
Dim txtSQL As String
Dim rs          As ADODB.Recordset
Dim rsOpen      As Boolean
Dim rsSQL       As String
Dim osp         As VB6MousePointer
Dim j           As Integer
   
    With cib
        .BoxCaption = "Import Destinations"
        .BoxPromptText = "Enter Existing Job #:"
        .BoxDataType = ibxLongInteger
        .ShowDataTypeDescription = False
        .InputBoxValue "", tmpstr, m
    End With
    If m <> vbCancel Then
        If Val(tmpstr) > 0 Then
            
            'Load the grid
            On Error GoTo LAM_ERR
            rsOpen = False
            osp = GetMousePointer
            SetMousePointer vb6Hourglass
            txtSQL = "SELECT id, arjob_dest_type, arjob_dest_type_desc, arjob_dest_email, arjob_dest_fax, arjob_dest_printer_name, arjob_dest_printer_copies, arjob_dest_disk_path FROM dbo.vw_AR_JobsDestinations WHERE arjob_id = " & Val(tmpstr) & " ORDER BY arjob_dest_type_desc, id"
            Set rs = New ADODB.Recordset
            rs.Open txtSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
            rsOpen = True
            With rs
                If Not .EOF Then
                
                    'resize grid rows
                    If grdDestination.Rows = 2 And grdDestination.TextMatrix(1, 0) = "" Then
                        grdDestination.Rows = rs.RecordCount + 1
                        j = 1
                    Else
                        j = grdDestination.Rows '+ 1
                        grdDestination.Rows = grdDestination.Rows + rs.RecordCount
                        'j = rs.RecordCount + 1
                    End If
                
                    
                    Do Until .EOF
                        grdDestination.TextMatrix(j, 0) = rs("id")
                        grdDestination.TextMatrix(j, 1) = rs("arjob_dest_type")
                        grdDestination.TextMatrix(j, 2) = rs("arjob_dest_type_desc")
                        grdDestination.TextMatrix(j, 3) = rs("arjob_dest_email")
                        grdDestination.TextMatrix(j, 4) = rs("arjob_dest_disk_path")
                        grdDestination.TextMatrix(j, 5) = rs("arjob_dest_fax")
                        grdDestination.TextMatrix(j, 6) = rs("arjob_dest_printer_name")
                        grdDestination.TextMatrix(j, 7) = Val(rs("arjob_dest_printer_copies"))
                        .MoveNext
                        j = j + 1
                    Loop
                End If
            End With
LAM_END:
            On Error Resume Next
            SetMousePointer osp
            If rsOpen Then
                rsOpen = False
                rs.Close
            End If
            Set rs = Nothing
            Exit Sub
LAM_ERR:
            Ehandler Err.Number, Err.Description
            GoTo LAM_END
        End If
    End If

End Sub

Private Sub cmdDelete_Click()
    
    If grdDestination.Rows = 2 Then
        grdDestination.TextMatrix(1, 0) = ""
        grdDestination.TextMatrix(1, 1) = ""
        grdDestination.TextMatrix(1, 2) = ""
        grdDestination.TextMatrix(1, 3) = ""
        grdDestination.TextMatrix(1, 4) = ""
        grdDestination.TextMatrix(1, 5) = ""
        grdDestination.TextMatrix(1, 6) = ""
        grdDestination.TextMatrix(1, 7) = "0"
    Else
        grdDestination.RemoveItem grdDestination.row
    End If

End Sub

Private Sub cmdExit_Click()

    Unload Me

End Sub

Private Sub cmdSave_Click()
Dim txtSQL As String
Dim i As Integer

    'Validate Rows
    For i = 1 To grdDestination.Rows - 1
        If Trim(grdDestination.TextMatrix(i, 1)) = "" Then
            MsgBox "Please select a Destination.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        If Trim(grdDestination.TextMatrix(i, 7)) = "" Or Val(grdDestination.TextMatrix(i, 7)) <= 0 Then
            grdDestination.TextMatrix(i, 7) = "0"
        End If
        
        'Printer
        If grdDestination.TextMatrix(i, 1) = 0 Then
            If Trim(grdDestination.TextMatrix(i, 6)) = "" Then
                MsgBox "Please enter a Printer Name.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Trim(grdDestination.TextMatrix(i, 7)) = "" Or Val(grdDestination.TextMatrix(i, 7)) <= 0 Then
                MsgBox "Please enter Number of Printer Copies.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Trim(grdDestination.TextMatrix(i, 3)) <> "" Or Trim(grdDestination.TextMatrix(i, 5)) <> "" Or Trim(grdDestination.TextMatrix(i, 4)) <> "" Then
                MsgBox "Email/Fax/Disk Path must be blank.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If

        'Fax
        If grdDestination.TextMatrix(i, 1) = 1 Then
            If Trim(grdDestination.TextMatrix(i, 5)) = "" Then
                MsgBox "Please enter a Fax Number.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Trim(grdDestination.TextMatrix(i, 3)) <> "" Or Trim(grdDestination.TextMatrix(i, 6)) <> "" Or Val(grdDestination.TextMatrix(i, 7)) > 0 Or Trim(grdDestination.TextMatrix(i, 4)) <> "" Then
                MsgBox "Email/Printer/Disk Path must be blank.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Email
        If grdDestination.TextMatrix(i, 1) = 2 Then
            If Trim(grdDestination.TextMatrix(i, 3)) = "" Then
                MsgBox "Please enter an Email Address.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Trim(grdDestination.TextMatrix(i, 5)) <> "" Or Trim(grdDestination.TextMatrix(i, 6)) <> "" Or Val(grdDestination.TextMatrix(i, 7)) > 0 Or Trim(grdDestination.TextMatrix(i, 4)) <> "" Then
                MsgBox "Fax/Printer/Disk Path must be blank.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        
        'Disk
        If grdDestination.TextMatrix(i, 1) = 3 Then
            If Trim(grdDestination.TextMatrix(i, 4)) = "" Then
                MsgBox "Please enter a Disk Path and Name.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
            If Trim(grdDestination.TextMatrix(i, 3)) <> "" Or Trim(grdDestination.TextMatrix(i, 5)) <> "" Or Trim(grdDestination.TextMatrix(i, 6)) <> "" Or Val(grdDestination.TextMatrix(i, 7)) > 0 Then
                MsgBox "Email/Fax/Printer must be blank.", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
    Next i

    txtSQL = "DELETE FROM dbo.auto_report_job_dest WHERE arjob_id = " & Me.Tag
    For i = 1 To grdDestination.Rows - 1
        If grdDestination.TextMatrix(i, 1) <> "" Then
            txtSQL = txtSQL & "; INSERT INTO dbo.auto_report_job_dest (arjob_id , id, arjob_dest_type, arjob_dest_email, arjob_dest_fax, arjob_dest_printer_name, arjob_dest_printer_copies, arjob_dest_disk_path)"
            txtSQL = txtSQL & " VALUES (" & Me.Tag & ", " & i & ", " & Trim(grdDestination.TextMatrix(i, 1)) & ", '" & Trim(grdDestination.TextMatrix(i, 3)) & "', '" & Trim(grdDestination.TextMatrix(i, 5)) & "', '" & Trim(grdDestination.TextMatrix(i, 6)) & "', " & Val(grdDestination.TextMatrix(i, 7)) & ", '" & Trim(grdDestination.TextMatrix(i, 4)) & "')"
        End If
    Next i
    gJSDB.Execute txtSQL
        
    Call MsgBox("Successfully saved.", vbOKOnly, GetAppTitle)
    
End Sub

Private Sub Form_Activate()
    Call loadJobDestinations
End Sub

Private Sub Form_Load()

    Loaded = False
    
    With Me.cmbDestinationType
        .clear
        .AddItem "Printer"
        .AddItem "Fax"
        .AddItem "E-Mail"
        .AddItem "Disk"
    End With

    grdDestination.Cols = 8
    grdDestination.ColWidth(0) = 0      'id (hidden)
    grdDestination.ColWidth(1) = 0      'destination type id (hidden)
    grdDestination.ColWidth(2) = 1000   'destination type
    grdDestination.ColWidth(3) = 4000   'email
    grdDestination.ColWidth(4) = 9000   'Disk Path
    grdDestination.ColWidth(5) = 500   'fax
    grdDestination.ColWidth(6) = 2000   'printer name
    grdDestination.ColWidth(7) = 1000   'printer copies

    grdDestination.TextMatrix(0, 0) = "id"
    grdDestination.TextMatrix(0, 1) = "DestinationId"
    grdDestination.TextMatrix(0, 2) = "Destination"
    grdDestination.TextMatrix(0, 3) = "E-Mail"
    grdDestination.TextMatrix(0, 4) = "Disk Path"
    grdDestination.TextMatrix(0, 5) = "Fax"
    grdDestination.TextMatrix(0, 6) = "Printer"
    grdDestination.TextMatrix(0, 7) = "Print Copies"

    Call InitForm(Me)
    
    ' APP-2433
    bJobScheduler = (gSecureCode <> "ISYS")
    If bJobScheduler = True Then
        Me.grdDestination.enabled = False
        Me.cmdAdd.enabled = False
        Me.cmdSave.enabled = False
        Me.cmdDelete.enabled = False
        Me.cmdCopyJob.enabled = False
    End If
    ' END
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
    If Me.WindowState <> 0 Then
        grdDestination.ColWidth(4) = 12000
    Else
        grdDestination.ColWidth(4) = 9000
    End If
End Sub

Private Sub grdDestination_Click()
    cmbDestinationType.Visible = False
    txtEmail.Visible = False
    txtFax.Visible = False
    txtPrinterCopies.Visible = False
    txtDiskPath.Visible = False

    currRow = grdDestination.row
    currCol = grdDestination.col


    If grdDestination.TextMatrix(currRow, 1) = "" Then
        grdDestination.col = 2
        currCol = grdDestination.col

        cmbDestinationType.width = grdDestination.cellwidth
        cmbDestinationType.Left = grdDestination.CellLeft + grdDestination.Left
        cmbDestinationType.Top = grdDestination.CellTop + grdDestination.Top
        If grdDestination.Text = "" Then
            cmbDestinationType.ListIndex = 0
        Else
            cmbDestinationType.Text = grdDestination.Text
            Call ChooseText(cmbDestinationType, grdDestination.Text)
        End If
        cmbDestinationType.Visible = True
        cmbDestinationType.SetFocus
        cmbDestinationType.ZOrder (0)
        
        Exit Sub
    End If
    
    If grdDestination.col = 2 Then
        'Destination Type
        cmbDestinationType.width = grdDestination.cellwidth
        cmbDestinationType.Left = grdDestination.CellLeft + grdDestination.Left
        cmbDestinationType.Top = grdDestination.CellTop + grdDestination.Top
        If grdDestination.Text = "" Then
            cmbDestinationType.ListIndex = 0
        Else
            cmbDestinationType.Text = grdDestination.Text
            Call ChooseText(cmbDestinationType, grdDestination.Text)
        End If
        cmbDestinationType.Visible = True
        cmbDestinationType.SetFocus
        cmbDestinationType.ZOrder (0)
    ElseIf grdDestination.col = 3 Then
        
        If UCase(grdDestination.TextMatrix(currRow, 2)) <> "E-MAIL" Then Exit Sub
        
        'Email
        txtEmail.width = grdDestination.cellwidth
        txtEmail.Left = grdDestination.CellLeft + grdDestination.Left
        txtEmail.Top = grdDestination.CellTop + grdDestination.Top
        txtEmail.Text = Trim(grdDestination.Text)
        txtEmail.Visible = True
        txtEmail.SetFocus
        txtEmail.ZOrder (0)
    ElseIf grdDestination.col = 5 Then
    
        If UCase(grdDestination.TextMatrix(currRow, 2)) <> "FAX" Then Exit Sub
        
        'Fax
        txtFax.width = grdDestination.cellwidth
        txtFax.Left = grdDestination.CellLeft + grdDestination.Left
        txtFax.Top = grdDestination.CellTop + grdDestination.Top
        txtFax.Text = Trim(grdDestination.Text)
        txtFax.Visible = True
        txtFax.SetFocus
        txtFax.ZOrder (0)
    ElseIf grdDestination.col = 6 Then
        
        If UCase(grdDestination.TextMatrix(currRow, 2)) <> "PRINTER" Then Exit Sub
    
        'Printer Name
        gTempString = NullToS(grdDestination.TextMatrix(currRow, 6))
        frmARSelPrinter.Show vbModal
        grdDestination.TextMatrix(currRow, 5) = gTempString

    ElseIf grdDestination.col = 6 Then
            
        If UCase(grdDestination.TextMatrix(currRow, 2)) <> "PRINTER" Then Exit Sub
        
        'Printer Copies
        txtPrinterCopies.width = grdDestination.cellwidth
        txtPrinterCopies.Left = grdDestination.CellLeft + grdDestination.Left
        txtPrinterCopies.Top = grdDestination.CellTop + grdDestination.Top
        txtPrinterCopies.Text = Trim(grdDestination.Text)
        txtPrinterCopies.Visible = True
        txtPrinterCopies.SetFocus
        txtPrinterCopies.ZOrder (0)
    ElseIf grdDestination.col = 4 Then
    
        If UCase(grdDestination.TextMatrix(currRow, 2)) <> "DISK" Then Exit Sub

        'Disk Path
        txtDiskPath.width = grdDestination.cellwidth
        txtDiskPath.Left = grdDestination.CellLeft + grdDestination.Left
        txtDiskPath.Top = grdDestination.CellTop + grdDestination.Top
        txtDiskPath.Text = Trim(grdDestination.Text)
        txtDiskPath.Visible = True
        txtDiskPath.SetFocus
        txtDiskPath.ZOrder (0)
    End If
End Sub

Private Sub loadJobDestinations()
Dim txtSQL As String
Dim i As Integer
Dim rs          As ADODB.Recordset
Dim rsOpen      As Boolean
Dim rsSQL       As String
Dim osp         As VB6MousePointer
Dim j           As Integer
    
    If Loaded = False Then
    
        'Remove all rows from the grid
        If grdDestination.Rows > 1 Then
            For i = grdDestination.Rows To 3 Step -1
                grdDestination.RemoveItem i
            Next i
            
            grdDestination.TextMatrix(1, 0) = ""
            grdDestination.TextMatrix(1, 1) = ""
            grdDestination.TextMatrix(1, 2) = ""
            grdDestination.TextMatrix(1, 3) = ""
            grdDestination.TextMatrix(1, 4) = ""
            grdDestination.TextMatrix(1, 5) = ""
            grdDestination.TextMatrix(1, 6) = ""
            grdDestination.TextMatrix(1, 7) = "0"
        End If
    
        'Load the grid
        On Error GoTo LAM_ERR
        rsOpen = False
        osp = GetMousePointer
        SetMousePointer vb6Hourglass
        txtSQL = "SELECT id, arjob_dest_type, arjob_dest_type_desc, arjob_dest_email, arjob_dest_fax, arjob_dest_printer_name, arjob_dest_printer_copies, arjob_dest_disk_path FROM dbo.vw_AR_JobsDestinations WHERE arjob_id = " & Me.Tag & " ORDER BY arjob_dest_type_desc, id"
        Set rs = New ADODB.Recordset
        rs.Open txtSQL, gJSDB, adOpenForwardOnly, adLockReadOnly
        rsOpen = True
        With rs
            If Not .EOF Then
            
                'resize grid rows
                grdDestination.Rows = rs.RecordCount + 1
            
                j = 1
                Do Until .EOF
                    grdDestination.TextMatrix(j, 0) = rs("id")
                    grdDestination.TextMatrix(j, 1) = rs("arjob_dest_type")
                    grdDestination.TextMatrix(j, 2) = rs("arjob_dest_type_desc")
                    grdDestination.TextMatrix(j, 3) = rs("arjob_dest_email")
                    grdDestination.TextMatrix(j, 5) = rs("arjob_dest_fax")
                    grdDestination.TextMatrix(j, 6) = rs("arjob_dest_printer_name")
                    grdDestination.TextMatrix(j, 7) = Val(rs("arjob_dest_printer_copies"))
                    grdDestination.TextMatrix(j, 4) = rs("arjob_dest_disk_path")
                    .MoveNext
                    j = j + 1
                Loop
            End If
        End With

    End If
    
    Loaded = True

LAM_END:
    On Error Resume Next
    SetMousePointer osp
    If rsOpen Then
        rsOpen = False
        rs.Close
    End If
    Set rs = Nothing
    Exit Sub
LAM_ERR:
    Ehandler Err.Number, Err.Description
    GoTo LAM_END
End Sub

Private Sub txtDiskPath_LostFocus()
    'Place the selected item into the Cell
    grdDestination.TextMatrix(currRow, currCol) = txtDiskPath.Text
    txtDiskPath.Visible = False
    txtDiskPath.Text = ""
    txtDiskPath.ZOrder (1)
End Sub

Private Sub txtEmail_LostFocus()
    'Place the selected item into the Cell
    grdDestination.TextMatrix(currRow, currCol) = txtEmail.Text
    txtEmail.Visible = False
    txtEmail.Text = ""
    txtEmail.ZOrder (1)
End Sub

Private Sub txtFax_LostFocus()
    'Place the selected item into the Cell
    grdDestination.TextMatrix(currRow, currCol) = txtFax.Text
    txtFax.Visible = False
    txtFax.Text = ""
    txtFax.ZOrder (1)
End Sub
Private Sub txtPrinterCopies_LostFocus()
    'Place the selected item into the Cell
    grdDestination.TextMatrix(currRow, currCol) = txtPrinterCopies.Text
    txtPrinterCopies.Visible = False
    txtPrinterCopies.Text = ""
    txtPrinterCopies.ZOrder (1)
End Sub
