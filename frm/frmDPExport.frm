VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDPExport 
   Caption         =   "Export Price Configuration"
   ClientHeight    =   9675
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   15030
   LinkTopic       =   "Form1"
   ScaleHeight     =   9675
   ScaleWidth      =   15030
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   375
      Left            =   13080
      TabIndex        =   22
      Top             =   720
      Width           =   1095
   End
   Begin VB.CheckBox chkIncludeTourSeries 
      Alignment       =   1  'Right Justify
      Caption         =   "Include Tour Series"
      Height          =   375
      Left            =   120
      TabIndex        =   21
      Top             =   1680
      Width           =   1815
   End
   Begin MSFlexGridLib.MSFlexGrid grdPrices 
      Height          =   7335
      Left            =   120
      TabIndex        =   20
      Top             =   2280
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   12938
      _Version        =   393216
      FixedCols       =   0
      AllowUserResizing=   1
   End
   Begin VB.TextBox txtConfigID 
      Height          =   285
      Left            =   13920
      TabIndex        =   19
      Text            =   "Config ID"
      Top             =   1920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ComboBox cboGuestConfig 
      Height          =   315
      Left            =   1320
      TabIndex        =   15
      Top             =   1200
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.ComboBox cboCurrency 
      Height          =   315
      Left            =   1320
      TabIndex        =   14
      Top             =   720
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Effective Date and Time"
      Enabled         =   0   'False
      Height          =   975
      Left            =   7440
      TabIndex        =   9
      Top             =   120
      Width           =   5055
      Begin VB.TextBox txtEDTime 
         Height          =   285
         Left            =   3120
         MaxLength       =   5
         TabIndex        =   10
         Text            =   "12:00"
         Top             =   300
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker dtpEffectiveDate 
         Height          =   285
         Left            =   720
         TabIndex        =   11
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78249985
         CurrentDate     =   43167
      End
      Begin VB.Label Label6 
         Caption         =   "Date:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label7 
         Caption         =   "Time:"
         Height          =   255
         Left            =   2520
         TabIndex        =   12
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Date Range"
      Height          =   975
      Left            =   7440
      TabIndex        =   4
      Top             =   1200
      Width           =   5055
      Begin MSComCtl2.DTPicker dtpStartDate 
         Height          =   285
         Left            =   720
         TabIndex        =   5
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78249985
         CurrentDate     =   43167
      End
      Begin MSComCtl2.DTPicker dtpEndDate 
         Height          =   285
         Left            =   3120
         TabIndex        =   6
         Top             =   300
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   503
         _Version        =   393216
         Format          =   78249985
         CurrentDate     =   43167
      End
      Begin VB.Label Label8 
         Caption         =   "End:"
         Height          =   255
         Left            =   2520
         TabIndex        =   8
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label9 
         Caption         =   "Start:"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.TextBox txtId 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1320
      TabIndex        =   3
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox txtDescription 
      Enabled         =   0   'False
      Height          =   315
      Left            =   2280
      TabIndex        =   2
      Top             =   240
      Width           =   5055
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Run"
      Height          =   375
      Left            =   13080
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   13080
      TabIndex        =   0
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label lblId 
      Caption         =   "lblID"
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   240
      Width           =   975
   End
   Begin VB.Label Label5 
      Caption         =   "Currency:"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   780
      Width           =   975
   End
   Begin VB.Label lblGuestConfig 
      Caption         =   "Guest Config:"
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   1200
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00E0E0E0&
      X1              =   0
      X2              =   19600
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   0
      X2              =   19600
      Y1              =   10
      Y2              =   10
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   12600
      X2              =   12615
      Y1              =   0
      Y2              =   15
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileClose 
         Caption         =   "Close"
      End
   End
End
Attribute VB_Name = "frmDPExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' kt-mod DP-75 2018-04-10 Create report form for both contract/package

Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean
Dim m_SortColumn        As Integer
Dim m_SortOrder         As Integer
Dim eDocsPath           As String
Public lFormHeight      As Long
Public lFormWidth       As Long


Private Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileA" (ByVal lpFileName As String) As Long

Private Sub cmdClose_Click()

    Unload Me
    
End Sub

Private Sub cmdExport_Click()

    Dim xlObject    As Excel.application
    Dim xlWB        As Excel.Workbook
    Set xlObject = New Excel.application
    Set xlWB = xlObject.Workbooks.Add
    
    Clipboard.clear             'Clear the Clipboard
    
    With grdPrices
        .col = 1                'From first column
        .row = 0                'From first Row (header)
        .ColSel = .Cols - 1     'Select all columns
        .rowsel = .Rows - 1     'Select all rows
        Clipboard.SetText .clip 'Send to Clipboard
    End With
    
    With xlObject.ActiveWorkbook.ActiveSheet
        .Range("A1").Select     'Select Cell A1 (will paste from here, to different cells)
        .Paste                  'Paste clipboard contents
    End With
    
    ' This makes Excel visible
    xlObject.Visible = True
    
End Sub

Private Sub cmdRun_Click()

Dim txtSQL  As String
Dim i       As Integer
Dim clp     As String

    If dtpEffectiveDate >= dtpEndDate Then
        MsgBox "Effictive date must be less than End date", vbOKOnly, GetAppTitle
        'dtpEffectiveDate.SetFocus
        Exit Sub
    End If
    
    If dtpEndDate < dtpStartDate Then
        MsgBox "End date is less than Start date", vbOKOnly, GetAppTitle
        dtpEndDate.SetFocus
        Exit Sub
    End If
    
    If cboCurrency.ListIndex < 1 Then
        MsgBox "Invalid Currency", vbOKOnly, GetAppTitle
        cboCurrency.SetFocus
        Exit Sub
    End If
    
    If Me.Tag = "P" Then
        If cboGuestConfig.ListIndex < 0 Then
            MsgBox "Invalid Guest Config selected", vbOKOnly, GetAppTitle
            cboGuestConfig.SetFocus
            Exit Sub
        End If
    End If
    
    'dtpEffectiveDate.Value = Format(dtpEffectiveDate, "DD/MM/YY")
    dtpEffectiveDate.Value = Format(dtpEffectiveDate, "YYYY-MM-DD")
    
    If Me.Tag = "P" Then
        'txtSQL = "EXEC [dbo].[usp_dp_report_packageEffectivePrice] " & txtId & ", '" & FixQuote(Trim(dtpEffectiveDate.Value) & " " & Trim(txtEDTime.Text)) & "', " & "'" & FixQuote(Trim(dtpStartDate.Value)) & "', '" & FixQuote(Trim(dtpEndDate.Value)) & "', '" & cboGuestConfig.ItemData(cboGuestConfig.ListIndex) & "', '" & cboCurrency.Text & "', " & chkIncludeTourSeries.Value
        txtSQL = "EXEC [dbo].[usp_dp_report_packageEffectivePrice] " & txtId & ", '" & FixQuote(Trim(Format(dtpEffectiveDate.Value, gDateFmt)) & " " & Trim(txtEDTime.Text)) & "', " & "'" & FixQuote(Trim(Format(dtpStartDate.Value, gDateFmt))) & "', '" & FixQuote(Trim(Format(dtpEndDate.Value, gDateFmt))) & "', '" & cboGuestConfig.ItemData(cboGuestConfig.ListIndex) & "', '" & cboCurrency.Text & "', " & chkIncludeTourSeries.Value
    Else
        txtSQL = "EXEC [dbo].[usp_dp_report_contractEffectivePrice] " & txtId & ", '" & FixQuote(Trim(Format(dtpEffectiveDate.Value, gDateFmt) & " " & Trim(txtEDTime.Text))) & "', " & "'" & FixQuote(Trim(Format(dtpStartDate.Value, gDateFmt))) & "', '" & FixQuote(Trim(Format(dtpEndDate.Value, gDateFmt))) & "', '" & cboCurrency.Text & "' "
    End If
    
    grdPrices.clear
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
        If RECSET(0).RecordCount > 0 Then
            With grdPrices
                .Cols = 2
                .Rows = 2
                .FixedRows = 1
                .FixedCols = 1
                .col = 0
                .row = 0
                RECSET(0).MoveFirst
                clp = ""
                For i = 1 To RECSET(0).fields.count - 1
                    clp = clp & RECSET(0).fields(i).Name & vbTab
                    '.TextMatrix(.Rows - 2, i - 1) = RECSET(0).fields(i).Name
                    .Cols = .Cols + 1
                Next i
                .Cols = .Cols - 1
            End With
            Call LoadGrid(grdPrices, txtSQL, clp$)
            cmdExport.enabled = True
        End If
    Else
        cmdExport.enabled = False
    End If
End Sub

Private Sub mnuFileClose_Click()

    Unload Me

End Sub




Private Sub mnuReportExport_Click()

    Dim xlObject    As Excel.application
    Dim xlWB        As Excel.Workbook
    Set xlObject = New Excel.application
    Set xlWB = xlObject.Workbooks.Add
    
    Clipboard.clear             'Clear the Clipboard
    
    With grdPrices
        .col = 1                'From first column
        .row = 0                'From first Row (header)
        .ColSel = .Cols - 1     'Select all columns
        .rowsel = .Rows - 1     'Select all rows
        Clipboard.SetText .clip 'Send to Clipboard
    End With
    
    With xlObject.ActiveWorkbook.ActiveSheet
        .Range("A1").Select     'Select Cell A1 (will paste from here, to different cells)
        .Paste                  'Paste clipboard contents
    End With
    
    ' This makes Excel visible
    xlObject.Visible = True

End Sub


Private Sub Form_Activate()

Dim txtSQL  As String
Dim i       As Integer


    ' Load currency
    txtSQL = "usp_dp_get_dropdownlist '" & Trim(Me.Tag) & "', 'sale_curr', " & txtId.Text
    Call LoadBox_wText(cboCurrency, txtSQL, 0, "")
    
    If Me.Tag = "C" Then
        cboGuestConfig.Visible = False
        chkIncludeTourSeries.Visible = False
        lblGuestConfig.Visible = False
    Else
        ' Load the guest config
        txtSQL = "usp_dp_get_dropdownlist 'P', 'guest_config', " & txtId.Text
        Call LoadBox(cboGuestConfig, txtSQL, 0)
        cboGuestConfig.Visible = True
        chkIncludeTourSeries.Visible = True
        lblGuestConfig.Visible = True
    End If
    
    ' Get the dates
    
     If Me.Tag = "P" Then
        'txtSQL = "Select pckg_description as desc from package_header where package_id = " & txtId.Text
        txtSQL = "select pc.*, ph.pckg_description as description from dp_package_price_config pc join package_header ph on pc.package_id = ph.package_id where pc.config_id = " & txtConfigID.Text

    Else
        'txtSQL = "Select description as desc from contract where contract_id = " & txtId.Text
        txtSQL = "select pc.*, c.description as description from dp_contract_price_config pc join contract c on pc.contract_id = c.contract_id where pc.config_id = " & txtConfigID.Text
    End If
    
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        txtDescription.Text = RECSET(0)("description")
        dtpEffectiveDate.Value = RECSET(0)("effective_date")
        txtEDTime.Text = Format(dtpEffectiveDate.Value, "HH:MM")
        dtpStartDate.Value = RECSET(0)("start_date")
        dtpEndDate.Value = RECSET(0)("end_date")
        ' Set the currency
        For i = 0 To cboCurrency.ListCount - 1
            cboCurrency.ListIndex = i
            If Trim(cboCurrency.Text) = Trim(RECSET(0)("sale_curr")) Then
                Exit For
            End If
        Next i
    End If
    

End Sub

Public Sub Form_Load()

    Call InitForm(Me)
    
    cmdExport.enabled = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub txtEDTime_KeyPress(KeyAscii As Integer)

    Dim i   As Integer
    
    Select Case KeyAscii
        Case 8, 58, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
        Case Else
            KeyAscii = 0
    End Select
    
    If KeyAscii = 58 And InStr(1, txtEDTime.Text, ":") > 0 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtEDTime_LostFocus()

    Dim iHH As Integer
    Dim iMM As Integer
    
    If Trim$(txtEDTime.Text) <> "" Then
        If Len(Trim$(txtEDTime.Text)) <> 5 Then
            MsgBox "Time must be blank or in the format HH:MM", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        iHH = Val(mId(txtEDTime.Text, 1, 2))
        iMM = Val(mId(txtEDTime.Text, 4, 2))
        If iHH > 23 Then
            MsgBox "Invalid Hour value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
        If iMM > 59 Then
            MsgBox "Invalid Minute value", vbCritical
            txtEDTime.SetFocus
            Exit Sub
        End If
    End If
End Sub
