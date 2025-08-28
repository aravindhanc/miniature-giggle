VERSION 5.00
Begin VB.Form frmRunSQL 
   Caption         =   "SQL Commands"
   ClientHeight    =   9495
   ClientLeft      =   1095
   ClientTop       =   870
   ClientWidth     =   13365
   LinkTopic       =   "Form1"
   ScaleHeight     =   9495
   ScaleWidth      =   13365
   Begin VB.TextBox txtSPDescription 
      Enabled         =   0   'False
      Height          =   1815
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   6000
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Execute SQL"
      Height          =   375
      Left            =   6120
      TabIndex        =   2
      Top             =   8400
      Width           =   1695
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Exit"
      Height          =   375
      Left            =   10440
      TabIndex        =   3
      Top             =   8280
      Width           =   1695
   End
   Begin VB.ListBox lstSQL 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   4575
   End
   Begin VB.TextBox txtParameter 
      Height          =   285
      Index           =   0
      Left            =   4800
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.Label lbl 
      Caption         =   $"frmRunSQL.frx":0000
      ForeColor       =   &H000000FF&
      Height          =   1575
      Index           =   3
      Left            =   120
      TabIndex        =   9
      Top             =   7920
      Width           =   4575
   End
   Begin VB.Label lbl 
      Caption         =   "Input Parameters :"
      Height          =   255
      Index           =   2
      Left            =   4800
      TabIndex        =   8
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label lbl 
      Caption         =   "Procedure Description :"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   5640
      Width           =   1815
   End
   Begin VB.Label lbl 
      Caption         =   "Please select a procedure :"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   3015
   End
   Begin VB.Label lblParameter 
      Height          =   495
      Index           =   0
      Left            =   7680
      TabIndex        =   5
      Top             =   120
      Visible         =   0   'False
      Width           =   5535
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmRunSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdRun_Click()
Dim txtSQL As String
Dim rcds As Integer

    On Error GoTo ErrHandler

    If lstSQL.ListIndex > -1 Then
        'Build SQL command
        txtSQL = "exec " & Trim(lstSQL.Text)
        For i = 1 To txtParameter.count - 1
            If i = 1 Then
                txtSQL = txtSQL & " " & txtParameter(i).Tag & " = '" & FixQuote(txtParameter(i).Text) & "'"
            Else
                txtSQL = txtSQL & ", " & txtParameter(i).Tag & " = '" & FixQuote(txtParameter(i).Text) & "'"
            End If
        Next i
            
        If MsgBox("Are you sure you want to execute this process?" & vbCrLf & txtSQL, vbYesNo, "Confirm") = vbNo Then Exit Sub
            
        SetMousePointer vb6Hourglass
        
        'Execute the SQL process
        rcds = ATTEMPT(0, QUERY, txtSQL, True)
        If rcds > 0 Then
            'Display the results in Excel
            Call ExportToExcel(RECSET(0))
        Else
            SetMousePointer vb6Default
            Call MsgBox("No records found. Process Completed.", vbExclamation, GetAppTitle)
        End If
        
        SetMousePointer vb6Default
    Else
        Call MsgBox("Please select a procedure from the list.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
        
    Exit Sub
    
ErrHandler:
    SetMousePointer vb6Default
    Call MsgBox("The process failed due to an error. Please try again.", vbExclamation, GetAppTitle)

End Sub

Private Sub Form_Load()
Dim txtSQL As String

    txtSQL = "SELECT distinct spId, spName FROM dbo.odysseySQLProcedures (nolock) WHERE id = 0 ORDER BY spName"
    Call LoadBox(lstSQL, txtSQL, -1)

End Sub

Private Sub lstSQL_Click()
Dim txtSQL As String
Dim i As Integer

    If lstSQL.ListIndex > -1 Then
        'Retrieve the procedure description
        txtSQL = "SELECT spDescription FROM dbo.odysseySQLProcedures (nolock) WHERE spId = " & lstSQL.ItemData(lstSQL.ListIndex) & " AND id = 0"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            txtSPDescription.Visible = True
            txtSPDescription.Text = RECSET(0)("spDescription")
            If Trim(RECSET(0)("spDescription")) = "" Then
                Call MsgBox("Database procedure not setup correctly (check Odyssey Table 'odysseySQLProcedure').", vbExclamation, GetAppTitle)
                Exit Sub
            End If
        Else
            Call MsgBox("Database procedure not setup correctly (check Odyssey Table 'odysseySQLProcedure').", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
        'Unload any dynamically created textboxes
        Do While txtParameter.count > 1
            Unload txtParameter(txtParameter.UBound)
        Loop
        'Unload any dynamically created labels
        Do While lblParameter.count > 1
            Unload lblParameter(lblParameter.UBound)
        Loop
        
        'Retrieve the parameters required for this procedure
        i = 1
        txtSQL = "SELECT id, spParameter, spParameterDescription, spParameterDefault FROM dbo.odysseySQLProcedures (nolock) WHERE spId = " & lstSQL.ItemData(lstSQL.ListIndex) & " AND id > 0 ORDER BY id"
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            'For each parameter...
            Do Until RECSET(0).EOF
                'Create a textbox control array
                load txtParameter(i)
                With txtParameter(i)
                    .Text = RECSET(0)("spParameterDefault")
                    .Tag = RECSET(0)("spParameter")
                    .Visible = True
                    .Top = txtParameter(i - 1).Top + 550
                End With
            
                'Create a label control array
                load lblParameter(i)
                With lblParameter(i)
                    .Caption = RECSET(0)("spParameterDescription")
                    .Visible = True
                    .Top = lblParameter(i - 1).Top + 550
                End With
            
                i = i + 1
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
End Sub
