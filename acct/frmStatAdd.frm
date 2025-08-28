VERSION 5.00
Begin VB.Form frmStatAdd 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Statement"
   ClientHeight    =   1980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1980
   ScaleWidth      =   4695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboType 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   960
      Width           =   3255
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3255
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   3
      Text            =   "txt"
      Top             =   600
      Width           =   3255
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   3480
      TabIndex        =   7
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   2160
      TabIndex        =   6
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Compa&ny"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "&Type"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "&Description:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1095
   End
End
Attribute VB_Name = "frmStatAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Click(Index As Integer)
Dim scounter As Integer
Dim sStaType As String
Dim txtSQL$
    Select Case Index
    Case 0: 'Done
        gCHANGE = False
        If Not gMODIFY Then
            If Me.Tag = "Add" Then
                'find next statement_id
                txtSQL$ = "SELECT Max(statement_id) FROM statement"
                If ATTEMPT(0, QUERY, txtSQL$, True) < 0 Then
                    scounter = 1
                Else
                    If vb6IsNull(RECSET(0).Fields(0).Value) = True Then
                        scounter = 1
                    Else
                        scounter = RECSET(0).Fields(0).Value + 1
                    End If
                End If
    
                If cboType.ItemData(cboType.ListIndex) = 1 Then
                    sStaType = "I"
                ElseIf cboType.ItemData(cboType.ListIndex) = 2 Then
                    sStaType = "B"
                End If
            
                txtSQL$ = "INSERT INTO statement(statement_id,description,company_code,statement) "
                txtSQL$ = txtSQL$ & "VALUES ( " & scounter & ", '" & Trim$(txt(1).Text) & "' ," & cmbComp.ItemData(cmbComp.ListIndex) & ", '" & sStaType & "' )"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Exit Sub
                Else
                  Unload frmStatAdd
                  Set frmStatAdd = Nothing
                End If
            End If
        Else       'MODIFY
            If cboType.ItemData(cboType.ListIndex) = 1 Then
                sStaType = "I"
            ElseIf cboType.ItemData(cboType.ListIndex) = 2 Then
                sStaType = "B"
            End If
       
            txtSQL$ = "UPDATE statement SET description ='" & Trim$(txt(1).Text) & "', statement='" & sStaType & "' WHERE company_code=" & cmbComp.ItemData(cmbComp.ListIndex) & " AND statement_id=" & Me.Tag & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            Else
                gCHANGE = True
                Unload frmStatAdd
                Set frmStatAdd = Nothing
            End If
        End If
        'DELETE

    Case 1: 'Close
        Unload Me
    End Select
    
End Sub

Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub Form_Activate()
Me.cmbComp.Text = frmStatements.cmbComp.Text

End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    'Load Boxes
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    
    cboType.AddItem "Income Statement"
    cboType.ItemData(cboType.NewIndex) = 1
    cboType.AddItem "Balance Sheet"
    cboType.ItemData(cboType.NewIndex) = 2
    cboType.ListIndex = 1
   
End Sub

