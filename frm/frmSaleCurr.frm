VERSION 5.00
Begin VB.Form frmSaleCurr 
   Caption         =   "Selling Curencies"
   ClientHeight    =   5385
   ClientLeft      =   5745
   ClientTop       =   3000
   ClientWidth     =   4170
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   4170
   Tag             =   "0"
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2400
      TabIndex        =   3
      Top             =   4920
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   480
      TabIndex        =   2
      Top             =   4920
      Width           =   1095
   End
   Begin VB.ListBox lstCurrency 
      Height          =   4335
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   480
      Width           =   4095
   End
   Begin VB.Label Label1 
      Caption         =   "Select a currency(s) :"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2175
   End
End
Attribute VB_Name = "frmSaleCurr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
    Me.Tag = 0
    Me.Hide
End Sub

Private Sub cmdOk_Click()
    If lstCurrency.ListCount > 0 Then
        If lstCurrency.selCount <= 0 Then
            Call MsgBox("Select a currency(s).", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If

    Me.Tag = 1
    Me.Hide
End Sub

Private Sub Form_Load()
Dim txtSQL As String

    txtSQL = "SELECT DISTINCT 0, currency_code + ' - ' + description FROM dbo.curr WHERE currency_type = 2 AND base_currency = '" & gCurr & "' ORDER by currency_code + ' - ' + description"
    Call LoadBox(lstCurrency, txtSQL, -1)
    
End Sub

