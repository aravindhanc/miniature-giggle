VERSION 5.00
Begin VB.Form frmAddInvPool 
   Caption         =   "Add Inventory Pool"
   ClientHeight    =   1515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1515
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmd 
      Caption         =   "Cancel"
      Height          =   495
      Index           =   1
      Left            =   3480
      TabIndex        =   3
      Top             =   840
      Width           =   1095
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Save"
      Height          =   495
      Index           =   0
      Left            =   2280
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin VB.ComboBox cmbInvPool 
      Height          =   315
      Left            =   1920
      TabIndex        =   0
      Text            =   "cmbInvPool"
      Top             =   360
      Width           =   2655
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Inventory Pool:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   390
      Width           =   1575
   End
End
Attribute VB_Name = "frmAddInvPool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_Click(Index As Integer)

    Select Case Index:
    Case 0:  'Save
        gMODIFY = True
    Case 1:  'Cancel
        gMODIFY = False
    End Select
    frmAddInvPool.Hide
    
    
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT inventory_id, description, inv_type FROM inventory WHERE allotment_id = '0' AND inventory_id > 0 ORDER BY description"
    Call LoadBox(cmbInvPool, txtSQL$, 0)
    
End Sub

