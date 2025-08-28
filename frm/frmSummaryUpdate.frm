VERSION 5.00
Begin VB.Form frmSummaryUpdate 
   Caption         =   "Reload Database Summary Tables"
   ClientHeight    =   2730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "frmSummaryUpdate.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2730
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdUPD 
      Caption         =   "Update Summary Tables"
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Top             =   2040
      Width           =   2295
   End
   Begin VB.CheckBox chkProd 
      Caption         =   "Product (Brand, Classification, etc.)"
      Height          =   615
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   4095
   End
   Begin VB.CheckBox chkCust 
      Caption         =   "Customer (Market, Chain, Type, etc.)"
      Height          =   615
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   4095
   End
End
Attribute VB_Name = "frmSummaryUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdUPD_Click()
    Dim i As Integer
    i = 0
    If Me.chkCust = 1 Then
        RunSummUpdate 1
        i = i + 1
    End If
    If Me.chkProd = 1 Then
        RunSummUpdate 2
        i = i + 1
    End If
    If i < 1 Then
        MsgBox "Please select something to update.", vbInformation, GetAppTitle
    Else
        MsgBox "Selected table(s) successfully updated.", vbInformation, GetAppTitle
    End If
End Sub

Private Sub Form_Activate()
    If gDBIdx <> 0 Then
        MsgBox "You must be signed onto the LIVE database to run this option.", vbInformation, GetAppTitle
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    Me.chkCust = 0
    Me.chkProd = 0
End Sub
Private Sub RunSummUpdate(Index As Integer)
    Dim x As String
    Dim osp As VB6MousePointer
    
    x = ""
    osp = GetMousePointer
    On Error GoTo RSU_ERR
    
    Select Case Index
        Case 1
            x = "exec usp_LoadCustomerGroupings"
        Case 2
            x = "exec usp_LoadProductGroupings"
    End Select
    If Len(x) > 0 Then
        SetMousePointer vb6Hourglass
        gDB.Execute x
    End If
RSU_END:
    On Error Resume Next
    SetMousePointer osp
    Exit Sub
RSU_ERR:
    Ehandler Err.Number, Err.Description
    GoTo RSU_END
End Sub
