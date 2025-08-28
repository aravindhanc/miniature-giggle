VERSION 5.00
Begin VB.Form frmInvSearch1 
   Caption         =   "Reference"
   ClientHeight    =   2100
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   3585
   LinkTopic       =   "Form1"
   ScaleHeight     =   2100
   ScaleWidth      =   3585
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnsel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   2400
      TabIndex        =   4
      Top             =   1560
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Find"
      Height          =   375
      Index           =   0
      Left            =   1320
      TabIndex        =   3
      Top             =   1560
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3375
      Begin VB.TextBox txt 
         Height          =   285
         Left            =   240
         TabIndex        =   1
         Top             =   720
         Width           =   2895
      End
      Begin VB.Label lbl 
         Caption         =   "Enter Allotment Description:"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   2295
      End
   End
End
Attribute VB_Name = "frmInvSearch1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click(Index As Integer)

    Dim searchStr$, txtSQL$
    
Select Case Index
    Case 0:     'Find transaction
        If txt.Text = "" Then
            txt.SetFocus
            Exit Sub
        End If
        searchStr$ = "description LIKE '%" & FixQuote(txt.Text) & "%'"
        searchStr$ = searchStr$ & " AND allotment_id <> '0'"
        txtSQL$ = "SELECT DISTINCT 0, allotment_id, description, inventory_id as allot FROM inventory WHERE " & searchStr$ & "  ORDER BY allotment_id"
        frmInv.grdAllot.Tag = txtSQL$
        gCHANGEITEM = True
        
    Case 1:     'Cancel
        gCHANGEITEM = False
    End Select
    Unload Me
    
End Sub
Private Sub txt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        btnsel_Click (0)
    End If
End Sub

