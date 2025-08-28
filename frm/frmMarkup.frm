VERSION 5.00
Begin VB.Form frmMarkup 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Markup Calculation"
   ClientHeight    =   1890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3900
   Icon            =   "frmMarkup.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   3900
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btn 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1320
      Width           =   975
   End
   Begin VB.OptionButton opt 
      Caption         =   "Divide Cost By Markup Difference"
      Height          =   255
      Index           =   1
      Left            =   600
      TabIndex        =   1
      Top             =   720
      Width           =   2775
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Export"
      Height          =   375
      Index           =   0
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1320
      Width           =   975
   End
   Begin VB.OptionButton opt 
      Caption         =   "Add Markup Percentage to Cost"
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   0
      Top             =   360
      Value           =   -1  'True
      Width           =   2775
   End
End
Attribute VB_Name = "frmMarkup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btn_Click(Index As Integer)

    Select Case Index
    Case 0:     'Export
        gCHANGE = True
        Me.Hide
        
    Case 1:     'Cancel
        Unload Me
    End Select
    
End Sub
