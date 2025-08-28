VERSION 5.00
Begin VB.Form frmAddPaxType 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Pax Type"
   ClientHeight    =   1170
   ClientLeft      =   3645
   ClientTop       =   3885
   ClientWidth     =   5310
   ForeColor       =   &H80000008&
   Icon            =   "FrmAddPaxType.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1170
   ScaleWidth      =   5310
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   1935
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Index           =   0
      Left            =   2640
      MaxLength       =   100
      TabIndex        =   4
      Text            =   "0"
      Top             =   480
      Width           =   945
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Caption         =   "X"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   2280
      TabIndex        =   2
      Top             =   480
      Width           =   255
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "# of Pax"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   2640
      TabIndex        =   3
      Top             =   240
      Width           =   735
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select Pax Type:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddPaxType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer

Private Sub btnCan_Click()
    
    Unload Me
       
End Sub

Private Sub btnOK_Click()
    
    If Not IsNumeric(txtItem(0).Text) Then
        Call MsgBox("An invalid number was entered.  Please enter a valid number.", vbExclamation, GetAppTitle)
        txtItem(0).SetFocus
        Exit Sub
    End If
    gCHANGE = True
    Me.Hide
    
End Sub

Private Sub cmbType_Change()
    
    btnOK.enabled = True
    
End Sub

Private Sub cmbType_Click()

    If Loading Then Exit Sub
    
    If txtItem(0).Tag = 0 Then
    txtItem(0).SetFocus
    End If
    
End Sub

Private Sub Form_Activate()
    
    If txtItem(0).Tag = 1 Then
        txtItem(0).Text = 1
        txtItem(0).enabled = False
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
    
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'FIT PRICE CATEGORY' AND id > 0"
    Call LoadBox(cmbType, txtSQL$, 0)
    btnOK.enabled = False
    
    Loading = False
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    btnOK.enabled = True

End Sub

