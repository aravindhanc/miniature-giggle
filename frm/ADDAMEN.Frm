VERSION 5.00
Begin VB.Form frmAddAmen 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Amenity"
   ClientHeight    =   1860
   ClientLeft      =   2925
   ClientTop       =   2370
   ClientWidth     =   4695
   ForeColor       =   &H80000008&
   Icon            =   "ADDAMEN.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1860
   ScaleWidth      =   4695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbAmn 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1200
      Width           =   3015
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   480
      Width           =   3015
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select an Amenity Category:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Select an Amenity:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddAmen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()

    If cmbType.ListIndex > -1 And cmbAmn.ListIndex > -1 Then
        Me.Tag = 1
    End If
    Me.Hide
    
End Sub

Private Sub cmbAmn_Click()
Dim txtSQL$

    txtSQL$ = "SELECT image_name FROM supplier_detail WHERE supplier_id = 0 AND type = '" & cmbType.List(cmbType.ListIndex) & "' AND id = " & cmbAmn.ItemData(cmbAmn.ListIndex) & " ORDER BY id"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        lbl(0).Tag = RECSET(0)("image_name")
    End If
    
End Sub

Private Sub cmbType_Click()
Dim txtSQL$

    txtSQL$ = "SELECT id, description FROM supplier_detail WHERE supplier_id = 0 AND id > 0 AND type = '" & cmbType.List(cmbType.ListIndex) & "' ORDER BY id"
    Call LoadBox(cmbAmn, txtSQL$, 0)
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Me.Tag = 0
    
    txtSQL$ = "SELECT 0, type FROM supplier_detail WHERE supplier_id = 0 AND id = 0 ORDER BY type"
    Call LoadBox(cmbType, txtSQL$, 0)
    
End Sub
