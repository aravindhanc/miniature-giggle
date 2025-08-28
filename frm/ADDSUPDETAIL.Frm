VERSION 5.00
Begin VB.Form frmAddSupDetail 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Amenity"
   ClientHeight    =   2010
   ClientLeft      =   2925
   ClientTop       =   2370
   ClientWidth     =   4695
   ForeColor       =   &H80000008&
   Icon            =   "ADDSUPDETAIL.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2010
   ScaleWidth      =   4695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   240
      MaxLength       =   50
      TabIndex        =   5
      Top             =   1560
      Width           =   2745
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3360
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   100
      TabIndex        =   3
      Top             =   960
      Width           =   2745
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   828
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Image File Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Description Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddSupDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$

    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE supplier_detail SET description = '" & txtItem(1).Text & "', image_name = '" & txtItem(2).Text & "' WHERE type = '" & frmSupDetail.cmbLook.List(frmSupDetail.cmbLook.ListIndex) & "' and id = " & Val(txtItem(0).Text)
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO supplier_detail (supplier_id, type, id, description, image_name) values (0, '" & frmSupDetail.cmbLook.List(frmSupDetail.cmbLook.ListIndex) & "'," & Val(txtItem(0).Text) & ", '" & txtItem(1).Text & "', '" & txtItem(2).Text & "')"
    End If
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            frmSupDetail.grdDict.col = 1
            frmSupDetail.grdDict.Row = Val(txtItem(0).Text)
            frmSupDetail.grdDict.TextMatrix(Val(txtItem(0).Text), 1) = txtItem(1).Text
            frmSupDetail.grdDict.TextMatrix(Val(txtItem(0).Text), 2) = txtItem(2).Text
        End If
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True
    
    If Index = 0 And Not (IsNumeric(txtItem(0).Text) And Val(txtItem(0).Text) > 0) Then
        Call MsgBox("The Id must be an integer greater than 0.", vbExclamation, "Note")
        txtItem(0).Text = ""
        txtItem(0).SetFocus
    End If
        

End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If
         

End Sub

