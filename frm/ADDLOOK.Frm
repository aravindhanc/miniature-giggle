VERSION 5.00
Begin VB.Form frmAddLook 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lookup"
   ClientHeight    =   2715
   ClientLeft      =   2925
   ClientTop       =   2370
   ClientWidth     =   6585
   ForeColor       =   &H80000008&
   Icon            =   "ADDLOOK.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2715
   ScaleWidth      =   6585
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCurrentCategory 
      Height          =   285
      Left            =   5880
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   1800
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox txtMiscSubCat 
      Height          =   375
      Left            =   5880
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   2160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.ComboBox cmbSubCategory 
      Height          =   315
      Left            =   240
      TabIndex        =   7
      Top             =   2040
      Width           =   4935
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   50
      TabIndex        =   0
      Top             =   1320
      Width           =   6225
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   480
      Width           =   828
   End
   Begin VB.Label lblSubCategory 
      Caption         =   "Data Migration:"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Description Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddLook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim iDataMigration  As Integer

' APP-3167 KT 27102015 - Add new field in Lookup form and table to cater for Data Migration
Private Sub btnCan_Click()
    Unload Me
End Sub
Private Sub btnOK_Click()
    Dim i                   As Integer
    Dim txtSQL              As String
    Dim typ                 As String
    
    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    
    typ = Me.Tag
    If gMODIFY Then
        'gMODIFY records
        txtSQL = "UPDATE lookup SET " & _
            "description = '" & txtItem(1).Text & "', DataMigration = " & iDataMigration & _
            " where type = '" & typ & _
            "' and id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL = "INSERT INTO lookup " & _
            "(type, id, description, no_modify_sw, DataMigration) " & _
            "values ('" & typ & "'," & _
                txtItem(0).Text & ",'"
        If Trim(typ) = "MISC CATEGORY" Then
            txtSQL = txtSQL & txtItem(1).Text & "', 0, " & iDataMigration & ")"
        Else
            txtSQL = txtSQL & txtItem(1).Text & "', 1, " & iDataMigration & ")"
        End If
        
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
        If gMODIFY Then
            ' APP-3167 KT - not needed, was not working anyway
'            frmLookup.cmbLook.ListIndex = Val(txtCurrentCategory.Text)
'            frmLookup.grdDict.col = 1
'            frmLookup.grdDict.row = Val(txtItem(0).Text)
'            frmLookup.grdDict.Text = txtItem(1).Text
        End If
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub cmbSubCategory_Click()

    If cmbSubCategory.ListIndex > -1 Then
        iDataMigration = cmbSubCategory.ItemData(cmbSubCategory.ListIndex)
    Else
        iDataMigration = 0
    End If

    'iDataMigration = cmbSubCategory.ItemData(cmbSubCategory.ListIndex)
    
End Sub

Private Sub Form_Activate()

    ' APP-3167 - Load up Misc sub category combo box
    
    Dim txtSQL              As String
    
    txtSQL = "select id, description from lookup where type = 'DATAMIGRATE' and id <> 0 order by id"
    Call LoadBox(cmbSubCategory, txtSQL, 0)
    
    ' APP-3167 Enable or Disable the sub category combo box
    If Trim(frmAddLook.Tag) = "MISC CATEGORY" Then
        cmbSubCategory.enabled = True
        lblSubCategory.enabled = True
        If Val(frmAddLook.txtMiscSubCat.Text) > 0 Then
            cmbSubCategory.ListIndex = Val(frmAddLook.txtMiscSubCat.Text) - 1
        Else
            cmbSubCategory.ListIndex = 0
        End If
        iDataMigration = cmbSubCategory.ItemData(cmbSubCategory.ListIndex)
        
    Else
        cmbSubCategory.enabled = False
        lblSubCategory.enabled = False
    End If
    
End Sub


Private Sub txtitem_Change(Index As Integer)
    btnOK.enabled = True
    If Index = 0 And Not (IsNumeric(txtItem(0).Text) And Val(txtItem(0).Text) > 0) Then
        Call MsgBox("The Id must be a number greater than 0.", vbExclamation, "Note")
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

