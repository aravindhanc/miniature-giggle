VERSION 5.00
Begin VB.Form frmAddPackageVar 
   Caption         =   "Tour"
   ClientHeight    =   3690
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   4650
   LinkTopic       =   "Form1"
   ScaleHeight     =   3690
   ScaleWidth      =   4650
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSel 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   3240
      TabIndex        =   2
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton btnSel 
      Caption         =   "Update"
      Height          =   375
      Index           =   0
      Left            =   3240
      TabIndex        =   1
      Top             =   480
      Width           =   1095
   End
   Begin VB.ListBox lstPack 
      Height          =   2790
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   2175
   End
   Begin VB.Label lbl 
      Caption         =   "Packages:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmAddPackageVar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim txtSQL$

Private Sub btnsel_Click(index As Integer)
    
    Select Case index
    Case 0: 'update variations
        'loop through and insert all layout items in variation where
        'specific layout item exists within the date ranges
        'for which the variation exists on this tour.
                
        For i = 0 To lstPack.ListCount
            'also include all PK info to find exact match for this item.
            'note that GMT indicator may need to be inserted as a PK!!
            txtSQL$ = "SELECT * FROM package_detail_supplier WHERE package_id = " & lstPack.ItemData(lstPack.ListIndex) & ""
        Next i
            
        Call MsgBox("Your Data has been Successfully Saved.", vbExclamation, "notice")
    
    Case 1: 'close
        Unload Me
    End Select
End Sub

Private Sub Form_Activate()
    
    Me.Caption = Me.Caption & " " & Me.Tag
    txtSQL$ = "SELECT DISTINCT package_id, pckg_description FROM tour WHERE tour_id = " & Me.Tag & " and group_id <> 0"
    Call LoadBox(lstPack, txtSQL$, 0)
    
End Sub

