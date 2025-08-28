VERSION 5.00
Begin VB.Form frmInvoiceAddPhone 
   Caption         =   "Add Phone"
   ClientHeight    =   1380
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4410
   LinkTopic       =   "Form8"
   ScaleHeight     =   1380
   ScaleWidth      =   4410
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbAffiliate 
      Height          =   315
      Left            =   840
      TabIndex        =   4
      Top             =   840
      Width           =   1815
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   3000
      TabIndex        =   3
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox txtPhone 
      Height          =   375
      Left            =   840
      TabIndex        =   2
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "Affiliate:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Phone:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "frmInvoiceAddPhone"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
