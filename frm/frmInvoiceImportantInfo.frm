VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmImportantInfo 
   Caption         =   "Important Information Maintenance"
   ClientHeight    =   6540
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11175
   LinkTopic       =   "Form8"
   ScaleHeight     =   6540
   ScaleWidth      =   11175
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Section Type"
      Height          =   735
      Left            =   6840
      TabIndex        =   11
      Top             =   840
      Width           =   2895
      Begin VB.OptionButton Option2 
         Caption         =   "Stored Procedure"
         Height          =   375
         Left            =   1080
         TabIndex        =   13
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Text"
         Height          =   375
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   735
      End
   End
   Begin RichTextLib.RichTextBox RichTextBox1 
      Height          =   3975
      Left            =   120
      TabIndex        =   10
      Top             =   1680
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   7011
      _Version        =   393217
      Enabled         =   -1  'True
      TextRTF         =   $"frmImportantInfo.frx":0000
   End
   Begin VB.TextBox txtConfigName 
      Height          =   375
      Left            =   1560
      TabIndex        =   9
      Text            =   "Welcome abourd generic"
      Top             =   960
      Width           =   4815
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Manage Section"
      Height          =   495
      Left            =   6840
      TabIndex        =   8
      Top             =   120
      Width           =   1575
   End
   Begin VB.ComboBox Combo7 
      Height          =   315
      Index           =   1
      Left            =   1560
      TabIndex        =   4
      Text            =   "Travel Insurance"
      Top             =   240
      Width           =   4815
   End
   Begin VB.TextBox Text10 
      Height          =   285
      Index           =   1
      Left            =   10560
      TabIndex        =   3
      Text            =   "1"
      Top             =   960
      Width           =   495
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   495
      Index           =   10
      Left            =   9720
      TabIndex        =   2
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Save"
      Height          =   495
      Index           =   6
      Left            =   6600
      TabIndex        =   1
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Delete"
      Height          =   495
      Index           =   11
      Left            =   8160
      TabIndex        =   0
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   720
      Y2              =   720
   End
   Begin VB.Label Label4 
      Caption         =   "Content"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label14 
      Caption         =   "Config Name:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   7
      Top             =   1035
      Width           =   1095
   End
   Begin VB.Label Label14 
      Caption         =   "Info Section Name:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label15 
      Caption         =   "Order:"
      Height          =   255
      Index           =   1
      Left            =   9960
      TabIndex        =   5
      Top             =   1035
      Width           =   495
   End
End
Attribute VB_Name = "frmImportantInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command3_Click()

    frmImportantInformationSectionSearch.Show
    
End Sub

