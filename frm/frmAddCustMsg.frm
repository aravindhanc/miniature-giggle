VERSION 5.00
Begin VB.Form frmAddCustMsg 
   Caption         =   "Modify Customer Message"
   ClientHeight    =   4065
   ClientLeft      =   3375
   ClientTop       =   2610
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   ScaleHeight     =   4065
   ScaleWidth      =   5595
   Begin VB.TextBox txtItem 
      Height          =   2895
      Index           =   1
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   600
      Width           =   5295
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Send"
      Height          =   375
      Left            =   4080
      TabIndex        =   1
      Top             =   3600
      Width           =   1455
   End
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   0
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label lbl 
      Caption         =   "Recipient:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   135
      Width           =   735
   End
End
Attribute VB_Name = "frmAddCustMsg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Loading As Boolean

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmdMain_Click()
    Me.Hide
End Sub

Private Sub Form_Activate()

    Loading = False
    
End Sub

Private Sub Form_Load()

    Loading = True
    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()
    
    If Loading Then Exit Sub
    
    Call ResizeMe(Me)
    
'    txtItem(1).width = Me.width - txtItem(1).Left - 30
'    txtItem(1).height = Me.height - cmdMain.height - txtItem(1).Top - cmdMain.height - 60
'    cmdMain.Top = txtItem(1).height + txtItem(1).Top + 30
'    cmdMain.Left = Me.width - cmdMain.width - txtItem(1).Left - 30
    
End Sub
