VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmerrLog 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Package Pricing Error Log"
   ClientHeight    =   6135
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   8850
   Icon            =   "frmerrLog.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   8850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Left            =   7320
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdErr 
      Height          =   5295
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   9340
      _Version        =   393216
      WordWrap        =   -1  'True
      AllowUserResizing=   3
   End
   Begin VB.Label lbl 
      Caption         =   "List of Errors:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   2535
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   8640
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   8640
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Print"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmerrLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click()

    flemnu_Click (2)
    
End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'Print
    
    Case 1:     'Dash
    
    Case 2:     'Close
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()
    Dim i As Integer
    grdErr.col = 1
    For i = 1 To grdErr.Rows - 1
        grdErr.RowHeight(i) = 450
    Next i
    
End Sub

Private Sub Form_Load()
    grdErr.Cols = 2
    grdErr.ColWidth(0) = 500
    grdErr.ColWidth(1) = 6000
    grdErr.col = 1
    grdErr.Row = 0
    grdErr.Text = "Error Description"
    
End Sub
