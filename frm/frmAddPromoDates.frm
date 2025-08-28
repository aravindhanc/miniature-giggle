VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddPromoDates 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Promotion Date Ranges"
   ClientHeight    =   3150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3150
   ScaleWidth      =   3225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Departure Dates"
      Height          =   1095
      Left            =   105
      TabIndex        =   7
      Top             =   1335
      Width           =   3015
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   3
         Left            =   1620
         TabIndex        =   8
         Top             =   615
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54329345
         CurrentDate     =   38937
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   615
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54329345
         CurrentDate     =   38937
      End
      Begin VB.Label lbl 
         Caption         =   "To:"
         Height          =   255
         Index           =   3
         Left            =   1620
         TabIndex        =   11
         Top             =   255
         Width           =   840
      End
      Begin VB.Label lbl 
         Caption         =   "From:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   255
         Width           =   840
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Booking Dates"
      Height          =   1095
      Left            =   105
      TabIndex        =   2
      Top             =   135
      Width           =   3015
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   1
         Left            =   1575
         TabIndex        =   3
         Top             =   615
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54329345
         CurrentDate     =   38937
      End
      Begin MSComCtl2.DTPicker dtPick 
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   615
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Format          =   54329345
         CurrentDate     =   38937
      End
      Begin VB.Label lbl 
         Caption         =   "To:"
         Height          =   255
         Index           =   2
         Left            =   1575
         TabIndex        =   6
         Top             =   255
         Width           =   840
      End
      Begin VB.Label lbl 
         Caption         =   "From:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   255
         Width           =   840
      End
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   810
      TabIndex        =   1
      Top             =   2670
      Width           =   975
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   2145
      TabIndex        =   0
      Top             =   2670
      Width           =   975
   End
End
Attribute VB_Name = "frmAddPromoDates"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************
'Author:    Paul Heasley 29.09.2006
'Purpose:   Allows user to add or modify booking and
'           departure date ranges on the promotions screen.
'*********************************************************
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean

Private Sub cmdMain_Click(Index As Integer)
    Select Case Index
    Case 0:     'Save
        If dtPick(0).Value > dtPick(1).Value Then
            Call MsgBox("Invalid booking date range. End Date is before Begin Date.", vbExclamation)
            Exit Sub
        End If
        If dtPick(2).Value > dtPick(3).Value Then
            Call MsgBox("Invalid departure date range. End Date is before Begin Date.", vbExclamation)
            Exit Sub
        End If
        gCHANGE = True
        Me.Hide
    
    Case 1:     'Cancel
        Unload Me
        
    End Select
End Sub

Private Sub Form_Load()
Dim i As Integer

'    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
'    If Not prvModify Then
'        Unload Me
'    End If

    For i = 0 To dtPick.count - 1
        dtPick(i).Value = Date
    Next i
End Sub
