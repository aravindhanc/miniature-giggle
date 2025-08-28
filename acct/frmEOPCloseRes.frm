VERSION 5.00
Begin VB.Form frmEOPCloseRes 
   Caption         =   "Close Reservation #"
   ClientHeight    =   5985
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3465
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   3465
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Enabled         =   0   'False
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   5520
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Select Reservation # to CLOSE"
      Height          =   1575
      Left            =   120
      TabIndex        =   1
      Top             =   3120
      Width           =   3135
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "Update"
         Enabled         =   0   'False
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtCloseResNumber 
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Current OPEN Reservations"
      Height          =   2655
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   3135
      Begin VB.ListBox lstOpenRes 
         Height          =   2205
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Label lblWarning 
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   120
      TabIndex        =   6
      Top             =   4800
      Width           =   3135
   End
End
Attribute VB_Name = "frmEOPCloseRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim txtSQL As String

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdUpdate_Click()

    txtSQL = "update trip_header set ForceBookingOpen = 0 where trip_id = " & Val(txtCloseResNumber)
    If ATTEMPT(0, TRANSACTION, txtSQL, True) > 0 Then
        lstOpenRes.RemoveItem (lstOpenRes.ListIndex)
        MsgBox "Reservation # " & Val(txtCloseResNumber) & " is now CLOSED.", vbInformation
        txtCloseResNumber.Text = ""
        ' Reload the array without the just closed booking
        ReDim arrOpenReservations(0)
        For iLoop = 0 To lstOpenRes.ListCount
            If Val(lstOpenRes.List(iLoop)) > 0 Then
                arrOpenReservations(UBound(arrOpenReservations)) = Val(lstOpenRes.List(iLoop))
                ReDim Preserve arrOpenReservations(UBound(arrOpenReservations) + 1)
            End If
        Next
    Else
        MsgBox "Invalid Reservation # input" & vbCrLf & "Please try again.", vbCritical
    End If
    
    Call cmdCancel_Click
    
End Sub

Private Sub Form_Load()

    Dim iLoop   As Integer
    
    If UBound(arrOpenReservations) > 0 Then
        For iLoop = 0 To UBound(arrOpenReservations) - 1
            If arrOpenReservations(iLoop) > 0 Then
                lstOpenRes.AddItem arrOpenReservations(iLoop)
            End If
        Next
        txtCloseResNumber.Text = lstOpenRes.List(0)
        lstOpenRes.ListIndex = 0
    End If
    
    cmdUpdate.enabled = True
    cmdCancel.enabled = True
        
End Sub


Private Sub lstOpenRes_KeyDown(KeyCode As Integer, Shift As Integer)

    txtCloseResNumber.Text = lstOpenRes.List(lstOpenRes.ListIndex)
    
End Sub

Private Sub lstOpenRes_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

    txtCloseResNumber.Text = lstOpenRes.List(lstOpenRes.ListIndex)
    
End Sub

Private Sub txtCloseResNumber_KeyPress(KeyAscii As Integer)

    KeyAscii = 0
'    Select Case KeyAscii
'        Case 48 To 57, 8, 127
'        Case Else
'            KeyAscii = 0
'    End Select
    
End Sub
