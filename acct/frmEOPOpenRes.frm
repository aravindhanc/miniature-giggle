VERSION 5.00
Begin VB.Form frmEOPOpenRes 
   Caption         =   "Open Reservation"
   ClientHeight    =   2730
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2865
   LinkTopic       =   "Form1"
   ScaleHeight     =   2730
   ScaleWidth      =   2865
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   2160
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Caption         =   "Enter Reservation # to OPEN"
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2535
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "Update"
         Height          =   375
         Left            =   1320
         TabIndex        =   2
         Top             =   1080
         Width           =   975
      End
      Begin VB.TextBox txtOpenResNumber 
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmEOPOpenRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim txtSQL As String

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub cmdUpdate_Click()

    ' Check if booking already open
    txtSQL = "Select trip_id from trip_header where trip_id = " & Val(txtOpenResNumber) & " and isnull(ForceBookingOpen,0) = 1"
    If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
        MsgBox "Reservation # " & Val(txtOpenResNumber) & " is ALREADY OPEN", vbInformation
        Exit Sub
    End If
    
    txtSQL = "update trip_header set ForceBookingOpen = 1 where trip_id = " & Val(txtOpenResNumber)
    If ATTEMPT(0, TRANSACTION, txtSQL, True) > 0 Then
        MsgBox "Reservation # " & Val(txtOpenResNumber) & " is now OPEN" & vbCrLf & "Please ensure you close the reservation after completion.", vbInformation
        arrOpenReservations(UBound(arrOpenReservations)) = Val(txtOpenResNumber)
        ReDim Preserve arrOpenReservations(UBound(arrOpenReservations) + 1)
    Else
        MsgBox "Invalid Reservation # input" & vbCrLf & "Please try again.", vbCritical
    End If
    
    Call cmdCancel_Click
    
End Sub

Private Sub txtOpenResNumber_KeyPress(KeyAscii As Integer)


    Select Case KeyAscii
        Case 48 To 57, 8, 127
        Case Else
            KeyAscii = 0
    End Select
       
End Sub
