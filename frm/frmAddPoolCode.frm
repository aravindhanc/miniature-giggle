VERSION 5.00
Begin VB.Form frmAddPoolCode 
   Caption         =   "Allotment Code"
   ClientHeight    =   4755
   ClientLeft      =   3090
   ClientTop       =   3225
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   ScaleHeight     =   4755
   ScaleWidth      =   10125
   Begin VB.Frame fme 
      Caption         =   "Enter an Allotment Code :"
      Height          =   3795
      Left            =   120
      TabIndex        =   14
      Top             =   180
      Width           =   9855
      Begin VB.TextBox txtAllotmentChars2 
         Height          =   285
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   10
         Top             =   2400
         Width           =   3315
      End
      Begin VB.TextBox txtAllotmentChars1 
         Height          =   285
         Left            =   2580
         MaxLength       =   20
         TabIndex        =   9
         Top             =   2400
         Width           =   3255
      End
      Begin VB.OptionButton opt 
         Caption         =   "Add Characters to Code"
         Height          =   435
         Index           =   4
         Left            =   360
         TabIndex        =   20
         Top             =   2280
         Width           =   1815
      End
      Begin VB.TextBox txtAllotmentSource 
         Height          =   285
         Index           =   2
         Left            =   2580
         MaxLength       =   20
         TabIndex        =   7
         Top             =   1800
         Width           =   3255
      End
      Begin VB.TextBox txtAllotmentDest 
         Height          =   285
         Index           =   2
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   8
         Top             =   1800
         Width           =   3315
      End
      Begin VB.TextBox txtAllotmentSource 
         Height          =   285
         Index           =   1
         Left            =   2580
         MaxLength       =   20
         TabIndex        =   5
         Top             =   1440
         Width           =   3255
      End
      Begin VB.TextBox txtAllotmentDest 
         Height          =   285
         Index           =   1
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   6
         Top             =   1440
         Width           =   3315
      End
      Begin VB.TextBox txtAllotmentSource 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   285
         Index           =   0
         Left            =   2580
         MaxLength       =   20
         TabIndex        =   3
         Top             =   1080
         Width           =   3255
      End
      Begin VB.OptionButton opt 
         Caption         =   "Replace Allotment Code "
         Height          =   435
         Index           =   3
         Left            =   360
         TabIndex        =   2
         Top             =   1020
         Width           =   1815
      End
      Begin VB.TextBox txtAllotmentDest 
         Height          =   285
         Index           =   0
         Left            =   6360
         MaxLength       =   20
         TabIndex        =   4
         Top             =   1080
         Width           =   3315
      End
      Begin VB.TextBox txtAllotment 
         Height          =   285
         Left            =   2580
         MaxLength       =   20
         TabIndex        =   1
         Top             =   360
         Width           =   2775
      End
      Begin VB.OptionButton opt 
         Caption         =   "On Request"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   12
         Top             =   3360
         Width           =   1575
      End
      Begin VB.OptionButton opt 
         Caption         =   "Freesale"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   11
         Top             =   2880
         Width           =   1575
      End
      Begin VB.OptionButton opt 
         Caption         =   "New Allotment Code "
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   0
         Top             =   360
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.Label Label7 
         Caption         =   "Characters to add  ...."
         Height          =   195
         Index           =   0
         Left            =   6360
         TabIndex        =   22
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "Starts With ...."
         Height          =   195
         Left            =   2640
         TabIndex        =   21
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "3."
         Height          =   195
         Left            =   2280
         TabIndex        =   19
         Top             =   1860
         Width           =   255
      End
      Begin VB.Label Label4 
         Caption         =   "2."
         Height          =   195
         Left            =   2280
         TabIndex        =   18
         Top             =   1500
         Width           =   255
      End
      Begin VB.Label Label3 
         Caption         =   "1."
         Height          =   195
         Left            =   2280
         TabIndex        =   17
         Top             =   1140
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "With"
         Height          =   195
         Left            =   6360
         TabIndex        =   16
         Top             =   780
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Replace   ....."
         Height          =   195
         Left            =   2640
         TabIndex        =   15
         Top             =   780
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4440
      TabIndex        =   13
      Top             =   4200
      Width           =   1095
   End
End
Attribute VB_Name = "frmAddPoolCode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOk_Click()

    Dim i As Integer
    Dim txtTest As String
    
    txtTest = ""
    
    If opt(0).Value = True Then
        If Trim(txtAllotment) = "" Then
            Call MsgBox("Allotment Code must be entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
    
    If opt(3).Value = True Then
        
        ' Test on indiv replacement codes
        For i = 0 To txtAllotmentSource.count - 1
            txtTest = txtTest & Trim(txtAllotmentSource(i).Text) & Trim(txtAllotmentDest(i).Text)

            If Trim(txtAllotmentSource(i).Text) & Trim(txtAllotmentDest(i).Text) <> "" Then
                If Trim(txtAllotmentSource(i).Text) = "" And Trim(txtAllotmentDest(i).Text) = "" Then
                    Call MsgBox(" A 'Replace' code must be entered to complete the replacement.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
            End If
        Next
        
        ' Test on any replacment specified
        If txtTest = "" Then
            Call MsgBox("At least one Allotment Code replacement must be entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        
    End If
    
    If opt(4).Value = True Then
        If Trim(txtAllotmentChars1) = "" Or Trim(txtAllotmentChars2) = "" Then
            Call MsgBox("Additional Allotment Code Characters must be entered.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
    End If
        
    Me.Hide
End Sub

Private Sub Form_Load()

    Dim i As Integer

    txtAllotment = ""

        For i = 0 To txtAllotmentSource.count - 1
            With txtAllotmentSource(i)
                .enabled = False
                .BackColor = &HE0E0E0
            End With
            With txtAllotmentDest(i)
                .enabled = False
                .BackColor = &HE0E0E0
            End With
        Next i

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub opt_Click(Index As Integer)
    
    Dim i As Integer

    If opt(3).Value = True Then
        For i = 0 To txtAllotmentSource.count - 1
            With txtAllotmentSource(i)
                .enabled = True
                .BackColor = &H80000005
            End With
            With txtAllotmentDest(i)
                .enabled = True
                .BackColor = &H80000005
            End With
        Next i
    Else
        For i = 0 To txtAllotmentSource.count - 1
            With txtAllotmentSource(i)
                .enabled = False
                .BackColor = &HE0E0E0
            End With
            With txtAllotmentDest(i)
                .enabled = False
                .BackColor = &HE0E0E0
            End With
        Next i
    End If

End Sub

Private Sub txtAllotment_KeyPress(KeyAscii As Integer)
Dim char As String

    char = Chr(KeyAscii)
    KeyAscii = Asc(UCase(char))
End Sub

Private Sub txtAllotmentDest_KeyPress(Index As Integer, KeyAscii As Integer)
Dim char As String

    char = Chr(KeyAscii)
    KeyAscii = Asc(UCase(char))
End Sub

Private Sub txtAllotmentSource_KeyPress(Index As Integer, KeyAscii As Integer)
Dim char As String

    char = Chr(KeyAscii)
    KeyAscii = Asc(UCase(char))

End Sub
