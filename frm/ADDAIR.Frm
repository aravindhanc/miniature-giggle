VERSION 5.00
Begin VB.Form frmAddAir 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Air Information"
   ClientHeight    =   2220
   ClientLeft      =   1395
   ClientTop       =   2640
   ClientWidth     =   3180
   ForeColor       =   &H80000008&
   Icon            =   "ADDAIR.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2220
   ScaleWidth      =   3180
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   1920
      TabIndex        =   5
      Top             =   1680
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   720
      TabIndex        =   4
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   120
      MaxLength       =   4
      TabIndex        =   3
      Top             =   1200
      Width           =   2895
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   120
      MaxLength       =   3
      TabIndex        =   1
      Top             =   480
      Width           =   2895
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Enter Airline Number:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   3135
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Enter Airline Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   18
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   3135
   End
End
Attribute VB_Name = "frmAddAir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim Loading As Integer

Private Sub btnAdm_Click(Index As Integer)
Dim i   As Integer
Dim txtSQL$
    
    Select Case Index
    Case 0:  'save
        If Not IsNumeric(txt(1).Text) Then
            MsgBox ("Airline Number must be numeric")
            Exit Sub
        End If
        'build transaction
        gDB.BeginTrans
        txtSQL$ = "delete from supplier_air where supplier_id = " & Me.Tag
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
            txtSQL$ = "INSERT INTO supplier_air (supplier_id, airline_code, airline_no) VALUES (" & Me.Tag & ", '" & txt(0).Text & "', '" & Format(txt(1).Text, "0000") & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Else
            gDB.RollbackTrans
            Exit Sub
        End If
        
        gDB.CommitTrans
        Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
        
    Case 1:   'cancel
        'do nothing; exiting anyway
        If btnAdm(0).enabled Then
            If MsgBox("Are you sure you want to Cancel before Saving your changes ?", vbYesNoCancel, GetAppTitle) <> vbYes Then
                Exit Sub
            End If
        End If

    End Select
    Unload Me

End Sub


Private Sub Form_Activate()
Dim i As Integer
Dim txtSQL$

    If Loading Then
        Me.Refresh
        
        txtSQL$ = "select airline_code, airline_no from supplier_air where supplier_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then     'get value, then reset new value
            For i = 0 To 1
                If vb6IsNull(RECSET(0).Fields(i).Value) Then
                    txt(i).Text = ""
                Else
                    txt(i).Text = RECSET(0).Fields(i).Value
                End If
            Next i
        End If
        Loading = False     'form is loaded and now ready to display
    End If

End Sub

Private Sub Form_Load()
    Loading = True
    btnAdm(0).enabled = False   'disable save button
End Sub

Private Sub txt_Change(Index As Integer)

    If Not Loading Then
        btnAdm(0).enabled = True
    End If
    
End Sub


Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 0 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

End Sub


