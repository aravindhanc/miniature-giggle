VERSION 5.00
Begin VB.Form frmAddCountry 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Country"
   ClientHeight    =   2880
   ClientLeft      =   2850
   ClientTop       =   4035
   ClientWidth     =   4710
   ForeColor       =   &H80000008&
   Icon            =   "Addctry.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2880
   ScaleWidth      =   4710
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   240
      MaxLength       =   50
      TabIndex        =   9
      Top             =   2400
      Width           =   3105
   End
   Begin VB.ComboBox cmbTimeZone 
      Height          =   315
      Left            =   240
      TabIndex        =   6
      Text            =   "cmbTimeZone"
      Top             =   1680
      Width           =   3375
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   50
      TabIndex        =   3
      Top             =   960
      Width           =   3105
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   828
   End
   Begin VB.Label lbl 
      Caption         =   "Nationality:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   8
      Top             =   2160
      Width           =   2295
   End
   Begin VB.Label lbl 
      Caption         =   "Time Zone:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Country Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddCountry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()

    Unload Me

End Sub

Private Sub btnOK_Click()
Dim i As Integer
Dim txtSQL$

    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE country SET country_name = '" & FixQuote(Trim$(txtItem(1).Text)) & _
                                  "', timezone = '" & cmbTimeZone.List(cmbTimeZone.ListIndex) & _
                                  "', nationality = '" & txtItem(2).Text & _
                                  "' where country_id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO country (country_id, country_name, timezone, nationality) " & _
                               "values (" & txtItem(0).Text & ",'" & _
                                            FixQuote(Trim$(txtItem(1).Text)) & "', '" & _
                                            cmbTimeZone.List(cmbTimeZone.ListIndex) & "', '" & _
                                            FixQuote(Trim$(txtItem(2).Text)) & "')"
    End If
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        gCHANGE = True
    End If
    
    'Call AddNationality(FixQuote(Trim$(txtItem(2).Text)))
    
    Unload Me

End Sub

Private Sub Form_Load()
Dim txtSQL As String

    txtSQL = "SELECT DISTINCT 0, timezone FROM timezones ORDER BY timezone"
    Call LoadBox(cmbTimeZone, txtSQL, 0)
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True

End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If

End Sub

Private Sub AddNationality(Nationality As String)
    
    '*** Craig Smith 17/7/2013
    '*** The Nationality table doesn't exist any more as the Nationality field is in the Country table.
    '*** REDUNDANT CODE
    
    Dim sSQL As String
    
    sSQL = "SELECT * FROM Nationality WHERE [Description] = '" & Trim(Nationality) & "'"
    If ATTEMPT(0, QUERY, sSQL, True) = 0 Then
        '*** Nationality doesn't exist, so create a new record in Nationality table.
        sSQL = "INSERT INTO NATIONALITY ([Description]) VALUES ('" & Trim(Nationality) & "')"
        If ATTEMPT(0, TRANSACTION, sSQL, False) >= 0 Then
            gCHANGE = True
        End If
    End If

End Sub
