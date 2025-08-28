VERSION 5.00
Begin VB.Form frmAddCity 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "City"
   ClientHeight    =   3480
   ClientLeft      =   2460
   ClientTop       =   3015
   ClientWidth     =   4740
   ForeColor       =   &H80000008&
   Icon            =   "Addcity.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3480
   ScaleWidth      =   4740
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtItem 
      Height          =   285
      Index           =   4
      Left            =   240
      MaxLength       =   5
      TabIndex        =   12
      Top             =   2160
      Width           =   735
   End
   Begin VB.ComboBox cboTimeZone 
      Height          =   315
      ItemData        =   "Addcity.frx":000C
      Left            =   240
      List            =   "Addcity.frx":000E
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2880
      Width           =   3855
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   2520
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   828
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      Style           =   1  'Graphical
      TabIndex        =   6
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
      Top             =   1560
      Width           =   2868
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   3
      Left            =   240
      MaxLength       =   40
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   960
      Width           =   2868
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   360
      Width           =   828
   End
   Begin VB.Label lbl 
      Caption         =   "City Code:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   11
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Time Zone:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   10
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   8
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "City &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   7
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Country:"
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   9
      Top             =   720
      Width           =   1695
   End
End
Attribute VB_Name = "frmAddCity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
' APP-3290 KT 20160126 - Add a new field to the City lookup table to hold the City Code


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
    txtItem(1).Text = FixQuote(txtItem(1).Text)
        
    If cboTimeZone.ListIndex < 0 Then
        Call MsgBox("Time Zone must be selected.", vbExclamation, GetAppTitle)
        Exit Sub
    End If
    
    ' Check if City Code already exists for another city
    If Trim(txtItem(4).Text) <> "" Then
        txtSQL$ = "select ci.city_id, ci.city_name, c.country_name from city ci join country c on c.country_id = ci.country_id where ci.city_code = '" & Trim(txtItem(4).Text) & "' and city_id <> " & txtItem(0).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("City code already in use by " & Trim$(RECSET(0)("city_name")) & ", " & RECSET(0)("country_name"), vbExclamation, GetAppTitle)
            ' Reset the city code back to what it was
            txtSQL$ = "select city_code from city where city_id = " & txtItem(0).Text
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                frmCity!txtCityCode.Text = RECSET(0)("city_code")
            Else
                frmCity!txtCityCode.Text = ""
            End If
                
            Exit Sub
        End If
    End If
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE city SET city_name = '" & txtItem(1).Text & "', timezone = '" & cboTimeZone.List(cboTimeZone.ListIndex) & "', city_code = '" & txtItem(4).Text & "' where city_id = " & txtItem(0).Text
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO city (country_id, city_id, city_name, timezone, city_code) values (" & Val(txtItem(2).Text) & ", " & txtItem(0).Text & ",'" & txtItem(1).Text & "', '" & cboTimeZone.List(cboTimeZone.ListIndex) & "', '" & txtItem(4).Text & "')"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            For i = 1 To 1
                frmCity!grdDict.col = i
                frmCity!grdDict.Text = txtItem(i).Text
            Next i
        End If
        gCHANGE = True

        frmCity!txtCityCode.Text = frmAddCity.txtItem(4).Text
        Unload Me
    End If

End Sub

Private Sub Form_Load()
Dim txtSQL As String

    txtSQL = "SELECT DISTINCT 0, timezone FROM timezones ORDER BY timezone"
    Call LoadBox(cboTimeZone, txtSQL, 0)
    
End Sub

Private Sub txtitem_Change(Index As Integer)
    
    btnOK.enabled = True
    
End Sub


Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
     
    If Index = 4 Then
        If (KeyAscii = 8 Or KeyAscii = 127) Then Exit Sub
        If (KeyAscii < 48) Or (KeyAscii > 57 And KeyAscii < 65) Or (KeyAscii > 90 And KeyAscii < 97) Or (KeyAscii > 122) Then
            KeyAscii = 0
            Exit Sub
        End If
    End If
    
    If Index = 2 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If

End Sub


Private Sub txtItem_LostFocus(Index As Integer)

    If Index = 4 Then txtItem(4).Text = UCase(txtItem(4).Text)
    
End Sub
