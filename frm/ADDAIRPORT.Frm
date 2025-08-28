VERSION 5.00
Begin VB.Form frmAddAirport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Airport"
   ClientHeight    =   3765
   ClientLeft      =   1620
   ClientTop       =   1800
   ClientWidth     =   4950
   ForeColor       =   &H80000008&
   Icon            =   "ADDAIRPORT.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3765
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkSabre 
      Alignment       =   1  'Right Justify
      Caption         =   "Sabre Default"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   3240
      Width           =   1335
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3600
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   840
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3600
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   240
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   240
      MaxLength       =   6
      TabIndex        =   1
      TabStop         =   0   'False
      Tag             =   "air_code"
      Top             =   360
      Width           =   828
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   240
      MaxLength       =   3
      TabIndex        =   9
      Tag             =   "air_code"
      Top             =   2760
      Width           =   828
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   240
      MaxLength       =   50
      TabIndex        =   7
      Tag             =   "name"
      Top             =   2160
      Width           =   4215
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   4
      Left            =   240
      MaxLength       =   50
      TabIndex        =   5
      TabStop         =   0   'False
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
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   960
      Width           =   2868
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Airport &ID:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Airport &Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   8
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Airport &Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   6
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "Ci&ty:"
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   4
      Tag             =   "city_id"
      Top             =   1320
      Width           =   495
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Country:"
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   735
   End
End
Attribute VB_Name = "frmAddAirport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()
    Unload Me
End Sub

Private Sub btnOK_Click()
    'MODIFICATIONS:
    '   mr mod APP-1863 20150421 Require a pop up msg to advise an Airport Code already exists
    
    Dim i As Integer
    Dim fx  As Integer
    Dim txtSQL$

    fx = LoadedFormIndex("frmAirport")
    
    For i = 1 To 2
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    
    'APP-1863 MOD START
        txtSQL$ = "SELECT "
        txtSQL$ = txtSQL$ & "Top 1"
        txtSQL$ = txtSQL$ & "b.city_name, "
        txtSQL$ = txtSQL$ & "c.country_name "
        txtSQL$ = txtSQL$ & "FROM "
        txtSQL$ = txtSQL$ & "airport a INNER JOIN city b ON "
        txtSQL$ = txtSQL$ & "b.city_id = a.city_id "
        txtSQL$ = txtSQL$ & "INNER JOIN country c ON "
        txtSQL$ = txtSQL$ & "c.country_id = b.country_id "
        txtSQL$ = txtSQL$ & "WHERE "
        txtSQL$ = txtSQL$ & "a.air_code = '" & Trim(txtItem(1).Text) & "' "
            
        If gMODIFY Then
            txtSQL$ = txtSQL$ & " AND a.city_id NOT IN (" & Forms(fx).cmbCity.ItemData(Forms(fx).cmbCity.ListIndex) & ") "
        End If
        
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            Call MsgBox("It is not possible to insert the airport." & Chr(10) & Chr(10) & "The airport code '" & Trim(txtItem(1).Text) & "' is being used by the city '" & Trim(RECSET(1).fields(0).Value) & "'." & Chr(10) & Chr(10) & "Use a different airport code or remove it first from:" & Chr(10) & "        Country: " & Trim(RECSET(1).fields(1).Value) & Chr(10) & "        City: " & Trim(RECSET(1).fields(0).Value), vbExclamation, GetAppTitle)
            txtItem(1).SetFocus
            Exit Sub
        End If
    'APP-1863 MOD END
    
    ' If we are setting the Sabre default value for this airport, clear all the others just in case a different one was set
    If ChkSabre.Value = 1 Then
        txtSQL$ = "UPDATE airport SET SabreDefault = 0 where city_id = " & Forms(fx).cmbCity.ItemData(Forms(fx).cmbCity.ListIndex)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            MsgBox "Error updating Airports table, please call Support", vbCritical, "Error"
        End If
    End If
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE airport SET name = '" & FixQuote(Trim(txtItem(2).Text)) & "', air_code = '" & Trim(txtItem(1).Text) & "', SabreDefault = " & ChkSabre.Value & " where city_id = " & Forms(fx).cmbCity.ItemData(Forms(fx).cmbCity.ListIndex) & " AND airport_id = " & lbl(0).Tag
        'txtSQL$ = "UPDATE airport SET SabreDefault = 0 where city_id = " & Forms(fx).cmbCity.ItemData(Forms(fx).cmbCity.ListIndex)
    
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO airport (airport_id, air_code, name, city_id, SabreDefault) values (" & Trim(txtItem(0).Text) & ", '" & Trim(txtItem(1).Text) & "', '" & FixQuote(txtItem(2).Text) & "', " & Forms(fx).cmbCity.ItemData(Forms(fx).cmbCity.ListIndex) & ", " & ChkSabre.Value & ")"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        If gMODIFY Then
            For i = 0 To 2
                Forms(fx).grdDict.col = i
                Forms(fx).grdDict.Text = Trim(txtItem(i).Text)
            Next i
        End If
        Forms(fx).grdDict.col = 3
        If frmAddAirport.ChkSabre.Value = 1 Then
            Forms(fx).grdDict.Text = "Y"
        Else
            Forms(fx).grdDict.Text = ""
        End If
        
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub txtitem_Change(Index As Integer)
    btnOK.enabled = True
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If Index = 1 Then
       'change keystroke to uppercase
        KeyAscii = cv.UCaseAscii(KeyAscii)
    End If

    If KeyAscii = 13 Then
        KeyAscii = 0        'turn off bell
        Call btnOK_Click
        Exit Sub
    End If

End Sub

