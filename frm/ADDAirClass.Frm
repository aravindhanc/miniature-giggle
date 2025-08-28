VERSION 5.00
Begin VB.Form frmAddAirClass 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Air Class Description"
   ClientHeight    =   1845
   ClientLeft      =   2925
   ClientTop       =   2370
   ClientWidth     =   4080
   ForeColor       =   &H80000008&
   Icon            =   "ADDAirClass.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1845
   ScaleWidth      =   4080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox combDesc 
      Height          =   315
      Left            =   1080
      TabIndex        =   6
      Text            =   "combDesc"
      Top             =   600
      Width           =   2535
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1080
      Width           =   1095
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   345
      Index           =   1
      Left            =   1080
      MaxLength       =   50
      TabIndex        =   0
      Top             =   1560
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   345
      Index           =   0
      Left            =   1080
      TabIndex        =   2
      Top             =   120
      Width           =   585
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Code:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Description:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   855
   End
End
Attribute VB_Name = "frmAddAirClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' KT 22-09-2014 - App-324 Suppliers - Set up a table for airline classes used on the invoice
Option Explicit ' Force variable declaration.

Private Sub btnCan_Click()
    Unload Me
End Sub
Private Sub btnOK_Click()
    Dim i                   As Integer
    Dim txtSQL              As String
    Dim typ                 As String
    
    If Trim$(txtItem(0).Text) = "" Then
        Call MsgBox("Enter class code", vbExclamation, GetAppTitle)
        txtItem(0).SetFocus
        Exit Sub
    End If

    If Trim$(txtItem(1).Text) = "" Then
        Call MsgBox("Enter class description", vbExclamation, GetAppTitle)
        txtItem(1).SetFocus
        Exit Sub
    End If
    
    typ = Me.Tag
    If gMODIFY Then
        'gMODIFY records
        txtSQL = "update airline_seat_class set airline_class = " & combDesc.ListIndex + 1 & " where airline_code = '" & Trim(Me.Tag) & "' and class_of_service = '" & Trim(txtItem(0).Text) & "'"
    Else
        'add new records from grid, Check if it exists first
        txtSQL = "select airline_code from airline_seat_class where airline_code = '" & Trim(Me.Tag) & "' and class_of_service = '" & Trim(txtItem(0).Text) & "' "
        If ATTEMPT(0, QUERY, txtSQL, True) > 0 Then
            Call MsgBox("Airline combination already exists   ", vbExclamation, GetAppTitle)
            Exit Sub
        End If
        ' Not there so we can add it
        txtSQL = "insert into airline_seat_class (airline_code, class_of_service, airline_class) values ('" & Trim(Me.Tag) & "', '" & Trim(txtItem(0).Text) & "'," & combDesc.ListIndex + 1 & ")"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL, False) >= 0 Then
        gCHANGE = True
        Unload Me
    End If

End Sub

Private Sub combDesc_Change()

    txtItem(1).Text = combDesc.Text
    
End Sub

Private Sub combDesc_KeyPress(KeyAscii As Integer)

    KeyAscii = 0
    
End Sub

Private Sub Form_Activate()

    Dim i As Integer
    
    For i = 0 To frmAddAirClass.combDesc.ListCount - 1
        frmAddAirClass.combDesc.ListIndex = i
        If Trim(UCase(frmAddAirClass.combDesc.Text)) = Trim(UCase(frmAddAirClass.txtItem(1).Text)) Then
            frmAddAirClass.combDesc.ListIndex = i
            txtItem(1).Text = combDesc.Text
            Exit For
        End If
    Next
    
    If Trim(txtItem(1).Text) = "" Then txtItem(1).Text = combDesc.Text
    
End Sub

Private Sub Form_Load()

Dim txtSQL$
Dim i   As Integer

    If gMODIFY Then
        txtItem(0).enabled = False
    Else
        txtItem(0).enabled = True
    End If
    
    combDesc.clear
    
    txtSQL$ = "select * from vwLK_airline_class"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            combDesc.AddItem RECSET(0)("Description"), RECSET(0)("id") - 1
            RECSET(0).MoveNext
        Loop
    End If
    
    For i = 0 To frmAddAirClass.combDesc.ListCount - 1
        frmAddAirClass.combDesc.ListIndex = i
        If Trim(UCase(frmAddAirClass.combDesc.Text)) = Trim(UCase(frmAddAirClass.txtItem(1).Text)) Then
            frmAddAirClass.combDesc.ListIndex = i
            txtItem(1).Text = combDesc.Text
            Exit For
        End If
    Next
    
    If Trim(txtItem(1).Text) = "" Then txtItem(1).Text = combDesc.Text
    
End Sub

Private Sub txtitem_Change(Index As Integer)

    If Index = 0 Then txtItem(0).Text = UCase(txtItem(0).Text)
    
End Sub

Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    
    'Allow Backspace & delete keys
    If KeyAscii = 8 Or KeyAscii = 127 Then
        Exit Sub
    End If
    'Only allow characters A thru Z
    If (KeyAscii > 64 And KeyAscii < 91) Or (KeyAscii > 96 And KeyAscii < 123) Then
    Else
        KeyAscii = 0
        Exit Sub
    End If
    
    ' Only allow one character
    If Len(Trim(txtItem(0).Text)) > 0 Then
        KeyAscii = 0
    End If
End Sub

