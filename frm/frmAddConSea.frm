VERSION 5.00
Begin VB.Form frmAddConSea 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Copy Seasons"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5100
   Icon            =   "frmAddConSea.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4800
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdChk 
      Caption         =   "Check All"
      Height          =   255
      Left            =   720
      TabIndex        =   11
      Top             =   2400
      Width           =   975
   End
   Begin VB.ListBox lstSea 
      Height          =   2085
      Left            =   1800
      Style           =   1  'Checkbox
      TabIndex        =   12
      Top             =   2040
      Width           =   3015
   End
   Begin VB.ComboBox cmbM 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1680
      Width           =   3015
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   570
      Left            =   0
      ScaleHeight     =   570
      ScaleWidth      =   5100
      TabIndex        =   15
      Top             =   4230
      Width           =   5100
      Begin VB.CommandButton cmd 
         Caption         =   "Cancel"
         Default         =   -1  'True
         Height          =   312
         Index           =   1
         Left            =   3720
         TabIndex        =   14
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Copy Seasons"
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   13
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmb2 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1320
      Width           =   3015
   End
   Begin VB.ComboBox cmb1 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   960
      Width           =   3015
   End
   Begin VB.ComboBox cmbGuest 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   3015
   End
   Begin VB.ComboBox cmbSup 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Se&asons:"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   10
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Min/Max:"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   8
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &2:"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   6
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Category &1:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Guest Configuration:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Select a &Supplier:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmAddConSea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb1_Click()
Dim txtSQL$

    cmb2.clear
    Select Case lbl(0).Tag
    Case 1, 10:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'BOARD ARRANGEMENT' AND id > 0 AND code1 = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)
        
    Case 2, 5, 8:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'FIT PRICE CATEGORY' AND id > 0 AND code1 = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)
    
    Case 12:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'MEAL ARRANGEMENT' AND id > 0 AND code1 = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex)
        Call LoadBox(cmb2, txtSQL$, 0)
    
    Case Else
        cmb2.AddItem ""
        cmb2.ItemData(0) = 0
        cmb2.ListIndex = 0
        
    End Select
    
End Sub

Private Sub cmb2_Click()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT min_config, CONVERT(varchar(5), min_config) + ' - ' + CONVERT(varchar(5), max_config) FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex)
    Call LoadBox(cmbM, txtSQL$, 0)
    
End Sub


Private Sub cmbGuest_Click()
Dim txtSQL$

    cmb1.clear
    Select Case lbl(0).Tag
    Case 1:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'HOTEL CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 2:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'TRANSFER CATEGORY' AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " ORDER BY description"
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 3:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'GUIDE CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 4:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'BUS CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 5:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'MISC CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 10:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'CRUISE CATEGORY' AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 11:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'CAR CATEGORY' AND id > 0 AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
    Case 12:
        txtSQL$ = "SELECT DISTINCT id, description FROM lookup, contract_detail WHERE type = 'RAIL CATEGORY' AND room_type_id = id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
        Call LoadBox(cmb1, txtSQL$, 0)
        
    Case Else
        cmb1.AddItem ""
        cmb1.ItemData(0) = 0
        cmb1.ListIndex = 0
        
    End Select
    
End Sub

Private Sub cmbM_Click()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT season_no, 'Season ' + CONVERT(varchar(5), season_no) FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex) & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & cmb1.ItemData(cmb1.ListIndex) & " AND code1 = " & cmb2.ItemData(cmb2.ListIndex) & " AND min_config = " & Split(cmbM.Text, "-")(0) & " AND max_config = " & Split(cmbM.Text, "-")(1)
    Call LoadBox(lstSea, txtSQL$, 0)
    
End Sub

Private Sub cmbSup_Click()
Dim txtSQL$

    cmbGuest.clear
    Select Case lbl(0).Tag
    Case 1, 8, 10, 12:
        txtSQL$ = "SELECT DISTINCT contract_detail.guest_config_id, guest_desc FROM contract_detail, supplier_guest_config_view WHERE contract_detail.guest_config_id = supplier_guest_config_view.guest_config_id AND contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex)
        Call LoadBox(cmbGuest, txtSQL$, 0)
        
    Case Else
        txtSQL$ = "SELECT DISTINCT guest_config_id FROM contract_detail WHERE contract_id = " & Me.Tag & " AND supplier_id = " & cmbSup.ItemData(cmbSup.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If RECSET(0)("guest_config_id") = 1 Then
                    cmbGuest.AddItem "Per Item"
                    cmbGuest.ItemData(cmbGuest.NewIndex) = 1
                Else
                    cmbGuest.AddItem "Per Person"
                    cmbGuest.ItemData(cmbGuest.NewIndex) = 2
                End If
                RECSET(0).MoveNext
            Loop
            If cmbGuest.ListCount > 0 Then
                cmbGuest.ListIndex = 0
            End If
        Else
            cmbGuest.AddItem ""
            cmbGuest.ItemData(0) = 0
            cmbGuest.ListIndex = 0
        End If
        
    End Select
    
End Sub

Private Sub cmd_Click(Index As Integer)
Dim i As Integer
Dim j As Integer
Dim found As Boolean

    Select Case Index
    Case 0
        found = False
        For i = 0 To lstSea.ListCount - 1
            If lstSea.Selected(i) = True Then
                found = True
                Exit For
            End If
        Next i
        If Not found Then
            MsgBox "No Seasons have been Selected.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
            
        found = False
        For i = 0 To lstSea.ListCount - 1
            For j = 0 To frmAddContractCost.lstSeason.ListCount - 1
                If lstSea.Selected(i) = True And lstSea.ItemData(i) = (j + 1) Then
                    found = True
                    Exit For
                End If
            Next j
            If found Then Exit For
        Next i
        If found Then
            MsgBox "Season " & lstSea.ItemData(i) & " already exists.", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        
        frmAddContractCost.lstSeason.Tag = 1
        Me.Hide
        
    Case 1
        frmAddContractCost.lstSeason.Tag = 0
        Unload Me
        
    End Select
    
End Sub

Private Sub cmdChk_Click()
Dim i As Integer

    If cmdChk.Caption = "Check All" Then
        For i = 0 To lstSea.ListCount - 1
            lstSea.Selected(i) = True
        Next i
        cmdChk.Caption = "Clear All"
    Else
        For i = 0 To lstSea.ListCount - 1
            lstSea.Selected(i) = False
        Next i
        cmdChk.Caption = "Check All"
    End If
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT contract_detail.supplier_id, name + ' - ' + city_name FROM contract_detail, supplier_view WHERE contract_detail.supplier_id = supplier_view.supplier_id AND contract_id = " & Me.Tag
    Call LoadBox(cmbSup, txtSQL$, 0)
    
End Sub
