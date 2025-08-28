VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddDep 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2205
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5685
   Icon            =   "frmAddDep.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2205
   ScaleWidth      =   5685
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbSeason 
      Height          =   315
      Left            =   1200
      TabIndex        =   16
      Text            =   "cmbSeason"
      Top             =   1095
      Width           =   1815
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Thu"
      Height          =   255
      Index           =   4
      Left            =   3345
      TabIndex        =   13
      Tag             =   "Q"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   580
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Wed"
      Height          =   255
      Index           =   3
      Left            =   2505
      TabIndex        =   12
      Tag             =   "W"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   640
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Tue"
      Height          =   255
      Index           =   2
      Left            =   1785
      TabIndex        =   11
      Tag             =   "T"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   580
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Mon"
      Height          =   255
      Index           =   1
      Left            =   1065
      TabIndex        =   10
      Tag             =   "M"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   610
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Sun"
      Height          =   255
      Index           =   0
      Left            =   345
      TabIndex        =   9
      Tag             =   "S"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   580
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   285
      Index           =   0
      Left            =   1200
      TabIndex        =   2
      Top             =   240
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   61997059
      CurrentDate     =   36980
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Save"
      Height          =   375
      Index           =   0
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Sat"
      Height          =   255
      Index           =   6
      Left            =   4680
      TabIndex        =   4
      Tag             =   "J"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   540
   End
   Begin VB.CheckBox chkselldate 
      Alignment       =   1  'Right Justify
      Caption         =   "Fri"
      Height          =   255
      Index           =   5
      Left            =   4065
      TabIndex        =   3
      Tag             =   "F"
      Top             =   1710
      Value           =   1  'Checked
      Width           =   470
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   285
      Index           =   1
      Left            =   1200
      TabIndex        =   8
      Top             =   682
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   61997059
      CurrentDate     =   36980
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Season:"
      Height          =   255
      Index           =   4
      Left            =   390
      TabIndex        =   15
      Top             =   1140
      Width           =   705
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Hidden"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   3225
      TabIndex        =   14
      Tag             =   "123"
      Top             =   765
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "&End Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Tag             =   "1"
      Top             =   720
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "&Begin Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   6
      Tag             =   "1"
      Top             =   240
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Sell &Day(s):"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   225
      TabIndex        =   5
      Tag             =   "1"
      Top             =   1470
      Width           =   855
   End
End
Attribute VB_Name = "frmAddDep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer

Private Sub btnsel_Click(Index As Integer)
Dim i As Integer
Dim selldat$

    gCHANGE = False
    Select Case Index
    Case 0:
        If dtPick(0).Value > dtPick(1).Value Then
            MsgBox "Begin Date is greater than the End Date.", vbExclamation, GetAppTitle
            Exit Sub
        End If
        
        For i = 0 To 6
            If chkselldate(i).Value = 1 Then
                selldat = selldat & chkselldate(i).Tag
            Else
                selldat = selldat & "-"
            End If
        Next i
        lbl(0).Tag = selldat$
        gCHANGE = True
        
        Me.Hide
        
    Case 1:     'cancel
        Unload Me
        
    End Select
    
End Sub

Private Sub chkselldate_Click(Index As Integer)
    
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub cmbSeason_Click()

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub dtPick_Change(Index As Integer)

    If Loading Then Exit Sub
    btnsel(0).enabled = True
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i&

    
    If Loading Then
        If gMODIFY Then
            If lbl(3).Tag <> 99 Then
                If lbl(1).Tag = 1 Then
                    txtSQL$ = "SELECT days_of_week FROM package_detail_supplier WHERE package_id = " & Me.Tag & " and contract_id = " & frmAddLay1.btnOpt(0).Tag & " AND supplier_id = " & frmAddLay1.txtSup.Tag & " AND room_type_id = " & frmAddLay1.lbl(5).Tag & " AND code1 = " & frmAddLay1.lbl(4).Tag & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "' AND start_day = " & Val(frmAddLay1.txtItem(0).Text) & ""
                Else
                    txtSQL$ = "SELECT days_of_week FROM package_price WHERE package_id = " & Me.Tag & " AND start_date = '" & dtPick(0).Tag & "' AND end_date = '" & dtPick(1).Tag & "'"
                End If
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    For i& = 0 To 6
                        chkselldate(i&).Value = 0
                    Next i
                    For i& = 0 To 6
                        If mId(RECSET(0)("days_of_week"), i& + 1, 1) <> "-" Then
                            chkselldate(i&).Value = 1
                        Else
                            chkselldate(i&).Value = 0
                        End If
                    Next i&
                End If
            End If
        End If
        btnsel(0).enabled = False
        Loading = False
    End If
    
End Sub
Private Sub Form_Load()
Dim txtSQL$

    Loading = True
    'ph mod745 18.03.2005 Add season selection box.
    txtSQL$ = "SELECT id, description FROM lookup WHERE type = 'season' AND id > 0 ORDER BY id"
    Call LoadBox(cmbSeason, txtSQL$, 0)
End Sub
