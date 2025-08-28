VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDBMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Database Maintenance"
   ClientHeight    =   5415
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7830
   Icon            =   "frmDBMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5415
   ScaleWidth      =   7830
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Height          =   4935
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   7575
      Begin VB.Frame Frame1 
         Caption         =   "Select a Product:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2415
         Left            =   1080
         TabIndex        =   27
         Top             =   1920
         Width           =   5535
         Begin VB.ListBox lstPrdcts 
            Height          =   1620
            Left            =   360
            TabIndex        =   28
            Top             =   480
            Width           =   4695
         End
      End
      Begin VB.Label lbl 
         Caption         =   "This wizard will take you though the steps of maintaining  your Database."
         Height          =   255
         Index           =   4
         Left            =   960
         TabIndex        =   26
         Top             =   1320
         Width           =   5295
      End
      Begin VB.Label Label2 
         Caption         =   "Welcome to the Database Maintenance Wizard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   480
         TabIndex        =   25
         Top             =   480
         Width           =   5295
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   2
      Left            =   120
      TabIndex        =   11
      Top             =   0
      Width           =   7575
      Begin VB.Frame fraTab 
         Caption         =   " Selection Criteria:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4575
         Index           =   0
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   7095
         Begin VB.Frame Frame3 
            BorderStyle     =   0  'None
            Height          =   1935
            Left            =   3600
            TabIndex        =   33
            Top             =   120
            Width           =   3375
            Begin VB.ComboBox cmbOper 
               Height          =   315
               Index           =   0
               Left            =   120
               Style           =   2  'Dropdown List
               TabIndex        =   36
               Top             =   960
               Width           =   3135
            End
            Begin VB.TextBox txtSelVal 
               Height          =   315
               Index           =   0
               Left            =   120
               Locked          =   -1  'True
               TabIndex        =   35
               Top             =   360
               Width           =   3135
            End
            Begin VB.ComboBox CmbVal 
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   34
               Top             =   1560
               Width           =   3135
            End
            Begin VB.Label Label3 
               Caption         =   "To Enter Existing Field Value:"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   39
               Top             =   1320
               Width           =   3135
            End
            Begin VB.Label Label1 
               Caption         =   "Select Operator:"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   38
               Top             =   720
               Width           =   1335
            End
            Begin VB.Label Label2 
               Caption         =   "Selected  Field:"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   37
               Top             =   120
               Width           =   1215
            End
         End
         Begin VB.ListBox lstOneof 
            Height          =   645
            Index           =   0
            Left            =   3720
            TabIndex        =   13
            Top             =   2040
            Width           =   3135
         End
         Begin VB.Frame FraBet 
            BorderStyle     =   0  'None
            Height          =   735
            Index           =   0
            Left            =   3600
            TabIndex        =   20
            Top             =   2040
            Width           =   3375
            Begin VB.OptionButton optLogic 
               Caption         =   "And"
               Height          =   255
               Index           =   0
               Left            =   960
               TabIndex        =   22
               Top             =   0
               Value           =   -1  'True
               Width           =   1335
            End
            Begin VB.ComboBox cmbBet 
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   21
               Top             =   240
               Width           =   3135
            End
         End
         Begin VB.CommandButton cmdremcry 
            Caption         =   "Remove Creteria"
            Height          =   255
            Index           =   0
            Left            =   5400
            TabIndex        =   19
            Top             =   3360
            Width           =   1335
         End
         Begin VB.CommandButton cmdaddcri 
            Caption         =   "Add Criteria"
            Height          =   255
            Index           =   0
            Left            =   3960
            TabIndex        =   18
            Top             =   3360
            Width           =   1335
         End
         Begin VB.ListBox lstCriteria 
            Height          =   840
            Index           =   0
            Left            =   120
            MultiSelect     =   2  'Extended
            TabIndex        =   17
            Top             =   3600
            Width           =   6855
         End
         Begin VB.Frame frabetadd 
            BorderStyle     =   0  'None
            Height          =   615
            Index           =   0
            Left            =   3720
            TabIndex        =   14
            Top             =   2640
            Width           =   3135
            Begin VB.CommandButton cmdoneof 
               Caption         =   "Add"
               Height          =   255
               Index           =   0
               Left            =   360
               TabIndex        =   16
               Top             =   240
               Width           =   1335
            End
            Begin VB.CommandButton cmdrem 
               Caption         =   "Delete"
               Height          =   255
               Index           =   0
               Left            =   1800
               TabIndex        =   15
               Top             =   240
               Width           =   1335
            End
         End
         Begin MSComctlLib.TreeView trvPrdtcs 
            Height          =   3015
            Index           =   0
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   3375
            _ExtentX        =   5953
            _ExtentY        =   5318
            _Version        =   393217
            Style           =   7
            Appearance      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.ListBox lstCritTag 
            Height          =   840
            Left            =   120
            TabIndex        =   41
            Top             =   3600
            Visible         =   0   'False
            Width           =   6855
         End
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   4
      Left            =   0
      TabIndex        =   42
      Top             =   0
      Width           =   7575
      Begin VB.Frame Frame5 
         Caption         =   "Update Statement:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4455
         Left            =   240
         TabIndex        =   45
         Top             =   240
         Width           =   7335
         Begin VB.TextBox txtUpdate 
            BackColor       =   &H80000004&
            ForeColor       =   &H00C00000&
            Height          =   3855
            Left            =   240
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   46
            Top             =   360
            Width           =   6855
         End
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   1
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   7575
      Begin VB.Frame fraTab 
         Caption         =   "Fields To Update"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4575
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   6975
         Begin VB.Frame Frame2 
            BorderStyle     =   0  'None
            Height          =   2655
            Left            =   3360
            TabIndex        =   29
            Top             =   240
            Width           =   3375
            Begin VB.TextBox txtfld 
               Height          =   975
               Left            =   120
               MaxLength       =   256
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   48
               Top             =   1200
               Width           =   3135
            End
            Begin VB.TextBox txtSelVal 
               Height          =   315
               Index           =   1
               Left            =   120
               Locked          =   -1  'True
               TabIndex        =   30
               Top             =   480
               Width           =   3135
            End
            Begin VB.Label Label2 
               Caption         =   "Selected  Field:"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   32
               Top             =   240
               Width           =   1575
            End
            Begin VB.Label Label3 
               Caption         =   "To Enter New  Field Value:"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   31
               Top             =   960
               Width           =   3015
            End
         End
         Begin VB.CommandButton cmdremcry 
            Caption         =   "Remove Field"
            Height          =   255
            Index           =   1
            Left            =   5520
            TabIndex        =   10
            Top             =   3000
            Width           =   1335
         End
         Begin VB.CommandButton cmdaddcri 
            Caption         =   "Add Field"
            Height          =   255
            Index           =   1
            Left            =   4080
            TabIndex        =   9
            Top             =   3000
            Width           =   1335
         End
         Begin VB.ListBox lstCriteria 
            Height          =   1035
            Index           =   1
            Left            =   120
            TabIndex        =   8
            Top             =   3240
            Width           =   6735
         End
         Begin MSComctlLib.TreeView trvPrdtcs 
            Height          =   2895
            Index           =   1
            Left            =   120
            TabIndex        =   23
            Top             =   240
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   5106
            _Version        =   393217
            LabelEdit       =   1
            Style           =   7
            Appearance      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.ListBox lstFld 
            Height          =   1035
            Left            =   120
            TabIndex        =   47
            Top             =   3240
            Visible         =   0   'False
            Width           =   6735
         End
      End
   End
   Begin VB.Frame FraPrdcts 
      BorderStyle     =   0  'None
      Caption         =   "Frame0"
      Height          =   4935
      Index           =   3
      Left            =   120
      TabIndex        =   40
      Top             =   0
      Width           =   7575
      Begin VB.Frame FraNorec 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   4575
         Left            =   120
         TabIndex        =   43
         Top             =   360
         Width           =   7335
         Begin VB.CheckBox cmdchk1 
            ForeColor       =   &H00C00000&
            Height          =   255
            Left            =   5400
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   240
            Width           =   1695
         End
         Begin MSComctlLib.ListView lstVUpdate 
            Height          =   3735
            Left            =   240
            TabIndex        =   44
            Top             =   480
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   6588
            View            =   3
            LabelEdit       =   1
            MultiSelect     =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            Checkboxes      =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   1
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Object.Width           =   88
            EndProperty
         End
      End
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "&Finish"
      Height          =   315
      Index           =   4
      Left            =   6120
      MaskColor       =   &H00000000&
      TabIndex        =   5
      Tag             =   "104"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "&Next >"
      Height          =   315
      Index           =   3
      Left            =   4680
      MaskColor       =   &H00000000&
      TabIndex        =   4
      Tag             =   "103"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "< &Back"
      Height          =   315
      Index           =   2
      Left            =   3600
      MaskColor       =   &H00000000&
      TabIndex        =   3
      Tag             =   "102"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   315
      Index           =   1
      Left            =   2280
      MaskColor       =   &H00000000&
      TabIndex        =   2
      Tag             =   "101"
      Top             =   5040
      Width           =   1092
   End
   Begin VB.CommandButton cmdNav 
      Caption         =   "Help"
      Height          =   315
      Index           =   0
      Left            =   480
      MaskColor       =   &H00000000&
      TabIndex        =   1
      Tag             =   "100"
      Top             =   5040
      Width           =   1092
   End
End
Attribute VB_Name = "frmDBMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer
Dim NextClick As Integer
Dim FraArray() As Integer
Dim mynode As Node
Dim NewQry$, whereQry$, NewFrom$, WhereFrom$, WhereCondt$, tabl$, join1$, join2$, join3$, join4$
Dim updcqry As String
Dim updcsetqry As String
Dim updcdpqry As String
Dim UpdCDSetQry As String
Dim upcdsetqry As String
Dim UpdSetQry As String
Dim UpdCDQry As String
Dim updcdpsetqry   As String
Dim updpqry As String
Dim updpsetqry As String
Dim cmbStat As Boolean
Dim cmbstat1 As Boolean
Dim Loadlist As Boolean
Dim Chk As Boolean
Dim tblName()  As String
Dim PriceQry As String
Private fldtype As String
Dim Simbol As String
Dim TypeRet As String
Dim FldDataTyp() As String

Private Sub cmbBet_DropDown(Index As Integer)

End Sub

'-------------------------------------
'Combo box with Logical Operators
'----------------------------------------
Private Sub cmbOper_click(Index As Integer)
    If cmbOper(Index).ListIndex = 8 Or cmbOper(Index).ListIndex = 9 Then
        FraBet(Index).Visible = True
        lstOneof(Index).Visible = False
        frabetadd(Index).Visible = False
    ElseIf cmbOper(Index).ListIndex = 2 Or cmbOper(Index).ListIndex = 3 Then
        lstOneof(Index).Visible = True
        frabetadd(Index).Visible = True
        FraBet(Index).Visible = False
    Else
        FraBet(Index).Visible = False
        lstOneof(Index).Visible = False
        frabetadd(Index).Visible = False
    End If
    Select Case cmbOper(Index).ListIndex
        Case 0:
           Simbol = "="
        Case 1:
           Simbol = "<>"
        Case 2:
           Simbol = " in"
        Case 3:
           Simbol = "not  in"
        Case 4:
           Simbol = "<"
        Case 5:
           Simbol = "<="
        Case 6:
           Simbol = ">"
        Case 7:
           Simbol = ">="
        Case 8:
           Simbol = "between"
        Case 9:
           Simbol = " not between"
        Case 10:
           Simbol = "Like "
        Case 11:
           Simbol = "not Like"
        Case 12:
           Simbol = "like "
        Case 13:
           Simbol = " not like "
    End Select
    
End Sub

Private Sub CmbVal_DropDown(Index As Integer)

End Sub

Private Sub CmbVal_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        cmdaddcri_Click (Index)
    End If
End Sub

'--------------------------------------------------------------------------
'Filling ListBoxes with Fields for updation,Fields for Selection Criteria
'----------------------------------------------------------------------------
Private Sub cmdaddcri_Click(Index As Integer)
Dim inTxt$, logic$
Dim cmbvalstr1 As String
Dim cmbBetStr1 As String
Dim i%
    
    If txtSelVal(Index).Text = "" Then MsgBox "Select a Field", vbInformation, GetAppTitle: txtSelVal(Index).SetFocus: Exit Sub
    If FraPrdcts(2).enabled = True Then
        If Len(CmbVal(0).Text) <= 0 Then MsgBox "Enter Value for the Selected field", vbInformation, GetAppTitle: CmbVal(0).SetFocus: Exit Sub
    ElseIf FraPrdcts(1).enabled = True Then
        If Len(txtfld.Text) <= 0 Then MsgBox "Enter Value for the Selected field", vbInformation, GetAppTitle: txtfld.SetFocus: Exit Sub
    End If
    If cmbOper(0).ListIndex = 8 Or cmbOper(0).ListIndex = 9 Then
        If cmbBet(0).Text = "" Then MsgBox "Select Enter the second value ", vbInformation, GetAppTitle: cmbBet(0).SetFocus: Exit Sub
    End If
    If optLogic(0).Value = True Then
        logic = " And"
    Else
        logic = " Or"
    End If
    cmbvalstr1 = CmbVal(0).Text
    cmbBetStr1 = cmbBet(0).Text
    If FraPrdcts(2).enabled = True Then
    Select Case cmbOper(0).ListIndex
    Case 0, 1, 2, 3, 4, 5, 6, 7, 8, 9:
        If TypeRet = "s" Then
            cmbvalstr1 = "'" & CmbVal(0).Text & "'"
            cmbBetStr1 = "'" & cmbBet(0).Text & "'"
        End If
    End Select
    End If
    If FraPrdcts(1).enabled = True Then
        lstCriteria(1).AddItem txtSelVal(1).Text + " = " + Trim$(txtfld.Text)
        If TypeRet = "s" Then
           lstFld.AddItem txtSelVal(1).Tag + " = " + "'" + Trim$(txtfld.Text) + "'"
        Else
           lstFld.AddItem txtSelVal(1).Tag + " = " + Trim$(txtfld.Text)
        End If
    ElseIf FraPrdcts(2).enabled = True Then
        Select Case cmbOper(Index).ListIndex
            Case 0:
               lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
               lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
            Case 1:
               lstCriteria(Index).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
               lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
            Case 2:
               If lstCriteria(Index).ListCount >= 0 And lstCriteria(Index).ListIndex >= 0 Then
                    For i = lstCriteria(0).ListCount - 1 To 0 Step -1
                        lstCriteria(0).RemoveItem i
                    Next
                    For i = lstCritTag.ListCount - 1 To 0 Step -1
                        lstCritTag.RemoveItem i
                    Next
               End If
               For i = 0 To lstOneof(0).ListCount - 1
                 inTxt = inTxt + lstOneof(0).List(i) + ","
               Next i
               If inTxt <> "" Then inTxt = mId$(inTxt, 1, Len(inTxt) - 1)
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " (" + inTxt + " )"
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + " (" + inTxt + " )"
            Case 3:
                If lstCriteria(Index).ListCount >= 0 And lstCriteria(Index).ListIndex >= 0 Then
                    For i = 0 To lstCriteria(0).ListCount - 1
                        lstCriteria(0).RemoveItem i
                    Next i
                    For i = 0 To lstCritTag.ListCount - 1
                        lstCritTag.RemoveItem i
                    Next i
                End If
                For i = 0 To lstOneof(0).ListCount - 1
                  inTxt = inTxt + lstOneof(0).List(i) + ","
                Next i
                inTxt = mId$(inTxt, 1, Len(inTxt) - 1)
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " (" + inTxt + " )"
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + " (" + inTxt + " )"
             Case 4:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
             Case 5:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
             Case 6:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
             Case 7:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1
             Case 8:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text + logic + " " + cmbBet(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1 + logic + " " + cmbBetStr1
             Case 9:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text + logic + " " + cmbBet(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + " " + cmbvalstr1 + logic + " " + cmbBetStr1
             Case 10:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + "'%" + cmbvalstr1 + "%'"
             Case 11:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + "'%" + cmbvalstr1 + "%'"
             Case 12:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + "'" + cmbvalstr1 + "%'"
             Case 13:
                lstCriteria(0).AddItem txtSelVal(0).Text + " " + cmbOper(0).Text + " " + CmbVal(0).Text
                lstCritTag.AddItem txtSelVal(0).Tag + " " + Simbol + "'" + cmbvalstr1 + "%'"
         End Select
         Call BuildWhereQry(cmbvalstr1)
  End If
   Loadlist = True
End Sub


'-----------------------------------------------------------
'Checking And Unchecking The Selected Items In the ListBox
'-----------------------------------------------------------
Private Sub cmdchk1_Click()
    Dim i%
If lstVUpdate.ListItems.Count <= 0 Then Exit Sub
If Chk = True Then
    For i = 1 To lstVUpdate.ListItems.Count
        lstVUpdate.ListItems.item(i).checked = True
    Next i
    cmdchk1.Caption = "Uncheck All"
    lstVUpdate.enabled = False
    Chk = False
Else
    For i = 1 To lstVUpdate.ListItems.Count
       lstVUpdate.ListItems.item(i).checked = False
    Next i
    cmdchk1.Caption = "Check All"
    lstVUpdate.enabled = True
    Chk = True
End If
End Sub

'-----------------------------------------------
'Navigating  thrgh Frames
'Creating Update Query And Loading the List Box
'Building the Update Statement
'Executing UPdate Statem
'-----------------------------------------------
Private Sub cmdNav_Click(Index As Integer)
Dim i%, j%
Dim TrvCheck As Boolean
Dim txtSQL$, lstStr$, lstStr1$, UpdFrom$
Dim FldStr$, SelUpdID$
Dim UpdStrArry()
TrvCheck = False
whereQry = ""
'txtUpdate.Text = ""
  If Index = 3 Then '-----Loading List Box with Selected Records
   
    cmdNav(2).enabled = True
    NextClick = NextClick + 1
   
    Select Case NextClick
    Case 3: '
        If lstCritTag.ListCount > 0 Then
            For i = 0 To lstCritTag.ListCount - 1
                whereQry = whereQry + lstCritTag.List(i) + " And "
            Next i
        End If
       
        If lstCriteria(0).ListCount > 0 Then
            whereQry = mId$(whereQry, 1, Len(whereQry) - 4)
            If PriceQry <> "" Then whereQry = whereQry & "" & PriceQry
            WhereFrom = GetFromTable(lstPrdcts.ListIndex, whereQry)
            WhereFrom = mId$(WhereFrom, 1, Len(WhereFrom) - 1)
            Select Case lstPrdcts.ListIndex
            Case 0:
                FldStr = "Supplier.supplier_Id,Supplier.name"
                txtSQL = "SELECT  DISTINCT " & FldStr & " FROM Supplier WHERE " & whereQry & " order by supplier.supplier_id"
            Case 1:
                FldStr = "Contract.contract_id,contract.description "
                WhereCondt = JoinCondtn()
                If WhereCondt <> "" Then
                  txtSQL = "SELECT  DISTINCT " & FldStr & WhereCondt & " WHERE " & whereQry & " order by contract.contract_id"
                Else
                  txtSQL = "SELECT  DISTINCT " & FldStr & " FROM " & WhereFrom & " WHERE " & whereQry & " order by contract.contract_id"
                End If
            Case 2:
                FldStr = "Package_header.package_id,package_header.pckg_description "
                WhereCondt = JoinCondtn()
                If WhereCondt <> "" Then
                    txtSQL = "SELECT  DISTINCT " & FldStr & WhereCondt & " WHERE " & whereQry & " order by package_header.package_id"
                Else
                    txtSQL = "SELECT  DISTINCT " & FldStr & " FROM " & WhereFrom & " WHERE " & whereQry & " order by package_header.package_id"
                End If
            Case 3:
                FldStr = "fit_trip_detail_supplier.Trip_id,trip_header.group_name "
                WhereCondt = JoinCondtn()
                If WhereCondt <> "" Then
                    txtSQL = "SELECT  DISTINCT " & FldStr & WhereCondt & " WHERE " & whereQry & " order by fit_trip_detail_supplier.trip_id"
                Else
                    txtSQL = "SELECT  DISTINCT " & FldStr & " FROM " & WhereFrom & " WHERE " & whereQry & " order by fit_trip_detail_supplier.trip_id"
                End If
            End Select
                If Loadlist = True Then LoadLstAdv (txtSQL) '------Loading List Box
                
        Else
                lstVUpdate.ListItems.clear
                FraNorec.Caption = "0  Record(s) Selected For Updation"
                cmdNav(4).enabled = False
        End If
    Case 4: '---------------------Creating Update Statement--------------------------
        UpdFrom = ""
        updcqry = ""
        updcsetqry = ""
        UpdCDQry = ""
        UpdCDSetQry = ""
        updpqry = ""
        SelUpdID = ""
        updpsetqry = ""
        For i = 1 To lstVUpdate.ListItems.Count
            If lstVUpdate.ListItems(i).checked = True Then
                SelUpdID = SelUpdID & lstVUpdate.ListItems(i).subItems(1) & ","
            End If
        Next i
        If SelUpdID <> "" Then
            SelUpdID = mId$(SelUpdID, 1, Len(SelUpdID) - 1)
            Select Case lstPrdcts.ListIndex
            Case 0:
                SelUpdID = " AND Supplier.Supplier_ID IN (  " & SelUpdID & " ) "
            Case 1:
                SelUpdID = " AND Contract.Contract_ID IN ( " & SelUpdID & " ) "
            Case 2:
                SelUpdID = " AND Package.Package_ID  IN ( " & SelUpdID & " ) "
            Case 3:
                SelUpdID = " AND fit_trip_detail_supplier.Trip_ID IN ( " & SelUpdID & " ) "
            End Select
        Else
            SelUpdID = ""
        End If
        If cmdchk1.Value = 1 Then SelUpdID = ""
        txtSQL = ""
        txtUpdate.Text = ""
        NewQry = ""
        If lstFld.ListCount > 0 And lstVUpdate.ListItems.Count > 0 Then
            For i = 0 To lstFld.ListCount - 1
                NewQry = NewQry & lstFld.List(i) & ","
                UpdFrom = Split(lstFld.List(0), ".")(0)
            Next i
            If NewQry <> "" Then NewQry = mId$(NewQry, 1, Len(NewQry) - 1)
            If lstCritTag.ListCount > 0 Then
               For i = 0 To lstCritTag.ListCount - 1
                   whereQry = whereQry + lstCritTag.List(i) + " And "
               Next i
            End If
            If lstCriteria(0).ListCount > 0 Then
                whereQry = mId$(whereQry, 1, Len(whereQry) - 4)
                If PriceQry <> "" Then whereQry = whereQry & "" & PriceQry
                WhereFrom = GetFromTable(lstPrdcts.ListIndex, NewQry)
                WhereFrom = mId$(WhereFrom, 1, Len(WhereFrom) - 1)
                txtSQL = ""
                Select Case lstPrdcts.ListIndex
                Case 0:
                    txtSQL = "UPDATE Supplier SET " & NewQry & " " & " WHERE " & whereQry & " " & SelUpdID
                Case 1:
                    Call MultiTablQry
                    txtSQL = ""
                    If join1 <> "" Then txtSQL = join1 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf    'updcqry & " " & updcsetqry & " " & WhereCondt & " WHERE " & whereQry & vbCrLf
                    Dim rep$
                    rep = Replace(whereQry, "Contract_Price", "Contract_detail")
                    If join2 <> "" Then txtSQL = txtSQL & join2 & " WHERE " & rep & " " & SelUpdID & vbCrLf & vbCrLf  'txtSQL & " " & UpdCDQry & " " & UpdCDSetQry & " " & WhereCondt & " WHERE " & whereQry & vbCrLf
                    If join3 <> "" Then txtSQL = txtSQL & join3 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf 'txtSQL & "" & updpqry & " " & updpsetqry & " " & WhereCondt & " WHERE " & whereQry
                    If join4 <> "" Then txtSQL = txtSQL & join4 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf
                Case 2:
                     Call MultiTablQry
                     txtSQL = ""
                     If join1 <> "" Then txtSQL = join1 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf
                     If join2 <> "" Then txtSQL = txtSQL & join2 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf
                     If join3 <> "" Then txtSQL = txtSQL & join3 & " WHERE " & whereQry & " " & SelUpdID & vbCrLf & vbCrLf
                Case 3:
                     txtSQL = "UPDATE Fit_Trip_Detail_Supplier SET " & NewQry & " " & " WHERE " & whereQry & " " & SelUpdID
                End Select
                txtUpdate.Text = ""
                txtUpdate.Text = txtSQL
            End If
        Else
            txtUpdate.Text = ""
        End If
    End Select
    If NextClick < (UBound(FraArray()) - 1) Then
       FraPrdcts(FraArray(NextClick)).enabled = True
       FraPrdcts(FraArray(NextClick)).ZOrder 0
       For i = 0 To FraPrdcts.Count - 1
       If i <> FraArray(NextClick) Then FraPrdcts(i).enabled = False
       Next i
    Else
       FraPrdcts(FraArray(NextClick)).enabled = True
       
       FraPrdcts(FraArray(NextClick)).ZOrder 0
       cmdNav(3).enabled = False
       cmdNav(2).enabled = True
       For i = 0 To FraPrdcts.Count - 1
          If i <> FraArray(NextClick) Then FraPrdcts(i).enabled = False
       Next i
    End If
    ElseIf Index = 2 Then '--BACK Button
    On Error Resume Next
       NextClick = NextClick - 1
      ' cmdNav(4).Enabled = True
    If NextClick > 0 Then
       FraPrdcts(FraArray(NextClick)).enabled = True
       FraPrdcts(FraArray(NextClick)).ZOrder 0
       cmdNav(3).enabled = True
        For i = 0 To FraPrdcts.Count - 1
        If i <> FraArray(NextClick) Then FraPrdcts(i).enabled = False
        Next i
    Else
    If NextClick >= 0 Then FraPrdcts(FraArray(NextClick)).enabled = True: FraPrdcts(FraArray(NextClick)).ZOrder 0
       cmdNav(2).enabled = False
       cmdNav(3).enabled = True
       For i = 0 To FraPrdcts.Count - 1
        If i <> FraArray(NextClick) Then FraPrdcts(i).enabled = False
       Next i
    End If
    ElseIf Index = 1 Then
    NextClick = 0
    Unload Me
    ElseIf Index = 4 Then '-----------------Executing Update Statements------------------'
        ReDim UpdStrArry(0)
        Select Case lstPrdcts.ListIndex
        Case 0:
            ReDim UpdStrArry(1)
            UpdStrArry(1) = Trim$(txtUpdate.Text)
        Case 1:
            ReDim UpdStrArry(3)
            j = 0
            For i = 0 To 6
                On Error Resume Next
                If Split(txtUpdate.Text, vbCrLf)(i) <> "" Then
                    j = j + 1
                    UpdStrArry(j) = Split(txtUpdate.Text, vbCrLf)(i)
                End If
            Next i
        Case 2:
            ReDim UpdStrArry(2)
            j = 0
            For i = 0 To 4
                If Split(txtUpdate.Text, vbCrLf)(i) <> "" Then
                j = j + 1
                On Error Resume Next
                UpdStrArry(j) = Split(txtUpdate.Text, vbCrLf)(i)
            End If
            Next i
        Case 3:
           ReDim UpdStrArry(1)
           UpdStrArry(1) = Trim$(txtUpdate.Text)
        End Select
'------Execution--------------
      gDB.BeginTrans
        For i = 1 To UBound(UpdStrArry())
            If UpdStrArry(i) <> "" Then
                txtSQL = ""
                txtSQL = UpdStrArry(i)
                If ATTEMPT(0, TRANSACTION, txtSQL, False) < 0 Then
                    gDB.RollbackTrans
                Exit Sub
                End If
            End If
        Next i
       gDB.CommitTrans
       Call MsgBox("Selected Records has been successfully Updated.", vbExclamation, GetAppTitle)
       cmdNav(4).enabled = False
    End If
    
    
End Sub

Private Sub FillFraAray(ByVal LIndex As Integer)
'---------------------------------------------------------------
'this SubRoutine Fills Frames for Navigation Into  FraArray
'it is called by the Lstprdcts_Click Event by Passing Listindex
'-----------------------------------------------------------------
    Select Case LIndex
    Case 0, 1, 2, 3:
        ReDim FraArray(5)
        FraArray(0) = 0
        FraArray(1) = 1
        FraArray(2) = 2
        FraArray(3) = 3
        FraArray(4) = 4
    End Select
End Sub
Private Sub cmdoneof_Click(Index As Integer)
    If CmbVal(0).Text = "" Then Exit Sub
    lstOneof(0).AddItem CmbVal(Index).Text
End Sub

Private Sub cmdrem_Click(Index As Integer)
    If lstOneof(0).ListIndex >= 0 Then
        lstOneof(0).RemoveItem lstOneof(Index).ListIndex
    End If
End Sub

Private Sub cmdremcry_Click(Index As Integer)
Dim i%
If lstCriteria(Index).selCount = 0 Then Exit Sub
    If lstCriteria(Index).ListCount > 0 Then
       If Index = 0 Then
            If lstCriteria(Index).ListIndex = -1 Then
               For i = lstFld.ListCount - 1 To 0 Step -1
                    lstFld.RemoveItem i
               Next i
            Else
               lstCritTag.RemoveItem Val(lstCriteria(Index).ListIndex)
            End If
       Else
            If lstCriteria(1).ListIndex = -1 Then
               For i = lstFld.ListCount - 1 To 0 Step -1
                    lstFld.RemoveItem i
               Next i
            Else
                lstFld.RemoveItem Val(lstCriteria(1).ListIndex)
            End If
       End If
       If lstCriteria(Index).ListIndex <> -1 Then
            lstCriteria(Index).RemoveItem lstCriteria(Index).ListIndex
       Else
            lstCriteria(Index).RemoveItem 0
       End If
      Loadlist = True
   End If
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim rcds As Integer
Dim i As Integer
    lstPrdcts.AddItem "Supplier", 0
    lstPrdcts.AddItem "Contract", 1
    lstPrdcts.AddItem "Package", 2
   'lstPrdcts.AddItem "Reservation Items", 3
    lstPrdcts.selected(0) = True
    
    FraPrdcts(0).ZOrder 0
    cmdNav(4).enabled = False
    For i = 0 To 4
        FraPrdcts(i).ZOrder 1
    Next i
    cmdchk1.Caption = "Check All"
    Chk = True
    FraBet(0).Visible = False
    fraTab(1).ZOrder 0
    fraTab(0).ZOrder 1
    cmbOper(0).AddItem "is equal to"
    cmbOper(0).AddItem "is not equal to"
    cmbOper(0).AddItem "is one of"
    cmbOper(0).AddItem "is not one of"
    cmbOper(0).AddItem "is less than"
    cmbOper(0).AddItem "is less than or equal to"
    cmbOper(0).AddItem "is greater than"
    cmbOper(0).AddItem "is greater than or equal to"
    cmbOper(0).AddItem "is between"
    cmbOper(0).AddItem "is not between"
    cmbOper(0).AddItem "is like"
    cmbOper(0).AddItem "is not like"
    cmbOper(0).AddItem "starts with"
    cmbOper(0).AddItem "does not Start with"
    lstOneof(0).Visible = False
    frabetadd(0).Visible = False
    cmbOper(0).ListIndex = 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Call cmdNav_Click(1)
End Sub

Private Sub lstCriteria_Click(Index As Integer)
  If Index = 0 Then lstCritTag_Click
  If Index = 1 Then lstFld_Click
End Sub

Private Sub lstCritTag_Click()
 If lstCritTag.ListIndex >= 0 Then lstCritTag.selected(lstCritTag.ListIndex) = True
End Sub

Private Sub lstFld_Click()
If lstFld.ListIndex >= 0 Then lstFld.selected(lstFld.ListIndex) = True
End Sub

'-------------------------------------------------
'Filling ListBox with Products
'-----------------------------------------------------
Private Sub lstPrdcts_Click()
    lstVUpdate.ColumnHeaders.clear
    If lstPrdcts.ListIndex = 0 Then
        lstVUpdate.ColumnHeaders.Add , , , 300
        lstVUpdate.ColumnHeaders.Add , , "Supplier ID", 1200
    ElseIf lstPrdcts.ListIndex = 1 Then
        lstVUpdate.ColumnHeaders.Add , , , 300
        lstVUpdate.ColumnHeaders.Add , , "Contract ID", 1200
    ElseIf lstPrdcts.ListIndex = 2 Then
        lstVUpdate.ColumnHeaders.Add , , , 300
        lstVUpdate.ColumnHeaders.Add , , "Package ID", 1200
  '  Else
       ' lstVUpdate.ColumnHeaders.Add , , , 300
       ' lstVUpdate.ColumnHeaders.Add , , "Reservation No", 1200
    End If
    Call FillFraAray(0)
    lstVUpdate.ColumnHeaders.Add , , "Description", 7000
    lstVUpdate.ColumnHeaders(1).width = 300
    Call FillTreeView(lstPrdcts.ListIndex, 0)
    Call FillTreeView(lstPrdcts.ListIndex, 1)
    txtSelVal(0).Text = ""
    txtSelVal(1).Text = ""
    CmbVal(0).clear
    txtfld.Text = ""
    txtUpdate.Text = ""
    lstCritTag.clear
    lstCriteria(0).clear
    lstFld.clear
    lstCriteria(1).clear
End Sub
'---------------------------------------------------------------------------------------
'this Function Gives The Data_Type Column ID for the Selected Table
'Returns the Column ID as Long
'------------------------------------------------------------------------------------------
Private Function RetColID(ByVal tablname As String) As Long
    Dim txtSQL$
    On Error Resume Next
    txtSQL = "USE master SELECT OBJECT_ID('" & gDBName & ".." & tablname & "') as Obid"
    If ATTEMPT(4, QUERY, txtSQL, False) > 0 Then
        RetColID = RECSET(4)("obid")
    End If
End Function

Private Sub lstVUpdate_ItemCheck(ByVal item As MSComctlLib.ListItem)
  If item.checked = True Then
    item.selected = True
  Else
    item.selected = False
  End If
End Sub

'-------------------------------------------------------------------------------
'Checking For the Data Type Of the Field that we select On TreeView
' Also Adding the Selected FIeld to the TextBox
'--------------------------------------------------------------------------------
Private Sub trvPrdtcs_NodeClick(Index As Integer, ByVal Node As MSComctlLib.Node)
Dim txtSQL$, ColValue$, tablname$
Dim COL_ID As Long
Dim i%

 i = 0
 If trvPrdtcs(Index).SelectedItem.children > 0 Then Exit Sub
 If Index = 1 Then NewQry = "": WhereCondt = "": whereQry = ""
 On Error GoTo l:
'  ColValue = IIf(Node.Parent.key = "Costing", "Contract_detail", IIf(Node.Parent.key = "Pricing", "Contract_price", "Contract"))
  If lstPrdcts.ListIndex <> 1 Then
    tablname = Node.Parent.Key
    COL_ID = RetColID(Node.Parent.Key)
  Else
    ColValue = IIf(Node.Parent.Key = "Costing", "Contract_detail", IIf(Node.Parent.Key = "Pricing", "Contract_price", IIf(Node.Parent.Key = "Contract_Detail", "Contract_detail", "Contract")))
    tablname = ColValue
    COL_ID = RetColID(ColValue)
  End If
  txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as SupCol,data_type FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME ='" & tablname & "'"
  If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
   ReDim FldDataTyp(RECSET(0).RecordCount + 1, RECSET(0).RecordCount + 1)
    Do Until RECSET(0).EOF
    i = i + 1
        FldDataTyp(i, 0) = RECSET(0)("supcol")
        FldDataTyp(i, 1) = RECSET(0)("data_type")
    RECSET(0).MoveNext
    Loop
  End If
    TypeRet = ""
    txtSelVal(Index).Text = ""
    CmbVal(0).clear
    cmbBet(0).clear
    cmbStat = False
    cmbstat1 = False
    On Error Resume Next
If lstPrdcts.ListIndex <> 1 Then
    If Index = 1 Then
        txtSelVal(1).Text = trvPrdtcs(1).SelectedItem.Text
        txtSelVal(1).Tag = trvPrdtcs(1).SelectedItem.Parent.Key + "." + mId$(trvPrdtcs(1).SelectedItem.Key, 3, Len(trvPrdtcs(1).SelectedItem.Key))
        TypeRet = FindDataTyp(mId$(trvPrdtcs(1).SelectedItem.Key, 3, Len(trvPrdtcs(1).SelectedItem.Key)), 1)
    Else
        txtSelVal(0).Text = trvPrdtcs(0).SelectedItem.Text
        txtSelVal(0).Tag = trvPrdtcs(0).SelectedItem.Parent.Key + "." + mId$(trvPrdtcs(0).SelectedItem.Key, 3, Len(trvPrdtcs(0).SelectedItem.Key))
        TypeRet = FindDataTyp(mId$(trvPrdtcs(0).SelectedItem.Key, 3, Len(trvPrdtcs(0).SelectedItem.Key)), 0)
    End If
Else
    If Index = 1 Then
        txtSelVal(1).Text = trvPrdtcs(1).SelectedItem.Text
        If trvPrdtcs(1).SelectedItem.Parent.Key = "Contract" Then
            txtSelVal(1).Tag = trvPrdtcs(1).SelectedItem.Parent.Key + "." + mId$(trvPrdtcs(1).SelectedItem.Key, 3, Len(trvPrdtcs(1).SelectedItem.Key))
            TypeRet = FindDataTyp(mId$(trvPrdtcs(1).SelectedItem.Key, 3, Len(trvPrdtcs(1).SelectedItem.Key)), 1)
        Else
            txtSelVal(1).Tag = trvPrdtcs(1).SelectedItem.Key
            TypeRet = FindDataTyp(Split(trvPrdtcs(1).SelectedItem.Key, ".")(1), 1)
        End If
    
        'TypeRet = FindDataTyp(Split(trvPrdtcs(1).SelectedItem.key, ".")(1), 1)
    Else
        txtSelVal(0).Text = trvPrdtcs(0).SelectedItem.Text
        If trvPrdtcs(0).SelectedItem.Parent.Key = "Contract" Then
            txtSelVal(0).Tag = trvPrdtcs(0).SelectedItem.Parent.Key + "." + mId$(trvPrdtcs(0).SelectedItem.Key, 3, Len(trvPrdtcs(0).SelectedItem.Key))
            TypeRet = FindDataTyp(mId$(trvPrdtcs(0).SelectedItem.Key, 3, Len(trvPrdtcs(0).SelectedItem.Key)), 0)
        Else
            txtSelVal(0).Tag = trvPrdtcs(0).SelectedItem.Key
            TypeRet = FindDataTyp(Split(trvPrdtcs(0).SelectedItem.Key, ".")(1), 0)
        End If
       ' TypeRet = FindDataTyp(Split(trvPrdtcs(0).SelectedItem.key, ".")(1), 0)
    End If
End If
l: End Sub

Private Sub txtfld_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = 13 Then cmdaddcri_Click (1)
End Sub

Private Sub txtSelVal_Change(Index As Integer)
   cmbStat = True
   cmbstat1 = True
End Sub

'---------------------------------------------------------------------------------------
'this Function is For Finding the Data Type Of the Field That You have Selected
'it is called by the trvPrdcts_NodeClick Event by Passing Field,TreeView indecs
'Function Returns a String Of Data Type
'------------------------------------------------------------------------------------------
Function FindDataTyp(ByVal fld As String, ByVal indecs) As String
Dim i%
  If lstPrdcts.ListIndex <> 1 Then
    For i = 1 To UBound(FldDataTyp()) - 1
        If StrComp(mId$(trvPrdtcs(indecs).SelectedItem.Key, 3, Len(trvPrdtcs(indecs).SelectedItem.Key)), FldDataTyp(i, 0)) = 0 Then Exit For
    Next i
  Else
    For i = 1 To UBound(FldDataTyp()) - 1
       If StrComp(fld, FldDataTyp(i, 0)) = 0 Then Exit For
    Next i
  End If
    Select Case mId$(FldDataTyp(i, 1), 1, 2)
    Case "va", "ch", "te", "da":
        fldtype = "s"
    Case "sm", "in", "ti", "bi", "mo", "fl", "re", "de", "nu":
        fldtype = "i"
    Case Else
    End Select
    FindDataTyp = fldtype
End Function

'---------------------------------------------------------------------------------------
'this Subroutine Fills TreeView that displays the Field Names(trvprdcts(0),trvprdcts(0))
'it is called by the lstprdcts_Click Event by Passing listindex,TreeView indecs
'------------------------------------------------------------------------------------------
Private Sub FillTreeView(ByVal lstIndex, ByVal indecs)
Dim txtSQL$
Dim rcds As Integer
Dim i As Integer
Dim j As Integer
Dim oldrcs As Integer
Dim COL_ID As Long

     Select Case lstPrdcts.ListIndex
    ' COL_ID = 0
    Case 0:   '------------------------------------ Supplier
        trvPrdtcs(indecs).Nodes.clear
        COL_ID = RetColID("Supplier")
        txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as SupCol,data_type FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'supplier'"
        rcds = ATTEMPT(0, QUERY, txtSQL, False)
        If rcds > 0 Then
        Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Supplier", "Supplier")
        mynode.Expanded = True
        i = 10
        Do Until RECSET(0).EOF
          i = i + 1
          If indecs = 1 And i = 11 Then GoTo n:
            Set mynode = trvPrdtcs(indecs).Nodes.Add("Supplier", tvwChild, i & RECSET(0)("supcol"), Replace(RECSET(0)("supcol"), "_", " "))
            mynode.Expanded = False
n:          RECSET(0).MoveNext
        Loop
        End If
    Case 1: '----------------------------------Contracts
        COL_ID = RetColID("Contract")
        trvPrdtcs(indecs).Nodes.clear
        txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as ContractCol FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Contract'"
        rcds = ATTEMPT(0, QUERY, txtSQL, False)
        If rcds > 0 Then
         Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Contract", "Contract")
         mynode.Expanded = True
         i = 10
            Do Until RECSET(0).EOF
            i = i + 1
            If indecs = 1 And i = 11 Then GoTo u:
             If vb6IsNull(RECSET(0)("contractcol")) = False Then
                 Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract", tvwChild, i & RECSET(0)("ContractCol"), Replace(RECSET(0)("ContractCol"), "_", " "))
                 mynode.checked = True
             End If
u:           RECSET(0).MoveNext
            Loop
        End If
        Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Contract_Detail", "Contract Detail")
        mynode.Expanded = True
        If indecs = 0 Then Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.Contract_id", "Contract ID")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.supplier_id", "Supplier ID")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.guest_config_id", "Guest Configuration")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.room_type_id", "Category 1")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.code1", "Category 2")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.price_desc", "Price Description")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Contract_detail.min_config", "Minimum Configuration")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Costing", "Costing")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.max_config", "Maximum Configuration")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.required", "Required")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.Start_Date", "Start Date")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.end_Date", "End Date")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.cost", "Cost")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.price_quantity", "Price Quantity")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.wkend_def", "Wkend Definition")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.wkend_cost", "Wkend Cost")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.consecutive", "Consecutive")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.free_code", "Free Code")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.pool_code", "Pool Code")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.comments", "Comments")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.season No", "Season No")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.voucher", "Voucher")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.max_child_age", "Maximum Child Age")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.days_of_week", "Days Of Week")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.rate_type", "Rate Type")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.comments2", "Comments2")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.tax", "Tax")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.gst_net", "Gst Net")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.wkend_tax", "Wkend Tax")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Costing", tvwChild, "Contract_detail.wkend_gst", "Wkend GSt")
        
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Contract_Detail", tvwChild, "Pricing", "Pricing")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.sale_code", "Sale Code")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.Sale_curr", "Sale Currency")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.price", "Price")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.non_commission", "Non Commission")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.gst", "Gst")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.wkend_price", "Wkend Price")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.wkend_non_comm", "Wkend NonCommission")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.wkend_gst", "Wkend Gst")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.extend_price", "Extend Price")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.extend_gst", "Extend Gst")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.markup", "Markup")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.min_comm", "Minimum Commission")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.max_comm", "Maximum Commission")
        Set mynode = trvPrdtcs(indecs).Nodes.Add("Pricing", tvwChild, "Contract_Price.exchange", "Exchange")
    Case 2:
        COL_ID = RetColID("Package_header")
        trvPrdtcs(indecs).Nodes.clear
        txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as PackCol FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Package_header'"
        rcds = ATTEMPT(0, QUERY, txtSQL, False)
        If rcds > 0 Then
        Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Package_Header", "Package Header")
        mynode.Expanded = True
        i = 20
        Do Until RECSET(0).EOF
        i = i + 1
        If indecs = 1 And i = 21 Then GoTo p:
        If vb6IsNull(RECSET(0)("Packcol")) = False Then
            Set mynode = trvPrdtcs(indecs).Nodes.Add("Package_Header", tvwChild, i & RECSET(0)("PackCol"), Replace(RECSET(0)("PackCol"), "_", " "))
            mynode.checked = True
        End If
p:      RECSET(0).MoveNext
        Loop
        End If
        COL_ID = RetColID("Package_detail_supplier")
        txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as PacksupCol FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Package_detail_supplier'"
        rcds = ATTEMPT(2, QUERY, txtSQL, False)
        If rcds > 0 Then
            Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Package_Detail_Supplier", "package DetailSupplier")
            mynode.Expanded = True
            i = 40
            Do Until RECSET(2).EOF
                i = i + 1
                If indecs = 1 And i = 41 Then GoTo q:
                If vb6IsNull(RECSET(2)("Packsupcol")) = False Then
                    Set mynode = trvPrdtcs(indecs).Nodes.Add("Package_Detail_Supplier", tvwChild, i & RECSET(2)("PacksupCol"), Replace(RECSET(2)("PacksupCol"), "_", " "))
                    mynode.checked = True
                End If
q:            RECSET(2).MoveNext
            Loop
        End If
        COL_ID = RetColID("Package_price")
        txtSQL = "USE " & gDBName & " SET NOCOUNT OFF SELECT COL_NAME(" & COL_ID & ", ORDINAL_POSITION) as PackPriceCol FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Package_price'"
        rcds = ATTEMPT(3, QUERY, txtSQL, False)
        If rcds > 0 Then
            Set mynode = trvPrdtcs(indecs).Nodes.Add(, , "Package_Price", "Package Price")
            mynode.Expanded = True
            i = 70
            Do Until RECSET(3).EOF
                i = i + 1
                If indecs = 1 And i = 71 Then GoTo r:
                If vb6IsNull(RECSET(3)("PackPricecol")) = False Then
                    Set mynode = trvPrdtcs(indecs).Nodes.Add("Package_Price", tvwChild, i & RECSET(3)("PackpriceCol"), Replace(RECSET(3)("PackpriceCol"), "_", " "))
                    mynode.checked = True
                End If
r:           RECSET(3).MoveNext
            Loop
        End If
    End Select
    Call FldName(indecs)
End Sub

'----------------------------------------------------------------------------------------------------
'this is General Function For Finding the Tables that You have Selected  For Updation
'it is called by the cmdNav_Click Event by Passing Listindex,Selection Criteria
'Fuction Returns a String Of Selected Table Names
'----------------------------------------------------------------------------------------------------
Function GetFromTable(ByVal LIndex As Integer, ByVal criteria As String) As String
Dim i%
tabl = ""
    Select Case LIndex
    Case 0:
        ReDim tblName(1)
        tblName(0) = "supplier,"
        GetFromTable = tblName(0)
    Case 1:
        ReDim tblName(1)
        tblName(0) = "Contract"
        If InStr(1, criteria, "Contract_detail") > 0 Then
        ReDim Preserve tblName(UBound(tblName()) + 1)
            tblName(UBound(tblName()) - 1) = "Contract_detail"
        End If
        If InStr(1, criteria, "Contract_Price") > 0 Then
        ReDim Preserve tblName(UBound(tblName()) + 1)
            tblName(UBound(tblName()) - 1) = "Contract_price"
        End If
        For i = 0 To UBound(tblName()) - 1
            If tblName(i) <> "" Then
                tabl = tabl & tblName(i) & ","
            End If
        Next i
        GetFromTable = tabl
    Case 2:
        ReDim tblName(1)
        tblName(0) = "Package_header"
        If InStr(1, criteria, "Package_Detail_Supplier") > 0 Then
        ReDim Preserve tblName(UBound(tblName()) + 1)
            tblName(UBound(tblName()) - 1) = "package_detail_supplier"
        End If
        If InStr(1, criteria, "Package_Price") > 0 Then
        ReDim Preserve tblName(UBound(tblName()) + 1)
            tblName(UBound(tblName()) - 1) = "package_price"
        End If
        For i = 0 To UBound(tblName()) - 1
            If tblName(i) <> "" Then
                tabl = tabl & tblName(i) & ","
            End If
        Next i
        GetFromTable = tabl
    Case 3:
        ReDim tblName(1)
        tblName(0) = "fit_trip_detail_supplier"
        tabl = tblName(0) & ","
        GetFromTable = tabl
    End Select
End Function

'-----------------------------------------------------------------------------------------
'this SubRoutine Loads the ListBox With Records that user is going to Update.
'This is Called By cmdNav_Click event by passing the Query String
'------------------------------------------------------------------------------------------
Private Sub LoadLstAdv(ByVal txtSQL As String)
Dim i%
i = 0
    lstVUpdate.ListItems.clear
    lstVUpdate.Visible = False
    SetMousePointer vb6Hourglass
    If ATTEMPT(0, QUERY, txtSQL, False) > 0 Then
    FraNorec.Caption = RECSET(0).RecordCount & " Record(s) Selected For Updation"
        Do Until RECSET(0).EOF
            lstVUpdate.ListItems.Add , "a" & RECSET(0).Fields(0)
            lstVUpdate.ListItems(lstVUpdate.ListItems.Count).subItems(1) = Trim$(RECSET(0).Fields(0))
            lstVUpdate.ListItems(lstVUpdate.ListItems.Count).subItems(2) = Trim$(RECSET(0).Fields(1))
            RECSET(0).MoveNext
        Loop
    cmdNav(4).enabled = True
    Else
        FraNorec.Caption = "0 Record(s) Selected For Updation"
        lstVUpdate.ListItems.clear
    
    End If
    SetMousePointer vb6Default
    lstVUpdate.Visible = True
    Loadlist = False
    
End Sub

'---------------------------------------------------------------------------------------
'this Function is For the Join Condition that we Use for the Update Query
'it is called by the cmdNac_Click Event
'Function returns a String Of Join Condition
'------------------------------------------------------------------------------------------
Function JoinCondtn() As String
Dim i%
Dim join$
    Select Case lstPrdcts.ListIndex
        Case 0:
        Case 1:
           If InStr(1, tabl, "detail") Then
                join = "FROM Contract  INNER JOIN Contract_detail ON (Contract.contract_id=Contract_detail.contract_id)"
                If InStr(1, tabl, "Contract_price") Then
                    join = ""
                    join = " FROM Contract  INNER JOIN Contract_detail ON (Contract.contract_id=Contract_detail.contract_id) INNER JOIN Contract_price ON(contract_detail.contract_id = contract_price.contract_id AND" & _
                        " contract_detail.supplier_id = contract_price.supplier_id AND contract_detail.guest_config_id = contract_price.guest_config_id AND contract_detail.room_type_id = contract_price.room_type_id AND" & _
                        " contract_detail.code1 = contract_price.code1 AND  contract_detail.min_config = contract_price.min_config AND  contract_detail.price_desc = contract_price.price_desc AND contract_detail.start_date <= contract_price.start_date AND contract_detail.end_date >= contract_price.start_date)"
                End If
            ElseIf InStr(1, tabl, "price") Then
                join = " FROM Contract  INNER JOIN Contract_Price ON (Contract.contract_id=Contract_price.contract_id)"
            ElseIf InStr(1, tabl, "Contract") Then
                join = "FROM Contract"
            End If
        Case 2:
            If InStr(1, tabl, "supplier") Then
                join = ""
                join = "FROM Package_header  INNER JOIN Package_detail_Supplier ON (package_header.package_id=Package_detail_Supplier.Package_id)"
            If InStr(1, tabl, "price") Then
                join = ""
                join = " FROM Package_header  INNER JOIN Package_detail_Supplier ON (package_header.package_id=Package_detail_Supplier.Package_id) INNER JOIN Package_Price ON (package_header.package_id=Package_Price.Package_id)"
            End If
            ElseIf InStr(1, tabl, "Packge_Price") Then
                join = " FROM Package_header  INNER JOIN Package_Price ON (package_header.package_id=Package_Price.Package_id)"
            End If
       Case 3:
             If InStr(1, tabl, "supplier") Then
                join = ""
                join = "FROM fit_trip_detail_supplier INNER JOIN trip_header ON(fit_trip_detail_supplier.trip_id=trip_header.trip_id) "
             End If
    End Select
    JoinCondtn = join
   
End Function

'---------------------------------------------------------------------------------------
'this SubRoutine is For Changing the Field Names On TreeView According To User Choice
'it is called by the Function FillTreeView  By Passing TreeView indecs
'------------------------------------------------------------------------------------------
Private Sub FldName(indecs)
    Select Case lstPrdcts.ListIndex
    Case 0:
     If indecs = 0 Then
        trvPrdtcs(indecs).Nodes(2).Text = "Supplier ID"
        trvPrdtcs(indecs).Nodes(3).Text = "Name"
        trvPrdtcs(indecs).Nodes(4).Text = "City ID"
        trvPrdtcs(indecs).Nodes(5).Text = "Address 1"
        trvPrdtcs(indecs).Nodes(6).Text = "Address 2"
        trvPrdtcs(indecs).Nodes(7).Text = "Address 3"
        trvPrdtcs(indecs).Nodes(8).Text = "Address 4"
        trvPrdtcs(indecs).Nodes(9).Text = "Phone 1"
        trvPrdtcs(indecs).Nodes(10).Text = "Phone 2"
        trvPrdtcs(indecs).Nodes(11).Text = "Fax"
        trvPrdtcs(indecs).Nodes(12).Text = "Email"
        trvPrdtcs(indecs).Nodes(13).Text = "General Manager"
        trvPrdtcs(indecs).Nodes(14).Text = "General Title"
        trvPrdtcs(indecs).Nodes(15).Text = "General Email"
        trvPrdtcs(indecs).Nodes(16).Text = "General Phone"
        trvPrdtcs(indecs).Nodes(17).Text = "General Fax"
        trvPrdtcs(indecs).Nodes(18).Text = "Sales Manager"
        trvPrdtcs(indecs).Nodes(19).Text = "Sales Title"
        trvPrdtcs(indecs).Nodes(20).Text = "Sales Email"
        trvPrdtcs(indecs).Nodes(21).Text = "Sales Phone"
        trvPrdtcs(indecs).Nodes(22).Text = "Sales Fax"
        trvPrdtcs(indecs).Nodes(23).Text = "Reservation Manager"
        trvPrdtcs(indecs).Nodes(24).Text = "Reservation Title"
        trvPrdtcs(indecs).Nodes(25).Text = "Reservation Email"
        trvPrdtcs(indecs).Nodes(26).Text = "Reservation Manager"
        trvPrdtcs(indecs).Nodes(27).Text = "Reservation Phone 1"
        trvPrdtcs(indecs).Nodes(28).Text = "Accounts Manager"
        trvPrdtcs(indecs).Nodes(29).Text = "Accounts Title"
        trvPrdtcs(indecs).Nodes(30).Text = "Accounts Email"
        trvPrdtcs(indecs).Nodes(31).Text = "Accounts Phone"
        trvPrdtcs(indecs).Nodes(32).Text = "Accounts Fax"
        trvPrdtcs(indecs).Nodes(33).Text = "Group Manager"
        trvPrdtcs(indecs).Nodes(34).Text = "Group Title"
        trvPrdtcs(indecs).Nodes(35).Text = "Group Email"
        trvPrdtcs(indecs).Nodes(36).Text = "Group Phone"
        trvPrdtcs(indecs).Nodes(37).Text = "Group Fax"
        trvPrdtcs(indecs).Nodes(38).Text = "Local Contact"
        trvPrdtcs(indecs).Nodes(39).Text = "Local Contact Name"
        trvPrdtcs(indecs).Nodes(40).Text = "Comments"
        trvPrdtcs(indecs).Nodes(41).Text = "Web Page"
        trvPrdtcs(indecs).Nodes(42).Text = "Third Party ID"
        trvPrdtcs(indecs).Nodes(43).Text = "Third Party Voucher"
        trvPrdtcs(indecs).Nodes(44).Text = "Third Party Billing"
        trvPrdtcs(indecs).Nodes(45).Text = "Third Party Correspondence"
        trvPrdtcs(indecs).Nodes(46).Text = "Bill Contact"
        trvPrdtcs(indecs).Nodes(47).Text = "Bill Name"
        trvPrdtcs(indecs).Nodes(48).Text = "Bill Address 1"
        trvPrdtcs(indecs).Nodes(49).Text = "Bill Address 2"
        trvPrdtcs(indecs).Nodes(50).Text = "Bill Address 3"
        trvPrdtcs(indecs).Nodes(51).Text = "Bill Address 4"
        trvPrdtcs(indecs).Nodes(52).Text = "Check Type"
        trvPrdtcs(indecs).Nodes(53).Text = "Tax ID"
        trvPrdtcs(indecs).Nodes(54).Text = "Contact Email"
        trvPrdtcs(indecs).Nodes(55).Text = "Coresponding Contact"
        trvPrdtcs(indecs).Nodes(56).Text = "Corespondibg Address 1"
        trvPrdtcs(indecs).Nodes(57).Text = "Corespondibg Address 2"
        trvPrdtcs(indecs).Nodes(58).Text = "Corespondibg Address 3"
        trvPrdtcs(indecs).Nodes(59).Text = "Corespondibg Address 4"
    Else
        trvPrdtcs(indecs).Nodes(2).Text = "Name"
        trvPrdtcs(indecs).Nodes(3).Text = "City ID"
        trvPrdtcs(indecs).Nodes(4).Text = "Address indecs"
        trvPrdtcs(indecs).Nodes(5).Text = "Address 2"
        trvPrdtcs(indecs).Nodes(6).Text = "Address 3"
        trvPrdtcs(indecs).Nodes(7).Text = "Address 4"
        trvPrdtcs(indecs).Nodes(8).Text = "Phone indecs"
        trvPrdtcs(indecs).Nodes(9).Text = "Phone 2"
        trvPrdtcs(indecs).Nodes(10).Text = "Fax"
        trvPrdtcs(indecs).Nodes(11).Text = "Email"
        trvPrdtcs(indecs).Nodes(12).Text = "General Manager"
        trvPrdtcs(indecs).Nodes(13).Text = "General Title"
        trvPrdtcs(indecs).Nodes(14).Text = "General Email"
        trvPrdtcs(indecs).Nodes(15).Text = "General Phone"
        trvPrdtcs(indecs).Nodes(16).Text = "General Fax"
        trvPrdtcs(indecs).Nodes(17).Text = "Sales Manager"
        trvPrdtcs(indecs).Nodes(18).Text = "Sales Title"
        trvPrdtcs(indecs).Nodes(19).Text = "Sales Email"
        trvPrdtcs(indecs).Nodes(20).Text = "Sales Phone"
        trvPrdtcs(indecs).Nodes(21).Text = "Sales Fax"
        trvPrdtcs(indecs).Nodes(22).Text = "Reservation Manager"
        trvPrdtcs(indecs).Nodes(23).Text = "Reservation Title"
        trvPrdtcs(indecs).Nodes(24).Text = "Reservation Email"
        trvPrdtcs(indecs).Nodes(25).Text = "Reservation Manager"
        trvPrdtcs(indecs).Nodes(26).Text = "Reservation Phone 1"
        trvPrdtcs(indecs).Nodes(27).Text = "Accounts Manager"
        trvPrdtcs(indecs).Nodes(28).Text = "Accounts Title"
        trvPrdtcs(indecs).Nodes(29).Text = "Accounts Email"
        trvPrdtcs(indecs).Nodes(30).Text = "Accounts Phone"
        trvPrdtcs(indecs).Nodes(31).Text = "Accounts Fax"
        trvPrdtcs(indecs).Nodes(32).Text = "Group Manager"
        trvPrdtcs(indecs).Nodes(33).Text = "Group Title"
        trvPrdtcs(indecs).Nodes(34).Text = "Group Email"
        trvPrdtcs(indecs).Nodes(35).Text = "Group Phone"
        trvPrdtcs(indecs).Nodes(36).Text = "Group Fax"
        trvPrdtcs(indecs).Nodes(37).Text = "Local Contact"
        trvPrdtcs(indecs).Nodes(38).Text = "Local Contact Name"
        trvPrdtcs(indecs).Nodes(39).Text = "Comments"
        trvPrdtcs(indecs).Nodes(40).Text = "Web Page"
        trvPrdtcs(indecs).Nodes(41).Text = "Third Party ID"
        trvPrdtcs(indecs).Nodes(42).Text = "Third Party Voucher"
        trvPrdtcs(indecs).Nodes(43).Text = "Third Party Billing"
        trvPrdtcs(indecs).Nodes(44).Text = "Third Party Correspondence"
        trvPrdtcs(indecs).Nodes(45).Text = "Bill Contact"
        trvPrdtcs(indecs).Nodes(46).Text = "Bill Name"
        trvPrdtcs(indecs).Nodes(47).Text = "Bill Address 1"
        trvPrdtcs(indecs).Nodes(48).Text = "Bill Address 2"
        trvPrdtcs(indecs).Nodes(49).Text = "Bill Address 3"
        trvPrdtcs(indecs).Nodes(50).Text = "Bill Address 4"
        trvPrdtcs(indecs).Nodes(51).Text = "Check Type"
        trvPrdtcs(indecs).Nodes(52).Text = "Tax ID"
        trvPrdtcs(indecs).Nodes(53).Text = "Contact Email"
        trvPrdtcs(indecs).Nodes(54).Text = "Coresponding Contact"
        trvPrdtcs(indecs).Nodes(55).Text = "Corespondibg Address 1"
        trvPrdtcs(indecs).Nodes(56).Text = "Corespondibg Address 2"
        trvPrdtcs(indecs).Nodes(57).Text = "Corespondibg Address 3"
        trvPrdtcs(indecs).Nodes(58).Text = "Corespondibg Address 4"
    End If
Case 1:
    If indecs = 0 Then
        trvPrdtcs(indecs).Nodes(2).Text = "Conract ID"
        trvPrdtcs(indecs).Nodes(3).Text = "Supplier Code"
        trvPrdtcs(indecs).Nodes(4).Text = "Description"
        trvPrdtcs(indecs).Nodes(5).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(6).Text = "End Date"
        trvPrdtcs(indecs).Nodes(7).Text = "Combination"
        trvPrdtcs(indecs).Nodes(8).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(9).Text = "Modify Date"
        trvPrdtcs(indecs).Nodes(10).Text = "Currency Code"
        trvPrdtcs(indecs).Nodes(11).Text = "Min Comb"
        trvPrdtcs(indecs).Nodes(12).Text = "Status1"
        trvPrdtcs(indecs).Nodes(13).Text = "Country ID"
        trvPrdtcs(indecs).Nodes(14).Text = "City ID"
'        trvPrdtcs(indecs).Nodes(15).Text = "Contract Detail"
'        trvPrdtcs(indecs).Nodes(16).Text = "Contract ID"
'        trvPrdtcs(indecs).Nodes(17).Text = "Supplier ID"
'        trvPrdtcs(indecs).Nodes(18).Text = "Guest Configuration ID"
'        trvPrdtcs(indecs).Nodes(19).Text = "Category 1"
'        trvPrdtcs(indecs).Nodes(20).Text = "Category 2"
'        trvPrdtcs(indecs).Nodes(21).Text = "Price Description"
'        trvPrdtcs(indecs).Nodes(22).Text = "Minimum Configuration"
'        trvPrdtcs(indecs).Nodes(23).Text = "Costing"
'        trvPrdtcs(indecs).Nodes(24).Text = "Maximum Configuration"
'        trvPrdtcs(indecs).Nodes(25).Text = "Required"
'        trvPrdtcs(indecs).Nodes(26).Text = "Start Date"
'        trvPrdtcs(indecs).Nodes(27).Text = "End Date"
'        trvPrdtcs(indecs).Nodes(28).Text = "Cost"
'        trvPrdtcs(indecs).Nodes(29).Text = "Price Quantity"
'        trvPrdtcs(indecs).Nodes(30).Text = "WeekEnd Definition"
'        trvPrdtcs(indecs).Nodes(31).Text = "WeekEnd Cost"
'        trvPrdtcs(indecs).Nodes(32).Text = "Consecutive"
'        trvPrdtcs(indecs).Nodes(33).Text = "Free Code"
'        trvPrdtcs(indecs).Nodes(34).Text = "Pool Code"
'        trvPrdtcs(indecs).Nodes(35).Text = "Comments"
'        trvPrdtcs(indecs).Nodes(36).Text = "Season No"
'        trvPrdtcs(indecs).Nodes(37).Text = "Voucher"
'        trvPrdtcs(indecs).Nodes(38).Text = "Maximum Child Age"
'        trvPrdtcs(indecs).Nodes(39).Text = "Days Of Week"
'        trvPrdtcs(indecs).Nodes(40).Text = "Rate Type"
'        trvPrdtcs(indecs).Nodes(41).Text = "Comments2"
'        trvPrdtcs(indecs).Nodes(42).Text = "Tax"
'        trvPrdtcs(indecs).Nodes(43).Text = "Gst Net"
'        trvPrdtcs(indecs).Nodes(44).Text = "WeekEnd Tax"
'        trvPrdtcs(indecs).Nodes(45).Text = "WeekEnd Gst"
'        trvPrdtcs(indecs).Nodes(46).Text = "Pricing"
'        trvPrdtcs(indecs).Nodes(47).Text = "Sale Code"
'        trvPrdtcs(indecs).Nodes(48).Text = "Sale Currency"
'        trvPrdtcs(indecs).Nodes(49).Text = "Price"
'        trvPrdtcs(indecs).Nodes(50).Text = "Non Commission"
'        trvPrdtcs(indecs).Nodes(51).Text = "Gst"
'        trvPrdtcs(indecs).Nodes(52).Text = "WeekEnd Price"
'        trvPrdtcs(indecs).Nodes(53).Text = "WeekEnd NonCommssion"
'        trvPrdtcs(indecs).Nodes(54).Text = "WeekEnd Gst"
'        trvPrdtcs(indecs).Nodes(55).Text = "Extend Price"
'        trvPrdtcs(indecs).Nodes(56).Text = "Extend Gst"
'        trvPrdtcs(indecs).Nodes(57).Text = "Markup"
'        trvPrdtcs(indecs).Nodes(58).Text = "Minimum Commission"
'        trvPrdtcs(indecs).Nodes(59).Text = "Maximum Commission"
'        trvPrdtcs(indecs).Nodes(60).Text = "Exchange"
    Else
        trvPrdtcs(indecs).Nodes(2).Text = "Supplier Code"
        trvPrdtcs(indecs).Nodes(3).Text = "Description"
        trvPrdtcs(indecs).Nodes(4).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(5).Text = "End Date"
        trvPrdtcs(indecs).Nodes(6).Text = "Combination"
        trvPrdtcs(indecs).Nodes(7).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(8).Text = "Modify Date"
        trvPrdtcs(indecs).Nodes(9).Text = "Currency Code"
        trvPrdtcs(indecs).Nodes(10).Text = "Min Comb"
        trvPrdtcs(indecs).Nodes(11).Text = "Status1"
        trvPrdtcs(indecs).Nodes(12).Text = "Country ID"
        trvPrdtcs(indecs).Nodes(13).Text = "City ID"
'        trvPrdtcs(indecs).Nodes(14).Text = "Contract Detail"
'        trvPrdtcs(indecs).Nodes(15).Text = "Supplier ID"
'        trvPrdtcs(indecs).Nodes(16).Text = "Guest Configuration ID"
'        trvPrdtcs(indecs).Nodes(17).Text = "Category 1"
'        trvPrdtcs(indecs).Nodes(18).Text = "Category 2"
'        trvPrdtcs(indecs).Nodes(19).Text = "Price Description"
'        trvPrdtcs(indecs).Nodes(20).Text = "Minimum Configuration"
'        trvPrdtcs(indecs).Nodes(21).Text = "Costing"
'        trvPrdtcs(indecs).Nodes(22).Text = "Maximum Configuration"
'        trvPrdtcs(indecs).Nodes(23).Text = "Required"
'        trvPrdtcs(indecs).Nodes(24).Text = "Start Date"
'        trvPrdtcs(indecs).Nodes(25).Text = "End Date"
'        trvPrdtcs(indecs).Nodes(26).Text = "Cost"
'        trvPrdtcs(indecs).Nodes(27).Text = "Price Quantity"
'        trvPrdtcs(indecs).Nodes(28).Text = "WeekEnd Definition"
'        trvPrdtcs(indecs).Nodes(29).Text = "WeekEnd Cost"
'        trvPrdtcs(indecs).Nodes(30).Text = "Consecutive"
'        trvPrdtcs(indecs).Nodes(31).Text = "Free Code"
'        trvPrdtcs(indecs).Nodes(32).Text = "Pool Code"
'        trvPrdtcs(indecs).Nodes(33).Text = "Comments"
'        trvPrdtcs(indecs).Nodes(34).Text = "Season No"
'        trvPrdtcs(indecs).Nodes(35).Text = "Voucher"
'        trvPrdtcs(indecs).Nodes(36).Text = "Maximum Child Age"
'        trvPrdtcs(indecs).Nodes(37).Text = "Days Of Week"
'        trvPrdtcs(indecs).Nodes(38).Text = "Rate Type"
'        trvPrdtcs(indecs).Nodes(39).Text = "Comments2"
'        trvPrdtcs(indecs).Nodes(40).Text = "Tax"
'        trvPrdtcs(indecs).Nodes(41).Text = "Gst Net"
'        trvPrdtcs(indecs).Nodes(42).Text = "WeekEnd Tax"
'        trvPrdtcs(indecs).Nodes(43).Text = "WeekEnd Gst"
'        trvPrdtcs(indecs).Nodes(44).Text = "Pricing"
'        trvPrdtcs(indecs).Nodes(45).Text = "Sale Code"
'        trvPrdtcs(indecs).Nodes(46).Text = "Sale Currency"
'        trvPrdtcs(indecs).Nodes(47).Text = "Price"
'        trvPrdtcs(indecs).Nodes(48).Text = "Non Commission"
'        trvPrdtcs(indecs).Nodes(49).Text = "Gst"
'        trvPrdtcs(indecs).Nodes(50).Text = "WeekEnd Price"
'        trvPrdtcs(indecs).Nodes(51).Text = "WeekEnd NonCommssion"
'        trvPrdtcs(indecs).Nodes(52).Text = "WeekEnd Gst"
'        trvPrdtcs(indecs).Nodes(52).Text = "Extend Price"
'        trvPrdtcs(indecs).Nodes(53).Text = "Extend Gst"
'        trvPrdtcs(indecs).Nodes(54).Text = "Markup"
'        trvPrdtcs(indecs).Nodes(55).Text = "Minimum Commission"
'        trvPrdtcs(indecs).Nodes(56).Text = "Maximum Commission"
'        trvPrdtcs(indecs).Nodes(57).Text = "Exchange"
    End If
 Case 2:
    If indecs = 0 Then
        trvPrdtcs(indecs).Nodes(2).Text = "Package ID"
        trvPrdtcs(indecs).Nodes(3).Text = "Package Description"
        trvPrdtcs(indecs).Nodes(4).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(5).Text = "Creation Date"
        trvPrdtcs(indecs).Nodes(6).Text = "Status1"
        trvPrdtcs(indecs).Nodes(7).Text = "Comments"
        trvPrdtcs(indecs).Nodes(8).Text = "No Days"
        trvPrdtcs(indecs).Nodes(9).Text = "Web Remarks"
        trvPrdtcs(indecs).Nodes(10).Text = "Package Type"
        trvPrdtcs(indecs).Nodes(11).Text = "Package DetailSupplier"
        trvPrdtcs(indecs).Nodes(12).Text = "Package ID"
        trvPrdtcs(indecs).Nodes(13).Text = "Contract ID"
        trvPrdtcs(indecs).Nodes(14).Text = "Supplier ID"
        trvPrdtcs(indecs).Nodes(15).Text = "Category 1"
        trvPrdtcs(indecs).Nodes(16).Text = "Category 2"
        trvPrdtcs(indecs).Nodes(17).Text = "Supplier Type"
        trvPrdtcs(indecs).Nodes(18).Text = "Class"
        trvPrdtcs(indecs).Nodes(19).Text = "Flight No"
        trvPrdtcs(indecs).Nodes(20).Text = "Start Day"
        trvPrdtcs(indecs).Nodes(21).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(22).Text = "End Date"
        trvPrdtcs(indecs).Nodes(23).Text = "Start Time"
        trvPrdtcs(indecs).Nodes(24).Text = "No Days"
        trvPrdtcs(indecs).Nodes(25).Text = "Estimated Cost"
        trvPrdtcs(indecs).Nodes(26).Text = "Item type"
        trvPrdtcs(indecs).Nodes(27).Text = "Invoice"
        trvPrdtcs(indecs).Nodes(28).Text = "Voucher"
        trvPrdtcs(indecs).Nodes(29).Text = "Pool Code"
        trvPrdtcs(indecs).Nodes(30).Text = "Comments"
        trvPrdtcs(indecs).Nodes(31).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(32).Text = "Consolidate Mul"
        trvPrdtcs(indecs).Nodes(33).Text = "Div Pax"
        trvPrdtcs(indecs).Nodes(34).Text = "Extend Stay"
        trvPrdtcs(indecs).Nodes(35).Text = "Air Detail"
        trvPrdtcs(indecs).Nodes(36).Text = "Link ID"
        trvPrdtcs(indecs).Nodes(37).Text = "Link Group"
        trvPrdtcs(indecs).Nodes(38).Text = "Link Text"
        trvPrdtcs(indecs).Nodes(39).Text = "Comments 2"
        trvPrdtcs(indecs).Nodes(40).Text = "Gst Tax"
        trvPrdtcs(indecs).Nodes(41).Text = "Currency Code"
        trvPrdtcs(indecs).Nodes(42).Text = "Days Of Week"
        trvPrdtcs(indecs).Nodes(43).Text = "City ID"
        trvPrdtcs(indecs).Nodes(44).Text = "Package Price"
        trvPrdtcs(indecs).Nodes(45).Text = "Package ID"
        trvPrdtcs(indecs).Nodes(46).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(47).Text = "End Date"
        trvPrdtcs(indecs).Nodes(48).Text = "Price Configuration ID"
        trvPrdtcs(indecs).Nodes(49).Text = "Sale Currency"
        trvPrdtcs(indecs).Nodes(50).Text = "Sale Code"
        trvPrdtcs(indecs).Nodes(51).Text = "Guest Configuration ID"
        trvPrdtcs(indecs).Nodes(52).Text = "Price Description"
        trvPrdtcs(indecs).Nodes(53).Text = "Pax Type"
        trvPrdtcs(indecs).Nodes(54).Text = "Pax Quantity"
        trvPrdtcs(indecs).Nodes(55).Text = "Cost"
        trvPrdtcs(indecs).Nodes(56).Text = "Price"
        trvPrdtcs(indecs).Nodes(57).Text = "Markup"
        trvPrdtcs(indecs).Nodes(58).Text = "Markup Air"
        trvPrdtcs(indecs).Nodes(59).Text = "Minimum Commission"
        trvPrdtcs(indecs).Nodes(60).Text = "Maximum Commission"
        trvPrdtcs(indecs).Nodes(61).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(62).Text = "Gst"
        trvPrdtcs(indecs).Nodes(63).Text = "Days Of Week"
        trvPrdtcs(indecs).Nodes(64).Text = "Price Rule"
        trvPrdtcs(indecs).Nodes(65).Text = "Air Cost"
        trvPrdtcs(indecs).Nodes(66).Text = "Air Price"
        trvPrdtcs(indecs).Nodes(67).Text = "Air Minimum"
        trvPrdtcs(indecs).Nodes(68).Text = "Air Maximum"
        trvPrdtcs(indecs).Nodes(69).Text = "Air Non"
        trvPrdtcs(indecs).Nodes(70).Text = "Air Gst"
        trvPrdtcs(indecs).Nodes(71).Text = "Sale Status"
    Else

       trvPrdtcs(indecs).Nodes(2).Text = "Package Description"
        trvPrdtcs(indecs).Nodes(3).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(4).Text = "Creation Date"
        trvPrdtcs(indecs).Nodes(5).Text = "Status1"
        trvPrdtcs(indecs).Nodes(6).Text = "Comments"
        trvPrdtcs(indecs).Nodes(7).Text = "No Days"
        trvPrdtcs(indecs).Nodes(8).Text = "Web Remarks"
        trvPrdtcs(indecs).Nodes(9).Text = "Package Type"
        trvPrdtcs(indecs).Nodes(10).Text = "Package DetailSupplier"
        trvPrdtcs(indecs).Nodes(11).Text = "Contract ID"
        trvPrdtcs(indecs).Nodes(12).Text = "Supplier ID"
        trvPrdtcs(indecs).Nodes(13).Text = "Category 1"
        trvPrdtcs(indecs).Nodes(14).Text = "Category 2"
        trvPrdtcs(indecs).Nodes(15).Text = "Supplier Type"
        trvPrdtcs(indecs).Nodes(16).Text = "Class"
        trvPrdtcs(indecs).Nodes(17).Text = "Flight No"
        trvPrdtcs(indecs).Nodes(18).Text = "Start Day"
        trvPrdtcs(indecs).Nodes(19).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(20).Text = "End Date"
        trvPrdtcs(indecs).Nodes(21).Text = "Start Time"
        trvPrdtcs(indecs).Nodes(22).Text = "No Days"
        trvPrdtcs(indecs).Nodes(23).Text = "Estimated Cost"
        trvPrdtcs(indecs).Nodes(24).Text = "Item type"
        trvPrdtcs(indecs).Nodes(25).Text = "Invoice"
        trvPrdtcs(indecs).Nodes(26).Text = "Voucher"
        trvPrdtcs(indecs).Nodes(27).Text = "Pool Code"
        trvPrdtcs(indecs).Nodes(28).Text = "Comments"
        trvPrdtcs(indecs).Nodes(29).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(30).Text = "Consolidate Mul"
        trvPrdtcs(indecs).Nodes(31).Text = "Div Pax"
        trvPrdtcs(indecs).Nodes(32).Text = "Extend Stay"
        trvPrdtcs(indecs).Nodes(33).Text = "Air Detail"
        trvPrdtcs(indecs).Nodes(34).Text = "Link ID"
        trvPrdtcs(indecs).Nodes(35).Text = "Link Group"
        trvPrdtcs(indecs).Nodes(36).Text = "Link Text"
        trvPrdtcs(indecs).Nodes(37).Text = "Comments 2"
        trvPrdtcs(indecs).Nodes(38).Text = "Gst Tax"
        trvPrdtcs(indecs).Nodes(39).Text = "Currency Code"
        trvPrdtcs(indecs).Nodes(40).Text = "Days Of Week"
        trvPrdtcs(indecs).Nodes(41).Text = "City ID"
        trvPrdtcs(indecs).Nodes(42).Text = "Package Price"
        trvPrdtcs(indecs).Nodes(43).Text = "Start Date"
        trvPrdtcs(indecs).Nodes(44).Text = "End Date"
        trvPrdtcs(indecs).Nodes(45).Text = "Price Configuration ID"
        trvPrdtcs(indecs).Nodes(46).Text = "Sale Currency"
        trvPrdtcs(indecs).Nodes(47).Text = "Sale Code"
        trvPrdtcs(indecs).Nodes(48).Text = "Guest Configuration ID"
        trvPrdtcs(indecs).Nodes(49).Text = "Price Description"
        trvPrdtcs(indecs).Nodes(50).Text = "Pax Type"
        trvPrdtcs(indecs).Nodes(51).Text = "Pax Quantity"
        trvPrdtcs(indecs).Nodes(52).Text = "Cost"
        trvPrdtcs(indecs).Nodes(53).Text = "Price"
        trvPrdtcs(indecs).Nodes(54).Text = "Markup"
        trvPrdtcs(indecs).Nodes(55).Text = "Markup Air"
        trvPrdtcs(indecs).Nodes(56).Text = "Minimum Commission"
        trvPrdtcs(indecs).Nodes(57).Text = "Maximum Commission"
        trvPrdtcs(indecs).Nodes(58).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(59).Text = "Gst"
        trvPrdtcs(indecs).Nodes(60).Text = "Days Of Week"
        trvPrdtcs(indecs).Nodes(61).Text = "Price Rule"
        trvPrdtcs(indecs).Nodes(62).Text = "Air Cost"
        trvPrdtcs(indecs).Nodes(63).Text = "Air Price"
        trvPrdtcs(indecs).Nodes(64).Text = "Air Minimum"
        trvPrdtcs(indecs).Nodes(65).Text = "Air Maximum"
        trvPrdtcs(indecs).Nodes(66).Text = "Air Non"
        trvPrdtcs(indecs).Nodes(67).Text = "Air Gst"
        trvPrdtcs(indecs).Nodes(68).Text = "Sale Status"
    End If
Case 3:
    If indecs = 0 Then
        trvPrdtcs(indecs).Nodes(2).Text = "Reservation No"
        trvPrdtcs(indecs).Nodes(3).Text = "Service Date"
        trvPrdtcs(indecs).Nodes(4).Text = "Service Type"
        trvPrdtcs(indecs).Nodes(5).Text = "Package ID"
        trvPrdtcs(indecs).Nodes(6).Text = "Contract ID"
        trvPrdtcs(indecs).Nodes(7).Text = "Supplier ID"
        trvPrdtcs(indecs).Nodes(8).Text = "Guest Configuration"
        trvPrdtcs(indecs).Nodes(9).Text = "Category 1"
        trvPrdtcs(indecs).Nodes(10).Text = "Category 2"
        trvPrdtcs(indecs).Nodes(11).Text = "Room ID"
        trvPrdtcs(indecs).Nodes(12).Text = "No Days"
        trvPrdtcs(indecs).Nodes(13).Text = "Voucher"
        trvPrdtcs(indecs).Nodes(14).Text = "Allotment Code"
        trvPrdtcs(indecs).Nodes(15).Text = "Allotment Quantity"
        trvPrdtcs(indecs).Nodes(16).Text = "Cost"
        trvPrdtcs(indecs).Nodes(17).Text = "Price"
        trvPrdtcs(indecs).Nodes(18).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(19).Text = "Commission"
        trvPrdtcs(indecs).Nodes(20).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(21).Text = "Creation Date"
        trvPrdtcs(indecs).Nodes(22).Text = "Comments"
        trvPrdtcs(indecs).Nodes(23).Text = "Invoice"
        trvPrdtcs(indecs).Nodes(24).Text = "Comments2"
        trvPrdtcs(indecs).Nodes(25).Text = "Comments3"
        trvPrdtcs(indecs).Nodes(26).Text = "Cstat"
        trvPrdtcs(indecs).Nodes(27).Text = "Currency Code"
    Else
        trvPrdtcs(indecs).Nodes(2).Text = "Service Date"
        trvPrdtcs(indecs).Nodes(3).Text = "Service Type"
        trvPrdtcs(indecs).Nodes(4).Text = "Package ID"
        trvPrdtcs(indecs).Nodes(5).Text = "Contract ID"
        trvPrdtcs(indecs).Nodes(6).Text = "Supplier ID"
        trvPrdtcs(indecs).Nodes(7).Text = "Guest Configuration"
        trvPrdtcs(indecs).Nodes(8).Text = "Category 1"
        trvPrdtcs(indecs).Nodes(9).Text = "Category 2"
        trvPrdtcs(indecs).Nodes(10).Text = "Room ID"
        trvPrdtcs(indecs).Nodes(11).Text = "No Days"
        trvPrdtcs(indecs).Nodes(12).Text = "Voucher"
        trvPrdtcs(indecs).Nodes(13).Text = "Allotment Code"
        trvPrdtcs(indecs).Nodes(14).Text = "Allotment Quantity"
        trvPrdtcs(indecs).Nodes(15).Text = "Cost"
        trvPrdtcs(indecs).Nodes(16).Text = "Price"
        trvPrdtcs(indecs).Nodes(17).Text = "Non Commission"
        trvPrdtcs(indecs).Nodes(18).Text = "Commission"
        trvPrdtcs(indecs).Nodes(19).Text = "Creator ID"
        trvPrdtcs(indecs).Nodes(20).Text = "Creation Date"
        trvPrdtcs(indecs).Nodes(21).Text = "Comments"
        trvPrdtcs(indecs).Nodes(22).Text = "Invoice"
        trvPrdtcs(indecs).Nodes(23).Text = "Comments2"
        trvPrdtcs(indecs).Nodes(24).Text = "Comments3"
        trvPrdtcs(indecs).Nodes(25).Text = "Cstat"
        trvPrdtcs(indecs).Nodes(26).Text = "Currency Code"
    End If
   End Select

End Sub

'---------------------------------------------------------------------------------------
'this Subroutine is For Buliding Update's FROM Statement
'------------------------------------------------------------------------------------------
Private Sub MultiTablQry()
Dim i%
updcdpqry = ""
UpdCDSetQry = ""
updcqry = ""
updcsetqry = ""
updcdpqry = ""
updcdpsetqry = ""
join1 = ""
join2 = ""
join3 = ""
join4 = ""
updpqry = ""
updpsetqry = ""
UpdSetQry = ""
    
    Select Case lstPrdcts.ListIndex
        Case 0:
            
        Case 1:
            For i = 0 To lstFld.ListCount - 1
                If Split(lstFld.List(i), ".")(0) = "Contract" Then
                   updcqry = "UPDATE Contract SET"
                   updcsetqry = updcsetqry & lstFld.List(i) & ", "
                   join1 = updcqry & " " & mId$(updcsetqry, 1, Len(updcsetqry) - 2) & " " & "FROM Contract"
                End If
                If Split(lstFld.List(i), ".")(0) = "Contract_detail" Then
                  UpdCDQry = "UPDATE Contract_detail SET "
                  UpdCDSetQry = UpdCDSetQry & lstFld.List(i) & ", "
                  join2 = UpdCDQry & " " & mId$(UpdCDSetQry, 1, Len(UpdCDSetQry) - 2) & " " & "FROM Contract  INNER JOIN Contract_detail ON (Contract.contract_id=Contract_detail.contract_id)"
                  Select Case Trim$(Split(Split(lstFld.List(i), ".")(1), "=")(0))
                  Case "supplier_id", "guest_config_id", "room_type_id", "code1", "price_desc", "min_config"
                      updcdpqry = "UPDATE Contract_Price SET"
                      updcdpsetqry = updcdpsetqry & "Contract_price." & Split(lstFld.List(i), ".")(1) & " , "
                      join3 = updcdpqry & " " & mId$(updcdpsetqry, 1, Len(updcdpsetqry) - 2) & " " & "FROM Contract  INNER JOIN Contract_detail ON (Contract.contract_id=Contract_detail.contract_id) INNER JOIN Contract_price ON(contract_detail.contract_id = contract_price.contract_id AND" & _
                        " contract_detail.supplier_id = contract_price.supplier_id AND contract_detail.guest_config_id = contract_price.guest_config_id AND contract_detail.room_type_id = contract_price.room_type_id AND" & _
                        " contract_detail.code1 = contract_price.code1 AND  contract_detail.min_config = contract_price.min_config AND  contract_detail.price_desc = contract_price.price_desc AND contract_detail.start_date <= contract_price.start_date AND contract_detail.end_date >= contract_price.start_date)"
                  End Select
                End If
                If Split(lstFld.List(i), ".")(0) = "Contract_Price" Then
                   updpqry = "UPDATE Contract_Price SET "
                   updpsetqry = updpsetqry & lstFld.List(i) & ", "
                   If join3 <> "" Then
                    join4 = updpqry & " " & updcdpsetqry & "" & mId$(updpsetqry, 1, Len(updpsetqry) - 2) & " " & "FROM Contract  INNER JOIN Contract_Price ON (Contract.contract_id=Contract_price.contract_id)"
                    join3 = ""
                   Else
                    join4 = updpqry & " " & mId$(updpsetqry, 1, Len(updpsetqry) - 2) & " " & "FROM Contract  INNER JOIN Contract_Price ON (Contract.contract_id=Contract_price.contract_id)"
                   End If
                End If
            Next i
        Case 2:
           
             For i = 0 To lstFld.ListCount - 1
                If Split(lstFld.List(i), ".")(0) = "Package_Header" Then
                   updcqry = "UPDATE Package_Header SET"
                   updcsetqry = updcsetqry & lstFld.List(i) & ", "
                   join1 = updcqry & " " & mId$(updcsetqry, 1, Len(updcsetqry) - 2) & " " & "FROM Package_Header"
                End If
                If Split(lstFld.List(i), ".")(0) = "Package_Detail_Supplier" Then
                   UpdCDQry = "UPDATE Package_Detail_Supplier SET"
                   UpdCDSetQry = UpdCDSetQry & lstFld.List(i) & ", "
                   join2 = UpdCDQry & " " & mId$(UpdCDSetQry, 1, Len(UpdCDSetQry) - 2) & " " & "FROM Package_Detail_Supplier"
                End If
                If Split(lstFld.List(i), ".")(0) = "Package_Price" Then
                   updpqry = "UPDATE Package_Price SET"
                   updpsetqry = updpsetqry & lstFld.List(i) & ", "
                   join3 = updpqry & " " & mId$(updpsetqry, 1, Len(updpsetqry) - 2) & " " & "FROM Package_Price"
                End If
            Next i
    End Select
    'if updcqry<
End Sub

Function JoinWhere(ByVal tablname As String, ByVal LIndex As Integer) As String
'    Select Case lstPrdcts.ListIndex
'    Case 0:
'    Case 1:
'        If InStr(1, tabl, "Contract") Then
'            join1 = ""
'        ElseIf InStr(1, tabl, "price") Then
'            join = " FROM Contract  INNER JOIN Contract_Price ON (Contract.contract_id=Contract_price.contract_id)"
'        ElseIf InStr(1, tabl, "Contract") Then
'            join = "FROM Contract"
'        End If
'    Case 2:
'    End Select
End Function

'---------------------------------------------------------------------------------------
'this Function is For Buliding Update Statement In case the User has Selected those fields
'which are Present in Contract_detail and Contrat_price table
'------------------------------------------------------------------------------------------
Private Sub BuildWhereQry(ByVal cmbvalstr1 As String)
PriceQry = ""
    If StrComp(Split(txtSelVal(0).Tag, ".")(0), "Contract_detail") = 0 Then
        Select Case Split(txtSelVal(0).Tag, ".")(1)
        Case "Contract_id", "supplier_id", "guest_config_id", "room_type_id", "code1", "price_desc", "min_config"
         If TypeRet = "s" Then
            PriceQry = PriceQry & "" & " AND Contract_Price." & Split(txtSelVal(0).Tag, ".")(1) + " " + Simbol + " '" + cmbvalstr1 + "'"
         Else
            PriceQry = PriceQry & "" & " AND Contract_Price." & Split(txtSelVal(0).Tag, ".")(1) + " " + Simbol + " " + cmbvalstr1
         End If
        End Select
    End If
End Sub
