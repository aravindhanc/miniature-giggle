VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmUpdCosts 
   Caption         =   "Update Contract Costs In Reservations"
   ClientHeight    =   7095
   ClientLeft      =   1950
   ClientTop       =   2475
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   7800
   Begin VB.Frame frmContract 
      Caption         =   "Contracts"
      Height          =   2175
      Left            =   960
      TabIndex        =   10
      Top             =   4200
      Width           =   4215
      Begin VB.CommandButton btnopt 
         Caption         =   "Re&move"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   13
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton btnopt 
         Caption         =   "&Add"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
      Begin VB.ListBox lstContract 
         Height          =   1815
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Close"
      Height          =   375
      Index           =   1
      Left            =   5400
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin VB.ListBox lstUpdate 
      Height          =   1035
      Left            =   960
      TabIndex        =   0
      Top             =   1440
      Width           =   6015
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Update Reservations"
      Height          =   375
      Index           =   0
      Left            =   600
      TabIndex        =   4
      Top             =   6600
      Width           =   1695
   End
   Begin VB.ComboBox cmbCompany 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2640
      Width           =   4335
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   300
      Index           =   0
      Left            =   3360
      TabIndex        =   2
      Top             =   3120
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   70123521
      CurrentDate     =   36804
   End
   Begin MSComCtl2.DTPicker DTPick 
      Height          =   300
      Index           =   1
      Left            =   3360
      TabIndex        =   3
      Top             =   3720
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   529
      _Version        =   393216
      Format          =   70123521
      CurrentDate     =   36804
   End
   Begin VB.Label lblWarning 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Caption         =   "WARNING : This function may take several minutes to execute."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1215
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   7455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Contracts Modified From :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   1200
      TabIndex        =   8
      Top             =   3150
      Width           =   2055
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Contracts Modified To :"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   4
      Left            =   1320
      TabIndex        =   7
      Top             =   3750
      Width           =   1935
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Company:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   1080
      TabIndex        =   6
      Top             =   2670
      Width           =   735
   End
End
Attribute VB_Name = "frmUpdCosts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Boolean

Private Sub btnopt_Click(Index As Integer)
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim vContract As String
    
    If Index = 0 Then
        With cib
            .Initialise
            .BoxCaption = "Contract Number"
            .BoxPromptText = "Enter the contract number."
            .BoxDataType = ibxInteger
            .ShowDataTypeDescription = False
            .TextLengthMax = 5
            .NumericMax = 99000
            .InputBoxValue "0", vContract, m
        End With
        If m = vbCancel Then Exit Sub
        If Trim(vContract) = "" Or Val(vContract) <= 0 Or Val(vContract) > 99999 Then Exit Sub
        lstContract.AddItem Trim(Val(vContract))
        lstContract.ItemData(lstContract.NewIndex) = Val(vContract)
    Else
        If lstContract.ListIndex < 0 Then Exit Sub
        If lstContract.ListCount = 1 Then
            lstContract.clear
        Else
            lstContract.RemoveItem (lstContract.ListIndex)
            lstContract.ListIndex = 0
        End If
    End If
End Sub

Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim cnt As String

    If Index = 0 Then
        If lstUpdate.ListIndex = 0 Then
            If CDate(DTPick(0).Value) > CDate(DTPick(1).Value) Then
                MsgBox "Please check the dates", vbOKOnly, GetAppTitle
                Exit Sub
            End If
        End If
        If cmbCompany.ListIndex < 0 Then
            MsgBox "Please select a company", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        If lstUpdate.ListIndex = 0 Then
            If DateDiff("d", CDate(DTPick(0).Value), CDate(DTPick(1).Value)) > 31 Then
                If MsgBox("The date range specified is greater than 1 month. Are you sure you want to Continue?", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
            End If
        End If
        
        'Determine contract(s) selection criteria
        cnt = ""
        If lstContract.ListCount > 0 Then
            For i = 0 To lstContract.ListCount - 1
                If Len(cnt) = 0 Then
                    cnt = lstContract.ItemData(i)
                Else
                    cnt = cnt & ", " & lstContract.ItemData(i)
                End If
            Next i
        End If
        
        
        Select Case lstUpdate.ListIndex
            Case 1
                If cnt <> "" Then
                    'Do not pass across the date range
                    txtSQL$ = "exec dbo.usp_update_contract_costs " & CInt(cmbCompany.ItemData(cmbCompany.ListIndex)) & ", '', '', '" & cnt & "'"
                Else
                    txtSQL$ = "exec dbo.usp_update_contract_costs " & CInt(cmbCompany.ItemData(cmbCompany.ListIndex)) & ", '" & Format(DTPick(0).Value, gDateFmt) & "', '" & Format(DTPick(1).Value, gDateFmt) & "', ''"
                End If
            Case 2
                txtSQL$ = "exec dbo.usp_update_cnct_cost_div " & CInt(cmbCompany.ItemData(cmbCompany.ListIndex)) & ", '', ''"
            Case 0
                txtSQL$ = "exec dbo.usp_update_contract_costs_per_person " & CInt(cmbCompany.ItemData(cmbCompany.ListIndex)) & ", '" & Format(DTPick(0).Value, gDateFmt) & "', '" & Format(DTPick(1).Value, gDateFmt) & "', '" & cnt & "'"
        End Select
        
        If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
            MsgBox "Update process failed!", vbOKOnly, GetAppTitle
            Exit Sub
        End If
        MsgBox "Update process is complete!", vbOKOnly, GetAppTitle
    Else
        Unload Me
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
        
    lstUpdate.clear
'    lstUpdate.AddItem "Update Hotel, Foreign Operators, Transfers & Misc per Item", 0
'    lstUpdate.AddItem "Divisable Pax Only. Note: Date Range & Contracts n/a", 1
'    lstUpdate.AddItem "Update Miscellaneous, Transfers per person", 2
    
    lstUpdate.AddItem "Update Miscellaneous, Transfers per person", 0
    lstUpdate.AddItem "Update Hotel, Foreign Operators, Transfers & Misc per Item", 1
    lstUpdate.AddItem "Divisable Pax Only. Note: Date Range & Contracts n/a", 2
    
    
    
    

    lstUpdate.ListIndex = 0
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbCompany, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbCompany, CInt(gCoID))
    End If
        
    DTPick(0).Format = dtpCustom
    DTPick(0).CustomFormat = gDateFmt
    DTPick(0).Value = Format(Now, gDateFmt)
    DTPick(1).Format = dtpCustom
    DTPick(1).CustomFormat = gDateFmt
    DTPick(1).Value = Format(Now, gDateFmt)

End Sub

Private Sub lstUpdate_Click()
    If lstUpdate.ListIndex = 0 Or lstUpdate.ListIndex = 1 Then
        lblWarning.Caption = "WARNING" & vbCrLf & "This function may take several minutes to execute."
        lbl(3).Caption = "Contracts Modified From :"
        lbl(4).Caption = "Contracts Modified To :"
        lbl(3).enabled = True
        lbl(4).enabled = True
        DTPick(0).enabled = True
        DTPick(1).enabled = True
        btnOpt(0).enabled = True
        btnOpt(1).enabled = True
        btnSel(0).enabled = True
    ElseIf lstUpdate.ListIndex = 2 Then
        lblWarning.Caption = "WARNING" & vbCrLf & "This function must be requested to Help Odyssey to schedule."
        lbl(3).Caption = "Reservation Departures From :"
        lbl(4).Caption = "Reservation Departures To :"
        lbl(3).enabled = False
        lbl(4).enabled = False
        DTPick(0).enabled = False
        DTPick(1).enabled = False
        btnOpt(0).enabled = False
        btnOpt(1).enabled = False
        btnSel(0).enabled = False
    End If
End Sub
