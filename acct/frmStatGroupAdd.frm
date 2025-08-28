VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmStatGroupAdd 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Statement Group"
   ClientHeight    =   2175
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4740
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   4740
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkHide 
      Caption         =   "&Hide Group Total && Description"
      Height          =   255
      Left            =   1800
      TabIndex        =   7
      Top             =   1200
      Width           =   2775
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   4740
      TabIndex        =   10
      Top             =   1560
      Width           =   4740
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   1920
         TabIndex        =   8
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   3360
         TabIndex        =   9
         Top             =   120
         Width           =   1215
      End
   End
   Begin MSComCtl2.UpDown UpDown1 
      Height          =   285
      Left            =   2280
      TabIndex        =   2
      Top             =   120
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   503
      _Version        =   393216
      AutoBuddy       =   -1  'True
      BuddyControl    =   "txtOrder_id"
      BuddyDispid     =   196614
      OrigLeft        =   2280
      OrigTop         =   120
      OrigRight       =   2520
      OrigBottom      =   405
      Max             =   1000
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin VB.ComboBox cboStatLoc 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   840
      Width           =   2775
   End
   Begin VB.TextBox txtDesc 
      Height          =   255
      Left            =   1800
      TabIndex        =   4
      Top             =   480
      Width           =   2775
   End
   Begin VB.TextBox txtOrder_id 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   120
      Width           =   495
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Statement Location:"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   5
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Group &Description:"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   480
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "&Order ID:"
      Height          =   255
      Index           =   0
      Left            =   960
      TabIndex        =   0
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmStatGroupAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim statType As String
Dim statLoc As String

Private Sub cmd_Click(Index As Integer)
Dim iNewId As Long
Dim sLoc As String
Dim txtSQL$
    Select Case Index
    Case 0: 'save
        If gMODIFY = False Then 'for Add
            'calculate next group_id
            txtSQL$ = "SELECT max(group_id) as newid FROM statement_group"
            If ATTEMPT(0, QUERY, txtSQL$, True) < 0 Then
                iNewId = 1
            Else
                If vb6IsNull(RECSET(0)("newid")) = True Then
                    iNewId = 1
                Else
                    iNewId = RECSET(0)("newid") + 1
                End If
            End If
            'translate statement
            statLoc = ""
            If statType = "B" Then  'balance sheet
                If cboStatLoc.ListIndex = 0 Then    'Asset
                    statLoc = "A"
                ElseIf cboStatLoc.ListIndex = 1 Then    'Liability
                    statLoc = "L"
                ElseIf cboStatLoc.ListIndex = 2 Then    'Owner's Equity
                    statLoc = "OE"
                End If
            ElseIf statType = "I" Then  'income statement
                If cboStatLoc.ListIndex = 0 Then
                    statLoc = "C"
                Else
                    statLoc = "EX"
                End If
            End If
            
            txtSQL$ = "INSERT INTO statement_group(statement_id, order_id, group_id, group_description, statement_location, hide_group_tot) VALUES (" & Me.Tag & "," & txtOrder_id.Text & "," & iNewId & ", '" & FixQuote(txtDesc.Text) & " ', '" & statLoc & "', " & chkHide.Value & ")"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
        Else
            'sLoc = Mid(cboStatLoc.Text, InStr(1, cboStatLoc.Text, "-") + 1)
            sLoc = ""
            If statType = "B" Then  'Balance Sheet
                If cboStatLoc.ListIndex = 0 Then
                    sLoc = "A"
                ElseIf cboStatLoc.ListIndex = 1 Then
                    sLoc = "L"
                Else
                    sLoc = "OE"
                End If
            ElseIf statType = "I" Then  'Income Statement
                If cboStatLoc.ListIndex = 0 Then
                    sLoc = "C"
                ElseIf cboStatLoc.ListIndex = 1 Then
                    sLoc = "EX"
                End If
            End If
                
            txtSQL$ = "UPDATE statement_group SET order_id=" & Trim$(txtOrder_id.Text) & ", group_description='" & FixQuote(Trim$(txtDesc.Text)) & "', statement_location = '" & sLoc & "', hide_group_tot = " & chkHide.Value & " WHERE statement_id = " & Me.Tag & " AND group_id =" & txtDesc.Tag & ""
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Exit Sub
            End If
        End If
        gCHANGE = True
        
    Case 1: 'cancel
        
    End Select
    Unload Me
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    statType = ""
    
    cboStatLoc.clear
    txtSQL$ = "SELECT statement FROM statement WHERE statement_id = " & Me.Tag
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If Not vb6IsNull(RECSET(0)("statement")) Then
            statType = RECSET(0)("statement")
           If RECSET(0)("statement") = "B" Then   'Balance Sheet
                cboStatLoc.AddItem "Asset"
                cboStatLoc.AddItem "Liability"
                cboStatLoc.AddItem "Owner's Equity"
           ElseIf RECSET(0)("statement") = "I" Then   'Income Statment
                cboStatLoc.AddItem "Sales"
                cboStatLoc.AddItem "Expense"
           End If
           cboStatLoc.ListIndex = 0
        End If
    End If
    
    If gMODIFY Then
        txtSQL$ = "SELECT group_description, order_id, statement_location, hide_group_tot FROM statement_group WHERE statement_id = " & Me.Tag & " AND group_id = " & txtDesc.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            txtOrder_id.Text = RECSET(0)("order_id")
            txtDesc.Text = RECSET(0)("group_description")
            Select Case RECSET(0)("statement_location")
            Case "A":       'Assets
                cboStatLoc.ListIndex = 0
            Case "L"        'Liabilites
                cboStatLoc.ListIndex = 1
            Case "OE"       'Owner's Equity
                cboStatLoc.ListIndex = 2
            Case "C"        'Sales
                cboStatLoc.ListIndex = 0
            Case "EX"       'Expenses
                cboStatLoc.ListIndex = 1
            End Select
            chkHide.Value = RECSET(0)("hide_group_tot")
        End If
    Else
        txtSQL$ = "SELECT MAX(order_id) AS newID FROM statement_group WHERE statement_id = " & Me.Tag
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If Not vb6IsNull(RECSET(0)("newid")) Then
                txtOrder_id.Text = RECSET(0)("newid") + 1
            Else
                txtOrder_id.Text = 1
            End If
        End If
    End If
    
End Sub
Private Sub Form_Load()
    gCHANGE = False
End Sub

Private Sub txtOrder_id_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
