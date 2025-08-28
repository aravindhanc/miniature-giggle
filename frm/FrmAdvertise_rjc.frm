VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAdvertise 
   Caption         =   "Source Of Business List"
   ClientHeight    =   7695
   ClientLeft      =   2130
   ClientTop       =   2070
   ClientWidth     =   8085
   Icon            =   "FrmAdvertise.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7695
   ScaleWidth      =   8085
   Begin VB.CheckBox chkActive 
      Caption         =   "Include Inactive Items"
      Height          =   255
      Left            =   6000
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin MSComctlLib.TreeView tvAdvertise 
      Height          =   5775
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   10186
      _Version        =   393217
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin VB.ComboBox cmbOffice 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   6600
      TabIndex        =   3
      Top             =   7200
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "NOTE : First tier items apply to ALL offices"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   7200
      Width           =   3255
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   10080
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Caption         =   "How Did You Hear About Us List:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   2655
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Office:"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   4
      Top             =   300
      Width           =   735
   End
   Begin VB.Menu mnu 
      Caption         =   "File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "&Add First Tier Item"
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Add Second Tier Item"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Rename Item"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "&Reset Active/Inactive Status"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmAdvertise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim prvRead             As Boolean
Dim prvModify           As Boolean
Dim prvDelete           As Boolean


Private Sub btnClose_Click()
    Call flemnu_Click(0)
End Sub
Private Sub LoadTreeView()
Dim txtSQL$
Dim nodX As Node
    
    tvAdvertise.Nodes.clear
    tvAdvertise.Style = tvwTreelinesText
    
    'Load How Did You Hear About Us
    If chkActive.Value = vbChecked Then
        'Include Active/Inactive Items
        txtSQL$ = "select office_id, advertisement_id, description, active, 0 as parent_advertisement_id " & _
        " From dbo.advertise(nolock) " & _
        " Where office_id = 0 " & _
        " Union All " & _
        " select office_id, advertisement_id, description, active, parent_advertisement_id " & _
        " From dbo.advertise(nolock) " & _
        " Where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & _
        " and parent_advertisement_id in (select advertisement_id from dbo.advertise (nolock) where office_id = 0) " & _
        " order by office_id, parent_advertisement_id, description"
    Else
        'Include Active Items Only
        txtSQL$ = "select office_id, advertisement_id, description, active, 0 as parent_advertisement_id " & _
        " From dbo.advertise(nolock) " & _
        " Where office_id = 0 " & _
        " and active = 1" & _
        " Union All " & _
        " select office_id, advertisement_id, description, active, parent_advertisement_id " & _
        " From dbo.advertise(nolock) " & _
        " Where office_id = " & cmbOffice.ItemData(cmbOffice.ListIndex) & _
        " and parent_advertisement_id in (select advertisement_id from dbo.advertise (nolock) where office_id = 0 and active = 1) " & _
        " and active = 1" & _
        " order by office_id, parent_advertisement_id, description"
    End If
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        Do Until RECSET(0).EOF
            If RECSET(0)("office_id") = 0 Then
                'Add root nodes
                Set nodX = tvAdvertise.Nodes.Add(, , "R" & RECSET(0)("advertisement_id"), RECSET(0)("description"))
                nodX.Expanded = True
            ElseIf RECSET(0)("office_id") > 0 Then
                'Create a child node under the root node
                Set nodX = tvAdvertise.Nodes.Add("R" & RECSET(0)("parent_advertisement_id"), tvwChild, "C" & RECSET(0)("advertisement_id"), RECSET(0)("description"))
            End If
            'If inactive then set background color to gray
            If RECSET(0)("active") = 0 Then
                nodX.BackColor = RGB(211, 211, 211)
            End If
            RECSET(0).MoveNext
        Loop
    End If
End Sub
Private Sub chkActive_Click()
    
    Call LoadTreeView

End Sub

Private Sub cmbOffice_Click()

    Call LoadTreeView
        
End Sub
Private Sub optmnu_Click(Index As Integer)
Dim txtSQL$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult
Dim desc$
    
    Select Case Index
    '** This menu item has been disabled
    Case 0:   'Add First Tier Item
        With cib
            .BoxCaption = "First Tier"
            .BoxPromptText = "Enter First Tier Description:"
            .BoxDataType = ibxText
            .InputBoxValue "", desc$, m
        End With
        If m = vbCancel Then Exit Sub
        If Trim$(desc$) <> "" Then
            desc$ = FixQuote(Trim$(desc$))

            txtSQL$ = "INSERT INTO dbo.advertise (office_id, description, active, parent_advertisement_id) VALUES (0, '" & desc$ & "', 1, 0)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Call MsgBox("Data was NOT saved. Please try again.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'reload treeview control
            Call LoadTreeView
            
        End If
    
    Case 1:   'Add Second Tier Item
        If cmbOffice.ListIndex > 1 Then
            With cib
                .BoxCaption = "Second Tier (" & tvAdvertise.SelectedItem.Text & ")"
                .BoxPromptText = "Enter Second Tier Description:"
                .BoxDataType = ibxText
                .InputBoxValue "", desc$, m
            End With
            If m = vbCancel Then Exit Sub
            If Trim$(desc$) <> "" Then
                desc$ = FixQuote(Trim$(desc$))
    
                txtSQL$ = "INSERT INTO dbo.advertise (office_id, description, active, parent_advertisement_id) VALUES (" & cmbOffice.ItemData(cmbOffice.ListIndex) & ", '" & desc$ & "', 1, " & mId(tvAdvertise.SelectedItem.Key, 2) & ")"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    Call MsgBox("Data was NOT saved. Please try again.", vbExclamation, GetAppTitle)
                    Exit Sub
                End If
                
                'reload treeview control
                Call LoadTreeView
                
            End If
        Else
            Call MsgBox("An office must be selected.", vbExclamation, GetAppTitle)
        End If
        
    Case 2:   'Rename Item
        With cib
            .BoxCaption = "Rename"
            .BoxPromptText = "Enter New Description:"
            .BoxDataType = ibxText
            .TextLengthMax = 100
            .UseTextLengthRange = True
            .InputBoxValue tvAdvertise.SelectedItem.Text, desc$, m
        End With
        If m = vbCancel Then Exit Sub
        If Trim$(desc$) <> "" Then
            desc$ = FixQuote(Trim$(desc$))

            txtSQL$ = "UPDATE dbo.advertise SET description = '" & desc$ & "' WHERE advertisement_id = " & mId(tvAdvertise.SelectedItem.Key, 2)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                Call MsgBox("Data was NOT saved. Please try again.", vbExclamation, GetAppTitle)
                Exit Sub
            End If
            
            'reload treeview control
            Call LoadTreeView
            
        End If
    
    Case 3:   'Reset Active/Inactive Status
        txtSQL$ = "UPDATE dbo.advertise SET active = case when active = 1 then 0 when active = 0 then 1 end WHERE advertisement_id = " & mId(tvAdvertise.SelectedItem.Key, 2)
        If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
            Call MsgBox("Data was NOT saved. Please try again.", vbExclamation, GetAppTitle)
            Exit Sub
        End If
            
        'reload treeview control
        Call LoadTreeView
    
    End Select
    
End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0: 'close
        Unload Me
    End Select

End Sub

Private Sub Form_Activate()

    On Error Resume Next
    UnpackPrivTag Me.Tag, prvRead, prvModify, prvDelete
    If Not prvRead Then
        Unload Me
        Exit Sub
    End If
    
    Me.optmnu(0).enabled = prvModify
    Me.optmnu(1).enabled = prvModify
    Me.optmnu(2).enabled = prvModify

End Sub

Private Sub Form_Load()
Dim txtSQL$

    'load office
    txtSQL$ = "select office_id, office_name from dbo.office (nolock) where office.company_code = " & gCoID & " order by office_name"
    Call LoadBox_wText(cmbOffice, txtSQL$, 0, "[None]")
            
End Sub


Private Sub tvAdvertise_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    If tvAdvertise.SelectedItem Is Nothing Then Exit Sub
    
    'If right-click mouse button
    If Button = 2 Then
        PopupMenu mnu(1)
    End If
End Sub

Private Sub tvAdvertise_NodeClick(ByVal Node As MSComctlLib.Node)

    If tvAdvertise.SelectedItem Is Nothing Then Exit Sub

    'First Tier Item Selected
    If mId(Node.Key, 1, 1) = "R" Then
        optmnu(0).enabled = True
        optmnu(1).enabled = True
        optmnu(2).enabled = True
    'Second Tier Item Selected
    ElseIf mId(Node.Key, 1, 1) = "C" Then
        optmnu(0).enabled = False
        optmnu(1).enabled = False
        optmnu(2).enabled = True
    End If
''MsgBox "root=" & Node.Root
'MsgBox "key=" & Node.Key
'MsgBox "text=" & Node.Text
'MsgBox "fullpath=" & Node.FullPath
''MsgBox "index=" & Node.Index
'If IsObject(Node.Parent) Then
'    MsgBox "parentkey=" & Node.Parent.Key
'Else
'    MsgBox "parentkey=" & Node.Parent.Key
'End If


End Sub
