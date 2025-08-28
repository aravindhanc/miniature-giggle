VERSION 5.00
Begin VB.Form frmAddTerritory 
   Caption         =   "Territory"
   ClientHeight    =   1665
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   4470
   LinkTopic       =   "Form1"
   ScaleHeight     =   1665
   ScaleWidth      =   4470
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   828
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   120
      MaxLength       =   50
      TabIndex        =   0
      Top             =   1320
      Width           =   4185
   End
   Begin VB.CommandButton btnCan 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "Save"
      Height          =   375
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Territory Name:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   2295
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      Caption         =   "&Id Value:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2295
   End
End
Attribute VB_Name = "frmAddTerritory"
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
Dim sSQL As String
Dim entityType As String

    For i = 0 To 1
        If Len(Trim$(txtItem(i).Text)) <= 0 Then
            Call MsgBox("Enter all necessary data before Saving.", vbExclamation, GetAppTitle)
            txtItem(i).SetFocus
            Exit Sub
        End If
    Next i
    
    If gMODIFY Then
        'gMODIFY records
        txtSQL$ = "UPDATE territory SET territory_name = '" & txtItem(1).Text & "' where company_code = " & gCoID & " AND territory_id = " & txtItem(0).Text
        
        '*** Obtain all current customers for the territory id and add the customer's to the SFQueue table
        sSQL = "select   c.customer_id, c.customer_code, case when c.customer_code IN (1,8) then 'PersonAccount' else 'BusinessAccount' end as entityType " & _
                "from    customer c " & _
                "join    customer_areas  ca on ca.customer_id = c.customer_id " & _
                "join    territory_areas ta on ta.area_Id = ca.area_id " & _
                "join    territory       t  on t.territory_id = ta.territory_id " & _
                "where   t.territory_id = " & txtItem(0).Text
        If ATTEMPT(0, QUERY, sSQL, True) > 0 Then
            Do Until RECSET(0).EOF
                '*** Loop through all customers assigned to the territory id and add the customers to the appropriate EntityType in the SFQueue table.  This will upload the customer (Business Account or Person Account) into Salesforce and update the new territory name for each Account in Salesforce.
                If CInt(RECSET(0)("customer_code")) = 1 Or CInt(RECSET(0)("customer_code")) = 8 Then
                    entityType = "PersonAccount"
                Else
                    entityType = "BusinessAccount"
                End If
                txtSQL$ = txtSQL$ & "; exec dbo.[usp_crm_add_item_to_SFQueue] '" & entityType & "', " & CLng(RECSET(0)("customer_id"))
                RECSET(0).MoveNext
            Loop
        End If
        
    Else
        'add new records from grid
        txtSQL$ = "INSERT INTO territory (company_code, office_id, territory_id, territory_name) values (" & gCoID & ", " & gOffID & ", " & txtItem(0).Text & ",'" & txtItem(1).Text & "')"
    End If
    
    If ATTEMPT(0, TRANSACTION, txtSQL$, False) >= 0 Then
        gCHANGE = True
        Unload Me
    End If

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


