VERSION 5.00
Begin VB.Form frmAcctList 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Accounting Setup"
   ClientHeight    =   4935
   ClientLeft      =   2595
   ClientTop       =   2805
   ClientWidth     =   5985
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4935
   ScaleWidth      =   5985
   Begin VB.CommandButton cmdHelp 
      Caption         =   "&Help"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   4440
      Width           =   1095
   End
   Begin VB.ListBox lstDict 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   3960
      Left            =   120
      TabIndex        =   3
      Top             =   360
      Width           =   5715
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4440
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Open ..."
      Height          =   375
      Index           =   0
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4440
      Width           =   1095
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Select a Category:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3135
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Open ..."
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmAcctList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.
Dim Loading As Integer
Dim dictArray() As String

Private Sub btnAdm_Click(Index As Integer)
    
    Call flemnu_Click(Index)
                            
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim comp$
Dim frmTxt$

    Select Case Index
    Case 0:  'select
        Select Case Me.Tag
        Case "STP":
       
            Select Case lstDict.ListIndex
            Case 0:   'Company
                frmCompany.Show vbModal
                
            Case 1:   'Currency
                frmCurrency.Show vbModal
                 
            Case 2:   'GL
                frmGL.Show vbModal
            
            Case 3:     'Gst
                frmGST.Show vbModal
                
            Case 4:   'Journal
                frmJrnl.Show vbModal
                
            Case 5:   'Suppliers
                frmSupplier.Show vbModal
                
            Case 6: 'user preferances
                frmUserPref.Show vbModal
                
            Case 7:   'Web Online Payment (setup)
                frmWebPayment.Show vbModal
                
            Case 8:   'Web Online Payment defaults (Assign)
                frmDeptPayment.Show vbModal
                
            End Select
        
        Case "RPT":     'Reports & Statements
            Select Case lstDict.ListIndex
                Case 0: 'Statements
                    frmStatements.Show vbModal
                    
                Case 1: 'Reports
                    frmJourRpt.tagData = "CS"
                    frmJourRpt.Show vbModal
                    
                Case 2:
                    frmProfitLossRpt.Show vbModal
                
                Case 3: 'Sales/Market Reports
                    frmSalesMarket.Show vbModal
            End Select
        End Select
        
    Case 1:  'dash

    Case 2:  'close
        Unload Me

    End Select

End Sub

Private Sub Form_Activate()
Dim i As Integer
   
    If Loading Then
        'setup list
        If Me.Tag = "STP" Then
            Unload frmAcctList
            frmAcctList.Tag = "STP"
            frmAcctList.Show
            
            ReDim dictArray(9)
            dictArray(0) = "Company"
            dictArray(1) = "Currency"
            dictArray(2) = "General Ledger Accounts"
            dictArray(3) = "GST/VAT"
            dictArray(4) = "Journal"
            dictArray(5) = "Supplier/Vendor Information"
            dictArray(6) = "User Preferences"
            dictArray(7) = "Web Online Payment Defaults (Setup)"
            dictArray(8) = "Web Online Payment Defaults (Assign To Departments) "
                
        ElseIf Me.Tag = "RPT" Then
            Unload frmAcctList
            frmAcctList.Tag = "RPT"
            frmAcctList.Show
               
            ReDim dictArray(4)
            dictArray(0) = "Statements"
            dictArray(1) = "Supplier/Customer History Report"
            dictArray(2) = "Sales, Profit/Loss Reports"
            dictArray(3) = "Sales/Marketing Reports"
       End If
      
        'load list
        On Error Resume Next
        For i = 0 To UBound(dictArray) - 1
            lstDict.AddItem dictArray(i)
        Next i
        
        lstDict.ListIndex = 0   'select first item
        On Error GoTo 0
        Loading = False
   End If
     
End Sub

Private Sub Form_Load()
Dim i As Integer

    Loading = True
    'center form on screen
    Call PlaceForm(Me)

End Sub
Private Sub lstDict_DblClick()
    
    Call btnAdm_Click(0)   'select

End Sub

