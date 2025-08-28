VERSION 5.00
Begin VB.MDIForm mdiSTArchive 
   BackColor       =   &H8000000C&
   Caption         =   "Spacetrack Archive"
   ClientHeight    =   5610
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   8610
   Icon            =   "mdiSTArchive.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu menFile 
      Caption         =   "&File"
      Begin VB.Menu menFileUser 
         Caption         =   "&User Setup"
      End
      Begin VB.Menu menFileB1 
         Caption         =   "-"
      End
      Begin VB.Menu menFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu menRes 
      Caption         =   "&Reservations"
      Begin VB.Menu menResBkng 
         Caption         =   "&Bookings"
      End
      Begin VB.Menu menResB1 
         Caption         =   "-"
      End
      Begin VB.Menu menResAgen 
         Caption         =   "&Agents"
      End
      Begin VB.Menu menResTour 
         Caption         =   "&Tours"
      End
      Begin VB.Menu menResPTFM 
         Caption         =   "&Precursor Tours"
      End
      Begin VB.Menu menResGRDM 
         Caption         =   "&Ground Resources (GRDM)"
      End
      Begin VB.Menu menResB2 
         Caption         =   "-"
      End
      Begin VB.Menu menResCP 
         Caption         =   "&Cost/Price Enquiry"
      End
   End
   Begin VB.Menu menAcct 
      Caption         =   "&Accounts"
      Begin VB.Menu menAcctGL 
         Caption         =   "&General Ledger Enquiry"
      End
      Begin VB.Menu menAcctTB 
         Caption         =   "Print &Trial Balance"
      End
      Begin VB.Menu menAcctb1 
         Caption         =   "-"
      End
      Begin VB.Menu menAcctCred 
         Caption         =   "&Creditors Enquiry"
      End
      Begin VB.Menu menAcctAPVF 
         Caption         =   "&Vendors"
      End
      Begin VB.Menu menAcctB2 
         Caption         =   "-"
      End
      Begin VB.Menu menAcctDebt 
         Caption         =   "&Debtors Enquiry"
      End
      Begin VB.Menu menAcctInvc 
         Caption         =   "Debtors Enquiry by &Invoice"
      End
      Begin VB.Menu menAcctCUSM 
         Caption         =   "C&ustomers"
      End
   End
End
Attribute VB_Name = "mdiSTArchive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub MDIForm_Unload(Cancel As Integer)
    Dim i   As Integer
    Do Until Forms.Count < 2
        For i = 0 To Forms.Count - 1
            If Forms(i).Name <> Me.Name Then
                Unload Forms(i)
                Exit For
            End If
        Next i
    Loop
    Unload Me
End Sub
Private Sub menAcctAPVF_Click()
    frmVendors.Show
End Sub
Private Sub menAcctCred_Click()
    frmAPEnq.Show
End Sub
Private Sub menAcctCUSM_Click()
    frmCUSM.Show
End Sub
Private Sub menAcctDebt_Click()
    frmAREnq.Show
End Sub
Private Sub menAcctGL_Click()
    frmGLEnq.Show
End Sub
Private Sub menAcctInvc_Click()
    frmInvcEnq.Show
End Sub
Private Sub menAcctTB_Click()
    frmTrialBal.Show
End Sub
Private Sub menFileExit_Click()
    Unload Me
End Sub
Private Sub menFileUser_Click()
    frmUsers.Show
End Sub
Private Sub menResAgen_Click()
    frmAgents.Show
End Sub
Private Sub menResBkng_Click()
    frmBkng.Show
End Sub
Private Sub menResCP_Click()
    frmCostPrce.Show
End Sub
Private Sub menResGRDM_Click()
    frmtblRGRD.Show
End Sub
Private Sub menResPTFM_Click()
    frmtblPRTR.Show
End Sub
Private Sub menResTour_Click()
    frmTours.Show
End Sub
