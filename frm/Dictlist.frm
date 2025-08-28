VERSION 5.00
Begin VB.Form frmDictList 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dictionaries"
   ClientHeight    =   6930
   ClientLeft      =   2400
   ClientTop       =   885
   ClientWidth     =   5535
   ForeColor       =   &H80000008&
   Icon            =   "Dictlist.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6930
   ScaleWidth      =   5535
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Close"
      Height          =   375
      Index           =   2
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton btnAdm 
      Caption         =   "&Open ..."
      Height          =   375
      Index           =   0
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6480
      Width           =   1095
   End
   Begin VB.ListBox lstDict 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   5715
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   5115
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   5400
      Y1              =   15
      Y2              =   15
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      Index           =   0
      X1              =   0
      X2              =   5400
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Select a Category:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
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
   Begin VB.Menu mnu 
      Caption         =   "&Help"
      Index           =   2
      Begin VB.Menu Hlpmnu 
         Caption         =   "&Contents"
         Index           =   0
      End
      Begin VB.Menu Hlpmnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu Hlpmnu 
         Caption         =   "&About"
         Index           =   2
      End
   End
End
Attribute VB_Name = "frmDictList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit ' Force variable declaration.

Dim dictArray() As String
Dim Loading As Integer

Private Sub btnAdm_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim inTxt$
Dim sAccess$, sAccess1$, sAccess2$, sAccess3$, sAccess4$, sAccess5$, sAccess6$, sAccess7$, sAccess8$
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)
ReDim param(0)

    sAccess$ = "PDEV,GRPS,YLD,ISYS,PWR,ACCT,ACCR,ACCP"
    sAccess1$ = "ISYS,PWR,PDEV"
    sAccess2$ = "ISYS"
    sAccess3$ = "ISYS,MRKT"
    sAccess4$ = "ISYS,OPS,PDEV"
    sAccess5$ = "ISYS,PWR,OPS"
    sAccess6$ = "ISYS,PWR,OPS,PDEV,ACCT,YLD,ACCP"
    sAccess7$ = "RES,PDEV,GRPS,ISYS,PWR, OPS"
    sAccess8$ = "MRKT,ISYS,PWR,ACCT,ACCP,ACCR,RES,PDEV,YLD"

    Select Case Index
    Case 0:  'open
        If Me.Tag = "D" Then 'Dictionary
        
            Select Case lstDict.ListIndex
            Case 0:   'airports
                If fCheckSec(sAccess1$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmAirport.Show vbModal  'modal
            
            Case 1:   'cancellation rules
                If fCheckSec(sAccess1$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmRule.Show vbModal  'modal
            
            Case 2:   'cities
                If fCheckSec(sAccess1$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmCity.Show vbModal  'modal
            
            Case 3:   'countries
                If fCheckSec(sAccess1$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmCountry.Show vbModal  'modal
            
            Case 4: 'database maintenence - General
                If fCheckSec(sAccess2$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmDBMain.Show vbModal
            
            Case 5: 'database maintenence - Reservations
                If fCheckSec(sAccess2$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmDBMainRes.Show vbModal
            
            Case 6:   'Departments
                frmDept.Show vbModal  'modal
            
            Case 7   'Guest Config
                frmGuest.Show vbModal  'modal
            
            Case 8:     'Supplier Amenities
                frmSupDetail.Show vbModal
            
            Case 9:   'itineraries
                If fCheckSec(sAccess7$, gSECCode) = 0 Then
                    Exit Sub
                End If
                Load frmItin
                frmItin.Tag = "0"
                frmItin.Caption = frmItin.Caption & " [Templates]"
            
                'disable template copy function
                frmItin!ldrmnu(3).Visible = False
                frmItin!ldrmnu(4).Visible = False

                frmItin.Show vbModal  'modal

            Case 10:   'lookup
                'RJC - Access is controlled within the form itself
                frmLookup.Show vbModal  'modal
            
            Case 11:   'offices
                frmOffice.Show vbModal  'modal
            
            Case 12:   'printers
                If fCheckSec(sAccess2$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmCtlPanel.Show vbModal
                
            Case 13:   'promotions
                If fCheckSec(sAccess8$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmPromotion.Show vbModal
            
            Case 14:   'assign areas to teritories
                If fCheckSec(sAccess3$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmTerrArea.Show vbModal
            
            Case 15:   'create sales rep areas
                If fCheckSec(sAccess3$, gSECCode) = 0 Then
                    Exit Sub
                End If
                Load frmArea
                frmArea.Show vbModal
                Unload frmArea
                Set frmArea = Nothing
                
            Case 16:   'create sales rep territories
                If fCheckSec(sAccess3$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmTerritory.Show vbModal
    
            Case 17:   'Sales Rep Reports
                If fCheckSec(sAccess3$, gSECCode) = 0 Then
                    Exit Sub
                End If
                'RJC - Screen not functional yet
                'frmSaleRepRpts.Show vbModal
    
            Case 18:   'Source of Business
                frmAdvertise.Show vbModal
        
            Case 19:   'states
                frmState.Show vbModal
            
            Case 20:   'system users
                frmUsr.Show vbModal

            Case 21:   'Transfers
                If fCheckSec(sAccess4$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmTransfer.Show vbModal

            Case 22:   'Schedule Changes
                frmQue.Show vbModal

            End Select
            
        ElseIf Me.Tag = "O" Then 'Operations
            Select Case lstDict.ListIndex
            Case 0:   'Documents
                frmDoc.Show vbModal
            
            Case 1:   'inventory
                frmInv.Show vbModal
                
            Case 2:   'tour status
                frmTourStatus.Show vbModal
                
            Case 3:   'res in operation
                frmOps.Show vbModal
                
            Case 4:   'res messages
                Load frmMessage
                frmMessage.lbl(0).Tag = "B"
                frmMessage.tagData = 0
                frmMessage.Show vbModal
                                       
            Case 5:   'Profit/Loss
                If fCheckSec(sAccess$, gSECCode) = 0 Then
                    Exit Sub
                End If
                inTxt$ = InputBox("Enter a Reservation #:", "Reservation Profit/Loss")
                If Val(inTxt) > 0 Then
                    Screen.MousePointer = vbHourglass
                    frmTxt = "{trip_header.trip_id} = " & Val(inTxt)
                    rptTitle = "Reservation Profit/Loss"
                    rptName = gRPTDIR & "PNL_res.rpt"
                    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
                    Screen.MousePointer = vbDefault
                End If
                
            Case 6:   'Tour Series
                frmTour.Show vbModal
                
            Case 7:   'Operations To Do Report
                If fCheckSec(sAccess5$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmRptOps1.Show vbModal    'kc mod 142
                                                                
            Case 8:   'Vendor Correspondence
                frmBooking.Show vbModal    'kc TP

            Case 9:   'Transfers
                If fCheckSec(sAccess7$, gSECCode) = 0 Then
                    Exit Sub
                End If
                frmTransfer.Show vbModal
                                
            Case 10:   'OnRequest/Waitlist Report   'kc TS
                frmRptWaitlist.Show vbModal
                                
            Case 11:   'Process Waitlist    'kc TS
                FrmWaitlist.Show vbModal
            
            Case 12:   'Schedule Changes
                frmQue.Show vbModal

            Case 13:   'Balance Due Report
                frmRptBal.Show vbModal
            
            Case 14:   'Banking Reports
                frmBankRpts.Show vbModal
                                                                
            Case 15:   'Day Tour Reports
                frmDayManifests.Show vbModal
            
            Case 16:   'Day Tour Cash Commission Reports
                frmDayCommission.Show vbModal
            
            Case 17:   'Customer Market Market Analysis
                frmMktAnalysis.Show vbModal
            
            Case 18:   'Package TBA report
                frmRptPTBA.Show vbModal
            
            Case 19:   'Tour Passenger List report
                frmRPTTourPaxList.Show vbModal
            
            End Select
        End If
        
    Case 1:  'dash

    Case 2:  'close
        Unload Me

    End Select

End Sub

Private Sub Form_Activate()
Dim i As Integer
    
    If Loading Then
        If Me.Tag = "D" Then 'Dictionary Items
              'setup dictionary list
            ReDim dictArray(23)
            dictArray(0) = "Airports"
            dictArray(1) = "Cancellation/Deposit/Final Due Rules"
            dictArray(2) = "Cities"
            dictArray(3) = "Countries"
            dictArray(4) = "Database Maintenance - General"
            dictArray(5) = "Database Maintenance - Reservations"
            dictArray(6) = "Departments"
            dictArray(7) = "Guest Configurations"
            dictArray(8) = "Supplier Amenities"
            dictArray(9) = "Itineraries"
            dictArray(10) = "Lookup Categories"
            dictArray(11) = "Offices"
            dictArray(12) = "Printer Setup"
            dictArray(13) = "Promotions/Special Fares"
            dictArray(14) = "Sales Representative  - Assign Areas to Territories"
            dictArray(15) = "Sales Representative  - Create Areas"
            dictArray(16) = "Sales Representative - Create Territories"
            dictArray(17) = "Sales Representative - Reports"
            dictArray(18) = "Source Of Business(Marketing)"
            dictArray(19) = "States"
            dictArray(20) = "System Users"
            dictArray(21) = "Transfers"
            dictArray(22) = "Schedule Changes - Air"
                       
        ElseIf Me.Tag = "O" Then 'Operations
            Const uAccess = "RES,OPS,PDEV,GRPS,ACCT,ACCP,ACCR,ISYS,PWR,YLD"
                If fCheckSec(uAccess, gSECCode) = 0 Then
                    Unload Me
                    Exit Sub
                End If

            ReDim dictArray(20)
            dictArray(0) = "Documents"
            dictArray(1) = "Inventory Control"
            dictArray(2) = "Tour Status"
            dictArray(3) = "Operator Assignments"
            dictArray(4) = "Reservation Messages"
            dictArray(5) = "Reservation Profit/Loss"
            dictArray(6) = "Tour Series"
            dictArray(7) = "Operations To Do Report" 'kc mod 142
            dictArray(8) = "Vendor Correspondence" 'kc TP
            dictArray(9) = "Tour Manifests"
            dictArray(10) = "On Request/Waitlist Report"
            dictArray(11) = "Process Waitlist"
            dictArray(12) = "Schedule Changes - Air"
            dictArray(13) = "Balance Due Report"
            dictArray(14) = "Banking Reports"
            dictArray(15) = "Day Tour Operation Reports"
            dictArray(16) = "Day Tour Commission Reports"
            dictArray(17) = "Customer Market Analysis"
            dictArray(18) = "Package TBA Report"
            dictArray(19) = "Tour Pax List Report"
        End If
        'load list
        For i = 0 To UBound(dictArray) - 1
            lstDict.AddItem dictArray(i)
        Next i
        lstDict.ListIndex = 0   'select first item
        Loading = False
    End If
    
End Sub
Private Sub Form_Load()
Dim i As Integer
    Loading = True
    App.HelpFile = GetAppName() & gHLPDIR & gHLPFLE
    Me.HelpContextID = 0   'main help screen
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim numData&
Dim Tmp&
    'unload help files
    numData& = 0
    Tmp& = WinHelp(hWnd, App.HelpFile, HELP_QUIT, ByVal numData&)
End Sub
Private Sub hlpmnu_Click(Index As Integer)
   Call ShowHelp(Index)
End Sub
Private Sub lstDict_DblClick()
    Call btnAdm_Click(0)   'select
End Sub
