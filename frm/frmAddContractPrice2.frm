VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAddContractPrice2 
   Caption         =   "Contract Pricing"
   ClientHeight    =   8055
   ClientLeft      =   510
   ClientTop       =   810
   ClientWidth     =   12540
   ClipControls    =   0   'False
   Icon            =   "frmAddContractPrice2.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8055
   ScaleWidth      =   12540
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton btnsel 
      Caption         =   "Temp Update"
      Height          =   315
      Index           =   11
      Left            =   11205
      Style           =   1  'Graphical
      TabIndex        =   53
      Top             =   7680
      Width           =   1185
   End
   Begin VB.TextBox txtConfigRef 
      Height          =   285
      Left            =   7920
      TabIndex        =   52
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   825
   End
   Begin VB.ListBox lstContractRoom 
      Height          =   5010
      Left            =   135
      Style           =   1  'Checkbox
      TabIndex        =   22
      Top             =   2565
      Width           =   2625
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Normal"
      Height          =   315
      Index           =   10
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   2160
      Width           =   960
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Wide"
      Height          =   315
      Index           =   9
      Left            =   1845
      Style           =   1  'Graphical
      TabIndex        =   50
      Top             =   2160
      Width           =   915
   End
   Begin VB.ComboBox cmbContractGroup 
      Height          =   315
      ItemData        =   "frmAddContractPrice2.frx":000C
      Left            =   90
      List            =   "frmAddContractPrice2.frx":000E
      TabIndex        =   49
      Tag             =   "1"
      Top             =   360
      Width           =   2625
   End
   Begin VB.CheckBox chkLinkSeason 
      Caption         =   "Link season prices"
      Height          =   195
      Left            =   10560
      TabIndex        =   48
      Top             =   2655
      Value           =   1  'Checked
      Width           =   1680
   End
   Begin VB.TextBox txtBatchId 
      Height          =   285
      Left            =   8820
      TabIndex        =   47
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   825
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Save"
      Height          =   315
      Index           =   8
      Left            =   10575
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   6795
      Width           =   870
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Retrieve"
      Height          =   315
      Index           =   6
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   6795
      Width           =   870
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Update Prices"
      Height          =   315
      Index           =   7
      Left            =   11205
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   7245
      Width           =   1185
   End
   Begin VB.ComboBox cmbContract 
      Height          =   315
      ItemData        =   "frmAddContractPrice2.frx":0010
      Left            =   90
      List            =   "frmAddContractPrice2.frx":0012
      TabIndex        =   30
      Tag             =   "1"
      Top             =   1125
      Width           =   2625
   End
   Begin VB.ComboBox cmbPriceConfig 
      Height          =   315
      Left            =   3195
      Style           =   2  'Dropdown List
      TabIndex        =   28
      Tag             =   "1"
      Top             =   675
      Width           =   2040
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Clear All"
      Height          =   315
      Index           =   5
      Left            =   1845
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   1800
      Width           =   915
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Select All"
      Height          =   315
      Index           =   3
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   1800
      Width           =   960
   End
   Begin VB.ListBox lstPriceCurr 
      Height          =   1635
      Left            =   3195
      Style           =   1  'Checkbox
      TabIndex        =   18
      Top             =   1035
      Width           =   2040
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   315
      Index           =   2
      Left            =   11145
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   1800
      Width           =   1095
   End
   Begin VB.ComboBox cmbPriceAction 
      Height          =   315
      ItemData        =   "frmAddContractPrice2.frx":0014
      Left            =   6840
      List            =   "frmAddContractPrice2.frx":0024
      TabIndex        =   12
      Tag             =   "1"
      Top             =   7260
      Width           =   4230
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   5400
      TabIndex        =   9
      Tag             =   "S"
      Top             =   630
      Width           =   195
   End
   Begin VB.TextBox txtContractId2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      DataField       =   "SIC"
      DataSource      =   "DataCtl(0)"
      Enabled         =   0   'False
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10890
      TabIndex        =   7
      Text            =   "156"
      Top             =   90
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   2
      Left            =   5400
      TabIndex        =   21
      Tag             =   "S"
      Top             =   1350
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   3
      Left            =   5400
      TabIndex        =   27
      Tag             =   "S"
      Top             =   1710
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   4
      Left            =   5400
      TabIndex        =   33
      Tag             =   "S"
      Top             =   2070
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   5
      Left            =   5400
      TabIndex        =   39
      Tag             =   "S"
      Top             =   2430
      Width           =   195
   End
   Begin VB.CheckBox chkcostdate 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   1
      Left            =   5400
      TabIndex        =   15
      Tag             =   "S"
      Top             =   990
      Width           =   195
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Report"
      Height          =   315
      Index           =   4
      Left            =   11145
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2160
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Clear prices"
      Height          =   315
      Index           =   1
      Left            =   11145
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Create Prices"
      Height          =   315
      Index           =   0
      Left            =   11145
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   675
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   0
      Left            =   5700
      TabIndex        =   11
      Top             =   630
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   75169793
      CurrentDate     =   38078
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   1
      Left            =   5700
      TabIndex        =   17
      Top             =   990
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   2
      Left            =   5700
      TabIndex        =   23
      Top             =   1350
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   3
      Left            =   5700
      TabIndex        =   29
      Top             =   1710
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   4
      Left            =   5700
      TabIndex        =   35
      Top             =   2070
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Index           =   5
      Left            =   5700
      TabIndex        =   41
      Top             =   2430
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   1
      Left            =   6975
      TabIndex        =   19
      Top             =   990
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   2
      Left            =   6975
      TabIndex        =   25
      Top             =   1350
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   3
      Left            =   6975
      TabIndex        =   31
      Top             =   1710
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   4
      Left            =   6975
      TabIndex        =   37
      Top             =   2070
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   5
      Left            =   6975
      TabIndex        =   43
      Top             =   2430
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   75169793
      CurrentDate     =   36525
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Index           =   0
      Left            =   6975
      TabIndex        =   13
      Top             =   630
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   75169793
      CurrentDate     =   38442
   End
   Begin MSDataGridLib.DataGrid grdPrice 
      Height          =   3705
      Left            =   2970
      TabIndex        =   34
      Top             =   2925
      Width           =   9465
      _ExtentX        =   16695
      _ExtentY        =   6535
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3081
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox cmbBatch 
      Height          =   315
      ItemData        =   "frmAddContractPrice2.frx":0112
      Left            =   3960
      List            =   "frmAddContractPrice2.frx":0114
      TabIndex        =   44
      Tag             =   "1"
      Top             =   6795
      Width           =   6555
   End
   Begin VB.ComboBox cmbPriceUploadConfig 
      Height          =   315
      Left            =   3600
      Style           =   2  'Dropdown List
      TabIndex        =   46
      Tag             =   "1"
      Top             =   7290
      Width           =   1950
   End
   Begin VB.Label lbl 
      Caption         =   "Contract:"
      Height          =   240
      Index           =   1
      Left            =   180
      TabIndex        =   32
      Top             =   810
      Width           =   1590
   End
   Begin VB.Label lbl 
      Caption         =   "Price Configuration:"
      Height          =   255
      Index           =   8
      Left            =   3240
      TabIndex        =   20
      Top             =   360
      Width           =   1575
   End
   Begin VB.Label lbl 
      Caption         =   "Existing Price Action:"
      Height          =   390
      Index           =   10
      Left            =   5625
      TabIndex        =   14
      Top             =   7245
      Width           =   1080
   End
   Begin VB.Label lbl 
      Caption         =   "Contract Group:"
      Height          =   240
      Index           =   9
      Left            =   180
      TabIndex        =   10
      Top             =   90
      Width           =   1590
   End
   Begin VB.Label lbl 
      Caption         =   "Contract No:"
      Height          =   255
      Index           =   6
      Left            =   9810
      TabIndex        =   8
      Top             =   90
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Label lbl 
      Caption         =   "To:"
      Height          =   255
      Index           =   5
      Left            =   7035
      TabIndex        =   3
      Top             =   390
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "From:"
      Height          =   255
      Index           =   4
      Left            =   5760
      TabIndex        =   2
      Top             =   390
      Width           =   735
   End
   Begin MSForms.TabStrip tabSeason 
      Height          =   2835
      Left            =   2955
      TabIndex        =   1
      Top             =   30
      Width           =   255
      ListIndex       =   0
      Size            =   "450;5001"
      Items           =   "Tab1;Tab2;"
      TipStrings      =   ";;"
      Names           =   "Tab1;Tab2;"
      NewVersion      =   -1  'True
      TabsAllocated   =   2
      Tags            =   ";;"
      TabData         =   2
      Accelerator     =   ";;"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      TabState        =   "3;3"
   End
   Begin VB.Label lbl 
      Caption         =   "Board / Room Type:"
      Height          =   240
      Index           =   0
      Left            =   180
      TabIndex        =   0
      Top             =   1485
      Width           =   2040
   End
   Begin VB.Label lbl 
      Caption         =   "Config:"
      Height          =   255
      Index           =   7
      Left            =   2925
      TabIndex        =   45
      Top             =   7290
      Width           =   615
   End
   Begin VB.Label lbl 
      Caption         =   "Fare Batch:"
      Height          =   255
      Index           =   3
      Left            =   2925
      TabIndex        =   42
      Top             =   6795
      Width           =   945
   End
End
Attribute VB_Name = "frmAddContractPrice2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Base 0

Private Declare Function LockWindowUpdate Lib "user32" (ByVal hWndLock As Long) As Long
Dim f As ADODB.Field
Dim Loading As Integer
Dim Nseason As Integer
Dim pardtDateData() As Date
Dim pariCheckData() As Integer
Dim parcuCostData() As Currency
Dim piCostRec As Integer
Dim piCostType As Integer
Dim piDateRec As Integer
Dim piRoomType As Integer
Dim piShareQuad As Integer
Dim piShareTwin As Integer
Dim piTabNew As Integer
Dim piTabOld As Integer
Dim piVoucherPrint As Integer
Dim psDaysOfWeek As String
Dim psRefId As String
Dim psSQL As String
Dim psSQLField As String
Dim psSQLHeader As String
Dim psSQLRow As String
Dim rs As New ADODB.Recordset
Dim rsContractRoom As ADODB.Recordset
Dim rsCurrPrice As New ADODB.Recordset
Dim rsProductPrice As New ADODB.Recordset
Dim rsProductPriceClone As New ADODB.Recordset

' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long

Private Sub btnsel_Click(Index As Integer)

Dim frmTxt$
Dim frmGrpTxt$
Dim i As Integer
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String

    Call tabSeason_Change

    Select Case Index
       
        Case 0:         'Create Prices
            psRefId = RefID()
            
            If FnValidateData("CREATE") = "Pass" Then
                ' Validation check passes records for uploading
                            
                On Error GoTo UploadErr
    
                Call RecordsetPickUpdate(rsContractRoom, Me.lstContractRoom, "pickref")
                Call RecordsetPickUpdate(rsCurrPrice, Me.lstPriceCurr, "pickref")

                Call LoadBatchData(Me, 0, 1)
                Call LoadBatchData(Me, 6, 2)
                Call LoadBatchData(Me, 12, 3)
        
                i = ATTEMPT(0, TRANSACTION, psSQL, False)
                
'                psSQL = "Fail"
'                If cmbPriceAction.List(cmbCostAction.ListIndex) = _
'                    "2. New Contract or Stop procedure if current costs exist" Then
'                    psSQL = "SELECT * FROM contract_costandprice_import WHERE RefId = '" & psRefId & "' AND Date_Validate = 'Fail'"
'                    i = ATTEMPT(0, QUERY, psSQL, False)
'                        If i > 0 Then
'                            MsgBox "Procedure halted - Costs already exist"
'                        Else
'                            psSQL = "Pass"
'                        End If
'                Else
'                    psSQL = "Pass"
'                End If
                
                gCHANGE = True
        
                psSQL = "exec usp_contract_price '" & psRefId & "', 'CREATE'"
        
                Call LoadRecordset(rs, rsProductPrice, psSQL)
                    If rsProductPrice.state = adStateOpen Then
                        Call LoadGrid(rsProductPrice, grdPrice)
                        Call FormatGrid(grdPrice, "GRID")
                        Me.cmbBatch.Text = ""
                        Me.btnSel(8).enabled = True
                    Else
                        Me.btnSel(8).enabled = False
                        Me.cmbBatch.Text = ""
                        MsgBox "No prices could be created"
                    End If
        
            End If
        
        Case 1:         'Create prices
        
            psSQL = "exec usp_contract_price '11_11', 'CREATE'"
            Call LoadRecordset(rs, rsProductPrice, psSQL)
            Call LoadGrid(rsProductPrice, grdPrice)
            Call FormatGrid(grdPrice, "GRID")

        Case 2:         'Close
            Unload Me
    
        Case 3:         'Select all contracts
            Call ListBoxPickUpdate(Me.lstContractRoom, "SELECT")
    
        Case 4:         'Creates Contract Price Report
    
            If FnValidateData("SAVE") = "Pass" Then
                If Left(Me.cmbBatch, 6) <> "#Ref -" Then
                    Call MdSaveBatch("New")
                Else
                    Call MdSaveBatch("Existing")
                End If
            
                frmTxt$ = ""
                frmGrpTxt = ""
                ReDim sort(0)
                ReDim subfrmTxt(0)
                ReDim param(1)
                param(1) = Me.txtBatchId.Text
                
                rptTitle = "Contract Price Report"
                rptName = gRPTDIR & "contract_price.rpt"
                Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
            End If
         
        Case 5:         'Deselect all contracts
            Call ListBoxPickUpdate(Me.lstContractRoom, "DESELECT")
    
        Case 6:         'Retrieve previously saved batch
            
            If Me.cmbBatch.ListIndex > -1 Then
                Me.txtBatchId = Me.cmbBatch.ItemData(Me.cmbBatch.ListIndex)
                psSQL = "exec usp_contract_price '" & Me.cmbBatch.ItemData(Me.cmbBatch.ListIndex) & "', 'RETRIEVE'"
        
                Call LoadRecordset(rs, rsProductPrice, psSQL)
                Call LoadGrid(rsProductPrice, grdPrice)
                Call FormatGrid(grdPrice, "GRID")
                Me.btnSel(8).enabled = True
            End If
            
        Case 7:         'Load fares into Live
                        
            If Me.cmbBatch.ListIndex > -1 Then
                Me.txtBatchId = Me.cmbBatch.ItemData(Me.cmbBatch.ListIndex)
                psRefId = Me.txtBatchId.Text
            End If
                
            If Me.cmbPriceUploadConfig.ListIndex > -1 Then
                Me.txtConfigRef.Text = Trim(Me.cmbPriceUploadConfig.List(Me.cmbPriceUploadConfig.ListIndex))
            End If
                
            Select Case cmbPriceAction.List(cmbPriceAction.ListIndex)
                Case "1. Adding new season to existing contract (DELETE prices)"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'MODIFY_SEASON', 1"
                Case "2. New Contract or Stop procedure if current prices exist"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'CHECK_DATES', 0"
                Case "3. Delete existing prices for all future seasons"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'DELETE_FUTURE', 0"
                Case "4. Adding new season to existing contract (DO NOT delete prices)"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'MODIFY_SEASON', 0"
                '**NOT USED
                'Case "5. Delete all existing prices for all seasons"
                '    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'DELETE_ALL_SEASONS', 0"
            End Select
            
            'Load prices
            i = ATTEMPT(0, TRANSACTION, psSQL, False)
            
            psSQL = "Fail"
            
            If i < 0 Then
                MsgBox "Price update failed"
            Else
                'Test if season checking required
                If cmbPriceAction.List(cmbPriceAction.ListIndex) = _
                    "2. New Contract or Stop procedure if current prices exist" Then
                    psSQL = "SELECT * FROM contract_price_batch WHERE batch_Id = '" & Me.txtBatchId.Text & "' AND action_result = 'Fail'"
                    i = ATTEMPT(0, QUERY, psSQL, False)
                        If i > 0 Then
                            MsgBox "Procedure halted - Prices already exist"
                        Else
                            psSQL = "Pass"
                        End If
                Else
                    psSQL = "Pass"
                End If
                                
                ' Synchronise costs and price season dates
                If psSQL = "Pass" Then
                    psSQL = "exec usp_contract_dates_match '" & psRefId & "',0, 'PRICE_UPLOAD'"
                    i = ATTEMPT(0, TRANSACTION, psSQL, False)
                        If i <= 0 Then
                            MsgBox "Price update completed"
                        ElseIf i = 2 Then
                            MsgBox "Price update failed"
                        End If
                End If
            End If
        
        Case 8:         'Saves batch
            If FnValidateData("SAVE") = "Pass" Then
                If Left(Me.cmbBatch, 6) <> "#Ref -" Then
                    Call MdSaveBatch("New")
                Else
                    Call MdSaveBatch("Existing")
                End If
                MsgBox "Procedure has completed"
            End If
        Case 9:         'Wide View
            Me.lstContractRoom.width = 4500
    
        Case 10:        'Normal View
            Me.lstContractRoom.width = 2625
    
        Case 11:        'Create Prices (Temporary Fix). This option is to be removed
            If Me.cmbBatch.ListIndex > -1 Then
                Me.txtBatchId = Me.cmbBatch.ItemData(Me.cmbBatch.ListIndex)
                psRefId = Me.txtBatchId.Text
            End If
                
            If Me.cmbPriceUploadConfig.ListIndex > -1 Then
                Me.txtConfigRef.Text = Trim(Me.cmbPriceUploadConfig.List(Me.cmbPriceUploadConfig.ListIndex))
            End If
                
            Select Case cmbPriceAction.List(cmbPriceAction.ListIndex)
                Case "1. Adding new season to existing contract (DELETE prices)"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'MODIFY_SEASON', 1"
                Case "2. New Contract or Stop procedure if current prices exist"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'CHECK_DATES', 0"
                Case "3. Delete existing prices for all future seasons"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'DELETE_FUTURE', 0"
                Case "4. Adding new season to existing contract (DO NOT delete prices)"
                    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'MODIFY_SEASON', 0"
                '**NOT USED
                'Case "5. Delete all existing prices for all seasons"
                '    psSQL = "usp_contract_price_upload '" & Me.txtBatchId.Text & "','" & Me.txtConfigRef.Text & "', 'DELETE_ALL_SEASONS', 0"
            End Select
            
            'Load prices
            i = ATTEMPT(0, TRANSACTION, psSQL, False)
                                            
            ' Synchronise costs and price season dates
            psSQL = "exec usp_contract_dates_match '" & psRefId & "',0, 'PRICE_UPLOAD'"
            i = ATTEMPT(0, TRANSACTION, psSQL, False)
            MsgBox "Prices updated"
    End Select
    
    Exit Sub

UploadErr:
        
    Call MsgBox("The specified costs cannot be uploaded." & vbCrLf & Err.Number & " : " & Err.Description, vbOKOnly, "Notice")
    Screen.MousePointer = vbDefault
    Exit Sub
    
End Sub

Private Sub chkCon_Click()

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub

Private Sub chkcostdate_Click(Index As Integer)

    With Me
        If .chkcostdate(Index).Value = 1 Then
            .dtSeasonFrom.item(Index).enabled = True
            .dtSeasonTo.item(Index).enabled = True
        Else
            .dtSeasonFrom.item(Index).enabled = False
            .dtSeasonTo.item(Index).enabled = False
        End If
    End With
    
End Sub


Private Sub chkselldate_Click(Index As Integer)

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub


Private Sub dtItem_Change(Index As Integer)

    If Loading Then Exit Sub
    
    btnSel(0).enabled = True
    
End Sub


Private Sub cmbConfig_Click()

Dim i As Integer

    'psSQL = "SELECT DISTINCT dbo.lookup.id, dbo.lookup.description FROM dbo.lookup INNER JOIN " & _
    '      "dbo.contract_costandprice_config ON dbo.lookup.id = dbo.contract_costandprice_config.code1 " & _
    '      "WHERE (dbo.lookup.type = 'BOARD ARRANGEMENT') AND (dbo.contract_costandprice_config.costconfig_ref = '" & Trim(cmbConfig.List(cmbConfig.ListIndex)) & "')"
    
    'Call LoadBox(lstBoardType, psSQL, -1)
    'Call ListBoxPickUpdate(Me.lstBoardType, "SELECT")

End Sub


Private Sub cmbBatch_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        If cmbBatch.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbBatch.Text)) <= 0 Then Exit Sub
        psSQL = "select batch_id, '#Ref - ' + convert(nvarchar(50), batch_id) + ' ' + batch_desc as Ref from contract_price_batch WHERE convert(nvarchar(50), batch_id) + batch_desc like '%" & FixQuote(Trim(Me.cmbBatch.Text)) & "%' order by batch_id"
        Call LoadBox(cmbBatch, psSQL, 0)
            If Me.cmbBatch.ListIndex > -1 Then
                Me.txtBatchId = Me.cmbBatch.ItemData(Me.cmbBatch.ListIndex)
                Me.btnSel(8).enabled = False
            Else
                Me.btnSel(8).enabled = True
            End If
    End If

End Sub

Private Sub cmbContract_Click()

Dim i As Integer

    If cmbContract <> "" Then
        'KC Mod 2507, 24 Oct 2007
        'Include supplier_code in group by list.
        psSQL = "select contract.contract_id, room_type_id, code1, " & _
            "min(dbo.udf_guest_desc_2 (contract.contract_id, contract.supplier_code, 1, room_type_id, code1, 'CONTRACTPRICE')) as ref_desc, " & _
            "'XXX' as pickref " & _
            "from contract_detail " & _
            "inner join contract on " & _
            "contract_detail.contract_id = contract.contract_id " & _
            "where contract.contract_id = " & Me.cmbContract.ItemData(Me.cmbContract.ListIndex()) & " " & _
            "group by contract.supplier_code, contract.contract_id, room_type_id, code1, dbo.udf_guest_desc_2 (contract.contract_id, contract.supplier_code, 1, room_type_id, code1, 'CONTRACTPRICE')" & _
            "order by " & _
            "dbo.udf_guest_desc_2 (contract.contract_id, contract.supplier_code, 1, room_type_id, code1, 'CONTRACTDESC'), " & _
            "ref_desc "
            
'            "and guest_config_id = 1 " & _

        Call LoadRecordset(rs, rsContractRoom, psSQL)
        Call LoadListBoxFromRecordset(rsContractRoom, Me.lstContractRoom, "ref_desc")
        Call ListBoxPickUpdate(Me.lstContractRoom, "SELECT")
    
    End If

End Sub

Private Sub cmbContract_KeyPress(KeyAscii As Integer)
        
        If KeyAscii = 13 Then
            If Len(Trim(cmbContract.Text)) <= 0 Then Exit Sub
                If IsNumeric(cmbContract.Text) = True Then
                    psSQL = "select contract_id, convert(varchar(50), contract_id) + ' - ' + description as contract_desc from contract_view WHERE (contract_id = " & Trim(cmbContract.Text) & ") order by description"
                Else
                    psSQL = "select contract_id, convert(varchar(50), contract_id) + ' - ' + description as contract_desc from contract_view WHERE (description like '%" & FixQuote(Trim(cmbContract.Text)) & "%') order by description"
                End If
            Call LoadBox(cmbContract, psSQL, 0)
        End If
    
End Sub

Private Sub cmbContractType_Click()
    
    Call ClearCostData
    piTabOld = 99
    piTabNew = 0
    Call tabSeason_Change

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
    If Loading Then Exit Sub
    If KeyAscii = 13 Then
        'If cmbSupplier.ListIndex >= 0 Then Exit Sub
        'If Len(Trim(cmbSupplier.text)) <= 0 Then Exit Sub
        'psSQL = "select supplier_id, name from supplier WHERE name like '" & FixQuote(Trim(cmbSupplier.text)) & "%' order by name"
        'Call LoadBox(cmbSupplier, psSQL, 0)
    End If

End Sub



Private Sub cmbContractGroup_Click()

    Dim i As Integer

    If cmbContractGroup <> "" Then
        psSQL = "select top 100 percent dbo.contract_detail.contract_id, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, " & _
            "min(dbo.udf_guest_desc_2(dbo.contract_detail.contract_id, 1, 1, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, 'CONTRACTPRICE')) as ref_desc, " & _
            "'XXX' as pickref " & _
            "from dbo.contract_detail " & _
            "inner join dbo.contract_group ON dbo.contract_group.contract_id = dbo.contract_detail.contract_id " & _
            "where (dbo.contract_group.group_desc = '" & Me.cmbContractGroup.List(Me.cmbContractGroup.ListIndex()) & "') " & _
            "group by dbo.contract_detail.contract_id, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, dbo.udf_guest_desc_2(dbo.contract_detail.contract_id, 1, 1, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, 'CONTRACTDESC'), " & _
            "dbo.contract_detail.contract_id, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, dbo.udf_guest_desc_2(dbo.contract_detail.contract_id, 1, 1, dbo.contract_detail.room_type_id, dbo.contract_detail.code1, 'CONTRACTPRICE') " & _
            "order by " & _
            "dbo.udf_guest_desc_2 (dbo.contract_detail.contract_id, 1, 1, room_type_id, code1, 'CONTRACTDESC'), " & _
            "ref_desc "

'            "where (dbo.contract_detail.guest_config_id = 1) " & _

        Call LoadRecordset(rs, rsContractRoom, psSQL)
        Call LoadListBoxFromRecordset(rsContractRoom, Me.lstContractRoom, "ref_desc")
        Call ListBoxPickUpdate(Me.lstContractRoom, "SELECT")
    
    End If

End Sub

Private Sub cmbContractGroup_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        If Len(Trim(cmbContractGroup.Text)) <= 0 Then Exit Sub
        psSQL = "select top 100 percent  min(group_id) AS group_id, group_desc from dbo.contract_group WHERE group_desc like '%" & FixQuote(Trim(cmbContractGroup.Text)) & "%' group by group_desc order by group_desc"
        Call LoadBox(cmbContractGroup, psSQL, 0)
    End If

End Sub

Private Sub cmbPriceConfig_Click()

Dim i As Integer

    If cmbPriceConfig <> "" Then
        psSQL = "select config_type, sale_curr, 'XXX' as pickref " & _
            "from contract_price_config " & _
            "where config_type = '" & Me.cmbPriceConfig.List(Me.cmbPriceConfig.ListIndex) & "' " & _
            "order by sale_curr"
    
            Call LoadRecordset(rs, rsCurrPrice, psSQL)
            Call LoadListBoxFromRecordset(rsCurrPrice, Me.lstPriceCurr, "sale_curr")
            Call RecordsetPickUpdate(rsCurrPrice, Me.lstPriceCurr, "pickref")
            Call ListBoxPickUpdate(Me.lstPriceCurr, "SELECT")
    End If

End Sub

Private Sub Form_Activate()

Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim x As Integer


ReDim pariCheckData(17, 1)
    ' 1 - Checkbox Enabled/Disabled
ReDim parcuCostData(17, 2)
    ' 1 - Cost - Person 1
    ' 2 - Cost - Person 2
ReDim pardtDateData(17, 2)
    ' 1 - Date From
    ' 2 - DateTo

piTabOld = 99

Me.height = 8430
    
    If Loading Then
        With Me
            Call ClearCostData
                ' Ensure all costs are set to zero
                With .tabSeason
                    .Left = 2970
                    .Top = 30
                    .width = 5685
                    .height = 2835
                    .clear
                    With .tabs
                        .Add "Seas1", "Season 1"
                        .Add "Seas2", "Season 2"
                        .Add "Seas3", "Season 3"
                    End With
                End With
        End With
        
        Nseason = 0

' Load configurations
        psSQL = "SELECT Max(config_id) as id, config_type FROM contract_price_config GROUP BY config_type ORDER BY config_type"
        Call LoadBox(cmbPriceConfig, psSQL, 0)

        psSQL = "SELECT Max(costconfig_id) as id, costconfig_ref FROM contract_costandprice_config WHERE costconfig_type = 'Price' GROUP BY costconfig_ref ORDER BY costconfig_ref "
        Call LoadBox(cmbPriceUploadConfig, psSQL, 0)

        Me.cmbPriceAction.ListIndex = 0

' Load contracts
        If Loading Then Exit Sub
        If cmbContract.ListIndex >= 0 Then Exit Sub
        If Len(Trim(cmbContract.Text)) <= 0 Then Exit Sub
        psSQL = "select contract_id, contract_name & ' - ' & description from contract_view WHERE description like '" & FixQuote(Trim(cmbContract.Text)) & "%' order by description"
        Call LoadBox(cmbContract, psSQL$, 0)
        Me.dtSeasonFrom(0).SetFocus
            ' Set cursor to first position
        Loading = False

    End If
    
    Loading = False
    
End Sub

Private Sub Form_Load()

Dim i As Integer

    Loading = True
    piCostRec = 5
    piDateRec = 5
'    Call PositionForm(Me, Screen.ActiveForm, 200, 500)

    Call InitForm(Me)
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub lstPriceCurr_Click()

    Call RecordsetPickUpdate(rsCurrPrice, lstPriceCurr, "pickref")

End Sub

Private Sub tabSeason_Change()

    piTabNew = Me.tabSeason.SelectedItem.Index
    
' Move data from form into array
    Select Case piTabOld
        Case 0
            Call LoadCostDataArray(Me, 0, 0)
                ' First cost tab
        Case 1
            Call LoadCostDataArray(Me, 6, 6)
                ' Second cost tab
        Case 2
            Call LoadCostDataArray(Me, 12, 12)
                ' Third cost tab
    End Select

' Move data from array into form
    Select Case piTabNew
        Case 0
            Call LoadFormDataArray(Me, 0, 0)
                ' First cost tab
        Case 1
            Call LoadFormDataArray(Me, 6, 6)
                ' Second cost tab
        Case 2
            Call LoadFormDataArray(Me, 12, 12)
                ' Third cost tab
    End Select
    
    piTabOld = piTabNew
    
End Sub


Private Sub LoadFormDataArray(pvObj, pvArrayPosDate, pvArrayPosCost)
' This routine moves data from the array into the form
' The tab number determines which position in the array the data is written into

Dim i As Integer

    With pvObj
        
        ' Dates
        For i = 0 To piDateRec
            
            If pardtDateData(i + pvArrayPosDate, 1) <> vbEmpty Then
                pvObj.dtSeasonFrom(i).Value = _
                    pardtDateData(i + pvArrayPosDate, 1)
            End If
            
            If pardtDateData(i + pvArrayPosDate, 2) <> vbEmpty Then
                pvObj.dtSeasonTo(i).Value = _
                    pardtDateData(i + pvArrayPosDate, 2)
            End If

            ' Dates activated
            pvObj.chkcostdate(i).Value = _
                Int(pariCheckData(i + pvArrayPosDate, 1))

            If pvObj.chkcostdate(i).Value = vbUnchecked Then
                pvObj.dtSeasonFrom(i).enabled = False
                pvObj.dtSeasonTo(i).enabled = False
            ElseIf pvObj.chkcostdate(i).Value = vbChecked Then
                pvObj.dtSeasonFrom(i).enabled = True
                pvObj.dtSeasonTo(i).enabled = True
            End If
        Next
    End With
    
End Sub


Private Sub LoadCostDataArray(pvObj, pvArrayPosDate, pvArrayPosCost)
' This routine moves data from the form into the form
' The tab number determines which position in the array the data is written from

Dim i As Integer
    
    With pvObj
        For i = 0 To piDateRec
            pardtDateData(i + pvArrayPosDate, 1) = _
                pvObj.dtSeasonFrom(i).Value
            pardtDateData(i + pvArrayPosDate, 2) = _
                pvObj.dtSeasonTo(i).Value
            pariCheckData(i + pvArrayPosDate, 1) = _
                pvObj.chkcostdate(i).Value
        Next
        
    End With
    
End Sub

Private Function RefID()

    Dim psVarA As String
    psVarA = Format(Now, "hhmmss")
    
    Randomize
    psVarA = psVarA & "_" & Format(9999 * Rnd, "0000")
    
    RefID = psVarA

End Function


Private Sub LoadBatchData(pvObj As Object, pvStartDate As Integer, pvSeason As Integer)

    Dim i As Integer
    
    rsContractRoom.MoveFirst
        Do Until rsContractRoom.EOF
            rsCurrPrice.MoveFirst
            
                Do Until rsCurrPrice.EOF
                    If rsContractRoom("pickref").Value = "YES" And rsCurrPrice("pickref").Value = "YES" Then
            
                        psSQL = ""
                        psSQL = "INSERT INTO contract_costandprice_import (refId, contract_id, room_type_id, code1, config_type, sale_curr, season, " & _
                                "start_date1, end_date1, start_date2, end_date2, start_date3, end_date3, start_date4, end_date4, start_date5, end_date5, start_date6, end_date6) "
                        
                        psSQL = psSQL & "VALUES (" & _
                             "'" & psRefId & "', '" & rsContractRoom("contract_id").Value & "', '" & rsContractRoom("room_type_id").Value & "', '" & rsContractRoom("code1").Value & "', '" & rsCurrPrice("config_type").Value & "', '" & rsCurrPrice("sale_curr").Value & "', '" & pvSeason & "', "
                
                            For i = 0 To piDateRec
                                If pariCheckData(i + pvStartDate, 1) = 1 And Trim(pardtDateData(i + pvStartDate, 1)) <> "" And Trim(pardtDateData(i + pvStartDate, 2)) <> "" Then
                                    psSQL = psSQL & _
                                        "'" & Format(pardtDateData(i + pvStartDate, 1), gDateFmt) & "', "
                                    psSQL = psSQL & _
                                        "'" & Format(pardtDateData(i + pvStartDate, 2), gDateFmt) & "'"
                                Else
                                    psSQL = psSQL & "NULL, NULL"
                                End If
                                    
                                If i < piDateRec Then
                                    psSQL = psSQL & ", "
                                End If
                            Next
        
                        psSQL = psSQL & ")"
                    
                        i = ATTEMPT(0, TRANSACTION, psSQL, False)
                    End If
                    rsCurrPrice.MoveNext
                Loop
            rsContractRoom.MoveNext
        Loop

End Sub


Private Sub ClearCostData()
'  This module resets all cost and date data
        
    Dim i As Integer
    Dim j As Integer
    
        ' Set first item
        If Month(Date) < 4 Then
            i = Year(Date)
        Else
            i = Year(Date) + 1
        End If
    
        ' Dates
        For j = 0 To UBound(pardtDateData, 1) - 1
            pardtDateData(j, 1) = DateSerial(i, 4, 1)
            pardtDateData(j, 2) = DateSerial(i + 1, 3, 31)
            pariCheckData(j, 1) = vbUnchecked
        Next
        
        pariCheckData(0, 1) = vbChecked
        
        ' Costs
        For i = 0 To UBound(parcuCostData, 1) - 1
            For j = 0 To UBound(parcuCostData, 2) - 1
                parcuCostData(i, j) = 0
            Next
        Next

End Sub


Private Function FnValidateData(psType As String)
' This function validates data on the form
' The value passed back in the function determines where the upload will proceed.
' and includes the error message

    Dim i As Integer
    Dim j As Integer
    Dim msValidateTest As String
    Dim msValidateTest2 As String
    
    msValidateTest = "Pass"
    
        If UCase(psType) = "CREATE" Then
            
            If Me.lstContractRoom.ListCount = 0 Then
                    msValidateTest = "No contract/room type has been selected"
            End If
                
            If msValidateTest = "Pass" Then
                msValidateTest2 = "Fail"
                    For i = 0 To Me.lstContractRoom.ListCount - 1
                        If Me.lstContractRoom.Selected(i) = True Then
                            msValidateTest2 = "Pass"
                        End If
                    Next
                    
                If msValidateTest2 = "Fail" Then
                    msValidateTest = "No contract/room type has been selected"
                End If
            End If
                
            If msValidateTest = "Pass" Then
                msValidateTest2 = "Fail"
                    For i = 0 To Me.lstPriceCurr.ListCount - 1
                        If Me.lstPriceCurr.Selected(i) = True Then
                            msValidateTest2 = "Pass"
                        End If
                    Next
                    
                If msValidateTest2 = "Fail" Then
                    msValidateTest = "No currency has been selected"
                End If
            End If
                
                
            If msValidateTest = "Pass" Then
                
                For i = 0 To UBound(pardtDateData, 1) - 1
                    For j = 0 To UBound(pardtDateData, 1) - 1
                        If pariCheckData(i, 1) > 0 And pariCheckData(j, 1) > 0 And i <> j Then
                            If pardtDateData(i, 1) >= pardtDateData(j, 1) And pardtDateData(i, 1) <= pardtDateData(j, 2) Then
                                msValidateTest = "Season dates overlap"
                            ElseIf pardtDateData(i, 2) >= pardtDateData(j, 1) And pardtDateData(i, 1) <= pardtDateData(j, 2) Then
                                msValidateTest = "Season dates overlap"
                            End If
                        End If
                    Next
                    
                    If pariCheckData(i, 1) > 0 And pardtDateData(i, 2) < pardtDateData(i, 1) Then
                        msValidateTest = "End of Season earlier than start of season"
                    End If
                Next
            End If
        End If
        
        If UCase(psType) = "SAVE" Then
            If Me.cmbBatch.Text = "" Then
                msValidateTest = "No batch name specified"
            End If
        End If

        If msValidateTest <> "Pass" Then
            MsgBox "Procedure terminated - " & msValidateTest
        End If

    FnValidateData = msValidateTest

End Function


Private Function LoadRecordset(prsRecsetSource As Recordset, prsRecset As Recordset, psSQLTemp As String)
' Thios function creates and loads data into a recordset

    Dim pvVarA As String

    Set prsRecset = New ADODB.Recordset
    Set prsRecsetSource = New ADODB.Recordset
    
    If prsRecset.state = adStateOpen Then prsRecset.Close
        
    prsRecset.CursorType = adOpenDynamic
    prsRecsetSource.Open psSQLTemp, gDB, adOpenDynamic, adLockBatchOptimistic, adCmdText
    
        With prsRecsetSource
            If .RecordCount > 0 Then
                For Each f In .fields
                    prsRecset.fields.Append f.Name, f.Type, f.DefinedSize, adFldMayBeNull
                Next
    
                .MoveFirst
                prsRecset.Open
    
                Do Until .EOF
                    prsRecset.AddNew
                        For Each f In .fields
                            prsRecset(f.Name).Value = prsRecsetSource(f.Name).Value
                        Next
                    .MoveNext
                Loop
            End If
        End With
        
    prsRecsetSource.Close
    Set prsRecsetSource = Nothing

End Function


Private Function LoadListBoxFromRecordset(prsRecset As Recordset, plstListBox As ListBox, psField As String)

    plstListBox.clear

    If prsRecset.RecordCount <= 0 Then Exit Function
        With prsRecset
            .MoveFirst
                Do Until prsRecset.EOF
                    plstListBox.AddItem (prsRecset(psField).Value)
                    prsRecset.MoveNext
                Loop
        End With

End Function



Private Function RecordsetPickUpdate(prsRecset As Recordset, plstListBox As ListBox, psField As String)

    Dim i As Integer
    
    If prsRecset.RecordCount <= 0 Then Exit Function
            With prsRecset
                i = 0
                .MoveFirst
                    Do Until prsRecset.EOF
                        If plstListBox.Selected(i) = True Then
                            prsRecset(psField).Value = "YES"
                            prsRecset.Update
                        Else
                            prsRecset(psField).Value = "XXX"
                            prsRecset.Update
                        End If
                        i = i + 1
                        prsRecset.MoveNext
                    Loop
            End With

End Function


Private Function LoadGrid(prsRecset As Recordset, pgrdData As DataGrid)

    Dim i As Integer

    Set pgrdData.DataSource = prsRecset

End Function
    

Private Function FormatGrid(pgrdData As DataGrid, psType As String)

    Dim i As Integer
    
    Select Case UCase(psType)
    
        Case "GRID"
            With pgrdData
                For i = 0 To .Columns.count - 1
                        
                    Select Case UCase(.Columns.item(i).DataField)
                        
                        Case "BATCH_ID"
                            .Columns.item(i).width = 0
                        Case "CODE1"
                            With .Columns.item(i)
                                .width = 0
                            End With
                        Case "CONFIG_TYPE"
                            .Columns.item(i).width = 0
                        Case "CONTRACT_ID"
                            With .Columns.item(i)
                                .width = 0
                            End With
                        Case "COST_SINGLE_CURR"
                            .Columns.item(i).width = 0
                        Case "COST_SINGLE_LOCAL"
                            With .Columns.item(i)
                                .width = 0
                                .Alignment = dbgRight
                                .NumberFormat = "#,##0.00"
                            End With
                        Case "COST_TWIN_CURR"
                            .Columns.item(i).width = 0
                        Case "COST_TWIN_LOCAL"
                            With .Columns.item(i)
                                .width = 0
                                .Alignment = dbgRight
                                .NumberFormat = "#,##0.00"
                            End With
                        Case "CURRENCY"
                            .Columns.item(i).width = 0
                        Case "CURRENCY_CODE"
                            .Columns.item(i).width = 0
                        Case "DESCR"
                            With .Columns.item(i)
                                .width = 2000
                                .Locked = True
                            End With
                        Case "END_DATE"
                            With .Columns.item(i)
                                .width = 1000
                                .Locked = True
                            End With
                        Case "END_DATE_MAX"
                            .Columns.item(i).width = 0
                        Case "MARKUP"
                            With .Columns.item(i)
                                .width = 400
                            End With
                        Case "PRICE_TWIN_CURR"
                            With .Columns.item(i)
                                .width = 1000
                                .Alignment = dbgRight
                                .NumberFormat = "#,##0.00"
                            End With
                        Case "PRICE_SINGLE_CURR"
                            With .Columns.item(i)
                                .width = 1000
                                .Alignment = dbgRight
                                .NumberFormat = "#,##0.00"
                            End With
                        Case "REC_ID"
                            .Columns.item(i).width = 0
                        Case "REF"
                            .Columns.item(i).width = 0
                        Case "ROOM_TYPE_ID"
                            With .Columns.item(i)
                                .width = 0
                            End With
                        Case "ROUNDING"
                            .Columns.item(i).width = 0
                        Case "SALE_CURR"
                            With .Columns.item(i)
                                .width = 600
                                .Locked = True
                            End With
                        Case "SEASON"
                            With .Columns.item(i)
                                .width = 600
                                .Locked = True
                            End With
                        Case "START_DATE"
                            With .Columns.item(i)
                                .width = 1000
                                .Locked = True
                            End With
                        Case "START_DATE_MIN"
                            .Columns.item(i).width = 0
                    End Select
                
                Next
            
            End With
            
    End Select

End Function


Private Sub grdPrice_AfterColEdit(ByVal ColIndex As Integer)

    Dim pvVarA As String
    
    ' Recalc prices and margins
        With Me.grdPrice
            If UCase(.Columns.item(.col).DataField) = "PRICE_TWIN_CURR" Then
                .Columns.item("MARKUP").Text = Int(((Val(.Columns.item("PRICE_TWIN_CURR").Text) / Val(.Columns.item("cost_twin_curr").Text)) - 1) * 100)
            ElseIf UCase(.Columns.item(.col).DataField) = "MARKUP" Then
                .Columns.item("PRICE_TWIN_CURR").Text = Int(Val(.Columns.item("COST_TWIN_CURR").Text) * (1 + (Val(.Columns.item("MARKUP").Text) / 100)))
                .Columns.item("PRICE_SINGLE_CURR").Text = Int(Val(.Columns.item("COST_SINGLE_CURR").Text) * (1 + (Val(.Columns.item("MARKUP").Text) / 100)))
            End If
        End With

    If Me.chkLinkSeason.Value = vbChecked Then
        Me.Refresh
        Call WriteRecordset(Me.grdPrice, rsProductPrice)
    End If
    
End Sub


Public Sub StopFormUpdating(f As Form)
  Dim Err As Long

  Err = LockWindowUpdate(f.hwnd)
End Sub


Public Sub AllowFormUpdating()
  Dim Err As Long

  Err = LockWindowUpdate(0)

End Sub


Private Sub WriteRecordset(pdGrid As DataGrid, prsRecset As Recordset)
' Thios function writes data back from a grid into a recordset

    Dim f As Field
    Dim piVarA As Integer
    Dim piVarB As Double
    Dim piVarC As Integer
    Dim piVarD As String
    Dim piVarE As Integer
    Dim psVarA As String
            
        With prsRecset

            psVarA = .fields("ref").Value
            piVarA = .fields("rec_id").Value
            piVarB = .fields("markup").Value
            piVarC = .fields("price_twin_curr").Value
            piVarD = .fields("price_single_curr").Value
            
            ' Check and update matched season records
            .MoveFirst
                Do Until .EOF
                    .Find "ref = '" & psVarA & "'"
                    If .EOF = True Then
                        Exit Do
                    Else
                        If piVarA <> .fields("rec_id").Value Then
                            .fields("markup").Value = piVarB
                            .fields("price_twin_curr").Value = piVarC
                            .fields("price_single_curr").Value = piVarD
                        End If
                    End If
                    .MoveNext
                Loop
            .UpdateBatch
            
            ' Relocate cursor in original row
            .MoveFirst
                
                Do Until .EOF
                    .Find "rec_id = '" & piVarA & "'"
                        For piVarB = 1 To 8
                            On Error Resume Next
                                .MoveNext
                            On Error GoTo 0
                        Next
                        
                        If .EOF = True Then
                            .MoveLast
                        End If
                        
                        For piVarB = 1 To 8
                            If piVarA = .fields("rec_id").Value Then
                                Exit For
                            Else
                                On Error Resume Next
                                    .MovePrevious
                                On Error GoTo 0
                            End If
                        Next
                        Exit Do
                Loop
        End With
        
    grdPrice.SetFocus

End Sub


Private Sub MdSaveBatch(psType)

    Dim pvVarA As String
    Dim i As Integer

    Set rs = New ADODB.Recordset

    psSQL = ""

    Call StopFormUpdating(Me)

        If psType = "New" Then
            If rs.state = adStateOpen Then rs.Close
            
            ' Get new batch Id
            rs.Open "contract_price_batch", gDB, adOpenDynamic, adLockOptimistic
            rs.AddNew
            rs("batch_desc").Value = Me.cmbBatch.Text
            rs("create_date").Value = Now()
            rs("lastupdate_date").Value = Now()
            rs.Update
            pvVarA = rs("batch_id").Value
            rs.Close
            Set rs = Nothing
            
            'Assign batch_id to records
            rsProductPrice.MoveFirst
            
                Do Until rsProductPrice.EOF
                    rsProductPrice("batch_id").Value = pvVarA
                    rsProductPrice.MoveNext
                Loop
                rsProductPrice.UpdateBatch
            'Assign batch_id to ref textbox
            Me.txtBatchId = pvVarA
        Else
            pvVarA = Me.txtBatchId.Text
            psSQL = "UPDATE contract_price_batch SET lastupdate_date = '" & Format(Now(), gDateFmtLng) & "'" & _
                "WHERE batch_id = " & pvVarA & ";"
        
'            i = -100
'
'            On Error Resume Next
'                i = rsProductPrice.RecordCount
'            On Error GoTo 0
        
'                If i <> -100 Then
                    rsProductPrice.MoveFirst
                        Do Until rsProductPrice.EOF
                            rsProductPrice("batch_id").Value = Me.txtBatchId.Text
                            rsProductPrice.MoveNext
                        Loop
                    rsProductPrice.UpdateBatch
'                End If
                
        End If
        
    'Delete existing data
    psSQL = psSQL & "DELETE FROM contract_price_batch_detail WHERE batch_id = " & pvVarA & "; "
    
    'Save data
'    Set rsProductPriceClone = rsProductPrice
    
    
    With rsProductPrice
        ' Update batch (may want to save over another batch so need to do)
                
        .MoveFirst
        psSQLHeader = ""
        psSQLHeader = "INSERT INTO contract_price_batch_detail ("
            'Field names
            For Each f In .fields
                psSQLHeader = psSQLHeader & f.Name & ","
            Next
        psSQLHeader = Left(psSQLHeader, Len(psSQLHeader) - 1) & ") "


            Do Until .EOF
                
                psSQLRow = ""
                psSQLRow = psSQLHeader & "VALUES ("
                    'Field values
                    For Each f In .fields
                            psSQLField = ""
'                            If f.Type = 135 Or f.Type = 200 Then
'                                psSQL = psSQL & "'"
'                            End If
                            
                            psSQLField = f.Value
                            
                            Select Case f.Type
                                Case 135
                                    psSQLField = "'" & Format(f.Value, gDateFmt) & "'"
                                Case 200
                                    psSQLField = "'" & FixQuote(f.Value) & "'"
                            End Select
                            
'                            If f.Type = 135 Or f.Type = 200 Then
'                                psSQLField = "'"
'                                    If f.Type = 135 Then
'                                        psSQLField = psSQLField & Format(f.Value, gDateFmt)
'                                    Else
'                                        psSQLField = psSQLField & f.Value
'                                    End If
'                                psSQLField = psSQLField & "'"
'                            Else
'                                psSQLField = f.Value
'                            End If
                            
'                            If f.Type = 135 Or f.Type = 200 Then
'                                psSQLField = psSQL & "'"
'                            End If
                        psSQLRow = psSQLRow & psSQLField & ","
                    Next
               
                psSQLRow = Left(psSQLRow, Len(psSQLRow) - 1)
                psSQL = psSQL & psSQLRow & ");"
                
                .MoveNext
            Loop
            psSQL = Left(psSQL, Len(psSQL) - 1)
    End With
    
    
    Call AllowFormUpdating
    
    i = ATTEMPT(0, TRANSACTION, psSQL, False)
    
        If i >= 0 Then
            If psType = "New" Then
                Me.cmbBatch.Text = "#Ref - " & pvVarA & " " & Me.cmbBatch.Text
            End If
        Else
            MsgBox "Procedure did not complete - please contact help desk"
        End If

End Sub


Private Function ListBoxPickUpdate(plstListBox As ListBox, psType As String)

    Dim i As Integer
    
        For i = 0 To plstListBox.ListCount - 1
            If UCase(psType) = "SELECT" Then
                plstListBox.Selected(i) = True
            ElseIf UCase(psType) = "DESELECT" Then
                plstListBox.Selected(i) = False
            End If
        Next

End Function

