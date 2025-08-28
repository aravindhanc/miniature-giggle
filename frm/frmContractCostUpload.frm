VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmContractCostUpload 
   Caption         =   "Import Contract Cost"
   ClientHeight    =   5805
   ClientLeft      =   3825
   ClientTop       =   3690
   ClientWidth     =   8355
   LinkTopic       =   "Form1"
   ScaleHeight     =   5805
   ScaleWidth      =   8355
   Begin VB.TextBox txtError 
      Height          =   3015
      Left            =   1560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   2520
      Width           =   4935
   End
   Begin VB.TextBox txtErrorOld 
      Height          =   735
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Top             =   4560
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox chkAllotments 
      Caption         =   "Alllotments"
      Height          =   255
      Left            =   6840
      TabIndex        =   12
      Top             =   2760
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5400
      Top             =   1680
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.ComboBox cmbWorkSheet 
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Text            =   "cmbWorkSheet"
      Top             =   720
      Width           =   4095
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6600
      TabIndex        =   8
      Top             =   1680
      Width           =   1335
   End
   Begin VB.CommandButton cmdUpload 
      Caption         =   "Upload"
      Default         =   -1  'True
      Height          =   375
      Left            =   6600
      TabIndex        =   7
      Top             =   1230
      Width           =   1335
   End
   Begin VB.TextBox txtBatch 
      Height          =   375
      Left            =   1560
      TabIndex        =   6
      Top             =   1680
      Width           =   3015
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   6600
      TabIndex        =   4
      Top             =   240
      Width           =   1335
   End
   Begin VB.TextBox txtFile 
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   240
      Width           =   4935
   End
   Begin VB.ComboBox cmbConfig 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Text            =   "cmbConfig"
      Top             =   1200
      Width           =   4095
   End
   Begin MSComCtl2.DTPicker dtSeasonFrom 
      Height          =   315
      Left            =   6840
      TabIndex        =   13
      Top             =   3840
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   102694913
      CurrentDate     =   38078
   End
   Begin MSComCtl2.DTPicker dtSeasonTo 
      Height          =   315
      Left            =   6840
      TabIndex        =   14
      Top             =   4680
      Visible         =   0   'False
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   556
      _Version        =   393216
      Format          =   102694913
      CurrentDate     =   38442
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Errors:"
      Height          =   255
      Left            =   360
      TabIndex        =   19
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Season:"
      Height          =   255
      Left            =   6840
      TabIndex        =   17
      Top             =   3120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lbl 
      Caption         =   "From:"
      Height          =   255
      Index           =   4
      Left            =   6840
      TabIndex        =   16
      Top             =   3480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lbl 
      Caption         =   "To:"
      Height          =   255
      Index           =   5
      Left            =   6840
      TabIndex        =   15
      Top             =   4320
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Validation (Opt)."
      Height          =   255
      Left            =   6720
      TabIndex        =   11
      Top             =   2400
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   240
      X2              =   8160
      Y1              =   2295
      Y2              =   2295
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   240
      X2              =   8175
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Worksheet:"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   750
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch:"
      Height          =   255
      Left            =   720
      TabIndex        =   5
      Top             =   1740
      Width           =   735
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "File:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   300
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Config Type:"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   1230
      Width           =   1095
   End
   Begin VB.Menu flemnu 
      Caption         =   "Cancel"
      Index           =   0
   End
End
Attribute VB_Name = "frmContractCostUpload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type Guid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Declare Sub CoCreateGuid Lib "ole32.dll" (ByRef pguid As Guid)
Private Declare Function StringFromGUID2 Lib "ole32.dll" (ByVal rguid As Long, ByVal lpsz As Long, ByVal cchMax As Long) As Long

' ****************************************************************
' dc-mod APP-409    2015-10-22  Odyssey Contract Cost Upload Enhancement
' ****************************************************************

'create an array for the contract_costandprice_spreadsheet table.
Private Type contract_costandprice_spreadsheet
    BatchID As String
    contract_id As Double
    Description As String
    code1_desc As String
    room_type_desc As String
    supplier_type_desc As String
    supplier_id As String
    supplier_name As String
    season As Integer
    fromDate As Date
    toDate As Date
    Curr As String '(field name is Currency)
    costTwin As Currency
    costSingleSupp As Currency
    costSingleTotal As Currency
    costExtra As Currency
    Breakfast As Currency
    Lunch As Currency
    Dinner As Currency
    rateType As String
    DaysOfWeek As String
    allotment_id As String
'    shareTwin As Integer
'    shareQuad As Integer
    PST As String
    PSTRate As Currency 'decimal
    gst As String
    GSTRate As Currency 'decimal
    MinConfig As Integer
    MaxConfig As Integer
    Vouchers As String
    InvoiceComment As String
    VoucherComment As String
    error As String
    error_msg As String
End Type


Private Sub cmbConfig_Click()

    Dim txtSQL$

    txtSQL$ = "SELECT Min(season_start_Date) As season_start_Date, Max(season_end_Date) As season_end_Date FROM contract_costandprice_config "
    txtSQL$ = txtSQL$ & "WHERE costconfig_type = 'CostSheet' AND costconfig_ref = '" & FixQuote(Trim(cmbConfig.List(cmbConfig.ListIndex))) & "'"
 
     If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(0).EOF
            If RECSET(0)("season_start_Date") <> vbNull Then
                Me.dtSeasonFrom = RECSET(0)("season_start_Date")
            End If
            If RECSET(0)("season_end_Date") <> vbNull Then
                Me.dtSeasonTo = RECSET(0)("season_end_Date")
            End If
            RECSET(0).MoveNext
        Loop
    End If

End Sub

Private Sub cmdSearch_Click()

    With Me.CommonDialog1
        .CancelError = False
        .DialogTitle = "Select Output Destination"
        .Filter = "Excel (*.xl*) | *.xl*"
        .ShowOpen
        If Len(.fileName) > 0 Then
            Me.txtFile = .fileName
            Call OpenSpreadheet
            If Len(Me.txtFile) > 0 Then
                cmdUpload.enabled = True
            Else
                cmdUpload.enabled = False
            End If
        Else
            MsgBox "You have not selected a file to process", vbOKOnly, "Error"
            cmdUpload.enabled = False
        End If
    End With
    
End Sub

Private Sub cmdUpload_Click()
Dim cn As ADODB.Connection
Dim rWorkSheet As ADODB.Recordset
Dim cmd As New ADODB.Command

Dim sSheet() As contract_costandprice_spreadsheet
Dim txtSQL$
Dim i, j As Integer
Dim ErrorCode As Integer
Dim errorMsg As String
Dim load As Boolean
Dim response
Dim rowcount As Integer
Dim rownum As Integer
Dim rowempty As Integer

    gCHANGE = False
    txtBatch.Text = RefID()
    
    Me.height = 2900
    Me.Refresh
    Me.txtError.Visible = False
    
    Set cn = New ADODB.Connection
    With cn
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .ConnectionString = "Data Source=" & Me.txtFile & ";" & _
        "Extended Properties = 'Excel 12.0 Xml;HDR=YES';"
        .Open
    End With
    Set rWorkSheet = New ADODB.Recordset
    rWorkSheet.Open "SELECT * FROM [" & cmbWorkSheet.List(cmbWorkSheet.ListIndex) & "]", cn, adOpenDynamic, adLockOptimistic
    
    ReDim sSheet(0)
    
    rowempty = 0
    rowcount = 1
    errorMsg = ""
    
    Do While Not rWorkSheet.EOF
    
        rowcount = rowcount + 1

        ' Test if working area around spreadsheet
        If "X" & Trim(Trim(rWorkSheet.fields("Description")) & Trim(rWorkSheet.fields("Meal Basis")) & Trim(rWorkSheet.fields("Category 1"))) & "Y" = "XY" Then
            If rowempty > 10 Then
                Exit Do
            Else
                rowempty = rowempty + 1
            End If
        Else
            rowempty = 0
            load = True
            ErrorCode = 0
            
            ReDim Preserve sSheet(UBound(sSheet) + 1)
            
            If vb6IsNull(rWorkSheet.fields("Contract ID")) Then
                sSheet(UBound(sSheet)).contract_id = 0
            ElseIf vb6IsNumeric(rWorkSheet.fields("Contract ID")) Then
                sSheet(UBound(sSheet)).contract_id = rWorkSheet.fields("Contract ID")
            Else
                sSheet(UBound(sSheet)).contract_id = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Contract number specified is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Description")) Then
                sSheet(UBound(sSheet)).Description = ""
            Else
                sSheet(UBound(sSheet)).Description = rWorkSheet.fields("Description")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Meal Basis")) Then
                sSheet(UBound(sSheet)).code1_desc = ""
            Else
                sSheet(UBound(sSheet)).code1_desc = rWorkSheet.fields("Meal Basis")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Category 1")) Then
                sSheet(UBound(sSheet)).room_type_desc = ""
            Else
                sSheet(UBound(sSheet)).room_type_desc = rWorkSheet.fields("Category 1")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Contract Type")) Then
                sSheet(UBound(sSheet)).supplier_type_desc = ""
            Else
                sSheet(UBound(sSheet)).supplier_type_desc = rWorkSheet.fields("Contract Type")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Supplier ID")) Then
                sSheet(UBound(sSheet)).supplier_id = 0
            ElseIf vb6IsNumeric(rWorkSheet.fields("Supplier ID")) Then
                sSheet(UBound(sSheet)).supplier_id = rWorkSheet.fields("Supplier ID")
            Else
                sSheet(UBound(sSheet)).supplier_id = 0
            End If
            
            If vb6IsNull(rWorkSheet.fields("Supplier")) Then
                sSheet(UBound(sSheet)).supplier_name = ""
            Else
                sSheet(UBound(sSheet)).supplier_name = rWorkSheet.fields("Supplier")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Season")) Then
                sSheet(UBound(sSheet)).season = 0
            ElseIf vb6IsNumeric(rWorkSheet.fields("Season")) Then
                sSheet(UBound(sSheet)).season = rWorkSheet.fields("Season")
            Else
                sSheet(UBound(sSheet)).season = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Season is not a number" & vbNewLine
            End If
            
            
            If vb6IsNull(rWorkSheet.fields("Date From")) Then
                sSheet(UBound(sSheet)).fromDate = 0
            ElseIf vb6IsDate(rWorkSheet.fields("Date From")) Then
                sSheet(UBound(sSheet)).fromDate = CDate(rWorkSheet.fields("Date From"))
            Else
                sSheet(UBound(sSheet)).fromDate = 0
                errorMsg = errorMsg & "Row " & rowcount & " - From date is not a date" & vbNewLine
            End If

            
            If vb6IsNull(rWorkSheet.fields("Date To")) Then
                sSheet(UBound(sSheet)).toDate = 0
            ElseIf vb6IsDate(rWorkSheet.fields("Date To")) Then
                sSheet(UBound(sSheet)).toDate = CDate(rWorkSheet.fields("Date To"))
            Else
                sSheet(UBound(sSheet)).toDate = 0
                errorMsg = errorMsg & "Row " & rowcount & " - To date is not a date" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Currency")) Then
                sSheet(UBound(sSheet)).Curr = ""
            'dc-mod APP-409
            ElseIf Len(rWorkSheet.fields("Currency")) <> 3 Then
                errorMsg = errorMsg & "Row " & rowcount & " - Currency is not valid." & vbNewLine
            ' end
            Else
                sSheet(UBound(sSheet)).Curr = rWorkSheet.fields("Currency")
            End If
            
            
            If vb6IsNull(rWorkSheet.fields("Cost Twin")) Then
                sSheet(UBound(sSheet)).costTwin = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Cost Twin")) Then
                sSheet(UBound(sSheet)).costTwin = rWorkSheet.fields("Cost Twin")
            Else
                sSheet(UBound(sSheet)).costTwin = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Twin Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Cost Single Supplement")) Then
                sSheet(UBound(sSheet)).costSingleSupp = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Cost Single Supplement")) Then
                sSheet(UBound(sSheet)).costSingleSupp = CCur(rWorkSheet.fields("Cost Single Supplement"))
            Else
                sSheet(UBound(sSheet)).costSingleSupp = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Single Supplement Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Total Single")) Then
                sSheet(UBound(sSheet)).costSingleTotal = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Total Single")) Then
                sSheet(UBound(sSheet)).costSingleTotal = CCur(rWorkSheet.fields("Total Single"))
            Else
                sSheet(UBound(sSheet)).costSingleTotal = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Total Single Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Extra Person")) Then
                sSheet(UBound(sSheet)).costExtra = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Extra Person")) Then
                sSheet(UBound(sSheet)).costExtra = CCur(rWorkSheet.fields("Extra Person"))
            Else
                sSheet(UBound(sSheet)).costExtra = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Extra Person Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Breakfast")) Then
                sSheet(UBound(sSheet)).Breakfast = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Breakfast")) Then
                sSheet(UBound(sSheet)).Breakfast = CCur(rWorkSheet.fields("Breakfast"))
            Else
                sSheet(UBound(sSheet)).Breakfast = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Breakfast Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Lunch")) Then
                sSheet(UBound(sSheet)).Lunch = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Lunch")) Then
                sSheet(UBound(sSheet)).Lunch = CCur(rWorkSheet.fields("Lunch"))
            Else
                sSheet(UBound(sSheet)).Lunch = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Lunch Cost is not a number" & vbNewLine
            End If
                            
            If vb6IsNull(rWorkSheet.fields("Dinner")) Then
                sSheet(UBound(sSheet)).Dinner = CCur(0)
            ElseIf vb6IsNumeric(rWorkSheet.fields("Dinner")) Then
                sSheet(UBound(sSheet)).Dinner = CCur(rWorkSheet.fields("Dinner"))
            Else
                sSheet(UBound(sSheet)).Dinner = 0
                errorMsg = errorMsg & "Row " & rowcount & " - Dinner Cost is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Cost Type")) Then
                sSheet(UBound(sSheet)).rateType = 0
            Else
                sSheet(UBound(sSheet)).rateType = rWorkSheet.fields("Cost Type")
            End If
            
            ' Days of Week
            sSheet(UBound(sSheet)).DaysOfWeek = ""
            
            'Allotment Code
            sSheet(UBound(sSheet)).allotment_id = ""
                        
            ' dc-mod APP-409 TODO: Use the same logic as allote
            'If vb6IsNull(rWorkSheet.fields("Share Twin")) Then
            '    sSheet(UBound(sSheet)).shareTwin = 0
            'Else
            '    If UCase(rWorkSheet.fields("Share Twin")) = "Y" Then
             '       sSheet(UBound(sSheet)).shareTwin = 1
            '    Else
            '        sSheet(UBound(sSheet)).shareTwin = 0
            '    End If
            'End If
            
            'If vb6IsNull(rWorkSheet.fields("Share Quad")) Then
            '    sSheet(UBound(sSheet)).shareQuad = 0
            'Else
            '    If UCase(rWorkSheet.fields("Share Quad")) = "Y" Then
            '        sSheet(UBound(sSheet)).shareQuad = 1
            '    Else
            '        sSheet(UBound(sSheet)).shareQuad = 0
            '    End If
            'End If
            ' end
            
            'PST fields
            sSheet(UBound(sSheet)).PST = "X"
            
            If vb6IsNull(rWorkSheet.fields("GST$")) Then
                sSheet(UBound(sSheet)).PSTRate = 0
            ElseIf vb6IsNumeric(rWorkSheet.fields("GST$")) Then
                sSheet(UBound(sSheet)).PSTRate = rWorkSheet.fields("GST$")
            Else
                sSheet(UBound(sSheet)).PSTRate = 0
                errorMsg = errorMsg & "Row " & rowcount & " - GST $ amount is not a number" & vbNewLine
            End If
            
            ' GST field
            sSheet(UBound(sSheet)).gst = "X"
            
            If vb6IsNull(rWorkSheet.fields("GST %")) Then
                sSheet(UBound(sSheet)).GSTRate = 0
            ElseIf vb6IsNumeric(rWorkSheet.fields("GST %")) Then
                sSheet(UBound(sSheet)).GSTRate = rWorkSheet.fields("GST %")
            Else
                sSheet(UBound(sSheet)).GSTRate = 0
                errorMsg = errorMsg & "Row " & rowcount & " - GST % amount is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Min")) Then
                sSheet(UBound(sSheet)).MinConfig = 1
            ElseIf vb6IsNumeric(rWorkSheet.fields("Min")) Then
                sSheet(UBound(sSheet)).MinConfig = rWorkSheet.fields("Min")
            Else
                sSheet(UBound(sSheet)).MinConfig = 1
                errorMsg = errorMsg & "Row " & rowcount & " - Min number specified is not a number" & vbNewLine
            End If
            
            If vb6IsNull(rWorkSheet.fields("Max")) Then
                sSheet(UBound(sSheet)).MaxConfig = 99
            ElseIf vb6IsNumeric(rWorkSheet.fields("Max")) Then
                sSheet(UBound(sSheet)).MaxConfig = rWorkSheet.fields("Max")
            Else
                sSheet(UBound(sSheet)).MaxConfig = 99
                errorMsg = errorMsg & "Row " & rowcount & " - Max number specicied is not a number" & vbNewLine
            End If
            
            sSheet(UBound(sSheet)).Vouchers = 0
            
            If vb6IsNull(rWorkSheet.fields("Voucher Comment")) Then
                sSheet(UBound(sSheet)).VoucherComment = ""
            Else
                sSheet(UBound(sSheet)).VoucherComment = rWorkSheet.fields("Voucher Comment")
            End If
            
            If vb6IsNull(rWorkSheet.fields("Invoice Comment")) Then
                sSheet(UBound(sSheet)).InvoiceComment = ""
            Else
                sSheet(UBound(sSheet)).InvoiceComment = rWorkSheet.fields("Invoice Comment")
            End If
            
            txtSQL$ = "INSERT INTO contract_costandprice_spreadsheet " & _
                "VALUES ('" & txtBatch.Text & "'," & rowcount & "," & sSheet(UBound(sSheet)).contract_id & ", " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).Description) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).code1_desc) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).room_type_desc) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).supplier_type_desc) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).supplier_id) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).supplier_name) & "'," & sSheet(UBound(sSheet)).season & ", " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).fromDate) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).toDate) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).Curr) & "', " & _
                sSheet(UBound(sSheet)).costTwin & ", " & _
                sSheet(UBound(sSheet)).costSingleSupp & ", " & _
                sSheet(UBound(sSheet)).costSingleTotal & ", " & _
                sSheet(UBound(sSheet)).costExtra & ", " & _
                sSheet(UBound(sSheet)).Breakfast & ", " & _
                sSheet(UBound(sSheet)).Lunch & ", " & _
                sSheet(UBound(sSheet)).Dinner & ", " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).rateType) & "', '" & FixQuote(sSheet(UBound(sSheet)).DaysOfWeek) & "', " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).allotment_id) & "', 0,0, " & _
                "'" & FixQuote(sSheet(UBound(sSheet)).PST) & "', " & sSheet(UBound(sSheet)).PSTRate & ", '" & sSheet(UBound(sSheet)).gst & "', " & sSheet(UBound(sSheet)).GSTRate & ", " & _
                sSheet(UBound(sSheet)).MinConfig & ", " & sSheet(UBound(sSheet)).MaxConfig & ", '" & FixQuote(sSheet(UBound(sSheet)).Vouchers) & "', " & _
                "'" & sSheet(UBound(sSheet)).InvoiceComment & "','" & sSheet(UBound(sSheet)).VoucherComment & "'," & _
                "0, '', 0, '', 0, '', '', " & ErrorCode & ", '')"
                Debug.Print txtSQL$
            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                sSheet(UBound(sSheet)).error = "Error - item could not be imported."
            End If
        End If
        
        rWorkSheet.MoveNext
    Loop
        
    rWorkSheet.Close
    Set rWorkSheet = Nothing

    cn.Close
    Set cn = Nothing
    Dim x As Integer
     
    ' dc-mod APP409
    txtSQL$ = "SELECT COUNT(*) FROM Contract_costandprice_spreadsheet WHERE batchid = '" & txtBatch.Text & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) <= 0 Then
    
        response = "The Contract Cost Loadsheet is empty. " & vbCr & vbLf
    
    Else
    
        txtSQL$ = "exec dbo.usp_ContractCostUpload_spreadsheet '" & txtBatch.Text & "','" & FixQuote(Trim(cmbConfig.List(cmbConfig.ListIndex))) & "'"
        
        If chkAllotments.Value = vbChecked Then
            txtSQL$ = txtSQL$ & ",'ALLOTMENT'"
        Else
            txtSQL$ = txtSQL$ & ",''"
        End If
        
        txtSQL$ = txtSQL$ & ", '" & Format(dtSeasonFrom, "dd mmm yyyy") & "', '" & Format(dtSeasonTo, "dd mmm yyyy") & "'"
        
        If errorMsg = "" Then ' No errors determined during data preparation test
    
            x = ATTEMPT(0, TRANSACTION, txtSQL$, True)
            
            If x > 0 Then
                response = "This Contract Cost Upload failed. " & vbCr & vbLf
            Else
                response = "This Contract Cost Upload completed. "
                gCHANGE = True
            End If
            
            'Retrieve errors to display
            txtSQL$ = "select" & _
                " ccs.row_no," & _
                " ccs.error_code, ccs.error_message As errorMsg," & _
                " ccs.contract_id, ccs.description, ccs.code1_desc,room_type_desc," & _
                " ccs.currency as spreadsheet_curr" & _
                " from contract_costandprice_spreadsheet ccs" & _
                " where BatchId = '" & txtBatch.Text & "'" & _
                " and error_code > 0" & _
                " order by row_no"
            
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                errorMsg = ""
                Do While Not RECSET(0).EOF
                  
                    If RECSET(0)("error_code") > 0 Then
                        response = "This Contract Cost Upload failed. " & vbCr & vbLf
        
                        If Len(errorMsg) = 0 Then
                            errorMsg = "Please note the following errors: "
                        End If
                        errorMsg = errorMsg & vbCr & vbLf & "Row " & RECSET(0)("row_no") & ", " & RECSET(0)("contract_id") & ", " & RECSET(0)("code1_desc") & ", " & RECSET(0)("room_type_desc") & ". Error " & RECSET(0)("error_code") & " - " & RECSET(0)("errorMsg")
                    End If
                    RECSET(0).MoveNext
                Loop
            End If
            
        Else 'No errors determined during data preparation test
        
            response = "This Contract Cost Upload failed. " & vbCr & vbLf
            errorMsg = "Please note the following errors: " & vbCr & vbLf & errorMsg
        End If

    End If
    ' end
      
    Call MsgBox(response, vbOKOnly, "Response")
      
    If errorMsg <> "" Then
        'Data validation fails
        errorMsg = errorMsg & vbNewLine & vbNewLine
        Me.txtError.Text = errorMsg
        Me.height = 6500
        Me.Refresh
        Me.txtError.Visible = True
    End If
        

End Sub

Private Sub Command3_Click()
    Call flemnu_Click(0)
End Sub

Private Sub flemnu_Click(Index As Integer)
    Unload Me
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    cmbWorkSheet.clear
    cmbConfig.clear
    
    cmdUpload.enabled = False
    
    txtSQL$ = "SELECT DISTINCT 0, costconfig_ref FROM contract_costandprice_config WHERE costconfig_type = 'CostSheet' ORDER BY costconfig_ref"
    Call LoadBox(cmbConfig, txtSQL$, 0)
    
    If Month(Now()) < 4 Then
        Me.dtSeasonFrom = DateSerial(Year(Now) - 1, 4, 1)
        Me.dtSeasonTo = DateSerial(Year(Now), 3, 31)
    Else
        Me.dtSeasonFrom = DateSerial(Year(Now), 4, 1)
        Me.dtSeasonTo = DateSerial(Year(Now) + 1, 3, 31)
    End If
    
    Me.height = 2900
    Me.Refresh
    Me.txtError.Visible = False
    
End Sub

Private Sub OpenSpreadheet()
Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset
Dim i As Integer
Dim errMessage

    On Error GoTo ErrHandler
    
    SetMousePointer vb6Hourglass
    cmbWorkSheet.clear
'    Set cn = New ADODB.Connection
    Set cn = New ADODB.Connection
    
    With cn
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .ConnectionString = "Data Source=" & Me.txtFile & ";" & _
        "Extended Properties = 'Excel 12.0 Xml;HDR=YES';"
        .Open
    End With
    
    Set rs = cn.OpenSchema(adSchemaTables)

    Do While Not rs.EOF
        cmbWorkSheet.AddItem rs.fields(2).Value
        cmbWorkSheet.ItemData(cmbWorkSheet.NewIndex) = i
        i = i + 1
        rs.MoveNext
    Loop
    cmbWorkSheet.ListIndex = 0
rs.Close
Set rs = Nothing

SetMousePointer vb6Default
Exit Sub

ErrHandler:
    errMessage = Err.Number & ":  " & Err.Description
    SetMousePointer vb6Default
    Call MsgBox("The process failed due to error " & errMessage & vbCr & vbLf & "Please try again.", vbExclamation, GetAppTitle)
    txtFile.Text = ""

End Sub


Private Function vb6IsNumeric(anyThing As Variant) As Boolean
    vb6IsNumeric = False
    On Error Resume Next
    If IsNumeric(anyThing) Then vb6IsNumeric = True
End Function


Private Function vb6IsDate(anyThing As Variant) As Boolean
    vb6IsDate = False
    On Error Resume Next
    If IsDate(anyThing) Then vb6IsDate = True
End Function




