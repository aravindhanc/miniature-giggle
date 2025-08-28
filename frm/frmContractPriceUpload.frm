VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmContractPriceUpload 
   Caption         =   "Import Contract Price"
   ClientHeight    =   3555
   ClientLeft      =   3825
   ClientTop       =   3690
   ClientWidth     =   8355
   LinkTopic       =   "Form1"
   ScaleHeight     =   3555
   ScaleWidth      =   8355
   Begin VB.CheckBox chkAction 
      Caption         =   "Delete Prices only"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   13
      Top             =   1680
      Width           =   2775
   End
   Begin VB.CheckBox chkAllotments 
      Caption         =   "Alllotments"
      Height          =   255
      Left            =   1560
      TabIndex        =   12
      Top             =   2880
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   2775
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   7560
      Top             =   720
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
      Width           =   3375
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   6480
      TabIndex        =   8
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton cmdUpload 
      Caption         =   "Upload"
      Height          =   495
      Left            =   5160
      TabIndex        =   7
      Top             =   1200
      Width           =   1335
   End
   Begin VB.TextBox txtBatch 
      Height          =   375
      Left            =   1560
      TabIndex        =   6
      Top             =   2160
      Width           =   3015
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   6600
      TabIndex        =   4
      Top             =   240
      Width           =   1215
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
      Width           =   3375
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Action (Opt)."
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Validation (Opt)."
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2880
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   7920
      Y1              =   2655
      Y2              =   2655
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   7935
      Y1              =   2640
      Y2              =   2640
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
      Caption         =   "Batch"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   2220
      Width           =   1095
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
      Left            =   240
      TabIndex        =   1
      Top             =   1230
      Width           =   1095
   End
   Begin VB.Menu flemnu 
      Caption         =   "Cancel"
      Index           =   0
   End
End
Attribute VB_Name = "frmContractPriceUpload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'create an array for the contract_costandprice_spreadsheet table.

Private Type contract_price_spreadsheet
    BatchID As String
    contract_id As Double
    Description As String
    code1_desc As String
    room_type_desc As String
    supplier_type_desc As String
    supplier_id As String
    supplier_name As String
    fromDate As Date
    toDate As Date
    Curr As String '(field name is Currency)
    price1 As Currency
    price2 As Currency
    price3 As Currency
    price4 As Currency
    price5 As Currency
    price6 As Currency
    price7 As Currency
    price8 As Currency
    min_comm As Integer
    max_comm As Integer
    error As String
    error_msg As String
End Type


Private Sub Check1_Click()

End Sub

Private Sub cmdSearch_Click()

    With Me.CommonDialog1
        .CancelError = False
        .DialogTitle = "Select Output Destination"
        .Filter = "Excel (*.xl*) | *.xl*"
        .ShowOpen
        If Len(.Filename) > 0 Then
            Me.txtFile = .Filename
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

Dim sSheet() As contract_price_spreadsheet
Dim txtSQL$
Dim i, j As Integer
Dim ErrorCode As Integer
Dim errorMsg As String
Dim load As Boolean
Dim response
Dim rownum As Integer
Dim rowempty As Integer

    gCHANGE = False
    txtBatch.Text = RefID()
    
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
    rownum = 1
    
    Do While Not rWorkSheet.EOF
    
        rownum = rownum + 1 ' Increment row counter
        
        ' Test if working area around spreadsheet
        If "X" & Trim(rWorkSheet.fields("Contract ID")) & Trim(rWorkSheet.fields("Description")) & Trim(rWorkSheet.fields("Meal Basis")) & "Y" = "XY" Then
            If rowempty > 15 Then
                Exit Do
            Else
                rowempty = rowempty + 1
            End If
        Else
            
            load = True
            ErrorCode = 0
            errorMsg = ""
            rowempty = 0
            
                For i = 1 To 15 ' For each currency specified in spreadsheet
                    
                    If "X" & Trim(rWorkSheet.fields("Date From " & i)) & Trim(rWorkSheet.fields("Date To " & i)) & Trim(rWorkSheet.fields("Currency " & i)) & Trim(rWorkSheet.fields("Price 1 " & i)) & "Y" <> "XY" Then
                        ' Test each currency group within row data to determine if any data to upload
                        
                        ReDim Preserve sSheet(UBound(sSheet) + 1)
                        
                        If vb6IsNull(rWorkSheet.fields("Contract ID")) Then
                            sSheet(UBound(sSheet)).contract_id = 0
                        Else
                            sSheet(UBound(sSheet)).contract_id = rWorkSheet.fields("Contract ID")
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
                        
                        If vb6IsNull(rWorkSheet.fields("Odyssey Room Type")) Then
                            sSheet(UBound(sSheet)).room_type_desc = ""
                        Else
                            sSheet(UBound(sSheet)).room_type_desc = rWorkSheet.fields("Odyssey Room Type")
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Date From " & i)) Then
                            sSheet(UBound(sSheet)).fromDate = 0
                        Else
                            If CDate(rWorkSheet.fields("Date From " & i)) = "12:00:00 AM " Then
                                ErrorCode = 15
                            Else
                                sSheet(UBound(sSheet)).fromDate = CDate(rWorkSheet.fields("Date From " & i))
                            End If
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Date To " & i)) Then
                            sSheet(UBound(sSheet)).toDate = 0
                        Else
                            If CDate(rWorkSheet.fields("Date To " & i)) = "12:00:00 AM " Then
                                ErrorCode = 15
                            Else
                                sSheet(UBound(sSheet)).toDate = CDate(rWorkSheet.fields("Date To " & i))
                            End If
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Currency " & i)) Then
                            sSheet(UBound(sSheet)).Curr = ""
                        Else
                            sSheet(UBound(sSheet)).Curr = rWorkSheet.fields("Currency " & i)
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 1 " & i)) Then
                            sSheet(UBound(sSheet)).price1 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price1 = rWorkSheet.fields("Price 1 " & i)
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 2 " & i)) Then
                            sSheet(UBound(sSheet)).price2 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price2 = CCur(rWorkSheet.fields("Price 2 " & i))
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 3 " & i)) Then
                            sSheet(UBound(sSheet)).price3 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price3 = CCur(rWorkSheet.fields("Price 3 " & i))
                        End If
                                                
                        If vb6IsNull(rWorkSheet.fields("Price 4 " & i)) Then
                            sSheet(UBound(sSheet)).price4 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price4 = rWorkSheet.fields("Price 4 " & i)
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 5 " & i)) Then
                            sSheet(UBound(sSheet)).price5 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price5 = CCur(rWorkSheet.fields("Price 5 " & i))
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 6 " & i)) Then
                            sSheet(UBound(sSheet)).price6 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price6 = CCur(rWorkSheet.fields("Price 6 " & i))
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 7 " & i)) Then
                            sSheet(UBound(sSheet)).price7 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price7 = CCur(rWorkSheet.fields("Price 7 " & i))
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Price 8 " & i)) Then
                            sSheet(UBound(sSheet)).price8 = CCur(0)
                        Else
                            sSheet(UBound(sSheet)).price8 = CCur(rWorkSheet.fields("Price 8 " & i))
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Min Comm " & i)) Then
                            sSheet(UBound(sSheet)).min_comm = 0
                        Else
                            sSheet(UBound(sSheet)).min_comm = rWorkSheet.fields("Min Comm " & i)
                        End If
                        
                        If vb6IsNull(rWorkSheet.fields("Max Comm " & i)) Then
                            sSheet(UBound(sSheet)).max_comm = 0
                        Else
                            sSheet(UBound(sSheet)).max_comm = rWorkSheet.fields("Max Comm " & i)
                        End If
                        
                        txtSQL$ = "INSERT INTO contract_price_spreadsheet " & _
                            "VALUES ('" & txtBatch.Text & "'," & rownum & "," & sSheet(UBound(sSheet)).contract_id & ", " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).Description) & "', " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).code1_desc) & "', " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).room_type_desc) & "', " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).fromDate) & "', " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).toDate) & "', " & _
                            "'', " & _
                            "'" & FixQuote(sSheet(UBound(sSheet)).Curr) & "', " & _
                            sSheet(UBound(sSheet)).price1 & ", " & _
                            sSheet(UBound(sSheet)).price2 & ", " & _
                            sSheet(UBound(sSheet)).price3 & ", " & _
                            sSheet(UBound(sSheet)).price4 & ", " & _
                            sSheet(UBound(sSheet)).price5 & ", " & _
                            sSheet(UBound(sSheet)).price6 & ", " & _
                            sSheet(UBound(sSheet)).price7 & ", " & _
                            sSheet(UBound(sSheet)).price8 & ", " & _
                            sSheet(UBound(sSheet)).min_comm & ", " & _
                            sSheet(UBound(sSheet)).max_comm & "," & _
                            " '', 0, '', 0, 0, 0, 0, ''" & _
                            ")"
                            Debug.Print txtSQL$
                            
                       
                            If ATTEMPT(0, TRANSACTION, txtSQL$, True) < 0 Then
                                sSheet(UBound(sSheet)).error = "Error - item could not be imported."
                            End If
                    End If
                Next ' Next Currency Group
        End If
        rWorkSheet.MoveNext
    Loop
        
    rWorkSheet.Close
    Set rWorkSheet = Nothing

    cn.Close
    Set cn = Nothing
    Dim x As Integer
    
    txtSQL$ = "exec dbo.usp_contract_price_upload_spreadsheet '" & txtBatch.Text & "','" & FixQuote(Trim(cmbConfig.List(cmbConfig.ListIndex))) & "'"
    
    ' Add action parameters to stored procedure
    If chkAction(0).Value = vbChecked Then
        txtSQL$ = txtSQL$ & ",'/DELETE_SEASONS?'"
    Else
        txtSQL$ = txtSQL$ & ",'/DELETE_SEASONS?/ADD_PRICES?'"
    End If
    
    x = ATTEMPT(0, TRANSACTION, txtSQL$, True)
    
    If x > 0 Then
        response = "This Contract Price Upload failed. " & vbCr & vbLf
    Else
        response = "This Contract Price Upload completed. "
        gCHANGE = True
    End If
    
    
    'Retrieve errors to display
    txtSQL$ = "select" & _
        " ccs.row_no," & _
        " ccs.error_code, ccs.error_message As errorMsg," & _
        " ccs.contract_id, ccs.description, ccs.code1_desc, room_type_desc, ccs.sale_curr" & _
        " from contract_price_spreadsheet ccs" & _
        " where BatchId = '" & txtBatch.Text & "'" & _
        " and error_code > 0" & _
        " order by row_no"
    
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        errorMsg = ""
        Do While Not RECSET(0).EOF
          
            If RECSET(0)("error_code") > 0 Then
                response = "This Contract Price Upload failed. " & vbCr & vbLf

                If Len(errorMsg) = 0 Then
                    errorMsg = "Please note the following errors: "
                End If
                errorMsg = errorMsg & vbCr & vbLf & "Row " & RECSET(0)("row_no") & ", " & RECSET(0)("contract_id") & ", " & RECSET(0)("code1_desc") & ", " & RECSET(0)("room_type_desc") & ", " & RECSET(0)("room_type_desc") & ", " & RECSET(0)("sale_curr") & ", " & ". Error(s) " & RECSET(0)("error_code") & " - " & RECSET(0)("errorMsg")
            End If
            RECSET(0).MoveNext
        Loop
    End If
    
    errorMsg = errorMsg & vbCr & vbLf & vbCr & vbLf
    
    Call MsgBox(response & errorMsg, vbOKOnly, "Response")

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
    
    txtSQL$ = "SELECT DISTINCT 0, costconfig_ref FROM contract_costandprice_config WHERE costconfig_type = 'price' ORDER BY costconfig_ref "
    Call LoadBox(cmbConfig, txtSQL$, 0)
    
End Sub

Private Sub OpenSpreadheet()
Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset
Dim i As Integer
Dim ErrMessage

    On Error GoTo ErrHandler
    
    SetMousePointer vb6Hourglass
    cmbWorkSheet.clear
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
    ErrMessage = Err.Number & ":  " & Err.Description
    SetMousePointer vb6Default
    Call MsgBox("The process failed due to error " & ErrMessage & vbCr & vbLf & "Please try again.", vbExclamation, GetAppTitle)
    txtFile.Text = ""

End Sub

