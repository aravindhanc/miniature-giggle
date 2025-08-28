VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmTourBoardUpload 
   Caption         =   "Tour Board Correspondence"
   ClientHeight    =   5175
   ClientLeft      =   3825
   ClientTop       =   3690
   ClientWidth     =   8220
   LinkTopic       =   "Form1"
   ScaleHeight     =   5175
   ScaleWidth      =   8220
   Begin VB.TextBox txtBatch 
      Height          =   375
      Left            =   1560
      TabIndex        =   11
      Top             =   1320
      Width           =   3375
   End
   Begin VB.TextBox txtError 
      Height          =   2535
      Left            =   1560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Top             =   2400
      Visible         =   0   'False
      Width           =   4935
   End
   Begin VB.CommandButton cmdUpload 
      Caption         =   "Upload"
      Default         =   -1  'True
      Height          =   375
      Left            =   5160
      TabIndex        =   7
      Top             =   840
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   7440
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.ComboBox cmbWorkSheet 
      Height          =   315
      Left            =   1560
      TabIndex        =   5
      Text            =   "cmbWorkSheet"
      Top             =   840
      Width           =   3375
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6600
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   6600
      TabIndex        =   2
      Top             =   360
      Width           =   1335
   End
   Begin VB.TextBox txtFile 
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Top             =   360
      Width           =   4935
   End
   Begin VB.Label Label8 
      Caption         =   "Board Import:"
      Height          =   255
      Left            =   480
      TabIndex        =   12
      Top             =   0
      Width           =   1335
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Errors"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   2400
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lblMessage 
      Height          =   255
      Left            =   1560
      TabIndex        =   8
      Top             =   1800
      Width           =   3255
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   120
      X2              =   8040
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Worksheet:"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   870
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   1380
      Width           =   1095
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "File:"
      Height          =   255
      Left            =   960
      TabIndex        =   1
      Top             =   420
      Width           =   495
   End
   Begin VB.Menu mnu 
      Caption         =   "File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Booking"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "Confimation"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "Cancellation"
         Index           =   2
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "Close"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmTourBoardUpload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'create an array for the contract_costandprice_spreadsheet table.

Private Type contract_price_spreadsheet
    BatchID As String
    error As String
    error_msg As String
End Type


Private Type FormulaErrorCheck
    error_code As String
    error_msg As String
End Type

Dim Err11 As FormulaErrorCheck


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

On Error GoTo ErrHandler:
    Dim xlsApp As Object
    Dim xlsWB1 As Object
    Dim xlsWS1 As Object
    'Opening the Excel source data file to parse
    Dim col As Integer
    Dim errorMsg As String
    Dim headingrow As Integer
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    Dim l As Integer
    Dim m As Integer
    Dim maxrow As Integer
    Dim maxcol As Integer
    Dim piContract As Integer
    Dim piContractType As Integer
    Dim piCorrespondence As Integer
    Dim piDayFrom As Integer
    Dim piDayTo As Integer
    Dim piDefaultAllotment As Integer
    Dim piDefaultTime As Integer
    Dim piDepart As Integer
    Dim piDescription As Integer
    Dim piMeal As Integer
    Dim piService As Integer
    Dim psDay As String
    Dim psTime As String
    Dim psMsg As String
    Dim psSeason As String
    Dim psSQL1 As String
    Dim psSQL2 As String
    Dim psSQL3 As String
    Dim psStatusOpen As String
    Dim psStatusClosed As String
    Dim psTour As String
    Dim resourcerow As Integer
    Dim rowDate As Integer
    Dim rowDateTour As Integer
    Dim rowDay As Integer
    Dim rowResource As Integer
    Dim rowStatus As Integer
    Dim response As String
    Dim row As Integer
    Dim startrow As Integer
    Dim Str As String
    Dim StrError As String
    Dim txtSQL$
    
    Str = ""
    maxrow = 2000
    maxcol = 2000
    rowDate = 0
    rowDateTour = 0
    rowResource = 0
    rowStatus = 0
    startrow = 0
    piCorrespondence = 0
    piContract = 0
    piContractType = 0
    piDayFrom = 0
    piDayTo = 0
    piDefaultAllotment = 0
    piDefaultTime = 0
    piDepart = 0
    piDescription = 0
    piMeal = 0
    piService = 0
    psStatusOpen = "?OPEN/?GUARANTEED/?GTD/?STOPSELL/?STOP SELL/?STOP/?SS/"
    psStatusClosed = "?CANC/?CANCEL/?CANCELLED/?CNX/"
    txtBatch.Text = RefID()
   
   
    ' Note : Temporary headings
    psSeason = "XXXX"
    psTour = "XXXX"
    psTour = Left(cmbWorkSheet.List(cmbWorkSheet.ListIndex), Len(cmbWorkSheet.List(cmbWorkSheet.ListIndex)) - 1)
        
    ' Reset Form width and height
    Me.width = 8340
    Me.height = 2800
    Me.Refresh
        
    ' Open Excel Spreadsheet
    Set xlsApp = CreateObject("Excel.Application")
    xlsApp.Visible = False
    Set xlsWB1 = xlsApp.Workbooks.Open(Me.txtFile, , True)
    Set xlsWS1 = xlsWB1.Worksheets(Left(cmbWorkSheet.List(cmbWorkSheet.ListIndex), Len(cmbWorkSheet.List(cmbWorkSheet.ListIndex)) - 1))
        
    ' Find rows used for headings and season
    headingrow = 1
        
        For row = 1 To maxrow
            
            If UCase(Trim(xlsWS1.Cells(row, 1).Value)) = "DAYFROM" Then
                ' Find row for headings
                headingrow = row
            ElseIf InStr(UCase(xlsWS1.Cells(row, 1).Value), "SEASON") > 0 Then
                ' Determine season
                psSeason = xlsWS1.Cells(row, 3).Value
                Exit For
            End If
        Next
   
    ' Find col used for each piece of data required
        For col = 1 To maxcol
        
            Select Case UCase(Trim(xlsWS1.Cells(headingrow, col).Value))
                        
                Case "CORRES"
                    piCorrespondence = col
                Case "CONID"
                    piContract = col
                Case "CONTYPE"
                    piContractType = col
                Case "DAYFROM"
                    piDayFrom = col
                Case "DAYTO"
                    piDayTo = col
                Case "DEFALLOT"
                    piDefaultAllotment = col
                Case "DEFTIME"
                    piDefaultTime = col
                Case "DEPART"
                    piDepart = col
                Case "DESCRIPTION"
                    piDescription = col
                Case "MEAL"
                    piMeal = col
                Case "DETAILS"
                    piService = col
            
            End Select
            
        Next
    
    ' Check all columns / heading data have been provided
        
    psMsg = ""
        
        If piCorrespondence = 0 Then
            psMsg = psMsg & " - Correspondence column" & vbNewLine
        End If
        
        If piContract = 0 Then
            psMsg = psMsg & " - Contract column" & vbNewLine
        End If
        
        If piContractType = 0 Then
            psMsg = psMsg & " - Contract Type column" & vbNewLine
        End If
        
        If piDayFrom = 0 Then
            psMsg = psMsg & " - From Day column" & vbNewLine
        End If
        
        If piDayTo = 0 Then
            psMsg = psMsg & " - To Day column" & vbNewLine
        End If
        
        If piDescription = 0 Then
            psMsg = psMsg & " - Description column" & vbNewLine
        End If
        
        If piMeal = 0 Then
            psMsg = psMsg & " - Meal column" & vbNewLine
        End If
        
        If piService = 0 Then
            psMsg = psMsg & " - Service column" & vbNewLine
        End If
        
        If psSeason = "XXXX" Then
            psMsg = psMsg & " - Season column" & vbNewLine
        End If
        
        If piDepart = 0 Then
            psMsg = psMsg & " - Departures" & vbNewLine
        End If
        
        ' Check for departure row
        
        For row = headingrow + 1 To maxrow
        
            ' Determine if header row for departure dates
            
            If "X" & Trim(xlsWS1.Cells(row, piDepart).Value) & "Y" <> "XY" And rowDateTour = 0 Then
            
                If IsDate(xlsWS1.Cells(row, piDepart).Value) = True Then
                    rowDateTour = row
                ElseIf UCase(Trim(xlsWS1.Cells(row, piDepart).Value)) = "DAY" Then
                    rowDateTour = row
                ElseIf UCase(Trim(xlsWS1.Cells(row, piDepart).Value)) = "TIME" Then
                    rowDateTour = row
                End If
            End If
        Next
        
        If rowDateTour = 0 Then
            psMsg = psMsg & " - Departure Row" & vbNewLine
        End If
        
        
        ' Check for Status row
        If piDepart > 0 And rowDateTour > 0 Then
        
            For row = rowDateTour + 1 To rowDateTour + 20
                For col = piDepart To piDepart + 5
                    ' Determine if header row for status
                    If "X" & Trim(xlsWS1.Cells(row, col).Value) & "Y" <> "XY" And InStr(psStatusOpen & psStatusClosed, "?" & UCase(Trim(xlsWS1.Cells(row, col).Value)) & "/") > 0 Then
                        rowStatus = row
                        Exit For
                    End If
                Next
                
                If rowStatus > 0 Then
                    Exit For
                End If
            Next
            
            If rowStatus = 0 Then
                psMsg = psMsg & " - Status Row" & vbNewLine
            End If
        
        End If
        
        
        If psMsg <> "" Then
            psMsg = "Program teminated - Unable to locate data columns/rows" & vbNewLine & psMsg & vbNewLine
            MsgBox psMsg
            Exit Sub
        End If
        
    ' Load column and row positions into an array so that we have references to the data we need
    
    ' Determine rows of valid Resource data requiring correspondence
    
    Dim resource() As Integer
    'Array structure
    ' 1 - Row for Day of tour operation
    ' 2 - Row for Resource

    i = 0
    j = 0
        
        For row = headingrow + 1 To maxrow
                   
            ' Determine if Day field
            If "X" & Trim(xlsWS1.Cells(row, piDayFrom).Value) & "Y" <> "XY" Then
                m = -999
                On Error Resume Next
                    m = CInt(Trim(xlsWS1.Cells(row, piDayFrom).Value))
                On Error GoTo 0
                
                If m > -999 Then
                    rowDate = row
                End If
            End If
            
            ' Determine if Resource required for correspondence
            
            k = 0
            
            If Trim(xlsWS1.Cells(row, piCorrespondence).Value) <> "Y" Then
                k = k + 1
            End If
                      
            If k = 0 Then
                j = 0
                i = i + 1
                ReDim Preserve resource(2, i)
                resource(1, i) = rowDate
                resource(2, i) = row

            Else
                j = j + 1
                    
                    If j >= 100 Then
                        Exit For
                    End If
            End If
        Next
      
    ' Determine Precursor departures
    
    Dim depart() As Integer
    'Array structure for each departure
    ' 1 - Column for departure specific Day
    ' 2 - Column for departure specific Time
    ' 3 - Column for departure date
    
    i = 0
    j = 0
        
        For col = piDepart To maxcol
        
            l = 0
            
                For k = 0 To 2
                    If Trim(xlsWS1.Cells(rowDateTour, col + k).Value) <> "" _
                        And IsDate(xlsWS1.Cells(rowDateTour, col + k).Value) = True Then
                        
                        If InStr(psStatusOpen, UCase("?" & Trim(xlsWS1.Cells(rowStatus, col + k)) & "/")) > 0 Then
                        ' Note : Must do as separate condition test on first valid date found in loop
                            l = 1
                        End If
                        
                        Exit For
                    End If
                Next
                                            
            If l = 1 Then
                                            
                j = 0
                k = 0
                i = i + 1
                ReDim Preserve depart(3, i)
                
                depart(1, i) = -999
                depart(2, i) = -999
                                
                    For k = 0 To 2
                        If IsDate(xlsWS1.Cells(rowDateTour, col + k).Value) = True Then
                            depart(3, i) = col + k
                            Exit For
                        ElseIf UCase(Trim(xlsWS1.Cells(rowDateTour, col + k).Value)) = "DAY" Then
                            depart(1, i) = col + k
                        ElseIf UCase(Trim(xlsWS1.Cells(rowDateTour, col + k).Value)) = "TIME" Then
                            depart(2, i) = col + k
                        End If
                    Next
                               
                col = col + k
                
            Else
                j = j + 1
                    
                    If j >= 100 Then
                        Exit For
                    End If
            End If
        Next
        

    'Populate each row of data and write to database
    
    psSQL3 = ""
     
         For row = 1 To UBound(resource, 2)
        
            psSQL1 = ""
                
            ' Batch (batchID)
            psSQL1 = psSQL1 & "'" & txtBatch.Text & "',"
            ' Spreadsheet Row No
            psSQL1 = psSQL1 & resource(2, row) & ","
            ' Tour Departure code (PTour)
            psSQL1 = psSQL1 & "'" & psTour & "',"
            ' Tour Season (Program)
            psSQL1 = psSQL1 & "'" & psSeason & "',"
            ' Contract Id (Vendor)
            Str = "'',"
            
           
            Call TestCheckJP(VarType(xlsWS1.Cells(resource(2, row), piContract).Value))
            
                If IsNumeric(Trim(xlsWS1.Cells(resource(2, row), piContract).Value)) = True Then
                    Str = "'" & Trim(xlsWS1.Cells(resource(2, row), piContract).Value) & "',"
                Else
                    errorMsg = errorMsg & "Row " & resource(2, row) & " - " & Trim(xlsWS1.Cells(resource(2, row), piContract).Value) & " - Contract Id is not a number" & vbNewLine
                End If
'            psSQL1 = psSQL1 & "'" & Trim(xlsWS1.Cells(resource(2, row), piContract).Value) & "',"
            psSQL1 = psSQL1 & Str
            ' Contract Type (Resf) & (ResfOdy)
            psSQL1 = psSQL1 & "'" & Trim(xlsWS1.Cells(resource(2, row), piContractType).Value) & "','" & Trim(xlsWS1.Cells(resource(2, row), piContractType).Value) & "',"
            ' Description (ServiceType)
            psSQL1 = psSQL1 & "'" & Trim(xlsWS1.Cells(resource(2, row), piService).Value)
                ' Add Meal service if data provided
                If Trim(xlsWS1.Cells(resource(2, row), piMeal).Value) <> "" Then
                    psSQL1 = psSQL1 & " - " & Trim(xlsWS1.Cells(resource(2, row), piMeal).Value)
                End If
            psSQL1 = psSQL1 & "',"
            
            
            If resource(2, row) = 100 Then
                row = row
            End If
            
            Me.lblMessage.Caption = "Adding data for row " & resource(2, row)
            Me.Refresh
         
                For col = 1 To UBound(depart, 2)
                
                    psSQL2 = ""
                            
                    ' Tour Departure date (DateDepPTour) and Tour Ref Code (DepRefCode)
                    
                    
                    If IsDate(Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy")) = True Then
                        psSQL2 = psSQL2 & "'" & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy") & "',"
                        ' Tour Ref Code (DepRefCode)
                        psSQL2 = psSQL2 & "'" & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "ddmm") & "-" & "',"
                    Else
                        psSQL2 = psSQL2 & "0, '0-',"
                        errorMsg = errorMsg & "Row " & resource(2, row) & " - " & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy") & " - Departure date cannot be recognised" & vbNewLine
                    End If
                   
                
                    ' Day of Operation (DayNo)
                    Str = "0,"
                    StrError = ""
                    ' Default day of operation
                    If IsNumeric(xlsWS1.Cells(resource(1, row), piDayFrom).Value) = True Then
                        Str = Trim(xlsWS1.Cells(resource(1, row), piDayFrom).Value) & ","
                    ElseIf Trim(xlsWS1.Cells(resource(1, row), piDayFrom).Value) <> "" Then
                        StrError = Trim(xlsWS1.Cells(resource(1, row), piDayFrom).Value)
                    End If
                    ' Departure specific day of operation
                    If depart(1, col) > -999 Then
                        If IsNumeric(Trim(xlsWS1.Cells(resource(2, row), depart(1, col)).Value)) = True Then
                            Str = Trim(xlsWS1.Cells(resource(2, row), depart(1, col)).Value) & ","
                            StrError = ""
                        ElseIf Trim(xlsWS1.Cells(resource(2, row), depart(1, col)).Value) <> "" Then
                            StrError = "Row " & resource(2, row) & " - " & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy") & " - " & Trim(xlsWS1.Cells(rowDateTour, depart(1, col)).Value) & " - Departure Day Number cannot be recognised" & vbNewLine
                        End If
                    End If
                    
                    psSQL2 = psSQL2 & Str
                    errorMsg = errorMsg & StrError
                    
                
                    ' Date of service (DateEvent)
                    Str = ""
                    StrError = ""
                    ' Default date of service
                    If IsDate(Format(Trim(xlsWS1.Cells(resource(1, row), depart(3, col)).Value), "dd mmm yyyy")) = True Then
                        Str = "'" & Format(Trim(xlsWS1.Cells(resource(1, row), depart(3, col)).Value), "dd mmm yyyy") & "',"
                    Else
                        StrError = "Row " & resource(2, row) & " - " & Trim(xlsWS1.Cells(rowDateTour, depart(1, col)).Value) & " - Departure date cannot be recognised" & vbNewLine
                    End If
                    ' Departure specific alternate Day number nominated
                    If depart(1, col) > -999 Then
                        If Trim(xlsWS1.Cells(resource(2, row), depart(1, col)).Value) <> "" Then
                        ' Departure specific alternate Day number nominated
                            For rowDay = 1 To UBound(resource, 2) - 1
                                If Trim(xlsWS1.Cells(resource(1, rowDay), piDayFrom).Value) = Trim(xlsWS1.Cells(resource(2, row), depart(1, col)).Value) Then
                                    Str = "'" & Format(Trim(xlsWS1.Cells(resource(1, rowDay), depart(3, col)).Value), "dd mmm yyyy") & "',"
                                End If
                            Next
                        End If
                    End If
                                    
                    psSQL2 = psSQL2 & Str
                    errorMsg = errorMsg & StrError
                    
                                               
                    ' Time of Operation (TimeActivity)
                    Str = "0,"
                    StrError = ""
                    'Default Time
                    If piDefaultTime > 0 Then
                        If IsNumeric(xlsWS1.Cells(resource(2, row), piDefaultTime)) = True Then
                            Str = "'" & Format(xlsWS1.Cells(resource(2, row), piDefaultTime).Value, "hh:mm") & "',"
                        ElseIf Trim(xlsWS1.Cells(resource(2, row), piDefaultTime)) <> "" Then
                            If InStr(errorMsg, "Row " & resource(2, row) & " - " & xlsWS1.Cells(rowDateTour, piDefaultTime) & " - Default Time cannot be recognised") = 0 Then
                                ' Test if error already added to list
                                StrError = "Row " & resource(2, row) & " - " & xlsWS1.Cells(rowDateTour, piDefaultTime) & " - Default Time cannot be recognised" & vbNewLine
                            End If
                        End If
                    End If
                    ' Departure specific Time nominated
                    If depart(2, col) > -999 Then
                        If IsNumeric(Trim(xlsWS1.Cells(resource(2, row), depart(2, col)).Value)) = True Then
                            Str = "'" & Format(xlsWS1.Cells(resource(2, row), depart(2, col)).Value, "hh:mm") & "',"
                            StrError = ""
                        ElseIf Trim(xlsWS1.Cells(resource(2, row), depart(2, col)).Value) <> "" Then
                            StrError = "Row " & resource(2, row) & " - " & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy") & " - Time cannot be recognised" & vbNewLine
                        End If
                    End If
                    
                    psSQL2 = psSQL2 & Str
                    errorMsg = errorMsg & StrError
                    
                                  
                    ' Rooms
                    Str = "0,"
                    StrError = ""
                    If Trim(xlsWS1.Cells(resource(2, row), depart(3, col)).Value) <> "N" Then
                    ' Default Room
                        If piDefaultAllotment > 0 Then
                            If Trim(xlsWS1.Cells(resource(2, row), piDefaultAllotment)) <> "" Then
                                If IsNumeric(Trim(xlsWS1.Cells(resource(2, row), piDefaultAllotment).Value)) = True Then
                                    Str = Trim(xlsWS1.Cells(resource(2, row), piDefaultAllotment).Value) & ","
                                Else
                                    If InStr(errorMsg, "Row " & resource(2, row) & " - " & xlsWS1.Cells(rowDateTour, piDefaultAllotment).Value & " - Default Room number cannot be recognised") = 0 Then
                                        StrError = "Row " & resource(2, row) & " - " & xlsWS1.Cells(rowDateTour, piDefaultAllotment).Value & " - Default Room number cannot be recognised" & vbNewLine
                                    End If
                                End If
                            End If
                        End If
                   ' Departure specific Rooms nominated
                        If Trim(xlsWS1.Cells(resource(2, row), depart(3, col)).Value) <> "" Then
                            ' Departure specific Rooms nominated
                            If IsNumeric(Trim(xlsWS1.Cells(resource(2, row), depart(3, col)).Value)) = True Then
                                Str = Trim(xlsWS1.Cells(resource(2, row), depart(3, col)).Value) & ","
                                StrError = ""
                            Else
                                StrError = "Row " & resource(2, row) & " - " & Format(Trim(xlsWS1.Cells(rowDateTour, depart(3, col)).Value), "dd mmm yyyy") & " - Room number cannot be recognised" & vbNewLine
                            End If
                        End If
                    End If
                    
                    psSQL2 = psSQL2 & Str
                    errorMsg = errorMsg & StrError
                    
                    ' Default Data OR data not required (ConfRequired) (Location) (Option Code) (RavaType) (ModularCode) (BudCostRequired)
                    psSQL2 = psSQL2 & "'Y','XXX','XX','','','N'"
                                           
                    txtSQL$ = "INSERT INTO tourplan_resource_spreadsheet (" & _
                        "batchID, row_no, PTour, Program, Vendor, Resf, ResfOdy, ServiceType, " & _
                        "DateDepPTour, DepRefCode, DayNo, DateEvent, TimeActivity, Rooms, " & _
                        "ConfRequired, Location, GrdmResource, OptionCode, ModularCode, BudCostRequired" & _
                        ") " & _
                        "VALUES (" & _
                        psSQL1 & psSQL2 & ");"
                        
                    If Trim(xlsWS1.Cells(resource(2, row), depart(3, col)).Value) <> "N" Then ' Departure Resource not overwritten
                    
                        psSQL3 = psSQL3 & txtSQL$
                    End If
                
                Next col
        Next row
        
    xlsWB1.Close savechanges:=False
    xlsApp.Quit
    
    Set xlsWS1 = Nothing
    Set xlsWB1 = Nothing
    Set xlsApp = Nothing
        
    Me.lblMessage.Caption = "Updating database"
               
        If errorMsg <> "" Then
            Me.lblMessage.Caption = ""
            'Data validation fails
            errorMsg = "Board Data upload aborted " & vbNewLine & vbNewLine & errorMsg
            errorMsg = errorMsg & vbNewLine & vbNewLine
            Call MsgBox(response & "Board Data upload aborted", vbOKOnly, "Response")
            Me.txtError.Text = errorMsg
            Me.height = 6000
            Me.Refresh
            Me.txtError.Visible = True
            Exit Sub
        ElseIf ATTEMPT(0, TRANSACTION, psSQL3, True) < 0 Then
            MsgBox "Data import aborted"
            Exit Sub
        End If
    
    Dim x As Integer
    
    Me.lblMessage.Caption = ""
    
    txtSQL$ = "exec dbo.usp_tourplan_upload_spreadsheet '" & txtBatch.Text & "', '?DELETE_RECORDS/?ADD_RECORDS?'"
      
    x = ATTEMPT(0, TRANSACTION, txtSQL$, True)
    
    Me.lblMessage.Caption = ""
    
        If x > 0 Then
            response = "The Board upload failed. " & vbNewLine
        Else
            response = "The Board upload completed. "
            gCHANGE = True
        End If
    
    
    'Retrieve errors to display
    txtSQL$ = "select" & _
        " ccs.row_no," & _
        " ccs.error_code, ccs.error_message As errorMsg," & _
        " ccs.DateDepPTour" & _
        " from tourplan_resource_spreadsheet ccs" & _
        " where BatchId = '" & txtBatch.Text & "'" & _
        " and error_code > 0" & _
        " order by row_no"
    
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            errorMsg = ""
            Do While Not RECSET(0).EOF
              
                If RECSET(0)("error_code") > 0 Then
                    response = "The Board upload failed. " & vbNewLine
    
                    If Len(errorMsg) = 0 Then
                        errorMsg = "Please note the following errors: "
                    End If
                    errorMsg = errorMsg & vbNewLine & "Row " & RECSET(0)("row_no") & " - " & RECSET(0)("errorMsg")
                End If
                RECSET(0).MoveNext
            Loop
        End If
    
    errorMsg = errorMsg & vbNewLine & vbNewLine
    
    Call MsgBox(response & errorMsg, vbOKOnly, "Response")
    
    Exit Sub

ErrHandler:
    
    MsgBox "An unknown error occurred while Parsing the Excel data.", vbCritical, "Error"

End Sub


Private Sub cmdCancel_Click()
    Call flemnu_Click(4)
End Sub


Private Sub Command3_Click()

End Sub




Private Sub flemnu_Click(Index As Integer)

    Select Case Index

        Case 0
            If Dir("y:\plan\dbprog\BkgAll.cmd") = "" Then
                MsgBox "Procedure halted - 'Y' drive mapped incorrectly"
            Else
                Shell "y:\plan\dbprog\BkgAll.cmd"
            End If
        Case 1
            If Dir("y:\plan\dbprog\ConAll.cmd") = "" Then
                MsgBox "Procedure halted - 'Y' drive mapped incorrectly"
            Else
                Shell "y:\plan\dbprog\ConAll.cmd"
            End If
        Case 2
            If Dir("y:\plan\dbprog\CnxAll.cmd") = "" Then
                MsgBox "Procedure halted - 'Y' drive mapped incorrectly"
            Else
                Shell "y:\plan\dbprog\CnxAll.cmd"
            End If
        Case 4
            Unload Me
            
    End Select

End Sub


Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    cmbWorkSheet.clear
    
    cmdUpload.enabled = False
       
    Me.width = 8340
    Me.height = 2800
    
End Sub


Private Sub OpenSpreadheet()
Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset
Dim i As Integer
Dim ErrMessage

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
    ErrMessage = Err.Number & ":  " & Err.Description
    SetMousePointer vb6Default
    Call MsgBox("The process failed due to error " & ErrMessage & vbNewLine & "Please try again.", vbExclamation, GetAppTitle)
    txtFile.Text = ""

End Sub


Private Sub TestCheckJP(gvValue As Variant)
    
    Err11.error_code = "6"
    Err11.error_msg = "JOE SMITH"

End Sub
