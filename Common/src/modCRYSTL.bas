Attribute VB_Name = "modCRYSTL"
Option Explicit

Public crxDebug_abort               As Boolean
Public crx_NewForm                  As String

Public crxApplication               As New CRAXDRT.application
Public crxReport                    As CRAXDRT.Report
Public crxParameterField            As CRAXDRT.ParameterFieldDefinition
Public crxTables                    As CRAXDRT.DatabaseTables
Public crxTable                     As CRAXDRT.DatabaseTable
Public crxDatabaseFieldDefinitions  As CRAXDRT.DatabaseFieldDefinitions
Public crxDatabaseFieldDefinition   As CRAXDRT.DatabaseFieldDefinition
Public crSecs                       As CRAXDRT.Sections
Public crSec                        As CRAXDRT.Section
Public crRepObjs                    As CRAXDRT.ReportObjects
Public crSubRepObj                  As CRAXDRT.SubreportObject
Public crSubReport                  As CRAXDRT.Report

'=====================================================================

Public Sub ViewReport(ByVal RptTitl As String, _
                        ByVal rptFileName As String, _
                        ByVal SelFormula As String, _
                        ByRef ParametArry() As String, _
                        ByRef SortArry() As String, _
                        ByRef SelGroupFormula As String, _
                        ByRef SubReportCriteria() As String, _
                        Optional ByVal ptrName As String, _
                        Optional ByVal ptrDvr As String, _
                        Optional ByVal ptrPort As String, _
                        Optional ByVal ptrOrient As String, _
                        Optional ByVal ptrSource As String, _
                        Optional ByVal outType As Integer)
    
    Dim i               As Integer
    Dim j               As Integer
    Dim k               As Integer
    Dim f               As frmCRDebug
    Dim p               As Long
    Dim t               As String
    Dim osp             As VB6MousePointer
    
    On Error GoTo CrystalErr
    
    osp = GetMousePointer
    SetMousePointer vb6Hourglass
    
    'Open The report
    Set crxReport = crxApplication.OpenReport(rptFileName, 1)
    Set f = New frmCRDebug
    crxDebug_abort = False
       
    If gCrystalDebugMode Then
        With f
            .txtF(0) = RptTitl
            .txtF(1) = rptFileName
            .txtF(2) = SelFormula
            .txtF(3) = SelGroupFormula
            t = ""
            For i = 1 To UBound(ParametArry())
                If i > 1 Then t = t & vbCrLf
                t = t & crxReport.ParameterFields.item(i).Name & "," & CStr(ParametArry(i))
            Next i
            .txtF(4) = t
            .Show vbModal
            If crxDebug_abort Then GoTo Crystal_End
            SelFormula = crx_NewForm
        End With
    End If
    
    CR_SetMainLogon
    CR_SetSubLogon
    CR_SetSubSelFormula SubReportCriteria
    CR_SetSelFormula SelFormula
    CR_SetGroupFormula SelGroupFormula
    CR_SetReportParams ParametArry
    CR_SetSortCriteria SortArry
    
    
    crxReport.ReportTitle = RptTitl
    frmCrystal.Caption = RptTitl
    crxReport.EnableParameterPrompting = False
    If outType = 0 Then
        LoadVBForm frmCrystal
        frmCrystal.rptViewr.ReportSource = crxReport
    End If
    
    'Pass over printer variables
    If Len(ptrDvr) > 0 Then
        crxReport.SelectPrinter ptrDvr, ptrName, ptrPort
        crxReport.PaperOrientation = ptrOrient
        crxReport.PaperSource = ptrSource
        frmCrystal.Tag = 1 'use requested printer
    Else
        frmCrystal.Tag = 0
    End If
    
    SetMousePointer vb6Default
    If outType = 0 Then
        frmCrystal.Show vbModal
    Else
        crxReport.PrintOut False, 1
    End If
    CleanupCrystalObjects
    
Crystal_End:
    SetMousePointer osp
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description
    GoTo Crystal_End
       
End Sub
Public Sub SendReport(ByVal RptTitl As String, _
                        ByVal rptFileName As String, _
                        ByVal SelFormula As String, _
                        ByRef ParametArry() As String, _
                        ByRef SortArry() As String, _
                        ByRef SelGroupFormula As String, _
                        ByRef SubReportCriteria() As String, _
                        ByVal EmailAdd As String, _
                        ByVal MailSubject As String, _
                        ByVal MailMessageText As String, _
                        ByVal FormatType As Integer)

    On Error GoTo CrystalErr

    SetMousePointer vb6Hourglass
    
    'Open The report
    Set crxReport = crxApplication.OpenReport(rptFileName, 1)
    
    CR_SetMainLogon
    CR_SetSubLogon
    CR_SetSubSelFormula SubReportCriteria
    CR_SetSelFormula SelFormula
    CR_SetGroupFormula SelGroupFormula
    CR_SetReportParams ParametArry
    CR_SetSortCriteria SortArry

    'Determine export format type
    Select Case FormatType
    Case 1:     'RTF
        crxReport.ExportOptions.FormatType = crEFTExactRichText
    Case 2:     'PDF
        crxReport.ExportOptions.FormatType = crEFTPortableDocFormat
    Case Else:  'RTF
        crxReport.ExportOptions.FormatType = crEFTExactRichText
    End Select
    crxReport.ExportOptions.DestinationType = crEDTEMailMAPI
    crxReport.ExportOptions.MailToList = EmailAdd
    crxReport.ExportOptions.MailSubject = MailSubject
    crxReport.ExportOptions.MailMessage = MailMessageText
    crxReport.Export False

    CleanupCrystalObjects
    SetMousePointer vb6Default
    
    Exit Sub
    
CrystalErr:
    Call MsgBox("The selected report cannot be sent." & vbCrLf & Err.Number & " : " & Err.Description, vbOKOnly, GetAppTitle)
    SetMousePointer vb6Default
    Exit Sub
    
End Sub
Public Sub FaxReport(ByVal rptFileName As String, _
                    ByVal SelFormula As String, _
                    ByRef ParametArry() As String, _
                    ByRef SubReportCriteria() As String)
'*** NOTE ***
'This function does not work correctly yet!
Dim i As Integer
Dim ServerStr As String

    SetMousePointer vb6Hourglass
    
    If InStr(1, gDBSvrName, "\\", vbTextCompare) > 0 Then
        ServerStr = Right$(gDBSvrName, Len(gDBSvrName) - 2)
    Else
        ServerStr = gDBSvrName
    End If
    crxApplication.LogOnServer "P2ssql.dll", UCase$(ServerStr), _
            UCase$(gDBName), gCrystalUser, gCrystalPwd
    
    Set crxReport = crxApplication.OpenReport(rptFileName, 1)
    If Len(Trim$(SelFormula)) > 0 Then crxReport.RecordSelectionFormula = SelFormula
    If UBound(ParametArry()) > 0 Then
        For i = 1 To UBound(ParametArry())
            Set crxParameterField = crxReport.ParameterFields.item(i)
            crxParameterField.AddCurrentValue ParametArry(i)
        Next i
    End If
    SetMousePointer vb6Default
    If Err.Number = cdlCancel Then Exit Sub
    crxReport.PrintOut True
   
    crxApplication.LogOffServer "P2ssql.dll", UCase$(ServerStr), _
            UCase$(gDBName), gCrystalUser, gCrystalPwd
    
    CleanupCrystalObjects
    
End Sub
Public Sub SaveReport(ByVal RptTitl As String, _
                        ByVal rptFileName As String, _
                        ByVal SelFormula As String, _
                        ByRef ParametArry() As String, _
                        ByRef SortArry() As String, _
                        ByRef SelGroupFormula As String, _
                        ByRef SubReportCriteria() As String, _
                        ByVal EmailAdd As String, _
                        ByVal MailSubject As String, _
                        ByVal attachName As String)

    On Error GoTo CrystalErr

    Set crxReport = crxApplication.OpenReport(rptFileName, 1)
    CR_SetMainLogon
    CR_SetSubLogon
    CR_SetSubSelFormula SubReportCriteria
    CR_SetSelFormula SelFormula
    CR_SetGroupFormula SelGroupFormula
    CR_SetReportParams ParametArry
    CR_SetSortCriteria SortArry

    If Right(attachName, 3) = "xls" Then
        crxReport.ExportOptions.FormatType = crEFTExcel80
    ElseIf Left(attachName, 5) = "Remit" Then
        crxReport.ExportOptions.FormatType = crEFTPortableDocFormat
    ElseIf Right(attachName, 3) = "pdf" Then
        crxReport.ExportOptions.FormatType = crEFTPortableDocFormat
    Else
        crxReport.ExportOptions.FormatType = crEFTExactRichText
    End If
    crxReport.ExportOptions.DestinationType = crEDTDiskFile
    crxReport.ExportOptions.DiskFileName = gATTACHDIR & attachName
    crxReport.Export False
    CleanupCrystalObjects
    
    Exit Sub

CrystalErr:
    Call MsgBox("The selected report cannot be saved." & vbCrLf & Err.Number & " : " & Err.Description, vbOKOnly, GetAppTitle)
    SetMousePointer vb6Default
    Exit Sub
    
End Sub
Private Sub CR_SetMainLogon()
    Dim i As Integer
    On Error GoTo CrystalErr

    With crxReport.Database
        For i = 1 To .Tables.count
            If gTrustedConnection = 1 Then
                .Tables(i).SetLogOnInfo gDBODBC(gDBIdx), _
                        gDB.DefaultDatabase, "", ""
            Else
                .Tables(i).SetLogOnInfo _
                        gDBODBC(gDBIdx), _
                        gDB.DefaultDatabase, gOdysseyStandardLogin, gOdysseyStandardPassword
            End If
        Next i
    End With
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetSubLogon()
    
    Dim i   As Integer
    Dim x   As Integer
    Dim k   As Integer
    
    On Error GoTo CrystalErr
    
    Set crSecs = crxReport.Sections
    For i = 1 To crSecs.count
        Set crSec = crSecs.item(i)
        Set crRepObjs = crSec.ReportObjects
        For x = 1 To crRepObjs.count
            'If the object is a subreport
            If crRepObjs.item(x).Kind = crSubreportObject Then
                Set crSubReport = crxReport.OpenSubreport(crRepObjs.item(x).SubreportName)
                 'Set logon properties for each table within this SUBREPORT
                For k = 1 To crSubReport.Database.Tables.count
                    If gTrustedConnection = 1 Then
                        crSubReport.Database.Tables(k).SetLogOnInfo _
                                    gDBODBC(gDBIdx), _
                                    gDB.DefaultDatabase, "", ""
                    Else
                        crSubReport.Database.Tables(k).SetLogOnInfo _
                                gDBODBC(gDBIdx), _
                                gDB.DefaultDatabase, gOdysseyStandardLogin, gOdysseyStandardPassword
                    End If
                Next k
            End If
        Next
    Next
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetSubSelFormula(SubReportCriteria() As String)
    Dim i   As Integer
    
    On Error GoTo CrystalErr
    
    If UBound(SubReportCriteria()) > 0 Then
        For i = 1 To UBound(SubReportCriteria())
            Set crSubReport = crxReport.OpenSubreport(Left$(Trim$(SubReportCriteria(i)), (InStr(SubReportCriteria(i), "-")) - 1))
            If Trim$(crSubReport.RecordSelectionFormula) <> "" Then
                crSubReport.RecordSelectionFormula = crSubReport.RecordSelectionFormula + " AND " + Right$(SubReportCriteria(i), Len(SubReportCriteria(i)) - InStr(SubReportCriteria(i), "-"))
            Else
                crSubReport.RecordSelectionFormula = Right$(SubReportCriteria(i), Len(SubReportCriteria(i)) - InStr(SubReportCriteria(i), "-"))
            End If
        Next i
    End If
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetSelFormula(SelFormula As String)
    
    Dim t   As String
    Dim t1  As String
    
    On Error GoTo CrystalErr
    
    If Len(Trim$(SelFormula)) > 0 Then
        If Trim$(crxReport.RecordSelectionFormula) <> "" Then
            t = crxReport.RecordSelectionFormula
            t1 = Right$(t, 2)
            While t1 = vbCrLf
                t = Left$(t, Len(t) - 2)
                t1 = Right$(t, 2)
            Wend
            If Len(t) > 0 Then
                crxReport.RecordSelectionFormula = t & " AND " & SelFormula
            Else
                crxReport.RecordSelectionFormula = SelFormula
            End If
        Else
            crxReport.RecordSelectionFormula = SelFormula
        End If
    End If
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetGroupFormula(SelGroupFormula As String)
    
    On Error GoTo CrystalErr
    
    If Len(Trim$(SelGroupFormula)) > 0 Then
        If Trim$(crxReport.GroupSelectionFormula) <> "" Then
            crxReport.GroupSelectionFormula = crxReport.GroupSelectionFormula + " AND " + SelGroupFormula
        Else
            crxReport.GroupSelectionFormula = SelGroupFormula
        End If
    End If
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetReportParams(ParametArry() As String)
    
    Dim i As Integer
    
    On Error GoTo CrystalErr
    
    If crxReport.ParameterFields.count > 0 Then
        If UBound(ParametArry()) > 0 Then
            'Pass in expected parameters
            For i = 1 To UBound(ParametArry())
                Select Case crxReport.ParameterFields(i).ValueType
                    Case crBooleanField
                        crxReport.ParameterFields(i).AddCurrentValue CBool(ParametArry(i))
                    Case crCurrencyField
                        crxReport.ParameterFields(i).AddCurrentValue CCur(ParametArry(i))
                    Case crDateField, crDateTimeField
                        crxReport.ParameterFields(i).AddCurrentValue CDate(ParametArry(i))
                    Case crNumberField
                        crxReport.ParameterFields(i).AddCurrentValue CLng(ParametArry(i))
                    Case Else
                        crxReport.ParameterFields(i).AddCurrentValue CStr(ParametArry(i))
                End Select
            Next i
            'Default Unexepected parameters
            If crxReport.ParameterFields.count > UBound(ParametArry()) Then
                For i = UBound(ParametArry()) + 1 To crxReport.ParameterFields.count
                    Set crxParameterField = crxReport.ParameterFields.item(i)
                    crxParameterField.AddCurrentValue ""
                Next i
            End If
        Else
            'Default Unexpected parameters
            For i = 1 To crxReport.ParameterFields.count
                Set crxParameterField = crxReport.ParameterFields.item(i)
                crxParameterField.AddCurrentValue ""
            Next i
        End If
    End If
    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
End Sub
Private Sub CR_SetSortCriteria(SortArry() As String)

    Dim i           As Integer
    Dim j           As Integer
    Dim k           As Integer
    Dim found       As Boolean
    Dim sortTable   As String
    Dim sortField   As String
    
    On Error GoTo CrystalErr
    
    'Set sort criteria
    If UBound(SortArry()) > 0 Then
        Set crxTables = crxReport.Database.Tables
        For i = 1 To UBound(SortArry())
            sortTable = Left$(SortArry(i), InStr(1, SortArry(i), ".") - 1)
            sortField = mId(SortArry(i), InStr(1, SortArry(i), ".") + 1)
            k = 1
            Do While k <= crxTables.count
                If crxReport.Database.Tables.item(k).Name = Trim$(sortTable) Then
                    j = 1
                    found = False
                    Set crxDatabaseFieldDefinitions = crxReport.Database.Tables.item(k).fields
                    Do While j <= crxDatabaseFieldDefinitions.count
                        If crxReport.Database.Tables.item(k).fields.item(j).DatabaseFieldName = Trim$(sortField) Then
                            crxReport.RecordSortFields.Add crxReport.Database.Tables.item(k).fields.item(j), crAscendingOrder
                            found = True
                            Exit Do
                        End If
                        j = j + 1
                    Loop
                End If
                If found = True Then
                    Exit Do
                Else
                    k = k + 1
                End If
            Loop
        Next i
    End If

    Exit Sub
CrystalErr:
    Ehandler Err.Number, Err.Description, "Error initialising report."
    
End Sub
Private Sub CleanupCrystalObjects()

    'Remove objects from memory
    If IsObject(crxParameterField) Then Set crxParameterField = Nothing
    If IsObject(crxDatabaseFieldDefinitions) Then Set crxDatabaseFieldDefinitions = Nothing
    If IsObject(crxDatabaseFieldDefinition) Then Set crxDatabaseFieldDefinition = Nothing
    If IsObject(crxTables) Then Set crxTables = Nothing
    If IsObject(crxTable) Then Set crxTable = Nothing
    If IsObject(crSecs) Then Set crSecs = Nothing
    If IsObject(crSec) Then Set crSec = Nothing
    If IsObject(crSubRepObj) Then Set crSubRepObj = Nothing
    If IsObject(crSubReport) Then Set crSubReport = Nothing
    If IsObject(crxReport) Then Set crxReport = Nothing
    If IsObject(crRepObjs) Then Set crRepObjs = Nothing
    If IsObject(crxApplication) Then Set crxApplication = Nothing
    
End Sub
