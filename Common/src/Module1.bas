Attribute VB_Name = "Module1"
Option Explicit
Public Sub process_report(rpt_type As Integer, office As Integer, department As Integer)
Dim txtSQL$
Dim frmtxt$
Dim frmGrpTxt$
Dim param() As String
Dim sort() As String
Dim rptTitle As String
Dim rptName As String
Dim stDate As String
Dim eDate As String
Dim pOffice As String
Dim pDept As String
Dim Driver As String
Dim printer As String
Dim port As String
Dim orient As String
Dim rptFILE As String

'    stDate = "Date(" & Year(Date) & ", " & Month(Date) & ", " & day(Date) & ")"
'    eDate = "Date(" & Year(Date) & ", " & Month(Date) & ", " & day(DateAdd("d", 1, Date)) & ")"
    stDate = "date(2002,05,06)"
    eDate = "date(2002,05,08)"
    pOffice = CStr(office)
    pDept = CStr(department)
    txtSQL$ = "SELECT * FROM auto_rpt_view WHERE rpt_name = " & rpt_type & " AND office = " & office & " AND dept_id = " & department
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do While Not RECSET(0).EOF
            Driver = RECSET(0)("ptrDriver")
            printer = RECSET(0)("ptrName")
            port = RECSET(0)("ptrPort")
            orient = RECSET(0)("ptrOrient")
            If RECSET(0)("rpt_name") = 0 Then   'Rooming list
                frmtxt$ = "{rooming_list_view.allotment_date} >= dateadd('d',{rooming_list_view.cutoff_days}," & stDate & ") AND "
                frmtxt$ = frmtxt$ & "{rooming_list_view.allotment_date} < dateadd('d',{rooming_list_view.cutoff_days}," & eDate & ") AND "
                frmtxt$ = frmtxt$ & "{rooming_list_view.office_id} = " & pOffice & " AND "
                frmtxt$ = frmtxt$ & "{rooming_list_view.department_id} = " & pDept
                frmGrpTxt$ = ""
                
                ReDim param(4)
                param(1) = Format(stDate, gDateFmt)
                param(2) = Format(eDate, gDateFmt)
                param(3) = CDbl(pOffice)
                param(4) = CDbl(pDept)
                ReDim sort(0)
                
                rptTitle = "Rooming List"
                rptName = GetAppName() & gRPTDIR & "Rooming_List.rpt"
                rptFILE = GetAppName() & gRPTDIR & "testroomlist.rpt"
                'Call SaveReport(rptTitle, rptName, frmtxt$, param(), sort(), frmGrpTxt$, "kathrine.callegari@aptours.com.au", "test", rptFILE)
            ElseIf RECSET(0)("rpt_name") = 1 Then   'On Request
                frmtxt$ = ""
                frmtxt$ = frmtxt$ & "{on_request_rpt_view.office_id} = " & pOffice & " "
                frmtxt$ = frmtxt$ & "AND {on_request_rpt_view.department_id} = " & pDept
'                frmtxt$ = frmtxt$ & "AND {on_request_rpt_view.status} IN [" & pStatus & "] "
'                frmtxt$ = frmtxt$ & "AND {on_request_rpt_view.supp_type_desc} IN [" & pSupType & "]"
'                frmtxt$ = frmtxt$ & "AND  {on_request_rpt_view.cstat} IN [" & pComm & "]"
                
                frmtxt$ = frmtxt$ & ""
                frmGrpTxt$ = ""
                
                ReDim param(7)
                param(1) = CDbl(pOffice)
                param(2) = CDbl(pDept)
                param(3) = CStr("on request")
                param(4) = CStr(1)
                param(5) = CStr("RF")
                param(6) = ""
                param(7) = ""
                ReDim sort(0)
                
                rptTitle = "On request/Cancellation"
                rptName = GetAppName() & gRPTDIR & "on_request1.rpt"
                rptFILE = GetAppName() & gRPTDIR & "testroomlist.rpt"
                'Call SaveReport(rptTitle, rptName, frmtxt$, param(), sort(), frmGrpTxt$, "kathrine.callegari@aptours.com.au", "test", rptFILE)
                
            ElseIf RECSET(0)("rpt_name") = 2 Then  'Waitlist
                frmtxt$ = ""
                frmtxt$ = frmtxt$ & ""
                frmGrpTxt$ = ""
                
                ReDim param(7)
                param(1) = CStr(office)
                param(2) = CStr(department)
                param(3) = CStr("waitlist")
                param(4) = CStr("1")
                param(5) = CStr("RF")
                param(6) = ""
                param(7) = ""
                ReDim sort(0)
                
                rptTitle = "Waitlist"
                rptName = GetAppName() & gRPTDIR & "wait_rpt.rpt"
            End If
            Call PrintReport(rptTitle, rptName, frmtxt$, param(), sort(), frmGrpTxt$, Driver, printer, port, orient)
            RECSET(0).MoveNext
        Loop
    End If
End Sub
