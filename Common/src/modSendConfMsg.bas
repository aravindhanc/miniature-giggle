Attribute VB_Name = "modSendConfMsg"
Option Explicit

Public Sub send_conf_msg(trip As Long, confirmed As Boolean, conf_creator As String, denied As Boolean, deny_creator As String)
Dim txtSQL$

Dim subject As String
Dim recipient As String
Dim sender As String
Dim cc As String
Dim Department As String
Dim response As Integer
Dim message As String
Dim online_cust As Boolean
Dim res_brand As Integer
Dim creator As String
Dim brand_desc As String

    If Not check_charter(trip) Then
        'KC Check if all confirmed items cleared.
        'check first that one item has been confirmed as part of this process.
        If confirmed Then
            
            If check_trip_confirmed(trip) Then
                'build automated message to customer
                If IsNumeric(conf_creator) Then
                    online_cust = True
                    Call get_agent_info(trip, subject, recipient)
                    sender = get_from_address(trip)
                    Department = "Reservations"
                Else
                    online_cust = False
                    Call get_internal_address(conf_creator, recipient)
                    If LCase$(Trim(conf_creator)) = Trim(gUSRID) Then Exit Sub
                    brand_desc = get_res_brand_desc(trip)
                    subject = UCase(brand_desc) & " - Confirmation for Res # " & trip & " last updated by " & conf_creator
                    sender = get_user_email(gUSRID)
                    cc = ""
                End If
                If Len(sender) = 0 Then
                    Call MsgBox("No Sender is defined for this Customer Office.  Message can not be sent.", vbOKOnly, "Error")
                    Exit Sub
                End If
                If Len(recipient) > 0 Then
                    response = MsgBox("Send a confirmation email to Customer?", vbYesNo, "Notice")
                    If response = vbYes Then
                        'message = "Agent Ref: " & get_agent_ref(trip) & vbCr & vbLf & vbCr & vbLf
                        message = message & "We are pleased to advise all services in this reservation are confirmed. "
                        message = message & vbCr & vbLf & vbCr & vbLf
                        message = message & "Reservation No: " & trip
                        Call get_distinct_tours(trip, message)
                        If online_cust Then
                            Call get_distinct_pax(trip, message, True)
                        Else
                            Call get_distinct_pax(trip, message, True)
                        End If
                        message = message & vbCr & vbLf & vbCr & vbLf
                        message = message & "Kind Regards"
                        message = message & vbCr & vbLf
                        res_brand = get_res_brand(trip)
                        If res_brand = 13 Then
                            message = message & "Topdeck Tours"
                        ElseIf res_brand = 8 Then
                            message = message & "Connections Adventures"
                        ElseIf res_brand = 14 Or res_brand = 9 Then
                            message = message & "Intrepid Connections"
                        ElseIf res_brand = 16 Then
                            message = message & "GW Travel Limited"
                        Else
                            message = message & "Australian Pacific Touring Pty Ltd"
                        End If
                        Call CDO_Send(sender, recipient, cc, subject, message, "")
                        
                        'Store the message
                        txtSQL$ = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, date_sent, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source, message_contact_id, allotment_id, allotment_date)"
                        txtSQL$ = txtSQL$ & " VALUES (" & trip & ", " & CDbl(GetId("MESSAGE")) & ", 0, getdate(), 'O', 'Sent', '" & sender & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', getdate(), 0, '', '" & recipient & "', '" & recipient & "', 'B', 0, null, null)"
                        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                            Call MsgBox("The message was sent but was unable to be saved in the booking.", vbOKOnly, "Warning")
                        End If
                    End If
                Else
                    Call MsgBox("No recipient found for this email.  Message can not be sent.", vbOKOnly, "Warning")
                End If
            End If
        End If
        
        If denied Then
            'build automated message to customer
            response = vbNo
            If IsNumeric(deny_creator) Then
            'If online_customer(trip) Then
                online_cust = True
                response = MsgBox("A denied message will be generated for this Online Customer.  Do you want to send an email?", vbYesNo, "Warning")
                If response = vbYes Then
                    Call get_agent_info(trip, subject, recipient)
                    'subject = "Denied services for Res # " & Val(txtRN.Text) & " created by " & get_trip_creator(Val(txtRN.Text))
                    sender = get_from_address(trip)
                    cc = sender 'i.e. ensure managing dept sees email
                    Department = "Reservations"
                End If
            Else
                online_cust = False
                Call get_internal_address(deny_creator, recipient)
                If LCase$(Trim(deny_creator)) = Trim(gUSRID) Then Exit Sub
                recipient = ""
                response = MsgBox("A denied message will be generated for this Internal Customer.  Do you want to send an email?", vbYesNo, "Warning")
                If response = vbYes Then
                    Call get_internal_address(deny_creator, recipient)
                    brand_desc = get_res_brand_desc(trip)
                    subject = UCase(brand_desc) & " - Denied services for Res # " & trip & " last updated by " & deny_creator
                    sender = get_user_email(gUSRID)
                    cc = get_from_address(trip)
                End If
            End If
            
            If Len(sender) = 0 Then
                Call MsgBox("No Sender is defined for this Customer Office.  Message can not be sent.", vbOKOnly, "Error")
                Exit Sub
            End If
            
            If Len(recipient) > 0 Then
                If LCase$(Trim(deny_creator)) <> Trim(gUSRID) Then
                    message = "Unfortunately the following service(s) cannot be confirmed:"
                    Call get_denied_items(trip, message)
                    message = message & "Please contact our local office for assistance in booking an alternative service."
                    message = message & vbCr & vbLf & vbCr & vbLf
                    message = message & "Reservation No: " & trip
    
                    Call get_distinct_tours(trip, message)
                    If online_cust Then
                        Call get_distinct_pax(trip, message, True)
                    Else
                        Call get_distinct_pax(trip, message, True)
                    End If
                    message = message & vbCr & vbLf
                    message = message & "Kind Regards"
                    message = message & vbCr & vbLf
                    
                    res_brand = get_res_brand(trip)
                    If res_brand = 13 Then
                        message = message & "Topdeck Tours"
                    ElseIf res_brand = 8 Then
                        message = message & "Connections Adventures"
                    ElseIf res_brand = 14 Or res_brand = 9 Then
                        message = message & "Intrepid Connections"
                    ElseIf res_brand = 16 Then
                        message = message & "GW Travel Limited"
                    Else
                        message = message & "Australian Pacific Touring Pty Ltd"
                    End If
                    response = MsgBox("Do you wish to edit this message before sending?", vbYesNo, "Customer Message")
                    If response = vbYes Then
                        load frmAddCustMsg
                        frmAddCustMsg.txtItem(0).Text = recipient
                        frmAddCustMsg.txtItem(1).Text = message
                        frmAddCustMsg.Show vbModal
                        recipient = frmAddCustMsg.txtItem(0).Text
                        message = frmAddCustMsg.txtItem(1).Text
                        Unload frmAddCustMsg
                    End If
                    Call CDO_Send(sender, recipient, cc, subject, message, "")
                    'Store the message
                    txtSQL$ = "INSERT INTO dbo.message (trip_id, message_id, supplier_id, date_sent, message_type, message_status, usr_id, message_subject, message_content, creation_date, message_code, attachment_name, recipient_name, recipient_address, message_source, message_contact_id, allotment_id, allotment_date)"
                    txtSQL$ = txtSQL$ & " VALUES (" & trip & ", " & CDbl(GetId("MESSAGE")) & ", 0, getdate(), 'O', 'Sent', '" & sender & "', '" & FixQuote(subject) & "', '" & FixQuote(message) & "', getdate(), 0, '', '" & recipient & "', '" & recipient & "', 'B', 0, null, null)"
                    If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                        Call MsgBox("The message was sent but was unable to be saved in the booking.", vbOKOnly, "Warning")
                    End If
                End If
            ElseIf response = vbYes Then
                Call MsgBox("No recipient found for this email.  Message can not be sent.", vbOKOnly, "Warning")
            End If
        End If

    End If
End Sub

Public Sub get_agent_info(trip As Long, subject As String, recipient As String)
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset
Dim brand_desc As String

    ' Get agent info for subject.
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_agent_contact_ref"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        subject = "Attention " & rs("contact_name") & ". "
        brand_desc = get_res_brand_desc(trip)
        subject = subject & UCase(brand_desc)
        If Len(rs("agent_ref")) > 0 Then
            subject = subject & " - Your Reference " & rs("agent_ref")
        End If
        recipient = rs("e_mail")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
label:

End Sub
Public Function get_agent_ref(trip As Long) As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    ' Get agent reference
    get_agent_ref = ""
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_agent_contact_ref"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
       get_agent_ref = rs("agent_ref")
       rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
label:

End Function

Public Sub get_distinct_tours(trip As Long, message As String)
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset
                    
    ' Get distinct tours.
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_distinct_res_package"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    Set rs = cmd.Execute
    On Error GoTo label
    If Not rs.EOF Then
        message = message & vbCr & vbLf
        message = message & "Tour Details:"
        Do While Not rs.EOF
            message = message & vbCr & vbLf & rs("pckg_description")
            message = message & vbCr & vbLf & "Departing - " & Format(rs("detail_date"), gDateFmt)
            message = message & vbCr & vbLf
            rs.MoveNext
        Loop
    End If
    rs.Close
    Set rs = Nothing
    
label:
End Sub

Public Sub get_distinct_pax(trip As Long, message As String, all_pax As Boolean)
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset
Dim first_selected As Boolean

    'Get distinct passengers
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_distinct_res_pax"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    Set rs = cmd.Execute
    On Error GoTo label
    If Not rs.EOF Then
        message = message & vbCr & vbLf
        If all_pax Then
            message = message & "Passenger Details:"
        End If
        first_selected = False
        Do Until rs.EOF Or (Not all_pax And first_selected)
            If all_pax Then
                message = message & vbCr & vbLf & rs("title") & " " & rs("first_name") & " " & rs("last_name")
            Else
                message = message & "Lead Passenger - " & rs("title") & " " & rs("first_name") & " " & rs("last_name")
            End If
            first_selected = True
            rs.MoveNext
        Loop
        message = message & vbCr & vbLf
    End If
    rs.Close
    Set rs = Nothing
label:
End Sub

Public Sub send_message(sender As String, recipient As String, subject As String, message As String, view As Boolean)
Dim MAPISession1 As MAPISession
Dim MAPIMessages1 As MAPIMessages

    With MAPISession1
        .DownLoadMail = False
        .UserName = sender
        .Password = ""
        .SignOn
    End With
    With MAPIMessages1
        .SessionID = MAPISession1.SessionID
        .Compose
        .MsgSubject = subject
        .MsgNoteText = message
        .RecipIndex = 0
        .RecipDisplayName = "Leah" 'Format(RECSET(0).Fields(2).Value)
        .RecipAddress = "SMTP:leah.jensen@aptouring.com.au" 'Format(RECSET(0).Fields(2).Value)
        .AddressResolveUI = False
        If UCase(Left$(.RecipAddress, 5)) = "SMTP:" Then
            .RecipAddress = Right$(.RecipAddress, Len(.RecipAddress) - 5)
            .RecipDisplayName = .RecipAddress
            .msgtype = "SMTP"
            .ResolveName
        End If
        
        On Error GoTo label
        .Send view
        
    End With
    MAPISession1.SignOff
    Exit Sub
label:
    Call MsgBox("Message was not sent", vbOKOnly, "Error")
End Sub

Public Sub CDO_Send(sender As String, recipient As String, cc As String, subject As String, body As String, attachment As String)
Dim iMsg  As New CDO.message
Dim iConf As New CDO.Configuration
Dim FLDS  As ADODB.fields

'NOTE!! This subroutine assumes a Crystal Sesion Object is open.
'Send the report as fax.
'Input fields:  recipient_address: fax to number with "fax:@" prefix
'               sender_address: fax from number
'               ??subject: text in fax??
'               ??body: text to appear in fax body??
'               attachment: address of file to fax

    Set iConf = New CDO.Configuration
    Set FLDS = iConf.fields
    
    FLDS(cdoSendUsingMethod) = cdoSendUsingPort
    FLDS(cdoSMTPServer) = "smtp_cheltenham"
    FLDS(cdoSMTPServerPort) = 25
    FLDS(cdoSMTPAuthenticate) = cdoAnonymous
    FLDS.Update
    Set iMsg = CreateObject("CDO.Message")

    With iMsg
    Set .Configuration = iConf
         .To = recipient
         .cc = cc
         .From = sender
         .subject = subject
         .TextBody = body
         If Len(attachment) Then
            .AddAttachment attachment
         End If
         .Send
    End With

    Set iMsg = Nothing
    Set iConf = Nothing
    Set FLDS = Nothing
   
End Sub


Public Sub get_denied_items(trip As Long, message As String)
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_res_denied"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        message = message & vbCr & vbLf
        If rs("in_date") <> rs("out_date") Then
            message = message & "IN " & Format(rs("in_date"), gDateFmt) & " OUT " & Format(rs("out_date"), gDateFmt)
        Else
            message = message & "ON " & Format(rs("in_date"), gDateFmt)
        End If
        message = message & " - " & rs("qty") & " " & rs("comments") & ".  "
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
label:
End Sub

Public Function check_trip_confirmed(trip As Long) As Boolean
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    check_trip_confirmed = False
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_check_trip_confirmed"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    cmd.Parameters.Append cmd.CreateParameter("@count", adSmallInt, adParamOutput)
    cmd.Execute
    On Error GoTo label
    If cmd(1) = 0 Then
        check_trip_confirmed = True
    End If
    
label:

End Function

Public Function get_res_brand(trip As Long) As Integer
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    get_res_brand = 0
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_getmainbrand"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    cmd.Parameters.Append cmd.CreateParameter("@brand", adSmallInt, adParamOutput)
    cmd.Execute
    On Error GoTo label
    get_res_brand = cmd(1)
    
label:
End Function
Public Function get_res_brand_desc(trip As Long) As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    get_res_brand_desc = ""
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "dbo.usp_getmainbrand_description"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    cmd.Parameters.Append cmd.CreateParameter("@brandDesc", adVarChar, adParamOutput, 200)
    cmd.Execute
    On Error GoTo label
    get_res_brand_desc = cmd(1)
    
label:
End Function

Public Sub add_to_notes(trip As Long, message As String)
Dim cmd As New ADODB.Command

    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_insert_notes"
    cmd.Parameters.Append cmd.CreateParameter("@allotment_Date", adVarChar, adParamInput, 20, "1 jan 1900")
    cmd.Parameters.Append cmd.CreateParameter("@allotment_id", adVarChar, adParamInput, 20, "0")
    cmd.Parameters.Append cmd.CreateParameter("@notation_code", adInteger, adParamInput, , 0)
    cmd.Parameters.Append cmd.CreateParameter("@notation_source", adVarChar, adParamInput, 5, "B")
    cmd.Parameters.Append cmd.CreateParameter("@note_text", adVarChar, adParamInput, 2000, message)
    cmd.Parameters.Append cmd.CreateParameter("@status1", adVarChar, adParamInput, 5, "0")
    cmd.Parameters.Append cmd.CreateParameter("@trip_id", adBigInt, adParamInput, , trip)
    cmd.Parameters.Append cmd.CreateParameter("@usr_id", adVarChar, adParamInput, 50, gUSRID)
    cmd.Execute
    Set cmd = Nothing
 
End Sub

Public Function online_customer(trip As Long) As Boolean
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    online_customer = False
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_check_online_res"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    cmd.Parameters.Append cmd.CreateParameter("@count", adSmallInt, adParamOutput)
    On Error GoTo label
    cmd.Execute
    If cmd(1) = 1 Then
        online_customer = True
    End If
    
label:

End Function


Public Function get_from_address(trip As Long) As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    get_from_address = ""
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_cust_res_dept_email"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    On Error GoTo label
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        get_from_address = rs("internal_email")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
label:

End Function

Public Sub get_internal_address(creator As String, internal_address As String)
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_internal_res_dept_email"
    cmd.Parameters.Append cmd.CreateParameter("@usr", adVarChar, adParamInput, 50, creator)
    On Error GoTo label
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        'creator = rs("creator_id")
        internal_address = rs("internal_email")
        'department = rs("department")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
label:

End Sub

Public Function get_user_email(usr_id As String) As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    get_user_email = ""
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_user_email_address"
    cmd.Parameters.Append cmd.CreateParameter("@user", adVarChar, adParamInput, 100, usr_id)
    On Error GoTo label
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        get_user_email = rs("usr_e_mail")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
label:

End Function

Public Function get_trip_creator(trip As Long) As String
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    get_trip_creator = ""
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_get_trip_creator"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    On Error GoTo label
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        get_trip_creator = rs("creator_name")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
label:

End Function

Public Function check_charter(trip As Long) As Boolean
Dim cmd As New ADODB.Command
Dim rs As ADODB.Recordset

    check_charter = False
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = gDB
    cmd.CommandText = "usp_check_charter"
    cmd.Parameters.Append cmd.CreateParameter("@trip", adInteger, adParamInput, 4, trip)
    On Error GoTo label
    Set rs = cmd.Execute
    On Error GoTo label
    Do While Not rs.EOF
        If rs("charter") = 1 Then
            check_charter = True
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    
label:

End Function



