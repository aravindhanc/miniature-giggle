Attribute VB_Name = "modEHandler"
Option Explicit
Public Sub Ehandler(erNum As Long, erTxt As String, _
            Optional optMsgTxt As String)
    
    Dim aObj            As ADODB.error
    
    Dim aTxt            As String
    Dim eTxt            As String
    Dim mTxt            As String
    Dim a               As Long
    Dim aec             As Long
    Dim e               As Long
    Dim i               As Long
    Dim x               As String
    Dim omp             As VB6MousePointer
    
    omp = GetMousePointer
    SetMousePointer vb6Normal
    e = 0
    a = 0
    aec = 0
    eTxt = ""
    aTxt = ""
    mTxt = ""
    
    On Error Resume Next    'We don't want to error in here
    
    If Not IsMissing(optMsgTxt) Then
        mTxt = Trim$(NullToS(optMsgTxt))
    End If
    
    If gDBOpen Then a = gDB.Errors.Count
    e = erNum
    If e <> 0 Then
        eTxt = "(" & e & ") " & Trim$(erTxt)
    End If

    If a > 0 Then
        aTxt = "ADO Errors:"
        For Each aObj In gDB.Errors
            i = aObj.Number
            x = Trim$(aObj.Description)
            If i <> 0 And i <> e Then
                aTxt = aTxt & vbCrLf
                aTxt = aTxt & "(" & i & ") " & x
                aec = aec + 1
            End If
        Next
    End If
    
    x = ""
    If Len(mTxt) > 0 Then
        x = mTxt & vbCrLf & vbCrLf
    End If
    If e <> 0 Then x = x & eTxt
    If aec > 0 Then
        If e > 0 Then x = x & vbCrLf & vbCrLf
        x = x & aTxt
    End If
    
    MsgBox x, vbExclamation + vbOKOnly, GetAppTitle
    SetMousePointer omp
    
End Sub




