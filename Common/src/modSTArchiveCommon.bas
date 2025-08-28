Attribute VB_Name = "modSTArchiveCommon"
Option Explicit
Const pcBKNGDIGITCODE As String = "23456789BCDFGHJKLMNPQRSTVWXZ"

Public Sub LoadBookOffice()

    Dim mySet           As ADODB.Recordset
    Dim mySQL           As String
    Dim mySetOpen       As Boolean
    Dim I               As Integer
    Dim x               As String
    
    On Error GoTo LoadBookOffice_End
    
    I = G_BookOffice.count
    Do Until I < 1
        G_BookOffice.Remove 1
        I = G_BookOffice.count
    Loop
    
    mySQL = "SELECT * from BookOffice order by BookOfficeName"
    
    Set mySet = New ADODB.Recordset
    mySet.Open mySQL, gSTDB, adOpenForwardOnly, adLockReadOnly
    mySetOpen = True
    
    With mySet
        If Not .EOF Then .MoveFirst
        Do Until .EOF
             x = Trim$(![BookOffice]) & "-" & _
                    Trim$(![BookOfficeName])
             G_BookOffice.Add item:=x, Key:=CStr(Trim$(![BookOffice]))
            .MoveNext
        Loop
    End With
    
LoadBookOffice_End:
    On Error Resume Next
    If mySetOpen Then
        mySetOpen = False
        mySet.Close
    End If
    Set mySet = Nothing
    Exit Sub

End Sub
Public Function BookOfficeArrIdx(BookOffice As String) As Integer

    Dim I       As Integer
    Dim x       As String
    Dim p       As Long
    
    On Error Resume Next
    
    BookOfficeArrIdx = -1
    I = 1
    Do Until I > G_BookOffice.count
        p = InStr(1, G_BookOffice(I), "-") - 1
        x = Left$(G_BookOffice(I), p)
        If BookOffice = x Then
            BookOfficeArrIdx = I
            I = G_BookOffice.count + 1
        Else
            I = I + 1
        End If
    Loop
    
End Function
Public Function StripOfficeKey(oTxtStr As String) As String
    Dim I       As Long
    Dim x       As String
    On Error Resume Next
    StripOfficeKey = ""
    If CalcLen(oTxtStr) > 0 Then
        I = InStr(1, oTxtStr, "-") - 1
        If I > 0 Then StripOfficeKey = Left$(oTxtStr, I)
    End If
End Function
Public Function VerifyBkngDigit(intCode As Integer) As Boolean

    Dim v   As Boolean
    Dim x   As String * 1
    
    v = False
    If intCode = 13 Or intCode = 8 Then  'Enter key or tab pressed
        v = True
    Else
        x = " "
        x = UCase$(Chr$(CLng(intCode)))
        v = ValidBkngChar(x)
    End If
    VerifyBkngDigit = v
End Function
Public Function ValidBkngChar(bChar As String) As Boolean
    If InStr(1, pcBKNGDIGITCODE, bChar) > 0 Then
        ValidBkngChar = True
    Else
        ValidBkngChar = False
    End If
End Function
