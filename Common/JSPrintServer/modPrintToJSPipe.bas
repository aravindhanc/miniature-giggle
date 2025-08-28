Attribute VB_Name = "modPrintToJSPipe"
Option Explicit

Private Declare Function CallNamedPipe Lib "kernel32" Alias "CallNamedPipeA" ( _
            ByVal lpNamedPipeName As String, _
            lpInBuffer As Any, _
            ByVal nInBufferSize As Long, _
            lpOutBuffer As Any, _
            ByVal nOutBufferSize As Long, _
            lpBytesRead As Long, _
            ByVal nTimeOut As Long) _
        As Long

Private Sub PrintToPipe(strPrinter As String, _
                        strFileName As String, _
                        lngCopies As Long)
                        
    Dim res                 As Long
    Dim myStr               As String
    Dim i                   As Long
    Dim cbRead              As Long
    Dim numBytes            As Long
    Dim bArray()            As Byte
    Dim temp                As String

    temp = "-PRINTER " & Trim$(strPrinter) & _
        "-FILE " & Trim$(strFileName) & _
        "-COPIES " & lngCopies
    
    numBytes = Len(temp)
    ReDim bArray(numBytes)  'Build the return buffer

    res = CallNamedPipe(szPipeName, numBytes, LenB(numBytes), _
            bArray(0), numBytes, _
            cbRead, 30000) 'Wait up to 30 seconds for a response


End Sub




