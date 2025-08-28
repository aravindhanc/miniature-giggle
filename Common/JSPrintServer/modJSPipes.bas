Attribute VB_Name = "modJSPipes"
Option Explicit

Public Const szPipeName     As String = "\\.\pipe\JSPrintServer_Pipe"
Public Const BUFFSIZE       As Long = 20000
Public BIGBUFFER(BUFFSIZE)  As Byte
Public pSD                  As Long
Public sa                   As SECURITY_ATTRIBUTES
Public hPipe                As Long

Public Const FILE_ATTRIBUTE_NORMAL = &H80
Public Const FILE_FLAG_NO_BUFFERING = &H20000000
Public Const FILE_FLAG_WRITE_THROUGH = &H80000000

Public Const PIPE_ACCESS_DUPLEX = &H3
Public Const PIPE_READMODE_MESSAGE = &H2
Public Const PIPE_TYPE_MESSAGE = &H4
Public Const PIPE_WAIT = &H0

Public Const INVALID_HANDLE_VALUE = -1

Public Const SECURITY_DESCRIPTOR_MIN_LENGTH = (20)
Public Const SECURITY_DESCRIPTOR_REVISION = (1)

Type SECURITY_ATTRIBUTES
        nLength As Long
        lpSecurityDescriptor As Long
        bInheritHandle As Long
End Type

Public Const GMEM_FIXED = &H0
Public Const GMEM_ZEROINIT = &H40
Public Const GPTR = (GMEM_FIXED Or GMEM_ZEROINIT)

Public Declare Function GlobalAlloc Lib "kernel32" ( _
            ByVal wFlags As Long, _
            ByVal dwBytes As Long) _
        As Long
Public Declare Function GlobalFree Lib "kernel32" ( _
            ByVal hMem As Long) _
        As Long
Public Declare Function CreateNamedPipe Lib "kernel32" Alias "CreateNamedPipeA" ( _
            ByVal lpName As String, _
            ByVal dwOpenMode As Long, _
            ByVal dwPipeMode As Long, _
            ByVal nMaxInstances As Long, _
            ByVal nOutBufferSize As Long, _
            ByVal nInBufferSize As Long, _
            ByVal nDefaultTimeOut As Long, _
            lpSecurityAttributes As Any) _
        As Long
Public Declare Function InitializeSecurityDescriptor Lib "advapi32.dll" ( _
            ByVal pSecurityDescriptor As Long, _
            ByVal dwRevision As Long) _
        As Long
Public Declare Function SetSecurityDescriptorDacl Lib "advapi32.dll" ( _
            ByVal pSecurityDescriptor As Long, _
            ByVal bDaclPresent As Long, _
            ByVal pDacl As Long, _
            ByVal bDaclDefaulted As Long) _
        As Long
Public Declare Function ConnectNamedPipe Lib "kernel32" ( _
            ByVal hNamedPipe As Long, _
            lpOverlapped As Any) _
        As Long
Public Declare Function DisconnectNamedPipe Lib "kernel32" ( _
            ByVal hNamedPipe As Long) _
        As Long
Public Declare Function WriteFile Lib "kernel32" ( _
            ByVal hFile As Long, _
            lpBuffer As Any, _
            ByVal nNumberOfBytesToWrite As Long, _
            lpNumberOfBytesWritten As Long, _
            lpOverlapped As Any) _
        As Long
Public Declare Function ReadFile Lib "kernel32" ( _
            ByVal hFile As Long, _
            lpBuffer As Any, _
            ByVal nNumberOfBytesToRead As Long, _
            lpNumberOfBytesRead As Long, _
            lpOverlapped As Any) _
        As Long
Public Declare Function FlushFileBuffers Lib "kernel32" ( _
            ByVal hFile As Long) _
        As Long
Public Declare Function CloseHandle Lib "kernel32" ( _
            ByVal hObject As Long) _
        As Long
