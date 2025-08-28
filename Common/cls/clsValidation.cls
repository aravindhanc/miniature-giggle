VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsValidation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This SOFTWARE PRODUCT is licensed, not sold, and is protected by international intellectual
'property laws and treaties, and remains the property of Roger Bryant (the OWNER).
'Limitations.
'*   You may not resell the SOFTWARE PRODUCT
'*   You may not rent, lease or lend the SOFTWARE PRODUCT.
'*   You may not copy the SOFTWARE PRODUCT unless this copy is being made for backup purposes.
'*   You may not reverse engineer, decompile or disassemble the SOFTWARE PRODUCT without the
'    written permission of the OWNER.
'
'Failure to meet these terms and conditions will terminate this license agreement.
'Should this event take place, all copies of the SOFTWARE PRODUCT must be destroyed.

Option Explicit

Public Function IntChar(KeyAscii As Integer) As Integer
    If Not VerifyIntChar(KeyAscii) Then
        IntChar = 0
    Else
        IntChar = KeyAscii
    End If
End Function
Public Function AlphaChar(KeyAscii As Integer) As Integer
    If Not VerifyAlphaChar(KeyAscii) Then
        AlphaChar = 0
    Else
        AlphaChar = KeyAscii
    End If
End Function
Public Function DecimalChar(KeyAscii As Integer) As Integer
    If Not VerifyDecimalChar(KeyAscii) Then
        DecimalChar = 0
    Else
        DecimalChar = KeyAscii
    End If
End Function
Public Function BinaryChar(KeyAscii As Integer) As Integer
    If Not VerifyBinaryChar(KeyAscii) Then
        BinaryChar = 0
    Else
        BinaryChar = KeyAscii
    End If
End Function
Public Function VerifyIntChar(KeyAscii As Integer) As Boolean
    VerifyIntChar = True
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            If KeyAscii <> 45 Then VerifyIntChar = False
        End If
    End If
End Function
Public Function VerifyAlphaChar(KeyAscii As Integer) As Boolean
    Dim i       As Integer
    VerifyAlphaChar = True
    i = KeyAscii
    If i <> 13 And i <> 8 Then
        If i > 90 Then i = i - 32
        If i < 65 Or i > 90 Then
            VerifyAlphaChar = False
        End If
    End If
End Function
Public Function VerifyDecimalChar(KeyAscii As Integer) As Boolean
    VerifyDecimalChar = True
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii < 48 Or KeyAscii > 57 Then
            If KeyAscii <> 46 _
            And KeyAscii <> 45 Then _
                VerifyDecimalChar = False
        End If
    End If
End Function
Public Function VerifyBinaryChar(KeyAscii As Integer) As Boolean
    VerifyBinaryChar = True
    If KeyAscii <> 13 And KeyAscii <> 8 Then
        If KeyAscii <> 48 And KeyAscii <> 49 Then
            VerifyBinaryChar = False
        End If
    End If
End Function
Public Function UCaseAscii(KeyAscii As Integer) As Integer
    UCaseAscii = KeyAscii
    If KeyAscii > 96 And KeyAscii < 123 Then
        UCaseAscii = KeyAscii - 32
    End If
End Function

