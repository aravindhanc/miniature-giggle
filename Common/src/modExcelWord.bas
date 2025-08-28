Attribute VB_Name = "modExcelWord"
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

Public Sub SetErrCondition(excelObject As excel.application, _
                            rw As Long, col As Long)

    Dim rowcol      As String
    Dim xpr         As Integer
    
    On Error Resume Next
    
    rowcol = ""
    BuildSumString rowcol, rw, col
    
    With excelObject
        .Range(rowcol).Select
        .Selection.FormatConditions.Delete
        .Selection.FormatConditions.Add Type:=xlExpression, _
                    Formula1:="=ISERROR(" & rowcol & ")"
        .Selection.FormatConditions(1).Font.ColorIndex = 2
    End With
    
End Sub
Public Sub BuildSumString(subString As String, rw As Long, cl As Long)
    If CalcLen(subString) > 0 Then
        subString = subString & ","
    End If
    subString = subString & ColNumToCol(cl) & rw
End Sub
Public Function ColNumToCol(col As Long) As String

    Dim i           As Long
    Dim dig2        As Long
    Dim tmpS        As String
    
    tmpS = ""
    i = col
    dig2 = Fix(i / 27)
    If dig2 > 0 Then
        tmpS = Chr(dig2 + 64)
        i = i - dig2 * 26
    End If
    tmpS = tmpS & Chr(i + 64)
    ColNumToCol = tmpS
    
End Function
Public Sub DrawXLBorders(excelObject As excel.application, _
                            rowOrCol As String, _
                            rangeLiteral As String, _
                            borderWeight As Integer)
                        
    
    On Error Resume Next
    
    If rowOrCol = "C" Then
        With excelObject
            .Columns(rangeLiteral).Select
            .Selection.Borders(xlDiagonalDown).LineStyle = xlNone
            .Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        End With
    Else
        If rowOrCol = "R" Then
            With excelObject
                .Rows(rangeLiteral).Select
                .Selection.Borders(xlDiagonalDown).LineStyle = xlNone
                .Selection.Borders(xlDiagonalUp).LineStyle = xlNone
            End With
        Else
            GoTo DrawXLBorders_End
        End If
    End If
    
    With excelObject.Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = borderWeight
        .ColorIndex = xlAutomatic
    End With
    With excelObject.Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = borderWeight
        .ColorIndex = xlAutomatic
    End With
    With excelObject.Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = borderWeight
        .ColorIndex = xlAutomatic
    End With
    With excelObject.Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = borderWeight
        .ColorIndex = xlAutomatic
    End With
        
    excelObject.Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
                                
DrawXLBorders_End:
    Exit Sub
    
End Sub
Public Sub CreateWordApp()

    On Error GoTo CWA_ERR
    
    If Not gWordApp_Set Then
        Set gWordApp = CreateObject("Word.Application")
        gWordApp_Set = True
    End If
CWA_END:
    Exit Sub
CWA_ERR:
    Ehandler Err.Number, Err.Description, "Error starting Word Application"
    GoTo CWA_END
    
End Sub
Public Sub KillWordApp()
    On Error Resume Next
    If gWordApp_Set Then
        gWordApp_Set = False
        gWordApp.Quit
        Set gWordApp = Nothing
    End If
End Sub



