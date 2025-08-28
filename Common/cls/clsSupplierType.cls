VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SupplierType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const supp_type_01  As String = "Hotel"
Private Const supp_type_02  As String = "Transfer"
Private Const supp_type_03  As String = "Guide"
Private Const supp_type_04  As String = "Coach"
Private Const supp_type_05  As String = "Miscellaneous"
Private Const supp_type_06  As String = "Rail Seat"
Private Const supp_type_07  As String = "Type 07 not defined"
Private Const supp_type_08  As String = "Foreign Operator / Land"
Private Const supp_type_09  As String = "Air"
Private Const supp_type_10  As String = "Cruise"
Private Const supp_type_11  As String = "Car Rental"
Private Const supp_type_12  As String = "Rail"

Enum supplier_type
    Hotel = 1
    Transfer = 2
    Guide = 3
    Coach = 4
    Miscellaneous = 5
    RailSeat = 6
    ForeignOperatorLand = 8
    Air = 9
    Cruise = 10
    CarRental = 11
    Rail = 12
End Enum

Public supplier_type   As Long


Property Get SupplierType(suppType As Integer) As String
    Dim x As String
    x = ""
    Select Case suppType
        Case 1: x = supp_type_01
        Case 2: x = supp_type_02
        Case 3: x = supp_type_03
        Case 4: x = supp_type_04
        Case 5: x = supp_type_05
        Case 6: x = supp_type_06
        Case 7: x = supp_type_07
        Case 8: x = supp_type_08
        Case 9: x = supp_type_09
        Case 10: x = supp_type_10
        Case 11: x = supp_type_11
        Case 12: x = supp_type_12
    End Select
    SupplierType = x
End Property
