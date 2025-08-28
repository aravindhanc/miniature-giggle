VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAddPckgPrice 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Price Plan"
   ClientHeight    =   7020
   ClientLeft      =   2985
   ClientTop       =   1980
   ClientWidth     =   7755
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "frmAddPckgPrice.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7020
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Tag             =   "Company"
   Begin VB.CheckBox chkRestrictedPrice 
      Caption         =   "Restricted Price?"
      Height          =   255
      Left            =   1920
      TabIndex        =   50
      Top             =   1080
      Width           =   4215
   End
   Begin VB.CheckBox chkTravelTrade 
      Caption         =   "Sell on Travel Trade Website?"
      Height          =   375
      Left            =   1920
      TabIndex        =   49
      Top             =   720
      Value           =   1  'Checked
      Width           =   4215
   End
   Begin VB.CheckBox chkConsumerWeb 
      Caption         =   "Sell on Consumer Websites?"
      Height          =   255
      Left            =   1920
      TabIndex        =   48
      Top             =   480
      Value           =   1  'Checked
      Width           =   4095
   End
   Begin VB.CommandButton cmdEditPricePlan 
      Caption         =   "Edit"
      Height          =   315
      Left            =   7080
      TabIndex        =   3
      Top             =   0
      Width           =   495
   End
   Begin VB.CommandButton cmdAddPromo 
      Caption         =   "New"
      Height          =   315
      Left            =   6960
      TabIndex        =   8
      Top             =   1800
      Width           =   495
   End
   Begin VB.CommandButton cmdNewPricePlan 
      Caption         =   "New"
      Height          =   315
      Left            =   6480
      TabIndex        =   2
      Top             =   0
      Width           =   495
   End
   Begin VB.CheckBox chk 
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   13
      Top             =   2520
      Width           =   255
   End
   Begin VB.ComboBox cmbPricePlan 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   0
      Width           =   4455
   End
   Begin VB.ComboBox cmbSale 
      Height          =   315
      Left            =   1920
      TabIndex        =   7
      Top             =   1800
      Width           =   4935
   End
   Begin VB.ComboBox cmbCurr 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1440
      Width           =   4215
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   0
      Left            =   1920
      TabIndex        =   10
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   61865987
      CurrentDate     =   36805
   End
   Begin VB.Frame Frame4 
      Caption         =   "&Air"
      Height          =   1095
      Left            =   3720
      TabIndex        =   36
      Top             =   5280
      Visible         =   0   'False
      Width           =   3495
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   7
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   38
         Text            =   "0"
         Top             =   360
         Width           =   585
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   5
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   40
         Text            =   "0"
         Top             =   720
         Width           =   585
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   6
         Left            =   2160
         MaxLength       =   100
         TabIndex        =   41
         Text            =   "0"
         Top             =   720
         Width           =   585
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "%"
         Height          =   255
         Index           =   11
         Left            =   2160
         TabIndex        =   45
         Top             =   360
         Width           =   135
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Markup:"
         Height          =   255
         Index           =   10
         Left            =   720
         TabIndex        =   37
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Min/Max Comm:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   39
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "%"
         Height          =   255
         Index           =   9
         Left            =   2760
         TabIndex        =   46
         Top             =   720
         Width           =   135
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "&Land"
      Height          =   1095
      Left            =   120
      TabIndex        =   29
      Top             =   5280
      Width           =   3495
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   31
         Text            =   "0"
         Top             =   360
         Width           =   585
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   3
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   34
         Text            =   "0"
         Top             =   720
         Width           =   585
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   4
         Left            =   2160
         MaxLength       =   100
         TabIndex        =   35
         Text            =   "0"
         Top             =   720
         Width           =   585
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Markup:"
         Height          =   255
         Index           =   3
         Left            =   720
         TabIndex        =   30
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "%"
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   32
         Top             =   360
         Width           =   135
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Min/Max Comm:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   33
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label lbl 
         Alignment       =   2  'Center
         Caption         =   "%"
         Height          =   255
         Index           =   6
         Left            =   2760
         TabIndex        =   44
         Top             =   720
         Width           =   135
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   7755
      TabIndex        =   47
      Top             =   6405
      Width           =   7755
      Begin VB.CommandButton btnsel 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Land Services"
      Height          =   2295
      Left            =   3720
      TabIndex        =   22
      Top             =   2880
      Width           =   3495
      Begin VB.OptionButton optPrice 
         Caption         =   "Display &Error"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   28
         Top             =   1800
         Width           =   1215
      End
      Begin VB.OptionButton optPrice 
         Caption         =   "&Use Adult Rate"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   27
         Top             =   1800
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "&Remove"
         Height          =   255
         Index           =   1
         Left            =   1800
         TabIndex        =   25
         Top             =   1080
         Width           =   855
      End
      Begin VB.ListBox lstPax 
         Height          =   645
         Left            =   240
         TabIndex        =   23
         Top             =   360
         Width           =   2655
      End
      Begin VB.CommandButton btnOpt 
         Caption         =   "A&dd"
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   24
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label lbl 
         Caption         =   "&When Prices Are Not Found Per Pax Type"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   26
         Top             =   1440
         Width           =   3135
      End
   End
   Begin VB.Frame frame1 
      Caption         =   "Hotel Services"
      Height          =   2295
      Left            =   120
      TabIndex        =   17
      Top             =   2880
      Width           =   3495
      Begin VB.CheckBox chkShare 
         Caption         =   "Sell Price Plan as Share."
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   1560
         Width           =   2895
      End
      Begin VB.OptionButton optCalc 
         Caption         =   "&No Average Out The Cost"
         Height          =   195
         Index           =   1
         Left            =   840
         TabIndex        =   20
         Top             =   1200
         Width           =   2175
      End
      Begin VB.OptionButton optCalc 
         Caption         =   "&Yes"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   19
         Top             =   1200
         Value           =   -1  'True
         Width           =   615
      End
      Begin VB.ComboBox cmbGuest 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label lbl 
         Caption         =   "Calculate Costs/Prices Per Pax Type:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   18
         Top             =   960
         Width           =   2895
      End
      Begin VB.Label lbl 
         Caption         =   "&Guest Configuration:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Width           =   1575
      End
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   315
      Index           =   1
      Left            =   3720
      TabIndex        =   12
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   61865987
      CurrentDate     =   36805
   End
   Begin VB.Label lbl 
      Caption         =   "Adjust Date Ranges to Optimize Costs"
      Height          =   255
      Index           =   1
      Left            =   2280
      TabIndex        =   14
      Top             =   2520
      Width           =   4695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Price Plan:"
      Height          =   315
      Index           =   2
      Left            =   840
      TabIndex        =   0
      Top             =   0
      Width           =   975
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Promotion(Special Fare):"
      Height          =   315
      Left            =   0
      TabIndex        =   6
      Top             =   1800
      Width           =   1815
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sale Currency:"
      Height          =   255
      Index           =   15
      Left            =   600
      TabIndex        =   4
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   2  'Center
      Caption         =   "To:"
      Height          =   255
      Index           =   14
      Left            =   3360
      TabIndex        =   11
      Top             =   2160
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Dates for Calculation:"
      Height          =   315
      Index           =   13
      Left            =   240
      TabIndex        =   9
      Top             =   2160
      Width           =   1575
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Cancel"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Options"
      Index           =   1
      Begin VB.Menu optmnu 
         Caption         =   "New Price Plan"
         Index           =   1
      End
      Begin VB.Menu optmnu 
         Caption         =   "Edit Price Plan"
         Index           =   2
      End
      Begin VB.Menu optmnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu optmnu 
         Caption         =   "New Promotion"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmAddPckgPrice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim item_id() As Integer
Dim no_pax() As Integer
Dim errlog() As String
Dim contract_type() As String

Const err1 = "Could not Find Rate for "
Const err2 = "This item was not included in the Package Price."

Private Type pckgType
    dep_date() As Date
    cost() As Currency
    air_cost() As Currency
    begindate() As Integer
End Type
Dim item() As pckgType

Function airCalc2(ByVal myObj As AClient.AClientc, ByVal package_id As Long, ByVal start_date As String, ByVal contract_id As String, ByVal supplier_id As Integer, ByVal flight_no As String, ByVal Class As String, ByVal orig_id As Integer, ByVal dest_id As Integer, ByVal est_cost As Single, ByVal air_detail As String, ByVal pax_type As Integer, ByVal start_day As Integer, ByVal link_id As String, ByVal contract_type As String) As Single
Dim txtSQL$
Dim SDate As String
Dim EDate As String
Dim orig As String
Dim Dest As String
Dim strAir As String
Dim i As Integer
Dim flag    As Integer
Dim totDay As Integer
Dim l As Long
Dim sendString$, sError$, sResponse$
Dim REC As New ADODB.Recordset

    On Error GoTo air_err:
        
    sendString$ = "AS_TransType=FARE4^AS_Format=F^AS_ParseMode=6^AS_Gross=N^AS_Tour=Y^"
    
    txtSQL$ = "SELECT DISTINCT a.air_code AS orig_code, b.air_code AS dest_code FROM airport as a, airport as b WHERE a.airport_id = " & orig_id & " AND b.airport_id = " & dest_id
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        orig = REC("orig_code")
        Dest = REC("dest_code")
    End If
    REC.Close
    Set REC = Nothing
    
    txtSQL$ = "SELECT DISTINCT air_code FROM airport WHERE city_code = '" & orig & "'"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        strAir = ""
        flag = 0
        Do Until REC.EOF
            If flag = 0 Then
                strAir = orig & "/" & orig & "," & REC("air_code")
                flag = 1
            Else
                strAir = strAir & "," & REC("air_code")
            End If
            REC.MoveNext
        Loop
    Else
        strAir = orig & "/" & orig
    End If
    REC.Close
    Set REC = Nothing
    sendString$ = sendString$ & "AS_From=" & strAir & "^"
    sendString$ = sendString$ & "AS_To=" & Dest & "^"
    sendString$ = sendString$ & "AS_ExtraInfo=Y" & "^"
    
    SDate = DateAdd("d", start_day - 1, start_date)
    
    sendString$ = sendString$ & "AS_DepDate=" & Format(SDate, "ddmmmyy") & "^"
    
    If Trim$(air_detail) = "R" Then
        sendString$ = sendString$ & "AS_FareType=" & Trim$(air_detail)
        If pax_type = 1 Then
            sendString$ = sendString$ & "^AS_PaxType=A^"
        ElseIf pax_type = 4 Then
            sendString$ = sendString$ & "^AS_PaxType=C^"
        Else
            sendString$ = sendString$ & "^AS_PaxType=A^"
        End If
        sendString$ = sendString$ & "AS_Class=" & Trim$(Class) & "^AS_RetFrom=^"
        sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
        txtSQL$ = "SELECT DISTINCT start_day FROM package_detail_supplier WHERE package_id = " & package_id & " AND supplier_type = 9 AND link_id = " & link_id & " AND item_type = 'S' AND ('" & start_date & "' BETWEEN start_date AND end_date OR start_date = '1 JAN 1900')"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            totDay = REC("start_day") - start_day
            'eDate = DateAdd("d", REC("start_date") - 1, start_date)
            'SendString$ = SendString$ & "AS_RetDate=" & Format(eDate, "ddmmmyy") & "^"
        End If
        REC.Close
        Set REC = Nothing
    ElseIf Trim$(air_detail) = "J" Then
        sendString$ = sendString$ & "AS_FareType=" & Trim$(air_detail)
        If pax_type = 1 Then
            sendString$ = sendString$ & "^AS_PaxType=A^"
        ElseIf pax_type = 4 Then
            sendString$ = sendString$ & "^AS_PaxType=C^"
        Else
            sendString$ = sendString$ & "^AS_PaxType=A^"
        End If
        sendString$ = sendString$ & "AS_Class=" & Trim$(Class) & "^"
        txtSQL$ = "SELECT DISTINCT air_code, start_day FROM package_detail_supplier, airport WHERE package_detail_supplier.room_type_id = airport.airport_id AND package_id = " & package_id & " AND supplier_type = 9 AND link_id = " & link_id & " AND item_type = 'S'"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            sendString$ = sendString$ & "AS_RetFrom=" & REC("air_code") & "^"
            totDay = REC("start_day") - start_day
            'eDate = DateAdd("d", REC("start_date") - 1, start_date)   'use of return dates will return only one fare instead of both a midweek fare and a weekend fare
            'SendString$ = SendString$ & "AS_RetDate=" & Format(eDate, "ddmmmyy") & "^"
        End If
        REC.Close
        Set REC = Nothing
        sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
    End If
    sendString$ = sendString$ & "AS_Contract=" & contract_id
    
    myObj.Reset
    myObj.SkipTCPIPStartup = True
    If myObj.ConnectToServer Then
        myObj.QUERY = sendString$
        If myObj.RunQuery Then          'now parse response
            sResponse$ = myObj.response
            If Len(sResponse$) > 0 Then
                If Left$(Trim$(sResponse$), 3) = "Err" Then
                    sResponse$ = ""
                    sError$ = "myAClient.RunQuery Failed"
                    ReDim Preserve errlog(UBound(errlog) + 1)
                    errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
                    airCalc2 = 0
                Else
                    If CInt(totDay) > CInt(myObj.FareMaxStay(1)) Or CInt(totDay) < CInt(Trim$(myObj.FareMinStay(1))) Then
                        lbl(2).Tag = myObj.FareEndPeriod(1)     'next start date
                        airCalc2 = 0
                        ReDim Preserve errlog(UBound(errlog) + 1)
                        errlog(UBound(errlog)) = "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found.  Min or Max Stay is Not Met."
                    Else
                        If Trim$(air_detail) = "J" Then
                            If CDate(myObj.FareEndPeriod(1)) <= CDate(myObj.FareReturnEndPeriod(1)) Then
                                lbl(2).Tag = myObj.FareEndPeriod(1)     'next start date
                            Else
                                lbl(2).Tag = myObj.FareReturnEndPeriod(1)     'next start date
                            End If
                        Else
                            lbl(2).Tag = myObj.FareEndPeriod(1)     'next start date
                        End If
                        airCalc2 = myObj.FareMidWeek(1) + Val(myObj.FareSurCharge(l))
                    End If
                End If
            End If
        Else                                'Error during query
            sResponse$ = ""
            sError$ = "myAClient.RunQuery Failed"
            ReDim Preserve errlog(UBound(errlog) + 1)
            errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
            airCalc2 = 0
        End If
    Else                                    'Could Not Connect
        sError$ = "myAClient.Connect Failed"
        ReDim Preserve errlog(UBound(errlog) + 1)
        errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
    End If
    myObj.Disconnect
    'Response.write "Response: " & sResponse & "<P>"

    Exit Function
    
air_err:
    airCalc2 = 0
    myObj.Disconnect
    
End Function

Function airCalc(ByVal myObj As AClient.AClientc, ByVal package_id As Long, ByVal start_date As String, ByVal contract_id As String, ByVal supplier_id As Integer, ByVal flight_no As String, ByVal Class As String, ByVal orig_id As Integer, ByVal dest_id As Integer, ByVal est_cost As Single, ByVal air_detail As String, ByVal pax_type As Integer, ByVal start_day As Integer, ByVal link_id As String, ByVal contract_type As String) As Single
Dim txtSQL$
Dim SDate As String
Dim totDay As Integer
Dim orig As String
Dim Dest As String
Dim strAir As String
Dim i As Integer
Dim flag As Integer
Dim l As Long
Dim sendString$, sError$, sResponse$
Dim REC As New ADODB.Recordset

    On Error GoTo air_err:
        
    sendString$ = "AS_TransType=FARE4^AS_Format=F^AS_ParseMode=6^AS_Gross=N^AS_Tour=Y^"
    
    txtSQL$ = "SELECT DISTINCT a.air_code AS orig_code, b.air_code AS dest_code FROM airport as a, airport as b WHERE a.airport_id = " & orig_id & " AND b.airport_id = " & dest_id
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        orig = REC("orig_code")
        Dest = REC("dest_code")
    End If
    REC.Close
    Set REC = Nothing
    
    txtSQL$ = "SELECT DISTINCT air_code FROM airport WHERE city_code = '" & orig & "'"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        strAir = ""
        flag = 0
        Do Until REC.EOF
            If flag = 0 Then
                strAir = orig & "/" & orig & "," & REC("air_code")
                flag = 1
            Else
                strAir = strAir & "," & REC("air_code")
            End If
            REC.MoveNext
        Loop
    Else
        strAir = orig
    End If
    REC.Close
    Set REC = Nothing
    
    sendString$ = sendString$ & "AS_From=" & strAir & "^"
    sendString$ = sendString$ & "AS_To=" & Dest & "^"
    
    SDate = DateAdd("d", start_day - 1, start_date)
    
    sendString$ = sendString$ & "AS_DepDate=" & Format(SDate, "ddmmmyy") & "^"
    
    If Trim$(air_detail) = "R" Then
        sendString$ = sendString$ & "AS_FareType=" & Trim$(air_detail)
        If pax_type = 1 Then
            sendString$ = sendString$ & "^AS_PaxType=A^"
        ElseIf pax_type = 4 Then
            sendString$ = sendString$ & "^AS_PaxType=C^"
        Else
            sendString$ = sendString$ & "^AS_PaxType=A^"
        End If
        sendString$ = sendString$ & "AS_Class=" & Trim$(Class) & "^AS_RetFrom=^"
        txtSQL$ = "SELECT DISTINCT start_day FROM package_detail_supplier WHERE package_id = " & package_id & " AND supplier_type = 9 AND link_id = " & link_id & " AND item_type = 'S'"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            totDay = REC("start_day") - start_day
            'eDate = DateAdd("d", REC("start_date") - 1, start_date)
            'SendString$ = SendString$ & "AS_RetDate=" & Format(eDate, "ddmmmyy") & "^"
        End If
        REC.Close
        Set REC = Nothing
        sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
    ElseIf Trim$(air_detail) = "J" Then
        sendString$ = sendString$ & "AS_FareType=" & Trim$(air_detail)
        If pax_type = 1 Then
            sendString$ = sendString$ & "^AS_PaxType=A^"
        ElseIf pax_type = 4 Then
            sendString$ = sendString$ & "^AS_PaxType=C^"
        Else
            sendString$ = sendString$ & "^AS_PaxType=A^"
        End If
        sendString$ = sendString$ & "AS_Class=" & Trim$(Class) & "^"
        txtSQL$ = "SELECT DISTINCT air_code, start_day FROM package_detail_supplier, airport WHERE package_detail_supplier.room_type_id = airport.airport_id AND package_id = " & package_id & " AND supplier_type = 9 AND link_id = " & link_id & " AND item_type = 'S'"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            sendString$ = sendString$ & "AS_RetFrom=" & REC("air_code") & "^"
            totDay = REC("start_day") - start_day
            'eDate = DateAdd("d", REC("start_date") - 1, start_date)
            'SendString$ = SendString$ & "AS_RetDate=" & Format(eDate, "ddmmmyy") & "^"
        End If
        REC.Close
        Set REC = Nothing
        sendString$ = sendString$ & "AS_RetTo=" & strAir & "^AS_Rules=N^"
    End If
    
    sendString$ = sendString$ & "AS_Contract=" & contract_id & "^"
    sendString$ = sendString$ & "AS_ExtraInfo=Y"
    
    myObj.Reset
    myObj.SkipTCPIPStartup = True
    If myObj.ConnectToServer Then
        myObj.QUERY = sendString$
        If myObj.RunQuery Then          'now parse response
            sResponse$ = myObj.response
        Else                                'Error during query
            sResponse$ = ""
            sError$ = "myAClient.RunQuery Failed"
            ReDim Preserve errlog(UBound(errlog) + 1)
            errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
        End If
    
    Else                                    'Could Not Connect
        sError$ = "myAClient.Connect Failed"
        ReDim Preserve errlog(UBound(errlog) + 1)
        errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
    End If
    'Response.write "Response: " & sResponse & "<P>"
    
    If Len(sResponse$) > 0 Then
        If Left$(Trim$(sResponse$), 3) = "Err" Then
            sResponse$ = ""
            sError$ = "myAClient.RunQuery Failed"
            ReDim Preserve errlog(UBound(errlog) + 1)
            errlog(UBound(errlog)) = "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found.  Min or Max Stay is Not Met."
            airCalc = 0
        Else
            If CInt(totDay) > CInt(myObj.FareMaxStay(1)) Or CInt(totDay) < CInt(myObj.FareMinStay(1)) Then
                airCalc = 0
                lbl(2).Tag = myObj.FareEndPeriod(1)
                lbl(1).Tag = 0
                lbl(3).Tag = myObj.FareOutDays(1)         'Inbound weekend def
                lbl(5).Tag = myObj.FareRetDays(1)   'Outbound weekend def
                ReDim Preserve errlog(UBound(errlog) + 1)
                errlog(UBound(errlog)) = "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found.  Min or Max Stay is Not Met."
            Else
                If Trim$(air_detail) = "J" Then
                    If CDate(myObj.FareEndPeriod(1)) <= CDate(myObj.FareReturnEndPeriod(1)) Then
                        lbl(2).Tag = myObj.FareEndPeriod(1)     'next start date
                    Else
                        lbl(2).Tag = myObj.FareReturnEndPeriod(1)     'next start date
                    End If
                Else
                    lbl(2).Tag = myObj.FareEndPeriod(1)     'next start date
                End If
                lbl(1).Tag = (myObj.FareWeekEnd(1) - myObj.FareMidWeek(1)) / 2  'weekend cost
                lbl(3).Tag = myObj.FareOutDays(1)         'Inbound weekend def
                lbl(5).Tag = myObj.FareRetDays(1)   'Outbound weekend def
                airCalc = myObj.FareMidWeek(1) + Val(myObj.FareSurCharge(l))
            End If
        End If
    Else
        sError$ = "Unable to Connect to Air Server."
        ReDim Preserve errlog(UBound(errlog) + 1)
        errlog(UBound(errlog)) = err1 & "Air On " & SDate & " " & sError & vbCrLf & " Rate Could Not Be Found."
    End If
    myObj.Disconnect

    Exit Function
    
air_err:
    airCalc = 0
    myObj.Disconnect
    
End Function

Private Sub btnopt_Click(Index As Integer)

    Select Case Index
    Case 0:
        gCHANGE = False
        LoadVBForm frmAddPaxType
        If chkShare.Value = vbChecked Then
            frmAddPaxType.txtItem(0).Tag = 1
        Else
            frmAddPaxType.txtItem(0).Tag = 0
        End If
        frmAddPaxType.Show vbModal
        If gCHANGE = True Then
            lstPax.AddItem Trim$(frmAddPaxType.txtItem(0).Text) & " " & frmAddPaxType.cmbType.Text
            lstPax.ItemData(lstPax.NewIndex) = frmAddPaxType.cmbType.ItemData(frmAddPaxType.cmbType.ListIndex)
            flemnu(0).enabled = True
            btnsel(0).enabled = True
            Unload frmAddPaxType
            Set frmAddPaxType = Nothing
        End If
    Case 1:
        If lstPax.ListCount < 1 Then Exit Sub
        If lstPax.ListIndex < 0 Then Exit Sub
        If lstPax.ListCount = 1 Then
            lstPax.clear
        Else
            lstPax.RemoveItem (lstPax.ListIndex)
        End If
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End Select
    
End Sub

Private Sub btnsel_Click(Index As Integer)

    flemnu_Click (Index)
    
End Sub

Private Sub chkConsumerWeb_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub chkRestrictedPrice_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub chkShare_Click()

'KC Shares - if share always force no pax as 1 adult only.
Dim txtSQL$
Dim REC As New ADODB.Recordset

    If Loading Then Exit Sub
    txtSQL$ = "SELECT no_adult, no_child FROM supplier_guest_config_view WHERE guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        lstPax.clear
        'KC Shares - if share always force no pax as 1 adult only.
        If chkShare.Value = vbChecked Then
            If REC("no_child") > 0 Or REC("no_adult") < 2 Then
                Call MsgBox("This Guest Configuration is not eligible for Shares.", vbOKOnly, GetAppTitle)
                REC.Close
                Set REC = Nothing
                Exit Sub
            End If
            lstPax.AddItem "1" & " Adult"
            lstPax.ItemData(lstPax.NewIndex) = 1
        Else
            If Val(REC("no_adult")) > 0 Then
                lstPax.AddItem REC("no_adult") & " Adult"
                lstPax.ItemData(lstPax.NewIndex) = 1
            End If
            If Val(REC("no_child")) > 0 Then
                lstPax.AddItem REC("no_child") & " Child"
                lstPax.ItemData(lstPax.NewIndex) = 4
            End If
        End If
    End If
    btnsel(0).enabled = True
    flemnu(0).enabled = True
    
End Sub

Private Sub chkTravelTrade_Click()
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub

Private Sub cmbCurr_Click()
Dim txtSQL$

    If Loading And gMODIFY Then Exit Sub
    'txtSQL$ = "SELECT MAX(price_config_id) AS max_id FROM package_price WHERE package_id = " & Me.Tag & " AND sale_curr = '" & Left$(Trim$(cmbCurr.text), 3) & "'"
    'If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
    '    If Not vb6IsNull(RECSET(0)("max_id")) Then
    '        txtItem(1).text = RECSET(0)("max_id") + 1
    '    Else
    '        txtItem(1).text = 1
    '        txtItem(1).Enabled = False
    '    End If
    'Else
    '    txtItem(1).text = 1
    '    txtItem(1).Enabled = False
    'End If
        
End Sub

Private Sub cmbGuest_Click()
Dim txtSQL$
Dim REC As New ADODB.Recordset

    If gMODIFY Then Exit Sub
    txtSQL$ = "SELECT no_adult, no_child FROM supplier_guest_config_view WHERE guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        lstPax.clear
        'KC Shares - if share always force no pax as 1 adult only.
        If chkShare.Value = vbChecked Then
            If REC("no_child") > 0 Or REC("no_adult") < 2 Then
                Call MsgBox("This Guest Configuration is not eligible for Shares.", vbOKOnly, GetAppTitle)
                REC.Close
                Set REC = Nothing
                Exit Sub
            End If
            lstPax.AddItem "1" & " Adult"
            lstPax.ItemData(lstPax.NewIndex) = 1
            btnOpt(0).enabled = False
            btnOpt(1).enabled = False
        Else
            btnOpt(0).enabled = True
            btnOpt(1).enabled = True
            If Val(REC("no_adult")) > 0 Then
                lstPax.AddItem REC("no_adult") & " Adult"
                lstPax.ItemData(lstPax.NewIndex) = 1
            End If
            If Val(REC("no_child")) > 0 Then
                lstPax.AddItem REC("no_child") & " Child"
                lstPax.ItemData(lstPax.NewIndex) = 4
            End If
        End If
    End If
End Sub

Private Sub cmdAddPromo_Click()
    Call optmnu_Click(4)
End Sub

Private Sub cmdEditPricePlan_Click()
    Call optmnu_Click(2)
    btnsel(0).enabled = True
End Sub

Private Sub cmdNewPricePlan_Click()
    Call optmnu_Click(1)
End Sub

Private Sub dtPick_Change(Index As Integer)

    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$, txt$
Dim div As String
Dim share_type As Long
Dim i As Integer
Dim divHotel As Integer
Dim paxCount As Integer
Dim REC As New ADODB.Recordset

    Select Case Index
    Case 0:     'Save
        
        If cmbPricePlan.ListIndex < 0 Then
            Call MsgBox("Price Plan must be selected before Saving.", vbOK, GetAppTitle)
            Exit Sub
        End If
        cmbPricePlan.Tag = cmbPricePlan.ItemData(cmbPricePlan.ListIndex)
        For i = 2 To 4 ' txtItem boxes 0 and 1 are not used anymore, there is now a combo box
                If Not IsNumeric(txtItem(i).Text) Then
                    Call MsgBox("All Values must be numeric.", vbOK, GetAppTitle)
                    Exit Sub
                End If
        Next i
        For i = 5 To 7
                If Not IsNumeric(txtItem(i).Text) Then
                    Call MsgBox("All Values must be numeric.", vbOK, GetAppTitle)
                    Exit Sub
                End If
        Next i
        
        'check to make sure itemdata is greater than 0
        If cmbPricePlan.ItemData(cmbPricePlan.ListIndex) <= 0 Then
            Call MsgBox("Must have valid Price Plan!", vbOKOnly, "Need Valid Price Plan")
        End If
  
        If cmbGuest.ListIndex < 0 Or lstPax.ListCount <= 0 Then
            Call MsgBox("Guest Configurations and Passenger Assignments must be selected before Saving.", vbOK, GetAppTitle)
            Exit Sub
        End If
        If chkShare.Value Then
            txtSQL$ = "SELECT no_adult, no_child FROM supplier_guest_config WHERE guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
            REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
            If (REC("no_adult") < 2 Or REC("no_child") <> 0) Then
                Call MsgBox("This Guest Configuration not eligible for Shares.", vbOK, GetAppTitle)
                Exit Sub
            End If
            paxCount = REC("no_adult")
            REC.Close
            Set REC = Nothing
            share_type = chkShare.Value
        End If
        For i = 0 To 1
            If Not IsDate(dtPick(i).Value) Then
                Call MsgBox("Please enter valid dates.", vbOK, GetAppTitle)
                Exit Sub
            End If
        Next i
        
        ' Checks for a valid promotion
        If Len(cmbSale.Text) > 0 Then
            txtSQL$ = "select * from promotion where sale_code = '" & cmbSale.Text & "'"
            If ATTEMPT(0, 1, txtSQL$, True) <= 0 Then
                Call MsgBox("Promotion not available!", vbOKOnly, "Invalid Promotion")
                Exit Sub
            End If
        End If
        
        divHotel = 0
        If optCalc(1).Value = True Then
            txtSQL$ = "SELECT no_adult, no_child FROM supplier_guest_config WHERE guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex)
            REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
            If Not REC.EOF Then
                If REC("no_adult") > 0 And REC("no_child") > 0 Then
                    If lstPax.ListCount < 2 Then
                        divHotel = 1
                    End If
                End If
                divHotel = 0
                For i = 0 To lstPax.ListCount - 1
                    If lstPax.ItemData(i) = 1 Then
                        If Int(Trim$(Left$(lstPax.List(i), 2))) <> REC("no_adult") Then
                            divHotel = 1
                            Exit For
                        End If
                    ElseIf lstPax.ItemData(i) = 4 Then
                        If Int(Trim$(Left$(lstPax.List(i), 2))) <> REC("no_child") Then
                            divHotel = 1
                            Exit For
                        End If
                    Else
                        divHotel = 1
                        Exit For
                    End If
                Next i
            End If
            REC.Close
            Set REC = Nothing
        End If
        If divHotel = 1 Then    'div pax
            div = "D"
        Else
            div = ""
        End If
        If optPrice(0).Value = True Then    'use adult rate
            div = div & "A"
        End If
        
        'KC Shares - don't reset paxcount
        If share_type <> 1 Then
            paxCount = 0
            For i = 0 To lstPax.ListCount - 1
                paxCount = paxCount + Int(Trim$(Left$(lstPax.List(i), 2)))
            Next i
        End If
        
        If gMODIFY Then
            txt$ = MsgBox("Existing prices have been found for this price plan.  Would you like to recalculate the prices for the entire price plan?", vbYesNoCancel, "New Prices?")
            If txt$ = vbNo Then
                'KC F494, 29 Sep 2009
                'Include price_consumer_web and price_travel_trade
                txtSQL$ = "UPDATE package_price SET price_config_id = " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", markup = " & (txtItem(2).Text / 100) & ", markup_air = " & (txtItem(7).Text / 100) & ", min_comm = " & (txtItem(3).Text / 100) & ", max_comm = " & (txtItem(4).Text / 100) & ", price_desc = '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', share_type = " & chkShare.Value & ", price_consumer_web = " & chkConsumerWeb.Value & ", price_travel_trade = " & chkTravelTrade.Value & ", restricted_price = " & chkRestrictedPrice.Value & _
                        " WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPricePlan.Tag & " AND start_date >= '" & dtPick(0).Value & "' AND end_date < '" & DateAdd("d", 1, dtPick(1).Value) & "' AND sale_curr = '" & Left$(Trim$(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbSale.Text & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    'gDB.RollbackTrans
                    Exit Sub
                End If
                Call MsgBox("Your data has been successfully Saved.", vbExclamation, GetAppTitle)
                gCHANGEITEM = True
                gMODIFY = False
                Me.Hide
                Exit Sub
            ElseIf txt$ = vbCancel Then
                Exit Sub
            Else
                txtSQL$ = "DELETE FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPricePlan.Tag & " AND start_date >= '" & dtPick(0).Value & "' AND end_date < '" & DateAdd("d", 1, dtPick(1).Value) & "' AND sale_curr = '" & Left$(Trim$(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbSale.Text & "'"
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    'gDB.RollbackTrans
                    Exit Sub
                End If
            End If
        End If
        If txtItem(3).Tag = 1 Then
            Call depDates(divHotel, div, paxCount)
        Else
            Call dateRanges(divHotel, div, paxCount)
        End If
        
    Case 2:     'Close
        Unload Me
        Exit Sub
        
    End Select
    
    If UBound(errlog) > 0 Then
        LoadVBForm frmerrLog
        frmerrLog.grdErr.Rows = frmerrLog.grdErr.FixedRows + UBound(errlog)
        For i = 1 To UBound(errlog)
            frmerrLog.grdErr.row = i
            frmerrLog.grdErr.col = 0
            frmerrLog.grdErr.Text = i & ". "
            frmerrLog.grdErr.col = 1
            frmerrLog.grdErr.Text = errlog(i)
        Next i
        frmerrLog.Show vbModal
    End If
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
Dim i As Integer
Dim j As Integer
Dim rcds&
Dim REC As New ADODB.Recordset
    
    If Loading Then
        'Load the Price Plans
        txtSQL$ = "SELECT DISTINCT price_config_id, CONVERT(varchar(5), price_config_id) + '. ' + price_desc from package_price WHERE package_id = " & Me.Tag & " AND price_config_id > 0 ORDER BY price_config_id"
        Call LoadBox(cmbPricePlan, txtSQL$, 0)
    
        txtSQL$ = "SELECT DISTINCT 0, currency_code + ' - ' + description, currency_code FROM curr WHERE base_currency = '" & gCurr & "' AND currency_type = 2 ORDER BY currency_code"
        Call LoadBox(cmbCurr, txtSQL$, 0)
        'cmbCurr.ListIndex = frmPckgPrice.cmbCurr.ListIndex
        
        'Load the sale codes that are present in the promotion table
        txtSQL$ = "SELECT DISTINCT 0, sale_code FROM promotion WHERE promo_type IN (3, 4) ORDER BY sale_code"
        Call LoadBox_wText(cmbSale, txtSQL$, 0, "")
        Call ChooseText(cmbSale, cmbSale.Tag)
        
'        If rcds& > 0 Then
'            ReDim item_id(1 To rcds&)
'            ReDim no_pax(1 To rcds&)
'
'            i = 0
'            RECSET(0).MoveFirst
'            Do Until RECSET(0).EOF
'                i = i + 1
'                item_id(i) = 0
'                no_pax(i) = 1
'                RECSET(0).MoveNext
'            Loop
'        Else
            ReDim item_id(0)
            ReDim no_pax(0)
'        End If
        
        txtSQL$ = "SELECT start_date, end_date FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            If REC("start_date") = REC("end_date") Then
                chk(0).enabled = False
            End If
        End If
        REC.Close
        Set REC = Nothing
        
        txtSQL$ = "SELECT min(start_date) AS min_date, Max(end_date) as max_date FROM package_price WHERE package_price.package_id = " & Me.Tag & " AND price_config_id = 0"
        REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
        If Not REC.EOF Then
            dtPick(0).Value = REC("min_date")
            dtPick(1).Value = REC("max_date")
        End If
        REC.Close
        Set REC = Nothing
        
        If gMODIFY Then
            Call ChooseItem(cmbPricePlan, cmbPricePlan.Tag)
            Call ChooseText(cmbCurr, cmbCurr.Tag)
            
            'KC F494, 29 Sep 2009
            'Include price_consumer_web and price_travel_trade
            txtSQL$ = "SELECT markup, markup_air, min_comm, max_comm, air_min, air_max, price_desc, guest_config_id, share_type, price_consumer_web, price_travel_trade, restricted_price " & _
                    "FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & " AND sale_curr = '" & Left$(Trim$(cmbCurr.Text), 3) & "' AND sale_code = '" & cmbSale.Text & "'"
            REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
            If Not REC.EOF Then
                txtItem(2).Text = REC("markup") * 100
                txtItem(7).Text = REC("markup_air") * 100
                txtItem(3).Text = REC("min_comm") * 100
                txtItem(4).Text = REC("max_comm") * 100
                txtItem(5).Text = REC("air_min") * 100
                txtItem(6).Text = REC("air_max") * 100
                'This field does not exist anymore. Description is in cmbPricePlan.
                'txtItem(0).Text = REC("price_desc")
                Call ChooseItem(cmbGuest, REC("guest_config_id"))
                chkShare.Value = REC("share_type")
                chkConsumerWeb.Value = REC("price_consumer_web")
                chkTravelTrade.Value = REC("price_travel_trade")
                chkRestrictedPrice.Value = REC("restricted_price")
            End If
            REC.Close
            Set REC = Nothing
            txtSQL$ = "SELECT DISTINCT pax_type, lookup.description AS pax_desc, pax_quantity FROM package_price, lookup WHERE id = pax_type AND type = 'FIT PRICE CATEGORY' AND package_id = " & Me.Tag & " AND price_config_id = " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & " AND sale_curr = '" & Left$(Trim$(cmbCurr.Text), 3) & "'"
            REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
            If Not REC.EOF Then
                lstPax.clear
                Do Until REC.EOF
                    If Val(REC("pax_quantity")) > 0 Then
                        lstPax.AddItem REC("pax_quantity") & " " & REC("pax_desc")
                        lstPax.ItemData(lstPax.NewIndex) = REC("pax_type")
                    End If
                    REC.MoveNext
                Loop
            End If
            REC.Close
            Set REC = Nothing
            cmbCurr.enabled = False
        End If
    
        ReDim errlog(0)
        flemnu(0).enabled = False
        btnsel(0).enabled = False
        
        If gOffID <> 1 Then
            chkConsumerWeb.Visible = False
            chkTravelTrade.Visible = False
            chkRestrictedPrice.Visible = False
        End If
        
        Loading = False
    End If
    

    
End Sub

Private Sub Form_Load()
Dim txtSQL$
Dim i As Integer

    Loading = True
    txtSQL$ = "SELECT guest_config_id, description FROM supplier_guest_config_view ORDER BY guest_config_id"
    Call LoadBox(cmbGuest, txtSQL$, 0)
    
    gCHANGEITEM = False
    
    For i = 0 To UBound(RECSET) - 1
        If RECSET(i).state = adStateOpen Then RECSET(i).Close
    Next i
    
End Sub

Private Sub optmnu_Click(Index As Integer)
Dim priceId As Integer
Dim txtSQL$
Dim pricePlan$
Dim cib     As New clsInputBox
Dim m       As VbMsgBoxResult

    Select Case Index
        Case 1: 'add price plan
            txtSQL$ = "SELECT MAX(price_config_id) as price_config_id from package_price where package_id =" & Me.Tag
            Call ATTEMPT(0, 1, txtSQL$, True)
            priceId = Int(RECSET(0)("price_config_id")) + 1
            RECSET(0).Close
            With cib
                .BoxCaption = "Price Plan Description"
                .BoxPromptText = "Enter Price Plan Description"
                .BoxDataType = ibxText
                .InputBoxValue "", pricePlan$, m
            End With
            If m <> vbCancel Then
                pricePlan$ = Trim$(pricePlan$)
                If pricePlan$ <> "" Then
                    pricePlan$ = priceId & ". " & pricePlan$
                    Call cmbPricePlan.AddItem(pricePlan$)
                    cmbPricePlan.ListIndex = cmbPricePlan.NewIndex
                    cmbPricePlan.ItemData(cmbPricePlan.NewIndex) = priceId
                    cmbPricePlan.Tag = priceId
                End If
            End If
        Case 2: ' edit price plan
            If cmbPricePlan.ListIndex < 0 Then
                Call MsgBox("Price Plan must be selected.", vbOK, GetAppTitle)
                Exit Sub
            End If
            priceId = cmbPricePlan.ItemData(cmbPricePlan.ListIndex)
            With cib
                .BoxCaption = "Edit"
                .BoxPromptText = "Edit Price Plan Description"
                .BoxDataType = ibxText
                .InputBoxValue Trim$(Split(cmbPricePlan.Text, ".")(1)), pricePlan$, m
            End With
            If m <> vbCancel Then
                If pricePlan$ <> "" Then
                    pricePlan$ = priceId & ". " & pricePlan$
                    Call cmbPricePlan.RemoveItem(cmbPricePlan.ListIndex)
                    
                    Call cmbPricePlan.AddItem(pricePlan$, 0)
                    cmbPricePlan.ListIndex = cmbPricePlan.NewIndex
                    cmbPricePlan.ItemData(cmbPricePlan.NewIndex) = priceId
                End If
             End If
        Case 4:
             frmPromotion.Show vbModal
    End Select

End Sub
Private Sub optPrice_Click(Index As Integer)
    If Loading Then Exit Sub
    If Index = 0 Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub cmbSale_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        KeyAscii = 0
    End If
    
    'This block will only allow letters and numbers and will capatalize letters
    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Then
        If KeyAscii > 90 Then
            KeyAscii = KeyAscii - 32
        End If
    Else
        If Not KeyAscii = 8 And Not KeyAscii = 13 Then
            KeyAscii = 0
        End If
    End If
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then
        flemnu(0).enabled = True
        btnsel(0).enabled = True
    End If
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub

Private Sub depDates(ByVal divHotel As Integer, ByVal div As String, ByVal paxCount As Integer)
Dim txtSQL$
Dim tmpstr As String
Dim tmpWeek As String
Dim free As String
Dim pckgCost As Currency
Dim tmpPrice As Currency
Dim itemPrice As Currency
Dim tmpAirPrice As Currency
Dim lstAirPrice As Currency
Dim airCost As Currency
Dim currRate As Currency
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim m As Integer
Dim minRate As Integer
Dim tmpRate As Integer
Dim price_flag As Integer
Dim Dest As Integer
Dim oj As Integer
Dim zone As Integer
Dim div_pax As Integer
Dim flag As Integer
Dim wDate As Integer
Dim myObj As New AClient.AClientc
Dim rcds As Long
Dim x As Long
Dim REC As New ADODB.Recordset
Dim REC1 As New ADODB.Recordset
Dim REC2 As New ADODB.Recordset
Dim REC3 As New ADODB.Recordset
Dim REC4 As New ADODB.Recordset
Dim smp As VB6MousePointer

    smp = GetMousePointer

    SetMousePointer vb6Hourglass

    gDB.BeginTrans
    flag = 0
    txtSQL$ = "SELECT supplier_id FROM package_detail_supplier WHERE package_id = " & Me.Tag & " AND (item_type = 'R' OR item_type = 'D' OR item_type = 'A') AND supplier_type = 9"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        myObj.address = gAirServer
        myObj.Port = gAIRServerPort
        myObj.TimeOut = 60
        flag = 1
    End If
    REC.Close
    Set REC = Nothing
    
    txtSQL$ = "SELECT DISTINCT start_date, end_date, days_of_week FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0" & " AND start_date >= '" & dtPick(0).Value & "' AND end_date < '" & DateAdd("d", 1, dtPick(1).Value) & "'"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        rcds = REC.RecordCount
    Else
        rcds = 0
    End If
    
    If rcds > 0 Then
        For i = 0 To lstPax.ListCount - 1   'loop through each pax_type
            REC.MoveFirst
            lbl(2).Tag = "1/1/00"   'start date of next date range
            lbl(1).Tag = 0  'weekend cost
            lbl(3).Tag = "" 'weekend def of outbound
            lbl(5).Tag = "" 'weekend def of inbound
            For x = 1 To rcds     'Loop through each dep date
                pckgCost = 0
                airCost = 0
                txtSQL$ = "SELECT start_day, start_date, end_date, no_days, contract_id, supplier_id, supplier_type, flight_no, class, room_type_id, code1, comments, est_cost, div_pax, air_detail, link_id, days_of_week, currency_code, sub_package_id, item_typeA, start_dateA, end_dateA, days_of_weekA, start_dayA, no_daysA FROM package_detail_supplier_view WHERE package_id = " & Me.Tag & " AND (item_type = 'R' OR item_type = 'D' OR item_type = 'A') AND (DateAdd(day, start_day - 1, '" & REC("start_date") & "') BETWEEN start_date and end_date OR start_date = '1/1/1900') ORDER BY start_day"
                REC1.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                If Not REC1.EOF Then
                    Do Until REC1.EOF    'Loop through each item
                        price_flag = 0
                        If REC1("sub_package_id") = 0 Then
                            If REC1("supplier_type") <> 0 Then
                                If (REC1("start_date") <= DateAdd("d", REC1("start_day") - 1, REC("start_date")) And DateAdd("d", REC1("start_day") - 1, REC("start_date")) <= REC1("end_date")) Or Format(REC1("start_date"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                    For j = 0 To REC1("no_days") - 1
                                        k = Weekday(DateAdd("d", (REC1("start_day") - 1) + j, REC("start_date")), vbSunday)
                                        If mId(REC1("days_of_week"), k, 1) = "-" Then
                                            price_flag = 0
                                            Exit For
                                        End If
                                        price_flag = 1
                                    Next j
                                End If
                            End If
                        Else
                            If REC1("item_typeA") = "R" Or REC1("item_typeA") = "D" Then
                                If (REC1("start_date") >= DateAdd("d", REC1("start_day") - 1, REC("start_date")) And DateAdd("d", REC1("start_day") - 1, REC("start_date")) <= REC1("end_dateA")) Or Format(REC1("start_dateA"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                    If (REC1("start_date") >= DateAdd("d", REC1("start_day") - 1, REC("start_date")) And DateAdd("d", REC1("start_day") - 1, REC("start_date")) <= REC1("end_date")) Or Format(REC1("start_date"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                        For j = 0 To REC1("no_daysA") - 1
                                            k = Weekday(DateAdd("d", (REC1("start_dayA") - 1) + j, REC("start_date")), vbSunday)
                                            If mId(REC1("days_of_weekA"), k, 1) = "-" Then
                                                price_flag = 0
                                                Exit For
                                            End If
                                            price_flag = 1
                                        Next j
                                        If price_flag = 1 Then
                                            For j = 0 To REC1("no_days") - 1
                                                k = Weekday(DateAdd("d", (REC1("start_day") - 1) + j, REC("start_date")), vbSunday)
                                                If mId(REC1("days_of_week"), k, 1) = "-" Then
                                                    price_flag = 0
                                                    Exit For
                                                End If
                                                price_flag = 1
                                            Next j
                                        End If
                                    End If
                                End If
                            End If
                        End If
                        If REC1("supplier_type") <> 0 Then
                            If Trim$(REC1("currency_code")) = Trim$(Left$(Trim$(cmbCurr.Text), 3)) Then
                                currRate = 1
                            Else
                                txtSQL$ = "SELECT curr_start_date, exchange FROM curr WHERE currency_type = 2 AND base_currency = '" & Left$(Trim$(cmbCurr.Text), 3) & "' AND currency_code = '" & REC1("currency_code") & "' AND curr_start_date <= '" & Format(DateAdd("d", (REC1("start_day") - 1) + j, REC("start_date")), gDateFmt) & "' ORDER BY curr_start_date DESC"
                                If ATTEMPT(0, QUERY, txtSQL$, True) <= 0 Then
                                    Call MsgBox("The currency exchange for " & REC1("currency_code") & " on " & Format(DateAdd("d", (REC1("start_day") - 1) + j, REC("start_date")), gDateFmt) & " was not found.", vbExclamation, GetAppTitle)
                                    gDB.RollbackTrans
                                    SetMousePointer smp
                                    Exit Sub
                                End If
                                    currRate = RECSET(0)("exchange")
                                RECSET(0).Close
                            End If
                        End If
                        tmpPrice = 0
                        tmpAirPrice = 0
                        free = ""
                        airCost = 0
                        pckgCost = 0
                        REC1.MoveNext
                    Loop
                End If
                REC1.Close
                Set REC1 = Nothing
                'KC F494, 29 Sep 2009
                'Include price_consumer_web and price_travel_trade
                txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, days_of_week, price_rule, air_cost, air_price, air_min, air_max, share_type, price_consumer_web, price_travel_trade, restricted_price) "
                txtSQL$ = txtSQL$ & "VALUES (" & Me.Tag & ", '" & REC("start_date") & "', '" & REC("end_date") & "', " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", '" & Left$(Trim$(cmbCurr.Text), 3) & "', '" & cmbSale.Text & "', " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', " & lstPax.ItemData(i) & ", " & Int(Trim$(Left$(lstPax.List(i), 2))) & ", " & Format(CCur(pckgCost), "0.00") & ", " & Format(CCur(pckgCost * (1 + (txtItem(2).Text / 100))), "0.00") & ", " & (txtItem(2).Text / 100) & ", " & (txtItem(7).Text / 100) & ", " & (txtItem(3).Text / 100) & ", " & (txtItem(4).Text / 100) & ", '" & REC("days_of_week") & "', '" & div & "', " & Format(CCur(airCost), "0.00") & ", " & Format(CCur(airCost * (1 + (txtItem(7).Text / 100))), "0.00") & ", " & (txtItem(5).Text / 100) & ", " & (txtItem(6).Text / 100) & ", " & chkShare.Value & ", " & chkConsumerWeb.Value & " , " & chkTravelTrade.Value & ", " & chkRestrictedPrice.Value & ")"
                If ATTEMPT(3, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    SetMousePointer smp
                    Exit Sub
                End If
                REC.MoveNext
            Next x&
        Next i
        gCHANGEITEM = True
        If flag = 1 Then
            myObj.Disconnect
        End If
    End If
    REC.Close
    Set REC = Nothing
    gDB.CommitTrans
    SetMousePointer smp
    Me.Hide
    
End Sub

Private Sub dateRanges(ByVal divHotel As Integer, ByVal div As String, ByVal paxCount As Integer)
Dim txtSQL$
Dim tmpPrice As Currency
Dim pCost() As Currency
Dim iCost() As Integer
Dim aCost() As Integer
Dim currRate As Currency
Dim Dest As Integer
Dim oj As Integer
Dim zone As Integer
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer
Dim m As Integer
Dim n As Integer
Dim pStDate() As Integer
Dim rate As Integer
Dim no_days As Integer
Dim flag1 As Integer
Dim price_flag As Integer
Dim flag As Integer
Dim start_date As Date
Dim pDate() As Date
Dim adlDate() As Date
Dim adlEnd() As Date
Dim end_date As Date
Dim max_date As Date
Dim lstDate As Date
Dim dow As String
Dim div_pax As Integer
Dim rcds As Long
Dim tmpstr As String
Dim myObj As New AClient.AClientc
Dim REC As New ADODB.Recordset
Dim REC1 As New ADODB.Recordset
Dim REC2 As New ADODB.Recordset
Dim smp As VB6MousePointer

    smp = GetMousePointer

    SetMousePointer vb6Hourglass

    gDB.BeginTrans
    
    txtSQL$ = "SELECT supplier_id FROM package_detail_supplier WHERE package_id = " & Me.Tag & " AND (item_type = 'R' OR item_type = 'D' OR item_type = 'A') AND supplier_type = 9"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        myObj.address = gAirServer
        myObj.Port = gAIRServerPort
        myObj.Delim = "^"
        myObj.TimeOut = 60
    End If
    REC.Close
    Set REC = Nothing
    
    ReDim adlDate(0)
    ReDim adlEnd(0)
    txtSQL$ = "SELECT DISTINCT start_date, end_date, days_of_week FROM package_price WHERE package_id = " & Me.Tag & " AND price_config_id = 0" & " AND start_date >= '" & dtPick(0).Value & "' AND end_date < '" & DateAdd("d", 1, dtPick(1).Value) & "'"
    REC.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
    If Not REC.EOF Then
        rcds = REC.RecordCount
    Else
        rcds = 0
    End If
    
    If rcds > 0 Then
        flag = 0
        For j = 0 To lstPax.ListCount - 1   'Loop through pax type
            lbl(2).Tag = "01 JAN 2001"
            txtSQL$ = "SELECT start_day, start_date, end_date, no_days, contract_id, supplier_id, supplier_type, flight_no, class, room_type_id, code1, comments, est_cost, div_pax, air_detail, link_id, sub_package_id, days_of_week, start_dayA, start_dateA, end_dateA, item_typeA, days_of_weekA, currency_code, no_daysA FROM package_detail_supplier_view WHERE package_id = " & Me.Tag & " AND (item_type = 'R' OR item_type = 'D' OR item_type = 'A') ORDER BY start_day, start_date"
            REC1.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
            If Not REC1.EOF Then
                rcds& = REC1.RecordCount
            Else
                rcds& = 0
            End If
            If rcds& > 0 Then
                ReDim item(1 To rcds&)
                REC1.MoveFirst
                For i = 1 To rcds&  'Loop through each item
                    REC.MoveFirst
                    ReDim item(i).dep_date(0)
                    ReDim item(i).cost(0)
                    ReDim item(i).begindate(0)
                    ReDim item(i).air_cost(0)
                    dow = ""
                    end_date = "01 JAN 2001"
                    flag1 = 0
                    max_date = "01 JAN 2001"
                    lstDate = "01 JAN 2001"
                    Do Until REC.EOF     'loop through each date range
                        For k = 1 To DateDiff("d", REC("start_date"), REC("end_date")) + 1  'loop through each day of date range
                            ReDim Preserve item(i).dep_date(UBound(item(i).dep_date) + 1)
                            ReDim Preserve item(i).cost(UBound(item(i).cost) + 1)
                            ReDim Preserve item(i).begindate(UBound(item(i).begindate) + 1)
                            ReDim Preserve item(i).air_cost(UBound(item(i).air_cost) + 1)
                            
                            item(i).dep_date(UBound(item(i).dep_date)) = DateAdd("d", k - 1, REC("start_date"))
                            item(i).cost(UBound(item(i).cost)) = 0
                            item(i).air_cost(UBound(item(i).air_cost)) = 0
                            If k = 1 Then   'tags the beginning dates of the date ranges
                                item(i).begindate(UBound(item(i).begindate)) = 1
                            Else
                                item(i).begindate(UBound(item(i).begindate)) = 0
                            End If
                            price_flag = 0
                            If REC1("sub_package_id") = 0 Then
                                If REC1("supplier_type") <> 0 Then
                                    If (DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) >= REC1("start_date") And DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) <= REC1("end_date")) Or Format(REC1("start_date"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                        For l = 0 To REC1("no_days") - 1
                                            m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                            If mId(REC1("days_of_week"), m, 1) = "-" Then
                                                ReDim Preserve errlog(UBound(errlog) + 1)
                                                errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                price_flag = 0
                                                Exit For
                                            Else
                                                price_flag = 1
                                            End If
                                        Next l
                                    End If
                                End If
                            Else
                                '****************************************  Sub Package Calculations  ****************************************
                                If (DateAdd("d", REC1("start_dayA") - 1, item(i).dep_date(UBound(item(i).dep_date))) >= REC1("start_dateA") And DateAdd("d", REC1("start_dayA") - 1, item(i).dep_date(UBound(item(i).dep_date))) <= REC1("end_dateA")) Or Format(REC1("start_dateA"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                    If REC1("item_typeA") = "D" Or REC1("item_typeA") = "R" Then
                                        If (DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) >= REC1("start_date") And DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) <= REC1("end_date")) Or Format(REC1("start_date"), gDateFmt) = Format("1/1/1900", gDateFmt) Then
                                            For l = 0 To REC1("no_daysA") - 1
                                                m = Weekday(DateAdd("d", REC1("start_dayA") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                If mId(REC1("days_of_weekA"), m, 1) = "-" Then   'checks contract for days of week
                                                    ReDim Preserve errlog(UBound(errlog) + 1)
                                                    errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_dayA") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                    price_flag = 0
                                                    Exit For
                                                Else
                                                    price_flag = 1
                                                End If
                                            Next l
                                            If price_flag = 1 Then
                                                For l = 0 To REC1("no_days") - 1
                                                    m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                    If mId(REC1("days_of_week"), m, 1) = "-" Then
                                                        ReDim Preserve errlog(UBound(errlog) + 1)
                                                        errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                        price_flag = 0
                                                        Exit For
                                                    Else
                                                        price_flag = 1
                                                    End If
                                                Next l
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                            If REC1("supplier_type") <> 0 Then
                                If Trim$(REC1("currency_code")) = Trim$(Left$(Trim$(cmbCurr.Text), 3)) Then
                                    currRate = 1
                                Else
                                    If CDate(Format(lstDate, gDateFmt)) <= CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt)) Then
                                        txtSQL$ = "SELECT curr_start_date, exchange FROM curr WHERE currency_type = 2 AND base_currency = '" & Left$(Trim$(cmbCurr.Text), 3) & "' AND currency_code = '" & REC1("currency_code") & "' ORDER BY curr_start_date DESC"
                                        If ATTEMPT(0, QUERY, txtSQL$, True) <= 0 Then
                                            Call MsgBox("The currency exchange was not found for " & REC1("currency_code") & ".", vbExclamation, GetAppTitle)
                                            gDB.RollbackTrans
                                            SetMousePointer smp
                                            Exit Sub
                                        End If
                                        RECSET(0).MoveFirst
                                        lstDate = RECSET(0)("curr_start_date")
                                        Do Until RECSET(0).EOF
                                            If RECSET(0)("curr_start_date") > DateAdd("d", (REC1("start_day") - 1) + j, REC("start_date")) Then
                                                lstDate = RECSET(0)("curr_start_date")
                                                RECSET(0).MoveNext
                                            Else
                                                Exit Do
                                            End If
                                        Loop
                                        If Not RECSET(0).EOF Then
                                            currRate = RECSET(0)("exchange")
                                        Else
                                            currRate = 1
                                        End If
                                        RECSET(0).Close
                                    End If
                                End If
                            End If
                            If price_flag = 1 Then
                                If REC1("contract_id") > 0 Then
                                    tmpPrice = 0
                                    If CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt)) > CDate(Format(end_date, gDateFmt)) Then
                                        Select Case REC1("supplier_type")
                                        Case 1, 8, 10, 12:      'Hotel, F/O, Cruise, Rail
                                            If REC1("supplier_type") = 8 Then
                                                txtSQL$ = "SELECT rate_type, price_quantity, price_desc, cost, days_of_week, min_config, max_config, free_code, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & lstPax.ItemData(j) & " AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND min_config <= " & paxCount & " AND max_config >= " & paxCount & " ORDER BY price_desc"
                                            Else
                                                txtSQL$ = "SELECT rate_type, price_quantity, price_desc, cost, days_of_week, min_config, max_config, free_code, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & REC1("code1") & " AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND min_config <= " & REC1("no_days") & " AND max_config >= " & REC1("no_days") & " ORDER BY price_desc"
                                            End If
                                            
                                            REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                            If Not REC2.EOF Then
                                                no_days = REC1("no_days")
                                                If REC1("supplier_type") = 1 And Left$(REC2("free_code"), 2) = "FR" And Left$(REC2("free_code"), 3) <> "FRP" Then
                                                    If CInt(REC1("no_days")) >= CInt(mId(Trim$(REC2("free_code")), 3, 2)) Then
                                                        no_days = no_days - 1
                                                    End If
                                                End If
                                                end_date = REC2("end_date")
                                                dow = REC2("days_of_week")
                                                If divHotel = 1 Then    'Get total room cost & divide by # pax
                                                    Do Until REC2.EOF   'loops through all the pricing components
                                                        rate = REC2("rate_type")
                                                        If REC2("rate_type") = 1 Then   'per day
                                                            For l = 0 To REC1("no_days") - 1
                                                                m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                                If mId(REC2("days_of_week"), m, 1) = "-" Then   'checks to days of the week the contract can not be sold
                                                                    ReDim Preserve errlog(UBound(errlog) + 1)
                                                                    errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                                    Exit Do
                                                                End If
                                                            Next l
                                                            tmpPrice = tmpPrice + (no_days * REC2("price_quantity") * (REC2("cost") / currRate))
                                                        ElseIf REC2("rate_type") = 2 Then   'per duration
                                                            tmpPrice = tmpPrice + (REC2("price_quantity") * (REC2("cost") / currRate))
                                                        End If
                                                        REC2.MoveNext
                                                    Loop
                                                    item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (tmpPrice / paxCount)
                                                Else
                                                    Do Until REC2.EOF
                                                        If REC2("price_desc") = lstPax.ItemData(j) Then     'checks to make sure the pax types match
                                                            rate = REC2("rate_type")
                                                            If REC2("rate_type") = 1 Then
                                                                For l = 0 To REC1("no_days") - 1
                                                                    m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                                    If mId(REC2("days_of_week"), m, 1) = "-" Then
                                                                        ReDim Preserve errlog(UBound(errlog) + 1)
                                                                        errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                                        Exit Do
                                                                    End If
                                                                Next l
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (no_days * (REC2("cost") / currRate))
                                                            ElseIf REC2("rate_type") = 2 Then
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC2("cost") / currRate)
                                                            End If
                                                            Exit Do
                                                        End If
                                                        REC2.MoveNext
                                                    Loop
                                                End If
                                            Else
                                                If flag1 = 0 Then
                                                    REC2.Close
                                                    Set REC2 = Nothing
                                                    txtSQL$ = "SELECT MAX(end_date) AS max_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND guest_config_id = " & cmbGuest.ItemData(cmbGuest.ListIndex) & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & REC1("code1") & " AND min_config <= " & REC1("no_days") & " AND max_config >= " & REC1("no_days")
                                                    REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                                    If Not REC2.EOF Then
                                                        If Not vb6IsNull(max_date) Then
                                                            If Not vb6IsNull(REC2("max_date")) Then
                                                                max_date = REC2("max_date")
                                                            Else
                                                                max_date = "1/1/00"
                                                            End If
                                                        Else
                                                            max_date = "1/1/00"
                                                        End If
                                                        flag1 = 1
                                                    End If
                                                End If
                                                If CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt)) > CDate(Format(max_date, gDateFmt)) Then
                                                    end_date = DateAdd("d", REC1("start_day") - 1, REC("end_date"))
                                                    ReDim Preserve errlog(UBound(errlog) + 1)
                                                    errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " from " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & " - " & Format(end_date, gDateFmt) & ".  " & err2
                                                Else
                                                    ReDim Preserve errlog(UBound(errlog) + 1)
                                                    errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                End If
                                            End If
                                            REC2.Close
                                            Set REC2 = Nothing
                                                                                        
                                        Case Else:      'Bus, Guide, Misc
                                            If REC1("div_pax") > 0 Then
                                                txtSQL$ = "SELECT guest_config_id, rate_type, price_quantity, code1, cost, days_of_week, min_config, max_config, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & lstPax.ItemData(j) & " AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' ORDER BY price_desc"
                                            Else
                                                txtSQL$ = "SELECT guest_config_id, rate_type, price_quantity, code1, cost, days_of_week, min_config, max_config, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & lstPax.ItemData(j) & " AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND min_config <= " & paxCount & " AND max_config >= " & paxCount & " ORDER BY price_desc"
                                            End If
                                            REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                            If Not REC2.EOF Then
                                                end_date = REC2("end_date")
                                                dow = REC2("days_of_week")
                                                rate = REC2("rate_type")
                                                For l = 0 To REC1("no_days") - 1
                                                    m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                    If mId(REC2("days_of_week"), m, 1) = "-" Then   'checks contract for days of week
                                                        ReDim Preserve errlog(UBound(errlog) + 1)
                                                        errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                    End If
                                                Next l
                                                If REC2("guest_config_id") = 1 Then      'Per Item
                                                    div_pax = REC1("div_pax")
                                                    If REC2("rate_type") = 1 Then   'Per day
                                                        If div_pax > 0 Then
                                                            item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC1("no_days") * (REC2("cost") / currRate)) / div_pax)
                                                        Else
                                                            item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC1("no_days") * (REC2("cost") / currRate) / paxCount)
                                                        End If
                                                    ElseIf REC2("rate_type") = 2 Then   'Per duration
                                                        If div_pax > 0 Then
                                                            item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC2("cost") / currRate) / div_pax)
                                                        Else
                                                            item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC2("cost") / currRate) / paxCount)
                                                        End If
                                                    End If
                                                Else    'Per Person
                                                    div_pax = 1
                                                    Do Until REC2.EOF
                                                        If REC2("code1") = lstPax.ItemData(j) Then     'matches up pax types
                                                            If REC2("rate_type") = 1 Then   'Per day
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC1("no_days") * (REC2("cost") / currRate))
                                                            ElseIf REC2("rate_type") = 2 Then   'Per duration
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC2("cost") / currRate)
                                                            End If
                                                            Exit Do
                                                        End If
                                                        REC2.MoveNext
                                                    Loop
                                                End If
                                            Else
                                                REC2.Close
                                                Set REC2 = Nothing
                                                If optPrice(0).Value = True Then
                                                    If REC1("div_pax") > 0 Then
                                                        txtSQL$ = "SELECT guest_config_id, rate_type, price_quantity, code1, cost, days_of_week, min_config, max_config, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = 1 AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' ORDER BY price_desc"
                                                    Else
                                                        txtSQL$ = "SELECT guest_config_id, rate_type, price_quantity, code1, cost, days_of_week, min_config, max_config, end_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = 1 AND start_date <= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND end_date >= '" & DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))) & "' AND min_config <= " & paxCount & " AND max_config >= " & paxCount & " ORDER BY price_desc"
                                                    End If
                                                    REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                                    If Not REC2.EOF Then
                                                        end_date = REC2("end_date")
                                                        dow = REC2("days_of_week")
                                                        rate = REC2("rate_type")
                                                        For l = 0 To REC1("no_days") - 1
                                                            m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                                            If mId(REC2("days_of_week"), m, 1) = "-" Then   'checks contract for days of week
                                                                ReDim Preserve errlog(UBound(errlog) + 1)
                                                                errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                            End If
                                                        Next l
                                                        If REC2("guest_config_id") = 1 Then      'Per Item
                                                            div_pax = REC1("div_pax")
                                                            If REC2("rate_type") = 1 Then   'Per day
                                                                If div_pax > 0 Then
                                                                    item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC1("no_days") * (REC2("cost") / currRate)) / div_pax)
                                                                Else
                                                                    item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC1("no_days") * (REC2("cost") / currRate) / paxCount)
                                                                End If
                                                            ElseIf REC2("rate_type") = 2 Then   'Per duration
                                                                If div_pax > 0 Then
                                                                    item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC2("cost") / currRate) / div_pax)
                                                                Else
                                                                    item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + ((REC2("cost") / currRate) / paxCount)
                                                                End If
                                                            End If
                                                        Else    'Per Person
                                                            div_pax = 1
                                                            If REC2("rate_type") = 1 Then   'Per day
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC1("no_days") * (REC2("cost") / currRate))
                                                            ElseIf REC2("rate_type") = 2 Then   'Per duration
                                                                item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost)) + (REC2("cost") / currRate)
                                                            End If
                                                        End If
                                                    Else
                                                        If flag1 = 0 Then
                                                            REC2.Close
                                                            Set REC2 = Nothing
                                                            If REC1("div_pax") > 0 Then
                                                                txtSQL$ = "SELECT MAX(end_date) AS max_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = 1"
                                                            Else
                                                                txtSQL$ = "SELECT MAX(end_date) AS max_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = 1 AND min_config <= " & paxCount & " AND max_config >= " & paxCount
                                                            End If
                                                            REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                                            If Not REC2.EOF Then
                                                                If Not vb6IsNull(REC2("max_date")) Then
                                                                    max_date = REC2("max_date")
                                                                Else
                                                                    max_date = "1/1/00"
                                                                End If
                                                                flag1 = 1
                                                            End If
                                                        End If
                                                        If CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), "mm/dd/yyyy")) > CDate(Format(max_date, "mm/dd/yyyy")) Then
                                                            end_date = DateAdd("d", REC1("start_day") - 1, REC("end_date"))
                                                            ReDim Preserve errlog(UBound(errlog) + 1)
                                                            errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " from " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & " - " & Format(end_date, gDateFmt) & ".  " & err2
                                                        Else
                                                            ReDim Preserve errlog(UBound(errlog) + 1)
                                                            errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                        End If
                                                    End If
                                                Else
                                                    If flag1 = 0 Then
                                                        REC2.Close
                                                        Set REC2 = Nothing
                                                        If REC1("div_pax") > 0 Then
                                                            txtSQL$ = "SELECT MAX(end_date) AS max_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & lstPax.ItemData(j) & ""
                                                        Else
                                                            txtSQL$ = "SELECT MAX(end_date) AS max_date FROM contract_detail WHERE contract_id = " & REC1("contract_id") & " AND supplier_id = " & REC1("supplier_id") & " AND room_type_id = " & REC1("room_type_id") & " AND code1 = " & lstPax.ItemData(j) & " AND min_config <= " & paxCount & " AND max_config >= " & paxCount
                                                        End If
                                                        REC2.Open txtSQL, gDB, adOpenKeyset, adLockOptimistic
                                                        If Not REC2.EOF Then
                                                            If Not vb6IsNull(REC2("max_date")) Then
                                                                max_date = REC2("max_date")
                                                            Else
                                                                max_date = "1/1/00"
                                                            End If
                                                            flag1 = 1
                                                        End If
                                                    End If
                                                    If CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), "mm/dd/yyyy")) > CDate(Format(max_date, "mm/dd/yyyy")) Then
                                                        end_date = DateAdd("d", REC1("start_day") - 1, REC("end_date"))
                                                        ReDim Preserve errlog(UBound(errlog) + 1)
                                                        errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " from " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & " - " & Format(end_date, gDateFmt) & ".  " & err2
                                                    Else
                                                        ReDim Preserve errlog(UBound(errlog) + 1)
                                                        errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                    End If
                                                End If
                                            End If
                                            REC2.Close
                                            Set REC2 = Nothing
                                        End Select
                                    Else
                                        For l = 0 To REC1("no_days") - 1
                                            m = Weekday(DateAdd("d", REC1("start_day") - 1 + l, item(i).dep_date(UBound(item(i).dep_date))))
                                            If mId(dow, m, 1) = "-" Then   'checks to days of the week the contract can not be sold
                                                ReDim Preserve errlog(UBound(errlog) + 1)
                                                errlog(UBound(errlog)) = err1 & "Contract = " & REC1("contract_id") & ", Supplier #" & REC1("supplier_id") & " on " & Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), gDateFmt) & ".  " & err2
                                                Exit Do
                                            End If
                                        Next l
                                        item(i).cost(UBound(item(i).cost)) = item(i).cost(UBound(item(i).cost) - 1)
                                    End If
                                Else
                                    If REC1("supplier_type") = 9 And InStr(1, REC1("comments"), "CON:") > 0 Then
                                        'On Error Resume Next
                                        If CDate(Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), "mm/dd/yyyy")) > CDate(Format(lbl(2).Tag, "mm/dd/yyyy")) Then      'lbl(2).Tag = start date of next date range for air
                                            tmpstr = mId(Trim$(REC1("comments")), InStr(1, REC1("comments"), ":") + 1)
                                            tmpstr = Trim$(tmpstr)
                                            item(i).air_cost(UBound(item(i).air_cost)) = airCalc2(myObj, Me.Tag, Format(DateAdd("d", REC1("start_day") - 1, item(i).dep_date(UBound(item(i).dep_date))), "mm/dd/yyyy"), tmpstr, REC1("supplier_id"), REC1("flight_no"), REC1("class"), REC1("room_type_id"), REC1("code1"), REC1("est_cost"), REC1("air_detail"), lstPax.ItemData(j), REC1("start_day"), REC1("link_id"), Left$(Trim$(REC1("comments")), 3))   'REC1("comments") = contract_id for air
                                            If CDate(lbl(2).Tag) > CDate(REC1("end_date")) And CDate(REC1("end_date")) <> CDate("1 JAN 1900") Then
                                                lbl(2).Tag = Format(REC1("end_date"), gDateFmt)
                                            End If
                                        Else
                                            item(i).air_cost(UBound(item(i).air_cost)) = item(i).air_cost(UBound(item(i).air_cost) - 1)
                                        End If
                                        'On Error GoTo 0
                                    Else
                                        rate = 1
                                        If REC1("div_pax") > 0 Then  'no contract
                                            item(i).cost(UBound(item(i).cost)) = REC1("no_days") * (REC1("est_cost") / REC1("div_pax")) / currRate
                                        Else
                                            item(i).cost(UBound(item(i).cost)) = REC1("no_days") * REC1("est_cost") / currRate
                                        End If
                                    End If
                                End If
                            End If
                            If chk(0).Value = 1 Then    'adjusts date ranges
                                If REC1("no_days") > 1 And rate = 1 And k > 1 Then
                                    If item(i).cost(UBound(item(i).cost)) > item(i).cost(UBound(item(i).cost) - 1) Then     'checks for a change in cost
                                        For m = 1 To REC1("no_days") - 1
                                            item(i).cost(UBound(item(i).cost) - m) = item(i).cost(UBound(item(i).cost))
                                        Next m
                                    End If
                                'ElseIf k = DateDiff("d", RECSET(3)("start_date"), RECSET(3)("end_date")) Then
                                    'ReDim Preserve item(i).dep_date(UBound(item(i).dep_date) - (REC1("no_days") - 1))
                                End If
                            End If
                        Next k
                        REC.MoveNext
                    Loop
                    REC1.MoveNext
                Next i
            Else    'no items were found
                ReDim item(1)
                i = 1
                REC.MoveFirst
                ReDim item(1).dep_date(0)
                ReDim item(1).cost(0)
                ReDim item(1).air_cost(0)
                ReDim item(1).begindate(0)
                Do Until REC.EOF     'sets all array values to defaults
                    For k = 1 To DateDiff("d", REC("start_date"), REC("end_date")) + 1
                        ReDim Preserve item(1).dep_date(UBound(item(1).dep_date) + 1)
                        ReDim Preserve item(1).cost(UBound(item(1).cost) + 1)
                        ReDim Preserve item(1).air_cost(UBound(item(1).air_cost) + 1)
                        ReDim Preserve item(1).begindate(UBound(item(1).begindate) + 1)
                        item(1).dep_date(UBound(item(1).dep_date)) = DateAdd("d", k - 1, REC("start_date"))
                        item(1).cost(UBound(item(1).cost)) = 0
                        If k = 1 Then
                            item(i).begindate(UBound(item(i).begindate)) = 1
                        Else
                            item(i).begindate(UBound(item(i).begindate)) = 0
                        End If
                    Next k
                    REC.MoveNext
                Loop
            End If
            REC1.Close
            Set REC1 = Nothing
            ReDim pDate(1 To UBound(item(1).dep_date))
            ReDim Preserve pCost(1 To UBound(item(1).cost))
            ReDim Preserve iCost(1 To UBound(item(1).cost))
            ReDim Preserve aCost(1 To UBound(item(1).air_cost))
            ReDim Preserve pStDate(1 To UBound(item(1).begindate))
            
            For m = 1 To UBound(item(1).dep_date)   'sets the cost, wkend_cost, wkend_def for each date range
                pDate(m) = item(1).dep_date(m)
                pCost(m) = 0
                iCost(m) = 0
                aCost(m) = 0
                If m > 1 Then
                    pStDate(m) = item(1).begindate(m)
                Else
                    pStDate(1) = 0
                End If
                For i = 1 To UBound(item)
                    If m <= UBound(item(i).cost) Then
                        pCost(m) = pCost(m) + item(i).cost(m) + item(i).air_cost(m)
                        iCost(m) = iCost(m) + item(i).cost(m)
                        aCost(m) = aCost(m) + item(i).air_cost(m)
                    End If
                Next i
            Next m
            start_date = pDate(1)
            If lstPax.ItemData(j) = 1 Or flag = 0 Then
                For i = 1 To UBound(pDate)  'inserts values into package_price
                    If i = UBound(pDate) Then
                        ReDim Preserve adlDate(UBound(adlDate) + 1)
                        adlDate(UBound(adlDate)) = start_date
                        ReDim Preserve adlEnd(UBound(adlEnd) + 1)
                        adlEnd(UBound(adlEnd)) = pDate(i)

                        REC.MoveFirst
                        dow = "-------"
                        Do Until REC.EOF
                            If (REC("end_date") >= pDate(i)) And (pDate(i) >= REC("start_date")) Then
                                dow = REC("days_of_week")
                                Exit Do
                            End If
                            REC.MoveNext
                        Loop
                        'KC F494, 29 Sep 2009
                        'Include price_consumer_web and price_travel_trade
                        txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, days_of_week, price_rule, air_min, air_max, air_cost, air_price, share_type, price_consumer_web, price_travel_trade, restricted_price) "
                        txtSQL$ = txtSQL$ & "VALUES (" & Me.Tag & ", '" & start_date & "', '" & pDate(i) & "', " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", '" & Left$(Trim$(cmbCurr.Text), 3) & "', '" & cmbSale.Text & "', " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', " & lstPax.ItemData(j) & ", " & Int(Trim$(Left$(lstPax.List(j), 2))) & ", " & Format(CLng(iCost(i)), "0.00") & ", " & Format(CLng(iCost(i) * (1 + (txtItem(2).Text / 100))), "0.00") & " , " & (txtItem(2).Text / 100) & ", " & (txtItem(7).Text / 100) & ", " & (txtItem(3).Text / 100) & ", " & (txtItem(4).Text / 100) & ", '" & dow & "', '" & div & "', " & (txtItem(5).Text / 100) & ", " & (txtItem(6).Text / 100) & ", " & Format(CCur(aCost(i)), "0.00") & ", " & Format(CCur(aCost(i) * (1 + (txtItem(7).Text / 100))), "0.00") & ", " & chkShare.Value & ", " & chkConsumerWeb.Value & ", " & chkTravelTrade.Value & ", " & chkRestrictedPrice.Value & ")"
                        If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            SetMousePointer smp
                            Exit Sub
                        End If
                    Else
                        If pCost(i) <> pCost(i + 1) Or DateDiff("d", pDate(i), pDate(i + 1)) > 1 Or pStDate(i + 1) = 1 Then
                            ReDim Preserve adlDate(UBound(adlDate) + 1)
                            adlDate(UBound(adlDate)) = start_date
                            ReDim Preserve adlEnd(UBound(adlEnd) + 1)
                            adlEnd(UBound(adlEnd)) = pDate(i)
                            REC.MoveFirst
                            dow = "-------"
                            Do Until REC.EOF
                                If (REC("end_date") >= pDate(i)) And (pDate(i) >= REC("start_date")) Then
                                    dow = REC("days_of_week")
                                    Exit Do
                                End If
                                REC.MoveNext
                            Loop
                            'KC F494, 29 Sep 2009
                            'Include price_consumer_web and price_travel_trade
                            txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, days_of_week, price_rule, air_min, air_max, air_cost, air_price, share_type, price_consumer_web, price_travel_trade, restricted_price) "
                            txtSQL$ = txtSQL$ & "VALUES (" & Me.Tag & ", '" & start_date & "', '" & pDate(i) & "', " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", '" & Left$(Trim$(cmbCurr.Text), 3) & "', '" & cmbSale.Text & "'," & cmbGuest.ItemData(cmbGuest.ListIndex) & ", '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', " & lstPax.ItemData(j) & ", " & Int(Trim$(Left$(lstPax.List(j), 2))) & ", " & Format(CCur(iCost(i)), "0.00") & ", " & Format(CCur(iCost(i) * (1 + (txtItem(2).Text / 100))), "0.00") & " , " & (txtItem(2).Text / 100) & ", " & (txtItem(7).Text / 100) & ", " & (txtItem(3).Text / 100) & ", " & (txtItem(4).Text / 100) & ", '" & dow & "', '" & div & "', " & (txtItem(5).Text / 100) & ", " & (txtItem(6).Text / 100) & ", " & Format(CCur(aCost(i)), "0.00") & ", " & Format(CCur(aCost(i) * (1 + (txtItem(7).Text / 100))), "0.00") & ", " & chkShare.Value & ", " & chkConsumerWeb.Value & ", " & chkTravelTrade.Value & ", " & chkRestrictedPrice.Value & ")"
                            If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer smp
                                Exit Sub
                            End If
                            start_date = pDate(i + 1)
                        End If
                    End If
                Next i
                flag = 1
            Else
                n = 1
                For i = 1 To UBound(pDate)  'inserts values into package_price
                    If n = UBound(adlDate) Then
                        REC.MoveFirst
                        dow = "-------"
                        Do Until REC.EOF
                            If (REC("end_date") >= adlDate(n)) And (adlDate(n) >= REC("start_date")) Then
                                dow = REC("days_of_week")
                                Exit Do
                            End If
                            REC.MoveNext
                        Loop
                        'KC F494, 29 Sep 2009
                        'Include price_consumer_web and price_travel_trade
                        txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, days_of_week, price_rule, air_min, air_max, air_cost, air_price, share_type, price_consumer_web, price_travel_trade, restricted_price) "
                        txtSQL$ = txtSQL$ & "VALUES (" & Me.Tag & ", '" & adlDate(n) & "', '" & pDate(UBound(pDate)) & "', " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", '" & Left$(Trim$(cmbCurr.Text), 3) & "', '" & cmbSale.Text & "', " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', " & lstPax.ItemData(j) & _
                            ", " & Int(Trim$(Left$(lstPax.List(j), 2))) & ", " & Format(CCur(iCost(UBound(pDate))), "0.00") & ", " & Format(CCur(iCost(UBound(pDate)) * (1 + (txtItem(2).Text / 100))), "0.00") & " , " & (txtItem(2).Text / 100) & ", " & (txtItem(7).Text / 100) & ", " & (txtItem(3).Text / 100) & ", " & (txtItem(4).Text / 100) & ", '" & dow & "', '" & div & "', " & (txtItem(5).Text / 100) & ", " & (txtItem(6).Text / 100) & ", " & Format(CCur(aCost(UBound(pDate))), "0.00") & ", " & Format(CCur(aCost(UBound(pDate)) * (1 + (txtItem(7).Text / 100))), "0.00") & ", " & chkShare.Value & ", " & chkConsumerWeb.Value & ", " & chkTravelTrade.Value & ", " & chkRestrictedPrice.Value & ")"
                        If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                            gDB.RollbackTrans
                            SetMousePointer smp
                            Exit Sub
                        End If
                        Exit For
                    Else
                        If pDate(i) = adlDate(n) Then
                            REC.MoveFirst
                            dow = "-------"
                            Do Until REC.EOF
                                If (REC("end_date") >= adlDate(n)) And (adlDate(n) >= REC("start_date")) Then
                                    dow = REC("days_of_week")
                                    Exit Do
                                End If
                                REC.MoveNext
                            Loop
                            'KC F494, 29 Sep 2009
                            'Include price_consumer_web and price_travel_trade
                            txtSQL$ = "INSERT INTO package_price (package_id, start_date, end_date, price_config_id, sale_curr, sale_code, guest_config_id, price_desc, pax_type, pax_quantity, cost, price, markup, markup_air, min_comm, max_comm, days_of_week, price_rule, air_min, air_max, air_cost, air_price, share_type, price_consumer_web, price_travel_trade, restricted_price) "
                            txtSQL$ = txtSQL$ & "VALUES (" & Me.Tag & ", '" & adlDate(n) & "', '" & adlEnd(n) & "', " & Int(cmbPricePlan.ItemData(cmbPricePlan.ListIndex)) & ", '" & Left$(Trim$(cmbCurr.Text), 3) & "', '" & cmbSale.Text & "', " & cmbGuest.ItemData(cmbGuest.ListIndex) & ", '" & Trim$(FixQuote(Split(cmbPricePlan.Text, ".")(1))) & "', " & lstPax.ItemData(j) & ", " & Int(Trim$(Left$(lstPax.List(j), 2))) & ", " & Format(CCur(iCost(i)), "0.00") & ", " & Format(CCur(iCost(i) * (1 + (txtItem(2).Text / 100))), "0.00") & " , " & (txtItem(2).Text / 100) & ", " & (txtItem(7).Text / 100) & ", " & (txtItem(3).Text / 100) & ", " & (txtItem(4).Text / 100) & ", '" & dow & "', '" & div & "', " & (txtItem(5).Text / 100) & ", " & (txtItem(6).Text / 100) & ", " & Format(CCur(aCost(i)), "0.00") & ", " & Format(CCur(aCost(i) * (1 + (txtItem(7).Text / 100))), "0.00") & ", " & chkShare.Value & ", " & chkConsumerWeb.Value & ", " & chkTravelTrade.Value & ", " & chkRestrictedPrice.Value & ")"
                            If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer smp
                                Exit Sub
                            End If
                            n = n + 1
                        End If
                    End If
                Next i
            End If
        Next j
        gCHANGEITEM = True
    End If
    REC.Close
    Set REC = Nothing
    gDB.CommitTrans
    SetMousePointer smp
    Me.Hide
        
End Sub

