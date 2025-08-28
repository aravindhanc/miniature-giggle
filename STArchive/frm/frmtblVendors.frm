VERSION 5.00
Begin VB.Form frmVendors 
   Caption         =   "Vendors"
   ClientHeight    =   4590
   ClientLeft      =   5280
   ClientTop       =   2790
   ClientWidth     =   6045
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmtblVendors.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4590
   ScaleWidth      =   6045
   Begin VB.Frame frameAddr 
      Caption         =   "Address Details"
      Height          =   2175
      Left            =   120
      TabIndex        =   10
      Top             =   2280
      Width           =   5775
      Begin VB.TextBox VFax 
         DataField       =   "VFax"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   3960
         TabIndex        =   25
         Top             =   1800
         Width           =   1695
      End
      Begin VB.TextBox VPhone 
         DataField       =   "VPhone"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   720
         TabIndex        =   23
         Top             =   1800
         Width           =   1695
      End
      Begin VB.TextBox VCountry 
         DataField       =   "VCountry"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   3960
         TabIndex        =   21
         Top             =   1440
         Width           =   1695
      End
      Begin VB.TextBox VPcode 
         DataField       =   "VPcode"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   720
         TabIndex        =   19
         Top             =   1440
         Width           =   1695
      End
      Begin VB.TextBox VState 
         DataField       =   "VState"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   3960
         TabIndex        =   17
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox VCity 
         DataField       =   "VCity"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   720
         TabIndex        =   15
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox Addr3 
         DataField       =   "Addr3"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   5535
      End
      Begin VB.TextBox Addr2 
         DataField       =   "Addr2"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   480
         Width           =   5535
      End
      Begin VB.TextBox Addr1 
         DataField       =   "Addr1"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   5535
      End
      Begin VB.Label Label12 
         Caption         =   "Fax"
         Height          =   255
         Left            =   3120
         TabIndex        =   24
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label Label11 
         Caption         =   "Phone"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label Label10 
         Caption         =   "Country"
         Height          =   255
         Left            =   3120
         TabIndex        =   20
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label Label9 
         Caption         =   "Pcode"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1440
         Width           =   495
      End
      Begin VB.Label Label8 
         Caption         =   "State"
         Height          =   255
         Left            =   3120
         TabIndex        =   16
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label7 
         Caption         =   "City"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   1080
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Header Details"
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   5775
      Begin VB.TextBox VendorName 
         DataField       =   "VendorName"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   1320
         TabIndex        =   6
         Top             =   600
         Width           =   4335
      End
      Begin VB.TextBox VendorKey 
         DataField       =   "VendorKey"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   3840
         TabIndex        =   5
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox CoyCode 
         DataField       =   "CoyCode"
         DataSource      =   "datVendors"
         Height          =   285
         Left            =   1320
         TabIndex        =   4
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Vendor Name"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label5 
         Caption         =   "Vendor Key"
         Height          =   255
         Left            =   2640
         TabIndex        =   8
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Company"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame frameDefaults 
      Caption         =   "Search Parameters"
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5775
      Begin VB.ComboBox cmbVend 
         Height          =   315
         Left            =   1440
         TabIndex        =   27
         Top             =   480
         Width           =   4215
      End
      Begin VB.ComboBox cmbCoy 
         Height          =   315
         Left            =   120
         TabIndex        =   26
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Vendor"
         Height          =   255
         Left            =   1440
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Company"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmVendors"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim WithEvents datVendors   As ADODB.Recordset
Attribute datVendors.VB_VarHelpID = -1

Private Sub Form_Load()

    Dim rs      As ADODB.Recordset
    Dim x       As String
    
    On Error GoTo GB_ERR
    
    x = "select CoyCode from GLCoyCodes order by CoyCode"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbCoy.clear
    With rs
        Do Until .EOF
            Me.cmbCoy.AddItem ![CoyCode]
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
    SetRecSource
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub cmbCoy_Click()
    LoadVendors
End Sub
Private Sub cmbVend_Click()
    SetRecSource
End Sub
Private Sub LoadVendors()

    Dim rs      As ADODB.Recordset
    Dim x       As String
    Dim smp     As VB6MousePointer
    
    On Error GoTo GB_ERR
    
    smp = GetMousePointer
    SetMousePointer vb6Hourglass
    x = "select * from tblVendors where CoyCode='" & Me.cmbCoy & _
        "' order by VendorName"
    Set rs = New ADODB.Recordset
    rs.Open x, gSTDB, adOpenForwardOnly, adLockReadOnly
    Me.cmbVend.clear
    With rs
        Do Until .EOF
            x = ![VendorName] & " (" & ![VendorKey] & ")"
            Me.cmbVend.AddItem x
            .MoveNext
        Loop
    End With
    rs.Close
    Set rs = Nothing
    SetMousePointer smp
GB_END:
    Exit Sub
GB_ERR:
    Ehandler Err.Number, Err.Description
    GoTo GB_END
End Sub
Private Sub SetRecSource()
    
    Dim newSQL      As String
    
    On Error GoTo SetRecSource_Err
    
    newSQL = BuildSQLStmnt()
    Set datVendors = New ADODB.Recordset
    datVendors.Open newSQL, gSTDB, adOpenKeyset, adLockReadOnly
    Set Me.CoyCode.DataSource = datVendors
    Set Me.VendorKey.DataSource = datVendors
    Set Me.VendorName.DataSource = datVendors
    Set Me.Addr1.DataSource = datVendors
    Set Me.Addr2.DataSource = datVendors
    Set Me.Addr3.DataSource = datVendors
    Set Me.VCity.DataSource = datVendors
    Set Me.VPcode.DataSource = datVendors
    Set Me.VPhone.DataSource = datVendors
    Set Me.VState.DataSource = datVendors
    Set Me.VCountry.DataSource = datVendors
    Set Me.VFax.DataSource = datVendors
    
SetRecSource_End:
    Exit Sub
    
SetRecSource_Err:
    Ehandler Err.Number, Err.Description
    GoTo SetRecSource_End
    
End Sub
Private Function BuildSQLStmnt() As String

    Dim tmpS        As String
    Dim x           As String
    Dim i           As Long
    Dim l           As Long
    Dim p           As Long
    
    BuildSQLStmnt = ""
    
    On Error Resume Next
    
    l = CalcLen(Me.cmbVend)
    p = -1
    i = l
    Do Until p > 0 Or i < 1
        If mId$(Me.cmbVend, i, 1) = "(" Then
            p = i
        Else
            i = i - 1
        End If
    Loop
    If p > 0 Then
        x = mId$(Me.cmbVend, p + 1, l - (p + 1))
    Else
        x = ""
    End If
    tmpS = "Select tblVendors.* FROM tblVendors " & _
        "where tblVendors.CoyCode='" & Me.cmbCoy & "' " & _
        "AND tblVendors.VendorKey='" & x & "'"
    
    BuildSQLStmnt = tmpS
    
End Function

