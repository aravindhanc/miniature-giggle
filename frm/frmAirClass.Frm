VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAirClass 
   BackColor       =   &H80000004&
   Caption         =   "Air Class Categories"
   ClientHeight    =   6555
   ClientLeft      =   1740
   ClientTop       =   1485
   ClientWidth     =   4080
   ForeColor       =   &H80000008&
   Icon            =   "frmAirClass.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6555
   ScaleWidth      =   4080
   Begin VB.CommandButton btnsel 
      Caption         =   "Print"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   4
      Top             =   5880
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "Close"
      Height          =   375
      Index           =   3
      Left            =   3000
      TabIndex        =   3
      Top             =   5880
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Add"
      Height          =   375
      Index           =   0
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5880
      Width           =   855
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Modify"
      Height          =   375
      Index           =   2
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5880
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdAirClass 
      Height          =   5535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   9763
      _Version        =   393216
      FixedCols       =   0
   End
End
Attribute VB_Name = "frmAirClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' KT 22-09-2014 - App-324 Suppliers - Set up a table for airline classes used on the invoice

Option Explicit

Private Sub btnsel_Click(Index As Integer)
    Call edtmnu_Click(Index)
End Sub


Private Sub edtmnu_Click(Index As Integer)
Dim i   As Integer
Dim x   As String
Dim s As String
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim subfrmTxt() As String
Dim param() As String
Dim rptTitle As String
Dim rptName As String
    
frmTxt$ = ""
frmGrpTxt = ""
ReDim sort(0)
ReDim subfrmTxt(0)


Dim txtSQL$

    Select Case Index
    Case 0:   'add row
        
        gMODIFY = False
        LoadVBForm frmAddAirClass
        frmAddAirClass.Caption = "Add " & frmAddAirClass.Caption
        frmAddAirClass.Tag = Me.Tag
        gCHANGE = False
        frmAddAirClass.Show vbModal
    Case 1:   'Print
        rptTitle = "Air Class Categories for  '" & Me.Tag & "'"
        rptName = gRPTDIR & "AirClassCategories.rpt"
        ReDim param(1)
        param(1) = Me.Tag
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 2:   'gMODIFY row
        grdAirClass.row = grdAirClass.rowsel
        grdAirClass.col = 1
        If Len(Trim$(grdAirClass.Text)) < 1 Then Exit Sub

        gMODIFY = True
        
        frmAddAirClass.Caption = "Modify " & frmAddAirClass.Caption
        grdAirClass.col = 0
        frmAddAirClass.txtItem(0).Text = grdAirClass.Text
        grdAirClass.col = 1
        frmAddAirClass.txtItem(1).Text = grdAirClass.Text
        frmAddAirClass.Tag = Me.Tag

        frmAddAirClass.Show vbModal  'modal
    Case 3:   ' Close
        Unload Me
        
    End Select

End Sub

Private Sub Form_Activate()

Dim txtSQL$

    grdAirClass.clear
    grdAirClass.Rows = 2
    grdAirClass.TextMatrix(0, 0) = "Class"
    grdAirClass.TextMatrix(0, 1) = "Description"
    grdAirClass.ColWidth(1) = 1800
    
    txtSQL$ = "select sc.class_of_service as 'Class Code', vac.description as 'Class Desc' from supplier s inner join supplier_air sa on "
    txtSQL$ = txtSQL$ & "s.supplier_id = sa.supplier_id inner join airline_seat_class sc on sa.airline_code = sc.airline_code "
    txtSQL$ = txtSQL$ & "inner join vwLK_airline_class vac on sc.airline_class = vac.id where sc.airline_code = '" & Trim(Me.Tag)
    txtSQL$ = txtSQL$ & "' order by sc.class_of_service"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        Do Until RECSET(0).EOF
            grdAirClass.TextMatrix(grdAirClass.Rows - 1, 0) = RECSET(0)("Class Code")
            grdAirClass.TextMatrix(grdAirClass.Rows - 1, 1) = RECSET(0)("Class Desc")
            grdAirClass.AddItem ""
            RECSET(0).MoveNext
        Loop
    End If
    
End Sub


