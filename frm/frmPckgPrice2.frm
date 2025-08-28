VERSION 5.00
Begin VB.Form frmPckgPrice2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Copy Package Prices"
   ClientHeight    =   3435
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7995
   Icon            =   "frmPckgPrice2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3435
   ScaleWidth      =   7995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   7995
      TabIndex        =   19
      Top             =   2940
      Width           =   7995
      Begin VB.CommandButton btnsel 
         Caption         =   "Copy Prices"
         Height          =   375
         Index           =   0
         Left            =   5040
         TabIndex        =   17
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "Cancel"
         Height          =   375
         Index           =   1
         Left            =   6480
         TabIndex        =   18
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Destination"
      Height          =   2655
      Left            =   4080
      TabIndex        =   7
      Top             =   120
      Width           =   3855
      Begin VB.ComboBox cmbCur 
         Height          =   315
         Index           =   1
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1680
         Width           =   3615
      End
      Begin VB.OptionButton opt 
         Caption         =   "Adjust by $"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   2280
         Width           =   1455
      End
      Begin VB.TextBox txt 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1680
         TabIndex        =   16
         Text            =   "0"
         Top             =   2160
         Width           =   1215
      End
      Begin VB.OptionButton opt 
         Caption         =   "Adjust by %"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   2040
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Index           =   1
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1080
         Width           =   3615
      End
      Begin VB.ComboBox cmbPrice 
         Height          =   315
         Index           =   1
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   480
         Width           =   3615
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Selling Currency:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   12
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Pax Type:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   840
         Width           =   2535
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Price Plan:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Source"
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3855
      Begin VB.ComboBox cmbCur 
         Height          =   315
         Index           =   0
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1680
         Width           =   3615
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Index           =   0
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1080
         Width           =   3615
      End
      Begin VB.ComboBox cmbPrice 
         Height          =   315
         Index           =   0
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   480
         Width           =   3615
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Selling Currency:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   5
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Pax Type:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   2535
      End
      Begin VB.Label lbl 
         Caption         =   "Select a Price Plan:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2535
      End
   End
End
Attribute VB_Name = "frmPckgPrice2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsel_Click(Index As Integer)
Dim txtSQL$, sqlVAR$

    Select Case Index
    Case 0:     'Save
        If Val(txt.Text) <> 0 Then
            If opt(0).Value = True Then
                sqlVAR$ = "CEILING(package_price.price * " & Format(Val(txt.Text)) & ")"
            Else
                sqlVAR$ = "CEILING(package_price.price + " & Format(Val(txt.Text)) & ")"
            End If
        Else
            sqlVAR$ = "package_price.price"
        End If
        
        txtSQL$ = "UPDATE package_price1 SET package_price1.price = " & sqlVAR$
        txtSQL$ = txtSQL$ & " FROM package_price, package_price AS package_price1"
        txtSQL$ = txtSQL$ & " WHERE package_price.package_id = package_price1.package_id AND"
        txtSQL$ = txtSQL$ & " package_price1.start_date = package_price.start_date AND"
        txtSQL$ = txtSQL$ & " package_price.package_id = " & Me.Tag & " AND package_price.price_config_id = " & cmbPrice(0).ItemData(cmbPrice(0).ListIndex) & " AND"
        txtSQL$ = txtSQL$ & " package_price1.price_config_id = " & cmbPrice(1).ItemData(cmbPrice(1).ListIndex) & " AND package_price.pax_type = " & cmbType(0).ItemData(cmbType(0).ListIndex) & " AND"
        txtSQL$ = txtSQL$ & " package_price1.pax_type = " & cmbType(1).ItemData(cmbType(1).ListIndex) & " AND "
        txtSQL$ = txtSQL$ & " package_price1.sale_curr = '" & Trim$(Split(cmbCur(1).Text, "-")(0)) & "' AND "
        txtSQL$ = txtSQL$ & " package_price.sale_curr = '" & Trim$(Split(cmbCur(0).Text, "-")(0)) & "'"
        Call ATTEMPT(0, TRANSACTION, txtSQL$, False)
        
    Case 1:     'Cancel
        
    End Select
    Unload Me
    
End Sub

Private Sub cmbPrice_Click(Index As Integer)
Dim txtSQL$

    'Fill pax type Boxes
    txtSQL$ = "SELECT DISTINCT pax_type, pax_desc FROM package_price_view WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice(Index).ItemData(cmbPrice(Index).ListIndex) & " ORDER BY pax_type"
    Call LoadBox(cmbType(Index), txtSQL$, 0)
    
    'Fill Currency Boxes
    txtSQL$ = "SELECT DISTINCT 0, sale_curr + ' - ' + description FROM package_price, curr WHERE package_id = " & Me.Tag & " AND price_config_id = " & cmbPrice(Index).ItemData(cmbPrice(Index).ListIndex) & " AND sale_curr = base_currency AND base_currency = currency_code ORDER BY sale_curr + ' - ' + description"
    Call LoadBox(cmbCur(Index), txtSQL$, 0)
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$

    'Fill Price Plan Boxes
    txtSQL$ = "SELECT DISTINCT price_config_id, CONVERT(varchar(3), price_config_id) + '. ' + price_desc FROM package_price WHERE package_id = " & Me.Tag & " AND guest_config_id > 0"
    Call LoadBox(cmbPrice(0), txtSQL$, 0)
    Call LoadBox(cmbPrice(1), txtSQL$, 0)
    
End Sub
