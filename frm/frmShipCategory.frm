VERSION 5.00
Begin VB.Form frmShipCategory 
   Caption         =   "Please Select a Ship and Category"
   ClientHeight    =   1665
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1665
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbShip 
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Text            =   "cnbShip"
      Top             =   240
      Width           =   2295
   End
   Begin VB.CommandButton cmd 
      Caption         =   "OK"
      Height          =   375
      Index           =   0
      Left            =   2640
      TabIndex        =   2
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton cmd 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   3600
      TabIndex        =   3
      Top             =   1200
      Width           =   855
   End
   Begin VB.ComboBox cmbCat 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Text            =   "cmbCat"
      Top             =   600
      Width           =   2295
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Ship:"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   270
      Width           =   1215
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Category"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   630
      Width           =   1335
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   4695
      Y1              =   1075
      Y2              =   1075
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      X1              =   0
      X2              =   4680
      Y1              =   1060
      Y2              =   1060
   End
End
Attribute VB_Name = "frmShipCategory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' kt - 16082016 - APP-4181 Ships Cabin Selection table in inventory showing same ship twic
Private Sub cmbShip_Click()
Dim txtSQL$

    txtSQL$ = "SELECT DISTINCT CabinCategory.CabinCategoryID, CabinCategory.CategoryName " & _
            "FROM Cabin " & _
            "JOIN Deck ON cabin.deckID = deck.deckID " & _
            "JOIN CabinContract ON Cabin.CabinID = CabinContract.CabinID " & _
            "JOIN CabinCategory ON CabinContract.CabinCategoryID = CabinCategory.CabinCategoryID " & _
            "WHERE deck.ShipID = " & cmbShip.ItemData(cmbShip.ListIndex) & _
            " ORDER BY CategoryName"
    Call LoadBox_wText(cmbCat, txtSQL$, 0, "[None]")

End Sub

Private Sub cmd_Click(Index As Integer)
    
    Select Case Index
    Case 0
        gCANCEL = False
    Case 1
        gCANCEL = True
    End Select
    Me.Hide
    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    gCANCEL = False
    txtSQL$ = "SELECT ShipID, ShipName FROM ship WHERE CabinSelection = 1 ORDER BY ShipName" ' APP-4181
    Call LoadBox_wText(cmbShip, txtSQL$, 0, "[None]")
    
End Sub


