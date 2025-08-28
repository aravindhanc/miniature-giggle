VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmInvoiceLogoSearch 
   Caption         =   "Logo Search"
   ClientHeight    =   8445
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   18180
   LinkTopic       =   "Form8"
   ScaleHeight     =   8445
   ScaleWidth      =   18180
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkAtolLogo 
      Alignment       =   1  'Right Justify
      Caption         =   "ABTA/ATOL logo"
      Enabled         =   0   'False
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   3000
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   2295
      Left            =   0
      ScaleHeight     =   2235
      ScaleWidth      =   10875
      TabIndex        =   4
      Top             =   3720
      Width           =   10935
   End
   Begin VB.CommandButton cmdModify 
      Caption         =   "Modify"
      Height          =   495
      Left            =   7680
      TabIndex        =   3
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Height          =   495
      Left            =   4800
      TabIndex        =   2
      Top             =   2280
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   495
      Left            =   6240
      TabIndex        =   1
      Top             =   2280
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdLogoSearch 
      Height          =   2775
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   4895
      _Version        =   393216
      FixedCols       =   0
      SelectionMode   =   1
   End
   Begin VB.Label lblInvalidPicture 
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   3360
      Width           =   8895
   End
   Begin VB.Menu mnuOptions 
      Caption         =   "Options"
      Begin VB.Menu mnuAdd 
         Caption         =   "Add"
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "Delete"
      End
      Begin VB.Menu mnuModify 
         Caption         =   "Modify"
      End
   End
End
Attribute VB_Name = "frmInvoiceLogoSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Kevin Thomas - 13/2/2018
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
Private Const MAX_PATH = 260

Private Declare Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" _
    (ByVal lpszPath As String, ByVal lpPrefixString As String, _
     ByVal wUnique As Long, ByVal lpTempFileName As String) As Long

Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" _
    (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
    
Dim sLogo_Name As String
Dim iLogo_id As Integer
 
 


Private Sub cmdAdd_Click()

    frmInvoiceLogoManage.Tag = ""
    frmInvoiceLogoManage.txtLogoName = ""
    frmInvoiceLogoManage.txtLogoName.enabled = True
    frmInvoiceLogoManage.Show 1

End Sub

Private Sub cmdDelete_Click()

    frmInvoiceLogoManage.Tag = "D"
    frmInvoiceLogoManage.Show
    
End Sub

Private Sub cmdModify_Click()

    frmInvoiceLogoManage.Tag = grdLogoSearch.TextMatrix(grdLogoSearch.row, 0) & "," & grdLogoSearch.TextMatrix(grdLogoSearch.row, 1)
    frmInvoiceLogoManage.txtLogoName = sLogo_Name
    frmInvoiceLogoManage.txtLogoName.enabled = False
    frmInvoiceLogoManage.Show 1
    
End Sub

Private Sub Form_Activate()
'
'    If Trim(Me.Tag) <> "" Then ' existing record, not a new record
'        sLogo_Name = mId(Me.Tag, 1, InStr(1, Me.Tag, ",") - 1)
'        iLogo_id = mId(Me.Tag, InStr(1, Me.Tag, ",") + 1, Len(Me.Tag) - InStr(1, Me.Tag, ","))
'        ExtractLogo iLogo_id
'    Else
'        txtLogoName.enabled = False
'    End If
        
End Sub

Private Sub Form_Load()

    Call InitForm(Me)
    
    grdLogoSearch.Cols = 2
    grdLogoSearch.FixedCols = 0
    grdLogoSearch.row = 0
    grdLogoSearch.col = 0
    grdLogoSearch.Text = "Logo ID"
    grdLogoSearch.ColWidth(0) = 700
    grdLogoSearch.col = 1
    grdLogoSearch.Text = "Logo Name"
    grdLogoSearch.ColWidth(1) = 5000

    txtSQL$ = "select * from inv_logo"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        With RECSET(0)
            If Not .EOF Then
                .MoveFirst
                Do Until .EOF
                    grdLogoSearch.TextMatrix(grdLogoSearch.Rows - 1, 0) = RECSET(0)("Logo_id")
                    grdLogoSearch.TextMatrix(grdLogoSearch.Rows - 1, 1) = RECSET(0)("Logo_desc")
                    grdLogoSearch.AddItem ""
                    .MoveNext
                Loop
            End If
        End With
    End If

    ' Default to the first logo
    grdLogoSearch.rowsel = 1
    
    sLogo_Name = grdLogoSearch.TextMatrix(1, 1)
    iLogo_id = CInt(grdLogoSearch.TextMatrix(1, 0))
    ExtractLogo iLogo_id
    
End Sub

Public Sub ExtractLogo(Logo_id As Integer)

'Dim adoRST As ADODB.Recordset, strSql$
'Dim bytes() As Byte
Dim file_name As String
Dim file_num As Integer

On Error GoTo ErrHandler

    lblInvalidPicture.Visible = False
    txtSQL$ = "SELECT logo, AbtaAtol, DATALENGTH(logo) as IMAGE_SIZE FROM inv_logo WHERE logo_ID = " & Logo_id
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        If RECSET(0)("AbtaAtol") = True Then
            chkAtolLogo.Value = 1
        Else
            chkAtolLogo.Value = 0
        End If
        ' Get a temporary file name.
        file_name = TemporaryFileName()
        
        Set strStream = New ADODB.Stream
        strStream.Type = adTypeBinary
        strStream.Open
        
        strStream.Write RECSET(0)("Logo").Value
        
        strStream.SaveToFile file_name, adSaveCreateOverWrite
        strStream.Close
        Picture1.Picture = LoadPicture(file_name)
        
        Kill (file_name)
    Else
        lblInvalidPicture.Caption = "Invalid picture image"
        Set Picture1.Picture = Nothing
    End If
    Exit Sub

ErrHandler:
'-----------

    'Resume Next
    Set Picture1.Picture = Nothing
    lblInvalidPicture.Caption = Err.Description
    lblInvalidPicture.Visible = True
    Kill (file_name)
    Exit Sub

End Sub

Public Function TemporaryFileName() As String
'==============================================
Dim temp_path As String
Dim temp_file As String
Dim Length As Long

    ' Get the temporary file path.
    temp_path = Space$(MAX_PATH)
    Length = GetTempPath(MAX_PATH, temp_path)
    temp_path = Left$(temp_path, Length)

    ' Get the file name.
    temp_file = Space$(MAX_PATH)
    GetTempFileName temp_path, "per", 0, temp_file
    TemporaryFileName = Left$(temp_file, InStr(temp_file, Chr$(0)) - 1)

End Function

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub

Private Sub grdLogoSearch_Click()

    If Trim(grdLogoSearch.TextMatrix(grdLogoSearch.row, 0)) <> "" Then ExtractLogo grdLogoSearch.TextMatrix(grdLogoSearch.row, 0)
    
End Sub
