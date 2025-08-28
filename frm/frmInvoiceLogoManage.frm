VERSION 5.00
Begin VB.Form frmInvoiceLogoManage 
   Caption         =   "Logo Manage"
   ClientHeight    =   10005
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   17115
   LinkTopic       =   "Form8"
   ScaleHeight     =   10005
   ScaleWidth      =   17115
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkAtolLogo 
      Alignment       =   1  'Right Justify
      Caption         =   "ABTA/ATOL logo"
      Height          =   255
      Left            =   1320
      TabIndex        =   14
      Top             =   2880
      Width           =   1695
   End
   Begin VB.TextBox txtPathName 
      Height          =   375
      Left            =   8640
      TabIndex        =   12
      Top             =   2280
      Width           =   7935
   End
   Begin VB.TextBox txtFileName 
      Height          =   375
      Left            =   7200
      TabIndex        =   11
      Top             =   720
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.FileListBox FileListBox 
      Height          =   1650
      Left            =   4440
      TabIndex        =   10
      Top             =   1080
      Width           =   2535
   End
   Begin VB.DirListBox Dirlistbox1 
      Height          =   1665
      Left            =   1320
      TabIndex        =   9
      Top             =   1080
      Width           =   3015
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   2295
      Left            =   1320
      ScaleHeight     =   2235
      ScaleWidth      =   10875
      TabIndex        =   7
      Top             =   4080
      Width           =   10935
   End
   Begin VB.DriveListBox DirveListBox 
      Height          =   315
      Left            =   1320
      TabIndex        =   6
      Top             =   720
      Width           =   5655
   End
   Begin VB.TextBox txtLogoName 
      Height          =   315
      Left            =   1320
      TabIndex        =   3
      Top             =   240
      Width           =   5655
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Index           =   4
      Left            =   2520
      TabIndex        =   2
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   495
      Index           =   4
      Left            =   1320
      TabIndex        =   1
      Top             =   3360
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Selected File Name:"
      Height          =   375
      Left            =   7080
      TabIndex        =   13
      Top             =   2400
      Width           =   1575
   End
   Begin VB.Label lblInvalidPicture 
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   7080
      TabIndex        =   8
      Top             =   2760
      Width           =   9495
   End
   Begin VB.Label Label2 
      Caption         =   "Sample:"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   3960
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Browse:"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label22 
      Alignment       =   1  'Right Justify
      Caption         =   " Logo Name:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   300
      Width           =   975
   End
End
Attribute VB_Name = "frmInvoiceLogoManage"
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
    
Dim gLogo_Id    As Integer
Dim gLogo_Name  As String
Dim oldPos          As Integer
Dim bNewConfig  As Boolean

Private Sub cmdCancel_Click(Index As Integer)

    Unload Me
    
End Sub

Private Sub cmdDelete_Click(Index As Integer)

End Sub


Private Sub cmdSave_Click(Index As Integer)

Dim iNextLogoID  As Integer

On Error GoTo SaveError

    If Trim$(txtFileName) = "" Then
        MsgBox "You must select a file to upload", vbCritical
        Exit Sub
    End If
    
     If Trim$(txtLogoName) = "" Then
        MsgBox "You must enter a Logo Name", vbCritical
        Exit Sub
    End If
    
    ' Are we modifying an existing Logo?
    
    If gLogo_Id <> 0 Then
        ' Update logo
        lblInvalidPicture = "Logo Updated"
        lblInvalidPicture.Visible = True
    End If
    
    ' Get the next Logo ID value
    txtSQL$ = "select max(logo_id) + 1 as NextID from inv_logo"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        iNextLogoID = RECSET(0)("NextID")
    End If
    
    ' Create a recordset to use to save the new logo
    
    Set rsNewLogo = New ADODB.Recordset
    txtSQL$ = "select * from inv_logo where logo_id = -1"
    'rsNewLogo.Open txtSQL$, gDB, adOpenForwardOnly, adLockReadOnly
    rsNewLogo.Open txtSQL$, gDB, adOpenDynamic, adLockOptimistic
    rsNewLogo.AddNew
    rsNewLogo.fields("Logo_id") = iNextLogoID
    rsNewLogo.fields("Logo_desc") = txtLogoName
    rsNewLogo.fields("Last_Modified") = Now
    rsNewLogo.fields("Modified_By") = gUSRID
    If chkAtolLogo.Value = 1 Then
        rsNewLogo.fields("AbtaAtol") = True
    Else
        rsNewLogo.fields("AbtaAtol") = False
    End If
    
    ' Now add the logo
    'create an instance of the stream object
    Set strStream = New ADODB.Stream
    'set the type to binary to load the image as a binary stream
    strStream.Type = adTypeBinary
    strStream.Open
    'Load the content of the picture into the stream object
    strStream.LoadFromFile txtPathName
    'Check the size of the ado stream to make sure there is data
    If strStream.Size > 0 Then
        rsNewLogo("Logo") = strStream.Read
        'Update the data
        rsNewLogo.Update
    End If

    lblInvalidPicture = "Logo loaded into the database"
    lblInvalidPicture.Visible = True
    Exit Sub
    
SaveError:

    MsgBox Err.Description, vbCritical
    
    
End Sub

Private Sub Form_Activate()

    If Trim(Me.Tag) <> "" Then ' existing record, not a new record
        bNewConfig = False
        gLogo_Id = mId(Me.Tag, 1, InStr(1, Me.Tag, ",") - 1)
        gLogo_Name = mId(Me.Tag, InStr(1, Me.Tag, ",") + 1, Len(Me.Tag) - InStr(1, Me.Tag, ","))
        txtLogoName = gLogo_Name
        txtLogoName.enabled = False
        ExtractLogo gLogo_Id
    Else
        txtLogoName.enabled = True
        bNewConfig = True
    End If
    
End Sub

Public Sub ExtractLogo(Logo_id As Integer)

'Dim adoRST As ADODB.Recordset, strSql$
'Dim bytes() As Byte
Dim file_name As String
Dim file_num As Integer

On Error GoTo ErrHandler

    lblInvalidPicture.Visible = False
    txtSQL$ = "SELECT logo, AbtaAtol, DATALENGTH(logo) as IMAGE_SIZE FROM inv_logo WHERE logo_ID = " & gLogo_Id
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


Private Sub DirListBox1_change()
    FileListBox.Path = Dirlistbox1.Path
End Sub


Private Sub FileListBox_Click()

On Error GoTo FileError


    txtFileName.Text = FileListBox.Filename
    txtPathName.Text = Dirlistbox1.Path & "\" & txtFileName.Text
    
    Picture1.Picture = LoadPicture(txtPathName.Text)

    Exit Sub
    
FileError:
    Set Picture1.Picture = Nothing
    MsgBox Err.Description
    
End Sub

Private Sub DirveListBox_change()

On Error GoTo DriveError

    Dirlistbox1.Path = DirveListBox.Drive
    
DriveError:

    Exit Sub
    
End Sub

Private Sub Form_Load()

    Call InitForm(Me)

  
End Sub

Private Sub Form_Resize()
    Call ResizeMe(Me)
End Sub







