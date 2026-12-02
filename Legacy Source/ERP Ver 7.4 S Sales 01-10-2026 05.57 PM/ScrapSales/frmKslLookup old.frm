VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form LookUp 
   BackColor       =   &H00B0AD84&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6195
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9570
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   9570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BackColor       =   &H00E2E4C2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   400
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   9015
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00B0AD84&
      Caption         =   "Check1"
      Height          =   435
      Left            =   240
      TabIndex        =   8
      Top             =   480
      Value           =   1  'Checked
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid Grid 
      Height          =   4575
      Left            =   120
      TabIndex        =   1
      Top             =   975
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8070
      _Version        =   393216
      BackColor       =   14869698
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox cmbColName 
      BackColor       =   &H00E2E4C2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2175
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   90
      Width           =   7335
   End
   Begin VB.CommandButton CancelButton 
      BackColor       =   &H009E9A5F&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5640
      Width           =   3495
   End
   Begin VB.CommandButton OkButton 
      BackColor       =   &H009E9A5F&
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   135
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5640
      Width           =   3495
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "Filtering Column Name"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   105
      TabIndex        =   7
      Top             =   120
      Width           =   1950
   End
   Begin VB.Label lblRows 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0FFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   4560
      TabIndex        =   6
      Top             =   5880
      Width           =   120
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "Rows Filtered"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4080
      TabIndex        =   5
      Top             =   5640
      Width           =   1320
   End
End
Attribute VB_Name = "LookUp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim n As Integer, I As Integer, cnt As Integer
Dim qry As String, WAlign  As String
Dim rs As Recordset
Dim con As Connection
Dim ColArr(25) As Long
Dim CnFlg As Boolean
Private Sub CancelButton_Click()
On Error Resume Next
Set rs = New Recordset
rs.Open "Select * From #in_KslTmpTable Where 1=2", con, adOpenStatic
CnFlg = True
Unload Me
End Sub
Public Property Let query(ByVal vNewValue As Variant)
'Query
qry = vNewValue
End Property
Private Sub cmbColName_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
On Error Resume Next
Set rs = New Recordset
rs.Open "Select * From #in_KslTmpTable", con, adOpenStatic
Set Grid.DataSource = rs
Call AutoAlign
lblRows.Caption = rs.RecordCount
Text1.SetFocus
End If
End Sub

Private Sub Form_Activate()
' Call SplitWidth
' Call AutoAlign
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 116 Then
        On Error Resume Next
        Set Grid.DataSource = Nothing
        Text1 = ""
        OkButton.Default = False
        lblRows.Caption = 0
        cmbColName.SetFocus
    End If
    If KeyCode = 27 Then Call CancelButton_Click
    If KeyCode = vbKeyEscape Then Call CancelButton_Click
        
End Sub

    Private Sub Form_Load()
    Set con = New Connection
    con.Open connectstring
     Set Grid.DataSource = Nothing
    On Error Resume Next
    con.Execute "DROP TABLE #in_KslTmpTable"
    con.Execute "SELECT * INTO #in_KslTmpTable FROM (" & qry & ")KslTmp"
    Me.Left = (Screen.Width - Me.Width) / 2
    Me.Top = (Screen.Height - Me.Height) / 2

    Set rs = New Recordset
    rs.Open "Select * FROM #in_KslTmpTable order by 1", con, adOpenStatic
    If rs.RecordCount > 0 Then
        For I = 0 To rs.Fields.COUNT - 1
            cmbColName.AddItem rs.Fields(I).Name
        Next I
   ' cnt = rs.Fields.count - 1
   ' Call SplitWidth
    Set Grid.DataSource = rs
    lblRows.Caption = rs.RecordCount
      
    Set Grid.DataSource = rs
    lblRows.Caption = rs.RecordCount
'    For I = 0 To rs.Fields.count - 1
'        Grid.Columns(I).Width = 3000
'    Next
' Call SplitWidth
' Call AutoAlign
    End If
    'Text1.SetFocus
End Sub

Private Sub grid_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call OkButton_Click
    If KeyCode = 116 Then
        Set rs = New Recordset
        rs.Open "Select * FROM #in_KslTmpTable order by 1 ", con, adOpenStatic
        If rs.RecordCount > 0 Then
            Set Grid.DataSource = rs
            lblRows.Caption = rs.RecordCount
             Call AutoAlign
             Text1.SetFocus
        End If
        Exit Sub
    End If
     If KeyCode = 27 Then Call CancelButton_Click
End Sub

Private Sub OkButton_Click()
    CnFlg = False
    Me.Hide
End Sub

Private Sub Text1_Change()
'   Filter
    If Trim(Text1) = "" Then
        Set rs = New Recordset
        rs.Open "Select * FROM #in_KslTmpTable order by 1 ", con, adOpenStatic
        If rs.RecordCount > 0 Then
            Set Grid.DataSource = rs
            lblRows.Caption = rs.RecordCount
             Call AutoAlign
             Text1.SetFocus
        End If
        Exit Sub
    End If
    If cmbColName.Text = "" Then Exit Sub
    If Check1.value = 1 Then
        Set rs = New Recordset
        rs.Open "Select * FROM #in_KslTmpTable WHERE " & cmbColName.Text & " LIKE '%" & Replace(Trim(Text1), "'", "''") & "%' order by " & cmbColName.Text & "", con, adOpenStatic
    Else
        Set rs = New Recordset
        rs.Open "Select * FROM #in_KslTmpTable WHERE " & cmbColName.Text & " LIKE '" & Replace(Trim(Text1), "'", "''") & "%' order by " & cmbColName.Text & "", con, adOpenStatic
    End If
    If rs.RecordCount > 0 Then
        Set Grid.DataSource = rs
        Call AutoAlign
        lblRows.Caption = rs.RecordCount
    Else
        Set Grid.DataSource = Nothing
        lblRows.Caption = 0
    End If
End Sub

Public Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    If KeyCode = 40 Then Grid.SetFocus
    If KeyCode = 13 Then OkButton_Click
    If KeyCode = 116 Then
        Set rs = New Recordset
        rs.Open "Select * FROM #in_KslTmpTable", con, adOpenStatic
        If rs.RecordCount > 0 Then
            Set Grid.DataSource = rs
            lblRows.Caption = rs.RecordCount
             Call AutoAlign
             Text1.Visible = True
             Text1.SetFocus
        End If
        Exit Sub
    End If
    
     If KeyCode = 27 Then Call CancelButton_Click
End Sub

Public Function Fields(n As Integer) As Variant
On Error Resume Next
    If rs.RecordCount > 0 Then Fields = rs(n): Exit Function
End Function

Public Property Let DefCol(ByVal c As String)
On Error Resume Next
    cmbColName.Text = c
End Property
Public Property Let ALIGN(ByVal W As String)
    WAlign = W
    Call SplitWidth
    Call AutoAlign
End Property
Private Sub SplitWidth()
Dim s As String
Dim j As Long
    cnt = 0
    For j = 1 To Len(WAlign)
        If Mid$(WAlign, j, 1) <> "," Then
            s = s & Mid(WAlign, j, 1)
        Else
            ColArr(cnt) = CLng(s)
            cnt = cnt + 1
            s = ""
        End If
    Next j
    ColArr(cnt) = CLng(Val(s))
End Sub

Private Sub AutoAlign()
 On Error Resume Next
    For I = 0 To cnt
        Grid.Columns(I).Width = ColArr(I)
    Next I
    Grid.Columns(0).Width = ColArr(0)
    On Error Resume Next
   Text1.SetFocus
End Sub

Public Property Get Cancel() As Boolean
    Cancel = CnFlg
End Property

Public Property Let CLEAR(ByVal Param As Boolean)
    If Param = True Then Unload Me
End Property

Public Property Let TVisible(ByVal Param As Boolean)
   ' If Param = True Then Text1.SetFocus
End Property

