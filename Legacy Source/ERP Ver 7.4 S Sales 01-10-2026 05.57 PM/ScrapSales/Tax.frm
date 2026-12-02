VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{7C3C09A6-5C19-11D5-879E-00C0A8562C82}#1.0#0"; "ksllist.ocx"
Begin VB.Form frmtax 
   BackColor       =   &H00C0C0C0&
   ClientHeight    =   6240
   ClientLeft      =   1110
   ClientTop       =   345
   ClientWidth     =   7080
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6240
   ScaleWidth      =   7080
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame4 
      Height          =   690
      Left            =   0
      TabIndex        =   16
      Top             =   -135
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":0000
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "Tax.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Next Record"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":0797
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "Tax.frx":0AA1
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   150
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":0E34
         Height          =   510
         Index           =   5
         Left            =   2145
         Picture         =   "Tax.frx":127E
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":15E3
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   2
         Left            =   1110
         Picture         =   "Tax.frx":18ED
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":1C89
         Height          =   510
         Index           =   1
         Left            =   585
         Picture         =   "Tax.frx":1F93
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1620
         Picture         =   "Tax.frx":230D
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Find"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":26A4
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "Tax.frx":2AEE
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":2E3E
         Height          =   510
         Index           =   11
         Left            =   5295
         Picture         =   "Tax.frx":3288
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Exit"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":361D
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "Tax.frx":3927
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":3CC9
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "Tax.frx":3FD3
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   150
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Tax.frx":434F
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "Tax.frx":4799
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   150
         Width           =   520
      End
      Begin VB.Label DATLAB 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMMM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   7725
         TabIndex        =   18
         Top             =   255
         Width           =   630
      End
      Begin VB.Label desc 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DESC"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6195
         TabIndex        =   17
         Top             =   255
         Width           =   840
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4050
      Left            =   735
      TabIndex        =   15
      Top             =   1155
      Width           =   7755
      _ExtentX        =   13679
      _ExtentY        =   7144
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "Tax.frx":4AFB
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "grdDataGrid"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin MSDataGridLib.DataGrid grdDataGrid 
         Height          =   3465
         Left            =   225
         TabIndex        =   11
         Top             =   315
         Width           =   7260
         _ExtentX        =   12806
         _ExtentY        =   6112
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   8388608
         HeadLines       =   1
         RowHeight       =   18
         TabAction       =   2
         WrapCellPointer =   -1  'True
         AllowAddNew     =   -1  'True
         AllowDelete     =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   9.75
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
   End
   Begin MSComctlLib.StatusBar Stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   14
      Top             =   5940
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Text            =   "KSL"
            TextSave        =   "KSL"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   9102
            MinWidth        =   9102
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            TextSave        =   "13/11/2003"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            TextSave        =   "10:59 PM"
         EndProperty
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
   End
   Begin VB.Frame Frame3 
      Height          =   4785
      Left            =   495
      TabIndex        =   12
      Top             =   1155
      Visible         =   0   'False
      Width           =   8370
      Begin VB.CommandButton Command3 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "Tax.frx":4B17
         Height          =   615
         Left            =   2595
         Picture         =   "Tax.frx":4EFD
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   3915
         Width           =   1185
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Cancel"
         DownPicture     =   "Tax.frx":52C3
         Height          =   615
         Left            =   4365
         Picture         =   "Tax.frx":56A5
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   3930
         Width           =   1185
      End
      Begin KSLLISTOCX.KslList KslList1 
         Height          =   3285
         Left            =   585
         TabIndex        =   21
         Top             =   540
         Width           =   7305
         _ExtentX        =   12885
         _ExtentY        =   5794
         ForeColor       =   -2147483635
      End
      Begin VB.Label listlb 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Caption"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   315
         Left            =   0
         TabIndex        =   22
         Top             =   135
         Width           =   8340
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tax"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   345
      Left            =   795
      TabIndex        =   13
      Top             =   705
      Width           =   480
   End
End
Attribute VB_Name = "frmtax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim db As Connection
Dim Opt As String
Dim st As String, st1 As String, st2 As String, st3 As String

Private Sub BUTTON_Click(Index As Integer)
Select Case Index
Case 0
    Opt = "add"
    desc.Caption = "Addition"
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open "select TAX_CODE ""Code"",TAX_DESC ""Description"",TAX_ABBR ""Abbreviation"",TAX_PER ""Tax %"",TAX_SCPER ""Sur.Chg. %"",TAX_ACODE ""Acc.Code"",TAX_SCACODE ""Sur.Acc.Code"",CHEKINS ""CheckIns"",FORM_TYPE ""Form Type"",SAL_TYPE ""Sal Type"" from IG_TAX where 1=2 Order by TAX_CODE", db, adOpenStatic, adLockBatchOptimistic
    Set grdDataGrid.DataSource = adoPrimaryRS
    db.BeginTrans
    adoPrimaryRS.AddNew
    grdDataGrid.AllowAddNew = True
    grdDataGrid.AllowUpdate = True
'Calling adddelmod procedure
    Call adddelmod(BUTTON)
    Call numformat(0)
    st = "b"
    st1 = "b"
    st2 = "b"
    st3 = "b"
'    lblStatus.Caption = "Tax Code should be of three characters in length"
    grdDataGrid.row = 0
    grdDataGrid.COL = 0
    grdDataGrid.Columns(2).Width = 1220
    grdDataGrid.Columns(4).Width = 1205
    grdDataGrid.Columns(2).Width = 1625
    grdDataGrid.SetFocus

Case 1
    If Record_Exists("ig_TAX", "No Tax Defined") = False Then Exit Sub
    Opt = "mod"
    Screen.MousePointer = 11
    desc.Caption = "Modification"
'    lblStatus.Visible = False
    db.BeginTrans
    Frame3.Visible = True
    Frame3.ZOrder
    SSTab1.Visible = False
    grdDataGrid.Visible = False
    listlb.Caption = "Tax Listing"
    KslList1.conn = connectstring
    KslList1.Table = "ig_tax"
    KslList1.listfield1 = "tax_code"
    KslList1.listfield2 = "tax_desc"
    KslList1.SetFocus
    grdDataGrid.AllowUpdate = True
'calling addmoddel procedure from module
Call adddelmod(BUTTON)
Screen.MousePointer = 0
BUTTON(9).Enabled = False

Case 2
    'Deletion
    If Record_Exists("ig_TAX", "No Tax Defined") = False Then Exit Sub
    Opt = "del"
    Screen.MousePointer = 11
    desc.Caption = "Deletion"
'    lblStatus.Visible = False
    Frame3.Visible = True
    Frame3.ZOrder
    SSTab1.Visible = False
    grdDataGrid.Visible = False
    listlb.Caption = "Tax Listing"
    KslList1.conn = connectstring
    KslList1.Table = "ig_tax"
    KslList1.listfield1 = "tax_code"
    KslList1.listfield2 = "tax_desc"
    KslList1.SetFocus
    grdDataGrid.AllowUpdate = False
    db.BeginTrans
    'calling addmoddel procedure from module
    Call adddelmod(BUTTON)
    BUTTON(9).Enabled = False
    Screen.MousePointer = 0

Case 3
'    desc.Caption = "Listing"
''    'list
'desc.Caption = "Listing"
'
'        Set cn = New Connection
'        Set dv1 = New DataEnvironment1
'        dv1.Connection1.Open "PROVIDER=MSDataShape;Data PROVIDER=MSDASQL;" & connectstring
'        If cn.State = 1 Then
'            cn.Close
'        End If
'        cn.Open "PROVIDER=MSDataShape;" & connectstring
'        If dv1.rsCommand1.State = adStateOpen Then
'          dv1.rsCommand1.Close
'        End If
'        dv1.rsCommand1.Open "select * from ig_tax order by tax_code", DB
'        Set Reptax.DataSource = dv1
'        desc.Caption = "Query"
'        Reptax.Show
'    Dim f As New Reptax
'    Dim dv1 As New DataEnvironment1
'    Dim cn As Connection
'    Set dv1 = New DataEnvironment1
'    Set cn = dv1.Connections("connection1")
'    If cn.State = 1 Then
'    cn.Close
'    End If
'    cn.Open connectstring
'    dv1.rsCommand4.Open "SELECT * FROM IG_TAX", db, adOpenKeyset, adLockBatchOptimistic
'
''    REPINDEX = 4
'    f.Show
Case 5
     'first
     desc.Caption = "Query"
'     lblStatus.Visible = True
     On Error GoTo GoFirstError
     adoPrimaryRS.MoveFirst
'     lblStatus.Caption = "First Record"
     'calling fir procedure from module
    ' Call navi(BUTTON)
     Call FIR(BUTTON)
     Exit Sub
GoFirstError:
   'MsgBox err.Description

Case 6
     'next
      desc.Caption = "Query"
'      lblStatus.Visible = True
      On Error GoTo GoNextError
      If Not adoPrimaryRS.EOF Then
        adoPrimaryRS.MoveNext
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
      End If
      If adoPrimaryRS.EOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        BUTTON(6).Enabled = False
        BUTTON(8).Enabled = False
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        'Call NEX(BUTTON)
        'moved off the end so go back
        adoPrimaryRS.MoveLast
'        lblStatus.Caption = "Last Record"
      End If
      'show the current record
     ' Call navi(BUTTON)

      Exit Sub
GoNextError:
  'MsgBox err.Description
Case 7
    'Previous
     desc.Caption = "Query"
'     lblStatus.Visible = True
     On Error GoTo GoPrevError
     If Not adoPrimaryRS.BOF Then
        adoPrimaryRS.MovePrevious
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
    End If
    If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        'moved off the end so go back
        BUTTON(5).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
        'Call PREV(BUTTON)
        adoPrimaryRS.MoveFirst
'        lblStatus.Caption = "First Record"
    End If
    'show the current record
    'Call navi(BUTTON)

    Exit Sub

GoPrevError:
  'MsgBox err.Description

Case 8
     'last
     desc.Caption = "Query"
'     lblStatus.Visible = True
     On Error GoTo GoLastError
     adoPrimaryRS.MoveLast
'     lblStatus.Caption = "Last Record"
    'calling las procedure from module
   '  Call navi(BUTTON)
     Call las(BUTTON)
     Exit Sub

GoLastError:
 ' MsgBox err.Description

Case 9
     'Save
     desc.Caption = "Query" 'After this mode QUERY WILL BE INVOKED
     Screen.MousePointer = 11
'     lblStatus.Visible = True
     If Opt = "add" Then
        On Error GoTo deler
        adoPrimaryRS.MoveLast
        If UCase(Mid$(grdDataGrid.Columns(0), 1, 1)) <> "T" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "C" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "E" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "N" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "X" Then
          MsgBox " ENTER FIRST CHARACTER AS " & Chr(13) & " T - WITHIN STATE(TNGST) " & Chr(13) & " C - INTERSTATE(CST)  " & Chr(13) & " E - EXPORT ", vbOKOnly, head + "Insertion Message"
          st3 = "A"
          Screen.MousePointer = 0
          Exit Sub
          Else
        adoPrimaryRS.UpdateBatch adAffectAllChapters
        db.CommitTrans
        MsgBox "Record saved", vbInformation, head
        Screen.MousePointer = 0
       End If
    End If
    If Opt = "mod" Then
        db.CommitTrans
        grdDataGrid.AllowUpdate = True
        adoPrimaryRS.UpdateBatch adAffectAllChapters
        MsgBox "Record saved", vbInformation, head
    End If
    If Opt = "del" Then
    On Error GoTo deler
     msg = MsgBox("Do want to Delete ?", vbOKCancel + vbQuestion, head + "Delete confirmation")
          If msg = vbOK Then
        db.Execute ("delete from IG_TAX where TAX_CODE=" + "'" + grdDataGrid.Columns(0) + "'")
        db.CommitTrans
'        MsgBox "Sucessfully deleted", vbOKOnly, head + "Deletion Message"
          Else
          Opt = ""
          Call query_mode
          'Call NEWFORM(BUTTON)
          db.CommitTrans

         Exit Sub
         End If
    End If
    'Return to query mode
   Opt = ""
          Call query_mode
'          Call NEWFORM(BUTTON)
Case 10
    desc.Caption = "Query"
    Screen.MousePointer = 11
'    lblStatus.Visible = True
    'CANCEL
    Select Case Opt
    Case "mod"
        db.RollbackTrans
    Case "add"
        db.RollbackTrans
    Case "del"
        db.RollbackTrans
    End Select
    Frame3.Visible = False
    SSTab1.Visible = True
    grdDataGrid.Visible = True
    If Opt <> "qry" Then
        Opt = "qry"
        Call query_mode
    End If
    'calling cancl procedure from module
    'Call cancl(BUTTON)
'    BUTTON(0).Enabled = False  'ADD
    Screen.MousePointer = 0
Case 11
    'EXIT
    Unload Me
End Select
Exit Sub
deler:
    'MsgBox err.Number
    If err = -2147467259 Then
        MsgBox "This Tax code cannot be delete", vbInformation, head
    Else
        If Mid$(err.Description, InStr(err.Description, "ORA-") + 4, 5) = "00001" Then
            MsgBox "This Tax Code already exists", vbInformation, head
            st = "B"
        End If
    End If
    If err = -2147217900 Then
        MsgBox "This Tax code cannot be delete", vbInformation, head
    End If
    Screen.MousePointer = 0
 End Sub

Private Sub Command1_Click()
Frame3.Visible = False
SSTab1.Visible = True
grdDataGrid.Visible = True
BUTTON(9).Enabled = True
db.RollbackTrans
Call query_mode
End Sub

Private Sub Command3_Click()
  SSTab1.Visible = True
  grdDataGrid.Visible = True
  BUTTON(9).Enabled = True
  Set adoPrimaryRS = New Recordset
  adoPrimaryRS.Open "select TAX_CODE ""Code"",TAX_DESC ""Description"",TAX_ABBR ""Abbreviation"",TAX_PER ""Tax %"",TAX_SCPER ""Sur.Chg. %"",TAX_ACODE ""Tax FA Code"",TAX_SCACODE ""Sur.Chg. FA Code"",TAX_SCACODE ""Add. Sur.Chg. FA Code"" from IG_TAX where TAX_CODE= '" & KslList1.code & "'", db, adOpenStatic, adLockBatchOptimistic
  Set grdDataGrid.DataSource = adoPrimaryRS
  grdDataGrid.AllowAddNew = False
  grdDataGrid.Columns(0).Locked = True
  grdDataGrid.Columns(6).Locked = True
  grdDataGrid.Columns(7).Locked = True
'  grdDataGrid.Columns(8).Locked = True
'  grdDataGrid.Columns(9).Locked = True
  grdDataGrid.Columns(0).Width = 616
  grdDataGrid.Columns(1).Width = 2025
  grdDataGrid.Columns(2).Width = 1155
  grdDataGrid.Columns(3).Width = 646
  grdDataGrid.Columns(4).Width = 1066
  grdDataGrid.Columns(5).Width = 1545
  grdDataGrid.Columns(6).Width = 1426
  grdDataGrid.Columns(7).Width = 1245
'  grdDataGrid.Columns(8).Width = 1665
'  grdDataGrid.Columns(9).Width = 2205
   Call numformat(0)
  Frame3.Visible = False
End Sub



Private Sub Form_Load()
  Set db = New Connection
  db.CursorLocation = adUseClient
  On Error Resume Next
  db.Open connectstring
  Call query_mode
  stbar.Panels(1).Text = head
  grdDataGrid.Columns(0).Width = 616
  grdDataGrid.Columns(1).Width = 2025
  grdDataGrid.Columns(2).Width = 1155
  grdDataGrid.Columns(3).Width = 646
  grdDataGrid.Columns(4).Width = 1066
  grdDataGrid.Columns(5).Width = 1545
  grdDataGrid.Columns(6).Width = 1426
  grdDataGrid.Columns(7).Width = 1245
  grdDataGrid.Columns(8).Width = 1665
  grdDataGrid.Columns(9).Width = 2205
  grdDataGrid.Caption = "Tax"
 End Sub

Private Sub Form_Resize()
  On Error Resume Next
  'This will resize the grid when the form is resized
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
 End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  'This will display the current record position for this recordset
  If Opt <> "ADD" Then
  stbar.Panels(2).Text = "Record: " & CStr(adoPrimaryRS.AbsolutePosition)
  End If
End Sub
Private Sub grddatagrid_AfterColUpdate(ByVal ColIndex As Integer)
If ColIndex = 0 Then
        If grdDataGrid.Columns(0).Text = Empty Or grdDataGrid.Columns(0).Text = "" Then
            MsgBox "Tax Code Code cannot be empty", vbInformation, head
        Else
            grdDataGrid.Columns(0).Text = UCase(grdDataGrid.Columns(0).Text)
            Set rs = New Recordset
            rs.Open "select 'X'  from IG_TAX where TAX_CODE ='" & grdDataGrid.Columns(0).Text & "'", db, adOpenStatic, adLockBatchOptimistic
            If Not rs.BOF Then
                MsgBox "Tax Code should not repeat", vbInformation, head
                grdDataGrid.Columns(0).Text = "  "
                st = "A"
                Exit Sub
            End If
        End If
    End If
    If ColIndex = 1 Then
       If grdDataGrid.Columns(1).Text <> Empty Then
           grdDataGrid.Columns(1).Text = UCase(grdDataGrid.Columns(1).Text)
       End If
    End If
    If ColIndex = 2 Then
       If grdDataGrid.Columns(2).Text <> Empty Then
           grdDataGrid.Columns(2).Text = UCase(grdDataGrid.Columns(2).Text)
       End If
    End If
    If ColIndex = 5 Then
       If grdDataGrid.Columns(5).Text <> Empty Then
           grdDataGrid.Columns(5).Text = UCase(grdDataGrid.Columns(5).Text)
       End If
    End If
     If ColIndex = 6 Then
       If grdDataGrid.Columns(6).Text <> Empty Then
           grdDataGrid.Columns(6).Text = UCase(grdDataGrid.Columns(6).Text)
       End If
    End If
     If ColIndex = 7 Then
       If grdDataGrid.Columns(7).Text <> Empty Then
           grdDataGrid.Columns(7).Text = UCase(grdDataGrid.Columns(7).Text)
       End If
    End If
     If ColIndex = 8 Then
       If grdDataGrid.Columns(8).Text <> Empty Then
           grdDataGrid.Columns(8).Text = UCase(grdDataGrid.Columns(8).Text)
       End If
    End If
     If ColIndex = 9 Then
       If grdDataGrid.Columns(9).Text <> Empty Then
           grdDataGrid.Columns(9).Text = UCase(grdDataGrid.Columns(9).Text)
       End If
    End If

    If ColIndex = 0 Then
        If grdDataGrid.Columns(0).Text = Empty Or grdDataGrid.Columns(0).Text = "" Then
            MsgBox "Tax Code cannot be empty", vbInformation, head
        Else
            grdDataGrid.Columns(0).Text = UCase(grdDataGrid.Columns(0).Text)
        End If
        If Opt = "add" Then
        If UCase(Mid$(grdDataGrid.Columns(0), 1, 1)) <> "T" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "C" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "E" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "N" And Mid$(grdDataGrid.Columns(0), 1, 1) <> "X" Then
          MsgBox " ENTER FIRST CHARACTER AS " & Chr(13) & " T - WITHIN STATE(TNGST) " & Chr(13) & " C - INTERSTATE(CST)  " & Chr(13) & " E - EXPORT " & Chr(13) & " N - NIL " & Chr(13) & " X - EXTRA ", vbInformation, head
          st3 = "A"
          grdDataGrid.COL = 0
        Else
            st3 = "B"
        End If
        End If
    End If
End Sub
Private Sub grdDataGrid_Error(ByVal DataError As Integer, Response As Integer)
If DataError = 7007 Then
    If grdDataGrid.COL = 0 Then
        MsgBox "Tax Code should not have more than three characters", vbInformation, head
        st = "A"
    ElseIf grdDataGrid.COL = 1 Then
        MsgBox "Tax Description should not exceed twenty five characters", vbInformation, head
        st2 = "A"
    ElseIf grdDataGrid.COL = 2 Then
        MsgBox "Tax Abbreivation should not exceed five characters", vbInformation, head
        st3 = "A"
    ElseIf grdDataGrid.COL = 3 Then
        MsgBox "Tax Percentage should not exceed five digits", vbInformation, head
        st4 = "A"
    ElseIf grdDataGrid.COL = 4 Then
        MsgBox "Tax Sur.Charge Percentage should not exceed five digits", vbInformation, head
        ST5 = "A"
    ElseIf grdDataGrid.COL = 5 Then
        MsgBox "Account Code should not exceed six characters", vbInformation, head
        ST6 = "A"
    ElseIf grdDataGrid.COL = 6 Then
        MsgBox "Sur.Charge account code should not exceed six characters", vbInformation, head
        st7 = "A"
    ElseIf grdDataGrid.COL = 7 Then
        MsgBox "Chekins should not exceed 100 characters", vbInformation, head
        st8 = "A"
    ElseIf grdDataGrid.COL = 8 Then
        MsgBox "Form Type should not exceed four characters", vbInformation, head
        st9 = "A"
    ElseIf grdDataGrid.COL = 9 Then
        MsgBox "Sal Type should not exceed 1 characters", vbInformation, head
        st10 = "A"
    End If

ElseIf DataError = 13 Then
    MsgBox " Numeric value expected ", vbInformation, head
    End If
Response = 0
End Sub
Private Sub grddatagrid_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyTab Then
     If grdDataGrid.Text = "" Then
        If grdDataGrid.COL = 1 Then
            MsgBox "Tax Description Cannot be empty", vbInformation, head
            st2 = "A"
         End If
        If grdDataGrid.COL = 0 Then
            MsgBox "Tax Code Cannot be empty", vbInformation, head
            grdDataGrid.SetFocus
            st = "A"
        End If
    End If
If grdDataGrid.COL = 9 Then
   adoPrimaryRS.MoveLast
End If
End If
End Sub


Public Sub query_mode()
On Error GoTo er1
Set adoPrimaryRS = New Recordset
  adoPrimaryRS.Open "select TAX_CODE ""Code"",TAX_DESC ""Description"",TAX_ABBR ""Abbreviation"",TAX_PER ""Tax %"",TAX_SCPER ""Sur.Chg. %"",TAX_ACODE ""Tax FA Code"",TAX_SCACODE ""Sur.Chg. FA Code"",CHEKINS ""Chkins"",FORM_TYPE ""Form Type"",SAL_TYPE ""Sal_type"" from IG_TAX  Order by TAX_CODE", db, adOpenStatic, adLockOptimistic
  grdDataGrid.AllowAddNew = False
  grdDataGrid.AllowUpdate = False
  Set grdDataGrid.DataSource = adoPrimaryRS
  desc.Caption = "Query"
  DATLAB.Caption = pdate  'This variable is declared as global to show the date
  'Calling newform procedure from Module to disable buttons
  'Call NEWFORM(BUTTON)
  'Call addmodel(BUTTON)
  'grdDataGrid.Columns(0).Width = 1300
  If adoPrimaryRS.BOF Then
    MsgBox "No Records Found", vbInformation, head
  End If
  grdDataGrid.AllowAddNew = False
  grdDataGrid.AllowUpdate = False
  Screen.MousePointer = 0
  grdDataGrid.Columns(0).Width = 616
  grdDataGrid.Columns(1).Width = 2025
  grdDataGrid.Columns(2).Width = 1155
  grdDataGrid.Columns(3).Width = 646
  grdDataGrid.Columns(4).Width = 1066
  grdDataGrid.Columns(5).Width = 1545
  grdDataGrid.Columns(6).Width = 1426
  grdDataGrid.Columns(7).Width = 1245
  grdDataGrid.Columns(8).Width = 1665
  grdDataGrid.Columns(9).Width = 2205
  Call numformat(1)

  Exit Sub
er1:
If err = 3021 Then
    MsgBox "No Records Exist", vbInformation, head
End If
If err = -2147467259 Then
    MsgBox "Connection  could  not  be  established " & Chr(13) & " Log out and  try  after some  time ", vbInformation, head + "Connection Message"
End If
End Sub

Private Sub GRDDATAGRID_KeyPress(KeyAscii As Integer)
If Opt = "add" Or Opt = "mod" Then
Select Case grdDataGrid.COL
 Case 0
    If KeyAscii <> 9 Then
        ToAlphaNumber grdDataGrid, 3, KeyAscii
    End If
 Case 1
    If KeyAscii <> 9 Then
        ToAlphaNumber grdDataGrid, 25, KeyAscii
    End If
Case 2
    If KeyAscii <> 9 Then
        ToAlphaNumber grdDataGrid, 5, KeyAscii
    End If
Case 3
    If (KeyAscii >= 65 And KeyAscii <= 90) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
        Beep
    ElseIf (KeyAscii >= 97 And KeyAscii <= 122) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
       Beep
    ElseIf Len(grdDataGrid) = 4 And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    grdDataGrid.SetFocus
    Beep
    End If
    If KeyAscii <> 9 Then
        ToNum grdDataGrid, 5, KeyAscii
    End If
    Case 4
    If (KeyAscii >= 65 And KeyAscii <= 90) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
        Beep
    ElseIf (KeyAscii >= 97 And KeyAscii <= 122) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
       Beep
    ElseIf Len(grdDataGrid) = 4 And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    grdDataGrid.SetFocus
    Beep
    grdDataGrid.COL = 4
    grdDataGrid.SetFocus
    Exit Sub
     End If
     If KeyAscii <> 9 Then
        ToNum grdDataGrid, 5, KeyAscii
    End If
    Case 5
    If (KeyAscii >= 65 And KeyAscii <= 90) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
        Beep
    ElseIf (KeyAscii >= 97 And KeyAscii <= 122) Then
        MsgBox "Enter Number Only", vbInformation, head
        KeyAscii = 0
       Beep
    ElseIf Len(grdDataGrid) = 4 And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    grdDataGrid.SetFocus
    Beep
    grdDataGrid.COL = 5
    grdDataGrid.SetFocus
    End If

If KeyAscii <> 9 Then
        ToNum grdDataGrid, 5, KeyAscii
    End If

End Select
End If
End Sub

Private Sub GRDDATAGRID_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

If Opt = "add" Then
    If st3 = "A" Then
        grdDataGrid.COL = 0
        Exit Sub
    End If
    If st = "A" Or st1 = "A" Then
        grdDataGrid.COL = 0
        st = "B"
    End If
    If st3 = "A" Then
        grdDataGrid.COL = 0
    End If
    If st2 = "A" Then
        grdDataGrid.COL = 1
        st2 = "B"
    End If
'    If grdDataGrid.Col = 0 And grdDataGrid.Columns(0).Text = "" Then
''    lblStatus.Visible = True
'    End If
     If grdDataGrid.row >= 0 And grdDataGrid.COL = 1 Then
        ln = Len(grdDataGrid.Columns(0).Text)
        For i = 1 To ln
                t = Asc(Mid$(grdDataGrid.Columns(0).Text, i, 1))
                If Not ((t >= 65 And t <= 90) Or (t >= 97 And t <= 122) Or (t >= 48 And t <= 57)) Then
                    grdDataGrid.COL = 0
                    Exit Sub
                End If
                Next i
                st = "B"
                End If
'        If OPT = "add" And grdDataGrid.Col = 1 And grdDataGrid.Columns(0) <> "" Then
''            lblStatus.Visible = False
'        End If
   End If
'   If LastRow = 2 Then
'   adoPrimaryRS.MoveNext
'   End If
End Sub

Public Sub numformat(l As Integer)
grdDataGrid.Columns(3).NumberFormat = "##0.00"
grdDataGrid.Columns(4).NumberFormat = "##0.00"
grdDataGrid.Columns(5).NumberFormat = "##0.00"
If l = 1 Then
    grdDataGrid.Columns(6).NumberFormat = "##0.00"
    grdDataGrid.Columns(7).NumberFormat = "##0.00"
    grdDataGrid.Columns(8).NumberFormat = "##0.00"
End If
End Sub
