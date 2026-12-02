VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form passthru 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Welcome to Scrap Invoicing System"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   8460
   ControlBox      =   0   'False
   FillColor       =   &H00404040&
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "passthru.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   8460
   StartUpPosition =   2  'CenterScreen
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   330
      Top             =   1995
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.ComboBox cboCmpny 
      CausesValidation=   0   'False
      ForeColor       =   &H8000000D&
      Height          =   360
      Left            =   2745
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   420
      Width           =   5610
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      Height          =   330
      Left            =   6840
      TabIndex        =   5
      Top             =   1620
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text2 
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   2745
      TabIndex        =   3
      Top             =   1215
      Width           =   5610
   End
   Begin VB.TextBox Text4 
      ForeColor       =   &H00000000&
      Height          =   360
      IMEMode         =   3  'DISABLE
      Left            =   2745
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   1620
      Width           =   1890
   End
   Begin VB.ComboBox Combo1 
      CausesValidation=   0   'False
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   2745
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   5610
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000004&
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      CausesValidation=   0   'False
      Height          =   375
      Left            =   4380
      MaskColor       =   &H8000000F&
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Exit"
      Top             =   2145
      Width           =   1050
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000004&
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2520
      MaskColor       =   &H8000000F&
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Launch the Application"
      Top             =   2130
      Width           =   1050
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   330
      Left            =   6840
      TabIndex        =   11
      Top             =   1620
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   194969601
      CurrentDate     =   37147
   End
   Begin VB.Label lblCmpny 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Company:"
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1410
      TabIndex        =   13
      Top             =   450
      Width           =   1155
   End
   Begin VB.Image Image2 
      Height          =   900
      Left            =   315
      Picture         =   "passthru.frx":000C
      Top             =   135
      Width           =   780
   End
   Begin VB.Label Label3 
      Caption         =   "Select a Division then Type a User Name and Password to Log on. "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   1425
      TabIndex        =   10
      Top             =   90
      Width           =   7095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Division:"
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1410
      TabIndex        =   0
      Top             =   885
      Width           =   1245
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&User Name:"
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1410
      TabIndex        =   2
      Top             =   1245
      Width           =   1080
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Password:"
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1410
      TabIndex        =   8
      Top             =   1665
      Width           =   945
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "&Transaction Date:"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   5010
      TabIndex        =   9
      Top             =   1665
      Width           =   1665
   End
End
Attribute VB_Name = "passthru"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim DB As Connection
Dim cnt As Integer
Dim temp As Integer
Dim rsSel As New ADODB.Recordset
Dim Password_Policy_Flag As String

Private Sub cboCmpny_Click()

Set adoPrimaryRS = New Recordset
    
    gl_Database = Trim(cboCmpny.Text)
    
    If gl_Driver = "Sql Server" Then
        connectstring = "driver={" & gl_Driver & "};server=" & gl_Server & ";uid=" & gl_userId & ";pwd=" & gl_Passwd & "; database=" & gl_Database & ""
    ElseIf gl_Server = "Microsoft ODBC for Oracle" Then
        connectstring = "driver={" & gl_Driver & "};server=" & gl_Server & ";uid=" & gl_userId & ";pwd=" & gl_Passwd & ";BUFFERSIZE=2097152;"
    End If
    
    DB.Close
    DB.Open connectstring
    adoPrimaryRS.Open "select divcode,divname from pp_DIVMAS Order by divcode", DB, adLockReadOnly
    
    Combo1.clear
    
    Do While Not adoPrimaryRS.EOF
        Combo1.AddItem adoPrimaryRS(0) + "  " + adoPrimaryRS(1)
        adoPrimaryRS.MoveNext
    Loop
    Combo1.ListIndex = gl_Divlst
            On Error Resume Next
    Set rstcomp = New ADODB.Recordset
    rstcomp.Open "SELECT isnull(Password_Policy_Flag,'N') FROM PP_DIVMAS WHERE DIVCODE='" & Mid$(Combo1.Text, 1, 2) & "'", DB, adOpenForwardOnly, adLockReadOnly
    If Not rstcomp.EOF Then
        Password_Policy_Flag = rstcomp(0)
    End If
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Text2.SetFocus
End Sub

Private Sub Combo1_Validate(Cancel As Boolean)
Text1.Text = ""
Text2.Text = ""
Text4.Text = ""
End Sub

Private Sub Command1_Click()

If IsDate(MaskEdBox2.Text) Then

    ddate = Format(Date, "DD/MM/YYYY")
    DTPicker2.MinDate = fnyfdate(DTPicker2.value)
    
    If CDate(MaskEdBox2.Text) > DTPicker2.MaxDate Then
        MsgBox "A Future Date Is Not Allowed ", vbInformation, head
        MaskEdBox2.SetFocus
    ElseIf CDate(MaskEdBox2.Text) < DTPicker2.MinDate Then
        MsgBox "Processing date cannot be less than Year first date", vbInformation, head
    End If
Else
    MsgBox "Sorry, It is not a valid date", vbInformation, head
    MaskEdBox2.SetFocus
End If

Dim s, c As String
Dim rs1 As Recordset
Dim l As Integer
GSERVER = gl_Server
 GSTRDBNAME = gl_Database
 DBUser = gl_userId
 DBPWD = gl_Passwd

If Combo1.Text = "" Then
    MsgBox "Division Code Cannot Be Empty", vbInformation, head
    Exit Sub
End If
      Password_Policy_Flag = "N"
    On Error Resume Next
    Set rstcomppwd = New ADODB.Recordset
    rstcomppwd.Open "SELECT isnull(Password_Policy_Flag,'N') FROM PP_DIVMAS WHERE DIVCODE='" & Mid$(Combo1.Text, 1, 2) & "'", DB, adOpenForwardOnly, adLockReadOnly
    If Not rstcomppwd.EOF Then
        Password_Policy_Flag = rstcomppwd(0)
    End If

''======================================================================================
 '''==================== LICESED DIVCODE VALIDATION =====================================
 Divcode = Mid$(Combo1.Text, 1, 2)
 Dim rstcomp As New ADODB.Recordset
 Set rstcomp = New ADODB.Recordset
 rstcomp.Open "SELECT isnull(LIC_DIVNAME,'') FROM PP_DIVMAS WHERE isnull(LIC_DIVNAME,'')<>'' and DIVCODE='" & Mid$(Combo1.Text, 1, 2) & "'", DB, adOpenForwardOnly, adLockReadOnly
 If Not rstcomp.EOF Then
     strcom = gEncriptCompanyname(Trim(Mid$(Combo1.Text, 3)))
     If strcom <> Trim(rstcomp(0)) Then
         MsgBox Trim(Mid$(Combo1.Text, 3)) & " Not Licensed Division Name." & vbCrLf & "Please Contact System Admin.", vbCritical, head
         Exit Sub
     End If
 Else
     MsgBox Trim(Mid$(Combo1.Text, 3)) & " Not Licensed Division Name." & vbCrLf & "Please Contact System Admin.", vbCritical, head
     Exit Sub
 End If
'''==================== LICESED DIVCODE VALIDATION =====================================
''======================================================================================

gl_Cmpnylst = cboCmpny.ListIndex
gl_Divlst = Combo1.ListIndex

If Password_Policy_Flag = "N" Then
Text4.Text = UCase(Text4.Text)
End If
cnt = cnt + 1

If cnt <= 3 Then

    s = ""
    l = Len(Text4.Text)
    Dim I As Integer
    
    For I = 1 To l
        Set rs1 = New Recordset
        c = (Asc(Mid$(UCase(Text4.Text), I, 1)) + 30) * 2
        rs1.Open "select char(" & c & ") ", DB
        s = s & rs1(0)
    Next
End If

Set adoPrimaryRS = New Recordset
adoPrimaryRS.Open "select password from pp_passwd where divcode='" + Mid$(Combo1.Text, 1, 2) + "' and user_NAME='" + Text2.Text + "' AND MODULE=15", DB
If adoPrimaryRS.RecordCount = 0 Then
   MsgBox "Incorrect UserName/Password", vbInformation, head
   Exit Sub
End If
   
On Error GoTo go3021error

If cnt <= 3 And s = adoPrimaryRS(0) Then

   
    pdate = Format(MaskEdBox2.Text, "dd/mm/yyyy")
    yopym = fnyopym(pdate)
    ylastym = fnylastym(pdate)
    yfdate = fnyfdate(pdate)
    yldate = fnyldate(pdate)
    mfdate = fnmfdate(Format(pdate, "DD/MM/YY"))
    mldate = fnmldate(pdate)
    yearmonth = Mid$(pdate, 7, 4) & Mid$(pdate, 4, 2)
    Divcode = Mid$(Combo1.Text, 1, 2)
    divname = Mid$(Combo1.Text, InStr(Combo1.Text, " "))
    Dim divrs As Recordset
    Set divrs = New Recordset
    divrs.Open "select isnull(abbr,''),cust_id,isnull(cust_id1,'')cust_id1 from pp_divmas where divcode ='" & Divcode & "'", DB
    DivAbbr = divrs(0)
    CustId = divrs(1)
    CustId1 = divrs("cust_id1")
    divrs.Close
    CustLen = 7
    Screen.MousePointer = 11
    Set Rs = New Recordset
    Rs.Open "SELECT YEAR_CODE FROM IG_TRANYEAR WHERE '" & Format(pdate, "YYYY/MM/DD") & "' BETWEEN START_DATE AND END_DATE AND DIVCODE='" & Divcode & "'", DB, adOpenStatic
    If Rs.RecordCount > 0 Then
        YearNo = Rs(0)
    Else
     MsgBox "Please Define Year Number for this Processing Date", vbInformation, head
     'MsgBox "After Defining the Transaction Year Logon Again!!", vbInformation, head
     trnyearflg = "Y"
     Tranyear.Show
    End If
    
    Set divrs = New Recordset
    divrs.Open "select isnull(a.abbr,''),divtype,a.compcode,compname from pp_divmas a,compmas b where a.compcode = b.compcode and divcode ='" & Divcode & "'", DB
    CompCode = divrs(2)
    CompName = divrs(3)

    
     ''==============================================================================================
    ''=================================== User Restriction  Start ==================================
        
    LocalHost = Winsock1.LocalHostName
    LocalIP = Winsock1.LocalIP
    LocalIPAdd = Winsock1.LocalIP
    TLocalIPAdd = StrReverse(Mid(StrReverse(Winsock1.LocalIP), 1, InStr(1, StrReverse(Winsock1.LocalIP), ".") - 1))
    
    GSTRDBNAME = DB.DefaultDatabase
    
    Dim Chkrs1 As New Recordset, CheckRs2, CChkrs As New Recordset
    
    Set Rs = New Recordset
    Rs.Open " SELECT DB_NAME(DBID)DBNAME,HOSTNAME From master.dbo.sysprocesses Where spid >= 50 AND dbid = DB_ID('" & GSTRDBNAME & "') GROUP BY DB_NAME(DBID),HOSTNAME ", DB
    If Not Rs.EOF Then
        DB.Execute ("Delete from Systemuser where  Hostname ='" & LocalHost & "' and CmpCode ='" & CompCode & "' and Divcode ='" & Divcode & "' and Module = " & ModuleNo & " ")
        DB.Execute (" INSERT INTO Systemuser(CmpCode,DIVCODE,DBNAME,HOSTNAME,module) VALUES ('" & CompCode & "','" & Divcode & "','" & Rs!dbname & "','" & LocalHost & "'," & ModuleNo & " )")
    End If
    
    Set Chkrs2 = New Recordset
    Set CChkrs = New Recordset
    
    'SS = gEncriptUsercountComp(10)
    
    If UCase(CustId) = "SARANYA" Then
        SS = gEncriptUsercountComp(25)
    ElseIf UCase(CustId) = "SHRIGIRI" Then
        SS = gEncriptUsercountComp(20)
    ElseIf UCase(CustId) = "SUBAM" Then
        SS = gEncriptUsercountComp(30)
    Else
        SS = gEncriptUsercountComp(10)
    End If
    
    CChkrs.Open "Select UserCount from CompMas ", DB, adOpenStatic, adLockBatchOptimistic
    If Not CChkrs.EOF Then
        If IsNull(CChkrs(0)) = True Or CChkrs(0) = "" Then
            TotCmpUsers = 0
        Else
            TotCmpUsers = gDecriptUsercountComp(CChkrs(0))
        End If
    End If
    If TotCmpUsers > 0 Then
        Set Chkrs1 = New Recordset
        Chkrs1.Open "Select Count(*) from Systemuser where CmpCode ='" & CompCode & "'", DB, adOpenStatic, adLockBatchOptimistic
        If Not Chkrs1.EOF Then
            CurrUsers = Chkrs1(0)
        End If
    End If
    
    If TotCmpUsers > 0 Then
        If CurrUsers > TotCmpUsers Then
            MsgBox "Access Denied !!! Please Contact System Administrator", vbInformation, head
            Call Command2_Click
        End If
    End If
    ''=================================== User Restriction =========================================
    ''==============================================================================================
         DB.Execute ("update User_log set logouttime=getdate() where moduleno='" & ModuleNo & "' and logouttime is null and divcode='" & Divcode & "' and ipaddress='" & LocalIPAdd & "' and hostname='" & LocalHost & "'")
     DB.Execute ("insert into User_log (UserID,UserName,divcode,Moduleno,logintime,ipaddress,hostname,ExeDate) values ('" & usrid & "','" & Text2.Text & "','" & Divcode & "'," & ModuleNo & ",getdate(),'" & LocalIPAdd & "','" & LocalHost & "','2025-03-04 03:59' )")

    
    MDIInvg.Show
    MDIInvg.WindowState = vbMaximized
    
    '04/07/12
'''    If CustId = "COTTON" Then
'''        MDIInvg.mnuinvapp.Visible = False
'''        MDIInvg.Show
'''    Else
'''        MDIInvg.Show
'''    End If
    
    Unload Me
    Screen.MousePointer = 0
    Exit Sub
End If
 
If cnt < 3 And s <> adoPrimaryRS(0) Then

    If s = Empty Then
        MsgBox "Sorry, You Must Enter A Password", vbInformation, head
        Text4.SetFocus
        Exit Sub
    End If
    
    MsgBox "Incorrect Password", vbInformation, head
    Text4.Text = ""
    Text4.SetFocus
    Exit Sub
End If

If cnt = 3 And s <> adoPrimaryRS(0) Then
    MsgBox "Sorry, Access Denied", vbInformation, head
    End
End If

Exit Sub

go3021error:

If err = 3021 Then
    MsgBox "Leaving Nulls Will Not Permit Entry", vbInformation, head
End If
End Sub

Private Sub Command2_Click()
Call DelSysUser
End
End Sub

Private Sub Command2_GotFocus()
temp = 9
End Sub

Private Sub DTPicker1_CloseUp()
MaskEdBox1.Text = DTPicker1.value
End Sub

Private Sub Form_Load()
On Error Resume Next
    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open connectstring
    
   gl_Database = "master"
    
    Set DB = New Connection
    If gl_Driver = "Sql Server" Then
        connectstring = "driver={" & gl_Driver & "};server=" & gl_Server & ";uid=" & gl_userId & ";pwd=" & gl_Passwd & "; database=" & gl_Database & ""
    ElseIf gl_Server = "Microsoft ODBC for Oracle" Then
        connectstring = "driver={" & gl_Driver & "};server=" & gl_Server & ";uid=" & gl_userId & ";pwd=" & gl_Passwd & ";BUFFERSIZE=2097152;"
    End If

    DB.Open connectstring

    rsSel.Open "SELECT name FROM sys.databases WHERE name Not In ('master','tempdb','msdb','model','ReportServer','ReportServerTempDB','pubs','Northwind')", DB, adLockReadOnly
     Do While Not rsSel.EOF
        cboCmpny.AddItem rsSel("name")
        rsSel.MoveNext
    Loop
    
    If gl_db <> "" Then
        cboCmpny.Text = gl_db
    Else
        cboCmpny.ListIndex = gl_Cmpnylst
    End If
    gl_db = ""
    
    cnt = 0
    Combo1.ListIndex = 0
    
    pdate_1 = Date
    
    DTPicker2.MaxDate = CDate(pdate_1)
    DTPicker2.value = CDate(pdate_1)
    MaskEdBox2.Text = Format(pdate_1, "dd/MM/yyyy")
    
End Sub
Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  Command1.SetFocus
End If
End Sub

Private Sub MaskEdBox1_LostFocus()

If IsDate((MaskEdBox2.Text)) Then
    ddate = Date
    DTPicker2.MinDate = fnyfdate(ddate)
    If CDate(MaskEdBox2.Text) > DTPicker2.MaxDate Then
        MsgBox "A Future Date Is Not Allowed ", vbInformation, head
        MaskEdBox2.Text = Date
        MaskEdBox2.SetFocus
    End If
Else
    MsgBox "Please enter a valid date", vbInformation, head
    MaskEdBox2.SetFocus
    MaskEdBox2.Text = Date
End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
Text2.Text = ""
If KeyAscii = 13 Then
  Text4.SetFocus
End If

If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 32 Or (KeyAscii >= 48 And KeyAscii <= 58) Then Exit Sub
If KeyAscii < 65 Then
    KeyAscii = 0
    Exit Sub
End If

If KeyAscii > 124 Then
    KeyAscii = 0
    Exit Sub
End If

If KeyAscii > 65 And KeyAscii < 124 Then
    If KeyAscii >= 91 And KeyAscii <= 95 Then
        KeyAscii = 0
        Exit Sub
    End If
    If KeyAscii > 96 And KeyAscii < 124 Then KeyAscii = KeyAscii - 32
End If

End Sub

Private Sub Text1_LostFocus()

If temp <> 9 Then

    If Combo1.Text = "" Then
        MsgBox "Division Code Cannot Be Empty", vbInformation, head
        Combo1.SetFocus
        Exit Sub
    End If
    
    If Text2.Text = "" Then
        MsgBox "Please Enter User Name", vbInformation, head
        Text2.SetFocus
    Else
        Text2.Text = UCase(Text2.Text)
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select USER_NAME,ALEVEL from pp_passwd WHERE DIVCODE='" + Mid$(Combo1.Text, 1, 2) + "' AND USER_name='" + Text1.Text + "' AND MODULE=5", DB, adLockReadOnly
        On Error GoTo GONORECERROR
        Text2.Text = adoPrimaryRS(0)
        ulevel = adoPrimaryRS(1)
    End If
    
    Exit Sub

End If

GONORECERROR:

    If err = 3021 Then
        MsgBox "Not A Valid User Name", vbInformation, head
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Sub Text2_LostFocus()
If temp <> 9 Then
    If Combo1.Text = "" Then
        MsgBox "Division Code Cannot Be Empty", vbInformation, head
        Combo1.SetFocus
        Exit Sub
    End If
    Exit Sub
End If

End Sub

Private Sub Text2_Validate(Cancel As Boolean)
    If Text2.Text = "" Then
        MsgBox "Please Enter User Name", vbInformation, head
        Cancel = True
    Else
        Text2.Text = UCase(Text2.Text)
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select USER_NAME,ALEVEL,USER_ID from pp_passwd where DIVCODE='" + Mid$(Combo1.Text, 1, 2) + "' AND USER_name='" + Text2.Text + "' AND MODULE=15", DB, adLockReadOnly
        On Error GoTo GONORECERROR
        If Not adoPrimaryRS.EOF Then
        'Text2.Text = adoPrimaryRS(0)
        'Text3.Text = adoPrimaryRS(0)
        'text5.Text = adoPrimaryRS(1)
            ulevel = adoPrimaryRS(1)
            uid = adoPrimaryRS(2)
            usrid = uid
        Else
            MsgBox "Not A Valid User Name", vbInformation, head
            Cancel = True
            SendKeys ("{HOME}+{END}")
        End If
    End If

GONORECERROR:
    If err = 3021 Then
        MsgBox "Not A Valid User Name", vbInformation, head
        'Text2.SetFocus
        Cancel = True
        SendKeys ("{HOME}+{END}")
    End If
    'MsgBox err.Description
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then MaskEdBox1.SetFocus
If Password_Policy_Flag = "N" Then
If KeyAscii > 96 And KeyAscii < 124 Then
    KeyAscii = KeyAscii - 32
End If
End If
End Sub

