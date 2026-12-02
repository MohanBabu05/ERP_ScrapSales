VERSION 5.00
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.Form pdate1 
   Caption         =   "Change Processing Date"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000004&
      Caption         =   "Change && Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3810
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4845
      Width           =   1665
   End
   Begin VB.PictureBox Picture1 
      Height          =   2580
      Left            =   1710
      ScaleHeight     =   2520
      ScaleWidth      =   5850
      TabIndex        =   1
      Top             =   2010
      Width           =   5910
      Begin MSACAL.Calendar Calendar1 
         Height          =   2695
         Left            =   -15
         TabIndex        =   2
         Top             =   -75
         Width           =   5950
         _Version        =   524288
         _ExtentX        =   10504
         _ExtentY        =   4763
         _StockProps     =   1
         BackColor       =   14737632
         Year            =   2000
         Month           =   8
         Day             =   31
         DayLength       =   1
         MonthLength     =   2
         DayFontColor    =   4210816
         FirstDay        =   2
         GridCellEffect  =   1
         GridFontColor   =   8388608
         GridLinesColor  =   65280
         ShowDateSelectors=   -1  'True
         ShowDays        =   -1  'True
         ShowHorizontalGrid=   -1  'True
         ShowTitle       =   -1  'True
         ShowVerticalGrid=   -1  'True
         TitleFontColor  =   8388608
         ValueIsNull     =   0   'False
         BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C00000&
      Enabled         =   0   'False
      Height          =   2700
      Left            =   1650
      Style           =   1  'Graphical
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1950
      Width           =   6015
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Processing Date"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   480
      Left            =   3135
      TabIndex        =   3
      Top             =   1305
      Width           =   3240
   End
End
Attribute VB_Name = "pdate1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim Rs As Recordset
Private Sub Calendar1_Click()
On Error GoTo Calendar1_Click_Error

    Set DB = New Connection
    DB.Open connectstring
    If IsDate(Calendar1.Day & "/" & Calendar1.Month & "/" & Calendar1.Year) Then
    
        If CDate(Calendar1.Day & "/" & Calendar1.Month & "/" & Calendar1.Year) > Date Then
            MsgBox "Processing Date must be earlier or equal to System Date", vbInformation, head
            Calendar1.Day = Day(pdate)
            Calendar1.Month = Month(pdate)
            Calendar1.Year = Year(pdate)
            Exit Sub
        End If
        Screen.MousePointer = 11
        Set Rs = New Recordset
        Rs.Open "SELECT YEAR_CODE FROM IG_TRANYEAR WHERE '" & Format(pdate, "YYYY/MM/DD") & "' BETWEEN START_DATE AND END_DATE", DB, adOpenStatic, adLockBatchOptimistic
        If Rs.RecordCount > 0 Then
            YearNo = Rs(0)
            Screen.MousePointer = 0
        Else
         MsgBox "Please Define Year Number for this Processing Date", vbInformation, head
         trnyearflg = "Y"
         Tranyear.Show
         Screen.MousePointer = 0
        End If

        
        pdate = CDate(Calendar1.Day & "/" & Calendar1.Month & "/" & Calendar1.Year)
        yopym = fnyopym(pdate)
        ylastym = fnylastym(pdate)
        yfdate = fnyfdate(pdate)
        yldate = fnyldate(pdate)
        mfdate = fnmfdate(pdate)
        mldate = fnmldate(pdate)
        
    End If

Exit Sub
Calendar1_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Calendar1_Click of Form pdate1", vbInformation, head

End Sub
Private Sub Command2_Click()
On Error GoTo Command2_Click_Error

    MDIInvg.Caption = "Sales And Distribution " & DivAbbr & " (" & Right(yfdate, 4) & " - " & Right(yldate, 4) & ")"
    Unload Me

Exit Sub
Command2_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command2_Click of Form pdate1", vbInformation, head
End Sub
Private Sub Form_Load()
On Error GoTo Form_Load_Error

    Calendar1.Day = Day(pdate)
    Calendar1.Month = Month(pdate)
    Calendar1.Year = Year(pdate)

Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form pdate1", vbInformation, head
End Sub
