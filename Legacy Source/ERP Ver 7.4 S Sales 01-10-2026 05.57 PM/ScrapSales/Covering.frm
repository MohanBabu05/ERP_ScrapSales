VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Covering 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10680
      Top             =   5880
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Frame2 
      Caption         =   " "
      Height          =   2370
      Left            =   1380
      TabIndex        =   0
      Top             =   1320
      Width           =   5910
      Begin VB.CommandButton Command1 
         Caption         =   "&Crystal"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2520
         TabIndex        =   8
         Top             =   1920
         Width           =   1185
      End
      Begin VB.CommandButton Cmd_Ok 
         Caption         =   "&Report"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1080
         TabIndex        =   2
         Top             =   1920
         Width           =   1185
      End
      Begin VB.CommandButton Cmd_Exit 
         Cancel          =   -1  'True
         Caption         =   "&Exit"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3960
         TabIndex        =   1
         Top             =   1920
         Width           =   1185
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Height          =   360
         Left            =   2430
         TabIndex        =   3
         Top             =   1170
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   635
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Height          =   360
         Left            =   2445
         TabIndex        =   6
         Top             =   720
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   635
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label2 
         Caption         =   "Inv.Type"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1440
         TabIndex        =   7
         Top             =   750
         Width           =   945
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Inv.No."
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1455
         TabIndex        =   5
         Top             =   1200
         Width           =   750
      End
      Begin VB.Label CoveringLetter 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "Covering Letter"
         DataField       =   "&H8000000D&"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   405
         Left            =   15
         TabIndex        =   4
         Top             =   90
         Width           =   5865
      End
      Begin VB.Line Line1 
         X1              =   45
         X2              =   5895
         Y1              =   1755
         Y2              =   1755
      End
   End
End
Attribute VB_Name = "Covering"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim a As Integer
Dim LINECOUNT As Integer
Dim Rs As Recordset
Dim BCount As Double
Dim Icount As Integer
Dim BGross As Double
Dim BTare As Double

Private Sub Cmd_Exit_Click()
Unload Me
End Sub

Private Sub Cmd_Ok_Click()
On Error GoTo Cmd_Ok_Click_Error

LINECOUNT = 0
    Screen.MousePointer = 11
    Dim HeadStr As String
    Set DB = New Connection
    DB.Open connectstring
    Set rep = New Report.ReportView
    a = FreeFile
    pg = 1
    co = 0
    Close
    'Open "c:\balerep.txt" For Output As #a
    Open KALFOLDERDATA & "\balerep.TXT" For Output As #a
    Print #a, Chr(18)
    Print #a,
    Print #a,
    Call INVOICEHeader(CStr(pg), CStr(co), CStr(DataCombo1.Text), CStr(DataCombo1.Text), a)
    Set invrs = New Recordset
    invrs.Open "SELECT A.SLCODE,isnull(VEHIcLENO,'') vehicle_no,invono inv_no,slname,invDt as pdate,ADD1,ADD2,ADD3,pin,isnull(TNGST,'')TNGST,TNGSTDT,isnull(CGST,'') AS CGST,CGSTDT,isnull(CITY,'PINCODE')CITY,isnull(PIN,'')PIN FROM FA_SLMAS A,IG_wINVHD B WHERE b.divcode='" & divcode & "' and  A.SLCODE=B.party_CODE and B.invono='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
    If invrs.BOF Then
        MsgBox "No records found for this month", vbInformation, head
        Close #f
        Screen.MousePointer = 0
        Exit Sub
    End If
    Print #a, Space(1) + Chr(14) & CENTRE("COVERING LETTER", 37, " ") & Chr(18)
    Print #a, Space(5); "Ref :"; Padr(DivAbbr & " /SCRAP / " & (Right(invrs("inv_no"), 6)) & "/" & Year(yfdate) & " - " & Year(yldate), 42, " ");
    Print #a, Space(20); "Date  :" & Padr(Format(invrs("Pdate"), "DD-MM-YYYY"), 10, " ")
    Print #a, Space(5); String(84, "-")
    Print #a, Space(5); "TO : -"
    Print #a, Space(5); "M/s. " & Padr(invrs("slname"), 40, " "); Space(7)
    Print #a, Space(5); Padr(invrs("add1"), 40, " "); Space(4)
    Print #a, Space(5); Padr(invrs("add2"), 40, " ")
    Print #a, Space(5); Padr(invrs("add3"), 40, " ")
    Print #a, Space(5); Padr(invrs("CITY") & " - " & invrs("PIN"), 40, " ")
    Print #a, Space(5); "TNGST:"; Padr(invrs("TNGST") & " " & invrs("TNGSTDT"), 40, " ")
    Print #a, Space(5); "CST  :"; Padr(invrs("CGST") & " " & invrs("CGSTDT"), 40, " ")
    Print #a, Space(5); "Lorry No  :"; Padr(invrs("vehicle_no"), 20, " ")
    Print #a, Space(5); Space(2)
    LINECOUNT = 20
    Print #a, Space(5); "Dear Sir,"
    Print #a, Space(5)
    Print #a, Space(5); "Please find herewith the following for your records and reference."
    Print #a, Space(5); String(86, "-")
    Set Rs = New Recordset
    Rs.Open "select distinct A.invono,A.INVDT,TOTALAMT from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' AND INVONO='" & DataCombo1.Text & "'", DB, adOpenStatic
    Print #a, Space(5); "INVOICE NO. & DATE                                          "; Space(21); "VALUE"
    Print #a, Space(5); String(86, "-")
    Print #a, Space(5); Padr(Rs("INVONO") & Rs("INVDT"), 20, " "); Space(35); Padl("Rs. " & INF(Rs("TOTALAMT"), 2), 31, " ")
    Print #a, Space(5); String(86, "-")
    Print #a,
    Print #a,
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5); "Kindly acknowledge."
    Print #a, Space(5)
    Print #a, Space(5); "Thanking You."
    Print #a, Space(5)
    Print #a, Space(5); Space(44); divname
    Print #a, Space(5)
    Print #a, Space(5); Space(60); "VICE PRESIDENT (TECH)"
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5); "CC TO : AO/CBE"
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    Print #a, Space(5)
    
    'Print #a, Space(5); CENTRE("  Regd.Office :  'Vijayshree'  36, Archbishop Mathias Avenue, Madras - 600 028", 80, " ")
    Print #a, Chr(12)
    Close #a
'    Open "c:\balerep.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type balerep.txt > prn"
'    Close #a
'    REP.txtfile = "c:\balerep.txt"
'    REP.Batfile = "c:\balerep.bat"
     a = FreeFile
     Call KALBATPROCESS("balerep")
    Screen.MousePointer = 0


Exit Sub
Cmd_Ok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Cmd_Ok_Click of Form Covering", vbInformation, head
End Sub

Private Sub Command1_Click()
 Dim invno, InvType As String
    invno = "": InvType = ""
    
    InvType = DataCombo2.Text
    invno = DataCombo1.Text
    
    Dim ClsLtr   As New clsCrystal
    Set ClsLtr.cryRept = Cry_CoveringLetter
    ClsLtr.CrystalPrint
    
    CrystalReport1.Reset
    CrystalReport1.Connect = connectstring
    CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
    CrystalReport1.ParameterFields(0) = "@Divcode; " & divcode
    CrystalReport1.ParameterFields(1) = "@Invno; " & invno
    CrystalReport1.ParameterFields(2) = "@Invtype; " & InvType
    
    CrystalReport1.WindowShowPrintSetupBtn = True
    CrystalReport1.WindowShowSearchBtn = True
    CrystalReport1.WindowState = crptMaximized
 
    SendKeys "{ENTER}"
    CrystalReport1.Action = 1
    CrystalReport1.PrinterCopies = 1
    Screen.MousePointer = 0
    Exit Sub
End Sub


Private Sub DataCombo2_Change()
On Error GoTo DataCombo2_Change_Error

Set Rs = New Recordset
Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo1.RowSource = Rs
    DataCombo1.ListField = "invono"
    Rs.MoveFirst
    DataCombo1.Text = Rs(0)
End If


Exit Sub
DataCombo2_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataCombo2_Change of Form Covering", vbInformation, head
End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

Set DB = New Connection
DB.Open connectstring

Set rs1 = New Recordset
rs1.Open "Select distinct inv_type from ig_winvhd where invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and divcode='" & divcode & "' AND NOT INV_TYPE=' '", DB, adOpenStatic
If Not rs1.EOF Then
  Set DataCombo2.RowSource = rs1
    DataCombo2.ListField = "Inv_type"
    rs1.MoveFirst
    DataCombo2.Text = rs1(0)
End If

Set Rs = New Recordset
Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
If Not Rs.EOF Then
    Set DataCombo1.RowSource = Rs
    DataCombo1.ListField = "invono"
    Rs.MoveFirst
    DataCombo1.Text = Rs(0)
End If


Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form Covering", vbInformation, head
End Sub


Public Sub PRNHEAD()
On Error GoTo PRNHEAD_Error

Print #a,
Print #a, Space(5); String(82, "-")
Print #a, Space(5); "BAG NO   GROSS WT     TARE    BAG NO   GROSS  WT     TARE   BAG NO  GROSS WT  TARE "
Print #a, Space(5); String(82, "-")


Exit Sub
PRNHEAD_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure PRNHEAD of Form Covering", vbInformation, head
End Sub



